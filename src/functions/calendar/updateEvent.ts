import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { getValidAccessTokenForSession, getTenantId } from '../../services/tokenCache.js';
import { createGraphClient } from '../../services/graphClient.js';
import { withPolicyEnforcement } from '../../services/policyEnforcement.js';
import { checkCalendarAccess } from '../../services/calendarAccess.js';
import { assertOpaqueId, encodeGraphId } from '../../services/opaqueId.js';
import { resolveMailboxTimeZone } from '../../services/mailboxTimeZone.js';
import type { AuthResult } from '../../services/authMiddleware.js';
import { withSecurity } from '../../services/securityHeaders.js';
import { logAccess } from '../../services/auditLog.js';
import { LabelGate } from '../../services/sensitivityLabels.js';
import { auditClientAddress } from '../../services/clientAddress.js';
import {
  enforceEventUpdatePolicy,
  OutboundPolicyError,
} from '../../services/outboundPolicy.js';
import { toGraphAttendees, type GraphAttendee } from '../../services/calendarAttendees.js';
import { ToolCallError } from '../../services/toolCallError.js';
import { eventReminderFields } from '../../services/eventReminder.js';

// Graph's free/busy status enum for an event (event.showAs). Writable on both
// POST and PATCH; omitting it leaves the event's current status untouched.
type ShowAs = 'free' | 'tentative' | 'busy' | 'oof' | 'workingElsewhere' | 'unknown';

interface UpdateEventRequest {
  subject?: string;
  start?: string;
  end?: string;
  timeZone?: string;
  location?: string;
  body?: string;
  bodyType?: 'text' | 'html';
  /** Each an address (invited as required) or { email, type }; see calendarAttendees.ts. */
  attendees?: unknown[];
  isAllDay?: boolean;
  showAs?: ShowAs;
  isReminderOn?: boolean;
  reminderMinutesBeforeStart?: number;
}

async function updateEventHandler(
  request: HttpRequest,
  context: InvocationContext,
  auth: AuthResult,
): Promise<HttpResponseInit> {
  const userId = auth.userId;

  const eventId = request.params['eventId'];
  if (!eventId) {
    return { status: 400, jsonBody: { error: 'eventId path param is required' } };
  }
  assertOpaqueId(eventId, 'eventId');

  const reqBody = (await request.json()) as UpdateEventRequest;
  const calendarId = request.query.get('calendarId');
  if (calendarId) assertOpaqueId(calendarId, 'calendarId');

  // Parse attendees before any Graph call, so a bad entry is refused up front.
  let attendees: GraphAttendee[] | undefined;
  if (reqBody.attendees !== undefined) {
    try {
      attendees = toGraphAttendees(reqBody.attendees);
    } catch (err: unknown) {
      if (err instanceof ToolCallError) return { status: 400, jsonBody: { error: err.message } };
      throw err;
    }
  }
  let reminder: ReturnType<typeof eventReminderFields>;
  try {
    reminder = eventReminderFields(reqBody);
  } catch (err: unknown) {
    if (err instanceof ToolCallError) return { status: 400, jsonBody: { error: err.message } };
    throw err;
  }

  const accessToken = await getValidAccessTokenForSession(auth.session);
  const graph = createGraphClient(accessToken);

  // Deny-list enforcement (by ID and name) for the explicit or default calendar.
  const tenantId = await getTenantId(userId);
  const violation = await checkCalendarAccess(graph, tenantId, userId, calendarId ?? undefined);
  if (violation) {
    return { status: violation.status, jsonBody: { error: violation.error } };
  }

  // Resolve a time zone only when start/end is actually being changed. Honor an
  // explicit timeZone, else default to the mailbox's own zone; never
  // guess a hardcoded one, and skip the mailbox lookup entirely when no time is
  // being rescheduled.
  const tz = (reqBody.start !== undefined || reqBody.end !== undefined)
    ? (reqBody.timeZone ?? (await resolveMailboxTimeZone(graph)))
    : reqBody.timeZone;
  const patch: Record<string, unknown> = {};

  if (reqBody.subject !== undefined) patch.subject = reqBody.subject;
  if (reqBody.isAllDay !== undefined) patch.isAllDay = reqBody.isAllDay;
  if (reqBody.start !== undefined) patch.start = { dateTime: reqBody.start, timeZone: tz };
  if (reqBody.end !== undefined) patch.end = { dateTime: reqBody.end, timeZone: tz };
  if (reqBody.location !== undefined) patch.location = { displayName: reqBody.location };
  if (reqBody.body !== undefined) {
    patch.body = {
      contentType: reqBody.bodyType === 'html' ? 'HTML' : 'Text',
      content: reqBody.body,
    };
  }
  if (attendees !== undefined) patch.attendees = attendees;
  // Free/busy status. Only patch it when supplied so an omitted showAs leaves
  // the event's current status untouched.
  if (reqBody.showAs !== undefined) patch.showAs = reqBody.showAs;
  // Reminder. Each field only when supplied, so an omitted one leaves the
  // event's current reminder untouched.
  Object.assign(patch, reminder);

  const encEventId = encodeGraphId(eventId, 'eventId');
  const apiPath = calendarId
    ? `/me/calendars/${encodeGraphId(calendarId, 'calendarId')}/events/${encEventId}`
    : `/me/events/${encEventId}`;

  // Outbound policy: an organizer's edit goes to every attendee as an update.
  try {
    await enforceEventUpdatePolicy(graph, tenantId, userId, apiPath, patch, reqBody.attendees);
  } catch (err: unknown) {
    if (err instanceof OutboundPolicyError) return outboundDenied(auth, tenantId, request, err);
    throw err;
  }

  const result = await graph.api(apiPath).patch(patch);
  const subject = await new LabelGate({ tenantId, session: auth.session, subject: userId, operation: 'calendar.update', source: 'http' })
    .echoableSubject(graph, apiPath, result.subject);

  return {
    status: 200,
    jsonBody: {
      id: result.id,
      subject,
      start: result.start,
      end: result.end,
      status: 'updated',
    },
  };
}

/** Refuse with 403 and record the refusal, as the policy wrapper does for its own checks. */
function outboundDenied(auth: AuthResult, tenantId: string, request: HttpRequest, err: OutboundPolicyError): HttpResponseInit {
  logAccess({
    tenantId,
    userId: auth.userId,
    userEmail: auth.session.email,
    deviceLabel: auth.session.deviceLabel,
    operation: 'calendar.patch',
    result: 'denied',
    reason: err.message,
    source: 'http',
    ip: auditClientAddress(request),
  });
  return { status: 403, jsonBody: { error: err.message } };
}

app.http('updateEvent', {
  methods: ['PATCH'],
  authLevel: 'anonymous',
  route: 'api/calendar/events/{eventId}',
  handler: withSecurity(withPolicyEnforcement('calendar', updateEventHandler, {
    mutating: true,
    getDenyListPaths: (req) => {
      const calendarId = req.query.get('calendarId');
      return calendarId ? [calendarId] : [];
    },
  })),
});
