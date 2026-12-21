import { createGraphClient } from '../graphClient.js';
import { getValidAccessTokenForSession, type UserSession } from '../tokenCache.js';
import { resolveMailboxTimeZone } from '../mailboxTimeZone.js';
import { resolveFrontendUrl } from '../frontendUrl.js';
import type { GrantLifetime } from '../indexGrants/config.js';

/**
 * A reminder before an index grant or a chosen site runs out.
 *
 * When a person opts in or renews, or an administrator picks or renews a
 * site, the console puts a short event on that person's own calendar ahead of
 * the end date, with their own delegated token, as the agent key reminder
 * does (agentKeyReminder.ts). Nobody else is invited, so nothing is sent. How
 * far ahead depends on the length picked: 14 days for 90 days or more, 7 for
 * 30, 3 for 14. "Always" has no end and no reminder. Best effort: a failure is
 * reported back and the opt-in stands.
 */

const DAY_MS = 24 * 60 * 60 * 1000;
const REMINDER_HOUR = 9;
const FALLBACK_HOUR_UTC = 16;
const REMINDER_LENGTH_MIN = 30;

/** Days before the end the reminder lands, or null for `always`. */
export function grantReminderLeadDays(lifetime: GrantLifetime): number | null {
  switch (lifetime) {
    case '14d':
      return 3;
    case '30d':
      return 7;
    case '90d':
    case '180d':
    case '365d':
      return 14;
    default:
      return null;
  }
}

/** When the reminder lands, in ms, or null when the length has none. */
export function grantReminderAtMs(lifetime: GrantLifetime, expiresAtMs: number | null): number | null {
  const lead = grantReminderLeadDays(lifetime);
  if (lead === null || expiresAtMs === null) return null;
  return expiresAtMs - lead * DAY_MS;
}

function wallClock(ms: number, hour: number): string {
  return `${new Date(ms).toISOString().slice(0, 10)}T${String(hour).padStart(2, '0')}:00:00`;
}

function plusMinutes(wall: string, minutes: number): string {
  const [date, time] = wall.split('T');
  const [h, m] = time.split(':').map(Number);
  const total = h * 60 + m + minutes;
  return `${date}T${String(Math.floor(total / 60) % 24).padStart(2, '0')}:${String(total % 60).padStart(2, '0')}:00`;
}

/** Create the reminder on the session owner's own calendar. Returns the event id, or null when the length has no reminder. */
export async function createIndexExpiryReminder(
  session: UserSession,
  input: { what: 'mailbox' | 'site'; name: string; lifetime: GrantLifetime; expiresAt: string | null },
): Promise<string | null> {
  const at = grantReminderAtMs(input.lifetime, input.expiresAt === null ? null : Date.parse(input.expiresAt));
  if (at === null || input.expiresAt === null) return null;
  const graph = createGraphClient(await getValidAccessTokenForSession(session));
  let tz = 'UTC';
  let hour = FALLBACK_HOUR_UTC;
  try {
    tz = await resolveMailboxTimeZone(graph);
    hour = REMINDER_HOUR;
  } catch {
    // UTC at a working hour, as the agent key reminder falls back to.
  }
  const start = wallClock(at, hour);
  const ends = new Date(input.expiresAt).toUTCString();
  const frontend = resolveFrontendUrl();
  const subject = input.what === 'mailbox' ? 'Your mailbox leaves the search index soon' : `Site "${input.name}" leaves the search index soon`;
  const content = [
    input.what === 'mailbox'
      ? `Your mailbox is in the search index until ${ends}. After that it stops syncing, and its entries are deleted within a day.`
      : `The site "${input.name}" is in the search index until ${ends}. After that it stops syncing, and its entries are deleted within a day.`,
    'To keep it, open the console and renew it. Syncing never extends it.',
    frontend ? `Open: ${frontend}` : '',
  ].filter((l) => l !== '').join('\n');
  const created = (await graph.api('/me/events').post({
    subject,
    body: { contentType: 'Text', content },
    start: { dateTime: start, timeZone: tz },
    end: { dateTime: plusMinutes(start, REMINDER_LENGTH_MIN), timeZone: tz },
    isAllDay: false,
    showAs: 'free',
    isReminderOn: true,
    reminderMinutesBeforeStart: 0,
    categories: ['Search index'],
  })) as { id?: string };
  if (!created?.id) throw new Error('Graph returned no event id');
  return created.id;
}
