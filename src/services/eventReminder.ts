/**
 * Reminder fields for create_event / update_event, shared by the MCP tools and
 * the REST routes.
 *
 * Graph's event carries the reminder as two writable fields, `isReminderOn`
 * and `reminderMinutesBeforeStart`. Without them every event the server writes
 * gets the mailbox default reminder, and a hold that should stay silent
 * (a roll-up or transition block) cannot be created that way.
 *
 * Each field is copied only when supplied, so an omitted one leaves Graph's
 * default on create and the event's current value on update. A supplied value
 * of the wrong type is refused rather than dropped or coerced: the string
 * "false" must not turn into a reminder that stays on.
 */

import { ToolCallError } from './toolCallError.js';

/**
 * The largest reminderMinutesBeforeStart accepted: Graph types the field as
 * Int32, so this is the Int32 maximum. Outlook's own picker stops at two weeks
 * (20160), but Graph stores longer lead times and a caller may want one, so
 * the server enforces Graph's contract rather than a client's menu.
 */
export const MAX_REMINDER_MINUTES = 2_147_483_647;

export interface EventReminderInput {
  isReminderOn?: unknown;
  reminderMinutesBeforeStart?: unknown;
}

/**
 * The reminder fields to put on a Graph event POST or PATCH body. Returns an
 * empty object when neither was supplied. Throws ToolCallError on a value of
 * the wrong type or out of range.
 */
export function eventReminderFields(input: EventReminderInput): {
  isReminderOn?: boolean;
  reminderMinutesBeforeStart?: number;
} {
  const out: { isReminderOn?: boolean; reminderMinutesBeforeStart?: number } = {};
  if (input.isReminderOn !== undefined) {
    if (typeof input.isReminderOn !== 'boolean') {
      throw new ToolCallError('isReminderOn must be true or false');
    }
    out.isReminderOn = input.isReminderOn;
  }
  if (input.reminderMinutesBeforeStart !== undefined) {
    const m = input.reminderMinutesBeforeStart;
    if (typeof m !== 'number' || !Number.isInteger(m) || m < 0 || m > MAX_REMINDER_MINUTES) {
      throw new ToolCallError(
        `reminderMinutesBeforeStart must be a whole number of minutes from 0 to ${MAX_REMINDER_MINUTES} (Graph Int32)`,
      );
    }
    out.reminderMinutesBeforeStart = m;
  }
  return out;
}
