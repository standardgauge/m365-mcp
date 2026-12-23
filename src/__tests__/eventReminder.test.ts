import { eventReminderFields, MAX_REMINDER_MINUTES } from '../services/eventReminder.js';

// Graph types reminderMinutesBeforeStart as Int32. The validator backs both the
// MCP tools and the REST routes, so its boundaries are pinned here directly.
describe('eventReminderFields — reminderMinutesBeforeStart range', () => {
  it('caps at the Int32 maximum', () => {
    expect(MAX_REMINDER_MINUTES).toBe(2 ** 31 - 1);
  });

  it.each([0, 20160, 20161, 2 ** 31 - 1])('accepts %p', (m) => {
    expect(eventReminderFields({ reminderMinutesBeforeStart: m })).toEqual({ reminderMinutesBeforeStart: m });
  });

  it.each([-1, 2 ** 31, 0.5, Number.NaN, Number.POSITIVE_INFINITY, '0', null])('refuses %p', (m) => {
    expect(() => eventReminderFields({ reminderMinutesBeforeStart: m })).toThrow(
      'reminderMinutesBeforeStart must be a whole number of minutes from 0 to 2147483647',
    );
  });
});
