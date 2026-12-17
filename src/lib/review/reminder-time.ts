export const reminderSettingsKey = (account: string) => 'sylar-reminders:' + account;

export function timeInZone(now: Date, timezone: string) {
  return new Intl.DateTimeFormat('en-GB', {timeZone: timezone, hour: '2-digit', minute: '2-digit', hourCycle: 'h23'}).format(now);
}

export function planningReminderTime(account: string) {
  try {
    const value = JSON.parse(localStorage.getItem(reminderSettingsKey(account)) ?? '{}')?.prefs?.planning;
    if (typeof value === 'string' && /^(?:[01][0-9]|2[0-3]):[0-5][0-9]$/.test(value)) return value;
  } catch {
    // The account's opt-in can still use the default delivery time.
  }
  return '00:00';
}
