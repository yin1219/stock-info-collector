export interface EmailSettings {
  enabled: boolean;
  start: string;
  end: string;
}

export const defaultEmailSettings: Readonly<EmailSettings> = { enabled: false, start: '18:00', end: '09:00' };
const validTime = /^(?:[01]\d|2[0-3]):[0-5]\d$/;

export function validateEmailSettings(value: unknown): EmailSettings {
  const input = value as Partial<EmailSettings> | null;
  if (!input || typeof input.enabled !== 'boolean' || typeof input.start !== 'string'
    || typeof input.end !== 'string' || !validTime.test(input.start) || !validTime.test(input.end)
    || input.start === input.end) throw new Error('下班時段格式無效，請選擇不同的開始與結束時間');
  return { enabled: input.enabled, start: input.start, end: input.end };
}

export function isAfterHours(now: Date, settings: EmailSettings): boolean {
  const time = new Intl.DateTimeFormat('en-GB', { timeZone: 'Asia/Taipei', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).format(now);
  const within = settings.start < settings.end
    ? time >= settings.start && time < settings.end
    : time >= settings.start || time < settings.end;
  return settings.enabled && within;
}
