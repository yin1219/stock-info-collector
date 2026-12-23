import type { CalendarGateway } from '../services/conference-sync';

export interface GoogleCalendarApiPort {
  events: {
    list(input: Record<string, unknown>): Promise<{ data?: { items?: Array<{ summary?: string; status?: string; start?: { dateTime?: string; date?: string } }> } }>;
    insert(input: Record<string, unknown>): Promise<{ data?: { id?: string } }>;
  };
}

export function createGoogleCalendarGateway(calendar: GoogleCalendarApiPort): CalendarGateway {
  return {
    async hasEvent(input) {
      const response = await calendar.events.list({
        calendarId: input.calendarId,
        q: input.query,
        timeMin: input.start.toISOString(),
        timeMax: input.end.toISOString(),
        singleEvents: true,
        showDeleted: false,
        maxResults: 100,
      });
      return (response.data?.items ?? []).some(({ summary, status, start }) => {
        if (status === 'cancelled' || summary !== input.query || start?.date) return false;
        const startsAt = Date.parse(start?.dateTime ?? '');
        if (Number.isNaN(startsAt)) throw new Error('Google Calendar 活動時間格式無效，未新增活動');
        return startsAt === input.start.getTime();
      });
    },
    async insert(event) {
      const response = await calendar.events.insert({ calendarId: 'primary', requestBody: event });
      return { id: response.data?.id };
    },
  };
}
