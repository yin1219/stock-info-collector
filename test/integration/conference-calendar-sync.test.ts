import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDatabase } from '../../src/repositories/migrations';
import { createRepositories } from '../../src/repositories';
import { createConferenceSyncService } from '../../src/services/conference-sync';
import { createGoogleCalendarGateway } from '../../src/providers/google-calendar';
import { createTestPaths, type TestPaths } from '../support';

let paths: TestPaths | undefined;
afterEach(async () => { await paths?.cleanup(); paths = undefined; });

const conference = (CompId: string, CompName: string, Time: string) => ({
  CompId, CompName, Time, Location: '線上法人說明會', Content: 'fixture 內容',
  SourceUrl: `https://mops.twse.com.tw/mops/web/t100sb07_1?co_id=${CompId}`,
});

describe('conference-calendar-sync / service integration', () => {
  it('rechecks a locally synced conference and does not insert while the remote event still exists', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let calendarCalls = 0;
    let remoteExists = false;
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { calendarCalls += 1; return remoteExists; },
        async insert() { calendarCalls += 1; remoteExists = true; return { id: 'existing-local-event-id' }; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const source = conference('2317', '測試電子股份有限公司', '115/09/29 時間：10 點 0 分 (24小時制)');
      const first = await service.sync([source]);
      expect(first[0]).toMatchObject({ status: 'synced' });
      expect(calendarCalls).toBe(2);

      const second = await service.sync([source]);
      expect(second[0]).toMatchObject({ status: 'existing', conferenceId: first[0].conferenceId });
      expect(calendarCalls).toBe(3);
      expect(repositories.calendarSyncs.find(first[0].conferenceId!)).toMatchObject({
        status: 'existing',
      });
    } finally { database.close(); }
  });

  it('keeps a previously found Calendar event marked existing on a repeated sync', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let lookups = 0;
    let inserts = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { lookups += 1; return true; },
        async insert() { inserts += 1; return { id: 'should-not-exist' }; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const source = conference('2454', '聯發科技股份有限公司', '115/09/28 時間：14 點 30 分 (24小時制)');
      const first = await service.sync([source]);
      const second = await service.sync([source]);
      expect(first[0].status).toBe('existing');
      expect(second[0].status).toBe('existing');
      expect(lookups).toBe(2);
      expect(inserts).toBe(0);
    } finally { database.close(); }
  });

  it.each(['existing', 'synced'] as const)('recreates a future event deleted from Google after local status %s', async (priorStatus) => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let remoteExists = priorStatus === 'existing';
    let inserts = 0;
    let lookups = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { lookups += 1; return remoteExists; },
        async insert() { inserts += 1; remoteExists = true; return { id: `replacement-${inserts}` }; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const source = conference('2454', '聯發科技股份有限公司', '115/09/28 時間：14 點 30 分 (24小時制)');
      const first = await service.sync([source]);
      expect(first[0].status).toBe(priorStatus);
      remoteExists = false;
      const second = await service.sync([source]);
      expect(second[0]).toMatchObject({ status: 'synced', conferenceId: first[0].conferenceId });
      expect(lookups).toBe(2);
      expect(inserts).toBe(priorStatus === 'synced' ? 2 : 1);
      expect(repositories.calendarSyncs.find(first[0].conferenceId!)).toMatchObject({
        status: 'synced', calendarEventId: `replacement-${inserts}`,
      });
    } finally { database.close(); }
  });

  it('does not replace a previously existing event when the remote lookup fails', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let lookup = 0;
    let inserts = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { if (++lookup === 1) return true; throw new Error('temporary Calendar lookup failure'); },
        async insert() { inserts += 1; return { id: 'unexpected' }; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const source = conference('2454', '聯發科技股份有限公司', '115/09/28 時間：14 點 30 分 (24小時制)');
      expect((await service.sync([source]))[0].status).toBe('existing');
      const retry = await service.sync([source]);
      expect(retry[0]).toMatchObject({ status: 'failed', errorMessage: 'temporary Calendar lookup failure' });
      expect(inserts).toBe(0);
    } finally { database.close(); }
  });

  it('stores sync outcomes, avoids existing calendar events, and continues after one invalid event', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    const now = '2026-09-25T00:00:00.000Z';
    const calendarCalls: string[] = [];
    const inserts: string[] = [];
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent(input) { calendarCalls.push(input.query); return input.query.startsWith('2454-'); },
        async insert(event) { inserts.push(event.summary); return { id: `calendar:${event.summary}` }; },
      },
      now: () => now,
    });
    try {
      const result = await service.sync([
        conference('2454', '聯發科技股份有限公司', '115/09/28 時間：14 點 30 分 (24小時制)'),
        conference('1101', '測試失敗股份有限公司', 'not a valid conference time'),
        conference('2317', '測試電子股份有限公司', '115/09/29 時間：10 點 0 分 (24小時制)'),
      ]);
      expect(result.map(({ status }) => status)).toEqual(['existing', 'failed', 'synced']);
      expect(calendarCalls).toEqual(['2454-聯發科技股份有限公司 法說會', '2317-測試電子股份有限公司 法說會']);
      expect(inserts).toEqual(['2317-測試電子股份有限公司 法說會']);
      expect(repositories.conferences.list()).toHaveLength(2);
      expect(repositories.conferences.find(result[0].conferenceId!)).toMatchObject({
        sourceUrl: 'https://mops.twse.com.tw/mops/web/t100sb07_1?co_id=2454',
      });
      expect(repositories.calendarSyncs.find(result[0].conferenceId!)).toMatchObject({ status: 'existing' });
      expect(repositories.calendarSyncs.find(result[2].conferenceId!)).toMatchObject({ status: 'synced', calendarEventId: 'calendar:2317-測試電子股份有限公司 法說會' });
    } finally { database.close(); }
  });

  it('does not query or create Calendar entries for expired conferences', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let calls = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: { async hasEvent() { calls += 1; return false; }, async insert() { calls += 1; return {}; } },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const result = await service.sync([conference('2454', '聯發科技股份有限公司', '115/09/20 時間：14 點 30 分 (24小時制)')]);
      expect(result).toMatchObject([{ status: 'expired' }]);
      expect(calls).toBe(0);
      expect(repositories.conferences.list()).toHaveLength(1);
    } finally { database.close(); }
  });

  it('records Calendar lookup failures, accepts nested event IDs, and keeps syncing the batch', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    repositories.companies.upsert({ market: 'TPEX', stockCode: '6488', name: '既有上櫃公司', updatedAt: '2026-09-25T00:00:00.000Z' });
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent(input) {
          if (input.query.startsWith('2317-')) throw new Error('calendar temporarily unavailable');
          return false;
        },
        async insert(event) {
          if (event.summary.startsWith('6488-')) throw 'raw calendar insertion failure';
          return event.summary.startsWith('2308-') ? { data: { id: 'nested-calendar-id' } } : {};
        },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const results = await service.sync([
        conference('2317', '查詢失敗公司', '115/09/29 時間：10 點 0 分 (24小時制)'),
        conference('2308', '巢狀事件代號公司', '115/09/29 時間：11 點 0 分 (24小時制)'),
        conference('2890', '無事件代號公司', '115/09/29 時間：12 點 0 分 (24小時制)'),
        conference('6488', '既有上櫃公司', '115/09/29 時間：13 點 0 分 (24小時制)'),
      ]);
      expect(results.map(({ status }) => status)).toEqual(['failed', 'synced', 'synced', 'failed']);
      expect(repositories.calendarSyncs.find(results[0].conferenceId!)).toMatchObject({ status: 'failed', lastError: 'calendar temporarily unavailable' });
      expect(repositories.calendarSyncs.find(results[1].conferenceId!)).toMatchObject({ status: 'synced', calendarEventId: 'nested-calendar-id' });
      expect(repositories.calendarSyncs.find(results[2].conferenceId!)).toMatchObject({ status: 'synced', calendarEventId: null });
      expect(results[3]).toMatchObject({ status: 'failed', errorMessage: 'raw calendar insertion failure' });
      expect(repositories.calendarSyncs.find(results[3].conferenceId!)).toMatchObject({ status: 'failed', lastError: 'raw calendar insertion failure' });
    } finally { database.close(); }
  });

  it('does not persist or return a token embedded in a Calendar lookup failure', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { throw new Error('Google timeout; access_token=LOOKUP-TOKEN-MUST-NOT-SAVE'); },
        async insert() { return {}; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const result = await service.sync([conference('2454', '聯發科技', '115/09/29 時間：10 點 0 分 (24小時制)')]);
      expect(result[0].status).toBe('failed');
      expect(result[0].errorMessage).not.toContain('LOOKUP-TOKEN-MUST-NOT-SAVE');
      expect(repositories.calendarSyncs.find(result[0].conferenceId!)?.lastError).not.toContain('LOOKUP-TOKEN-MUST-NOT-SAVE');
    } finally { database.close(); }
  });

  it('stops Calendar writes on rejected credentials and keeps all unsynced conferences pending', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let calendarCalls = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: {
        async hasEvent() { calendarCalls += 1; const error = new Error('invalid_grant'); Object.assign(error, { code: 401 }); throw error; },
        async insert() { calendarCalls += 1; return {}; },
      },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const results = await service.sync([
        conference('2330', '測試公司', '115/09/29 時間：10 點 0 分 (24小時制)'),
        conference('2317', '另一測試公司', '115/09/29 時間：11 點 0 分 (24小時制)'),
      ]);
      expect(calendarCalls).toBe(1);
      expect(results.map(({ status }) => status)).toEqual(['failed', 'pending']);
      expect(repositories.conferences.list()).toHaveLength(2);
      expect(repositories.calendarSyncs.find(results[0].conferenceId!)).toMatchObject({ status: 'pending' });
      expect(repositories.calendarSyncs.find(results[1].conferenceId!)).toMatchObject({ status: 'pending' });
      expect(results[0]).toMatchObject({ authorizationRequired: true });
    } finally { database.close(); }
  });

  it('reports a storage failure per conference and does not call Calendar', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    repositories.transaction = () => { throw new Error('disk is read-only'); };
    let calendarCalls = 0;
    const service = createConferenceSyncService({
      repositories,
      calendar: { async hasEvent() { calendarCalls += 1; return false; }, async insert() { calendarCalls += 1; return {}; } },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const result = await service.sync([conference('2330', '測試公司', '115/09/29 時間：10 點 0 分 (24小時制)')]);
      expect(result).toMatchObject([{ status: 'failed', errorMessage: 'disk is read-only' }]);
      expect(calendarCalls).toBe(0);
      expect(repositories.conferences.list()).toHaveLength(0);
    } finally { database.close(); }
  });

  it('recognizes a string-form OAuth rejection and leaves the attempted conference pending', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    const service = createConferenceSyncService({
      repositories,
      calendar: { async hasEvent() { throw 'invalid_grant'; }, async insert() { return {}; } },
      now: () => '2026-09-25T00:00:00.000Z',
    });
    try {
      const result = await service.sync([conference('2330', '測試公司', '115/09/29 時間：10 點 0 分 (24小時制)')]);
      expect(result).toMatchObject([{ status: 'failed', authorizationRequired: true }]);
      expect(repositories.calendarSyncs.find(result[0].conferenceId!)).toMatchObject({ status: 'pending' });
    } finally { database.close(); }
  });

  it('uses the injected fake system clock when no explicit clock port is supplied', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    vi.useFakeTimers();
    vi.setSystemTime(new Date('2026-09-25T00:00:00.000Z'));
    const service = createConferenceSyncService({
      repositories,
      calendar: { async hasEvent() { return false; }, async insert() { return { id: 'fake-clock-event' }; } },
    });
    try {
      const results = await service.sync([conference('2330', '測試公司', '115/09/29 時間：10 點 0 分 (24小時制)')]);
      expect(results).toMatchObject([{ status: 'synced' }]);
    } finally {
      vi.useRealTimers();
      database.close();
    }
  });
});

describe('conference-calendar-sync / multiple sessions and saved history', () => {
  it('keeps overlapping same-company sessions separate using the real Calendar gateway contract', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    const remote: Array<{ summary: string; start: { dateTime: string }; end: { dateTime: string } }> = [];
    const insert = vi.fn(async (input: Record<string, unknown>) => { remote.push(input.requestBody as typeof remote[number]); return { data: { id: `fake-${remote.length}` } }; });
    const calendar = createGoogleCalendarGateway({ events: {
      async list(input) { return { data: { items: remote.filter(event => Date.parse(event.start.dateTime) < Date.parse(String(input.timeMax)) && Date.parse(event.end.dateTime) > Date.parse(String(input.timeMin))) } }; }, insert,
    } });
    const service = createConferenceSyncService({ repositories, calendar, now: () => '2026-12-21T11:00:00.000Z' });
    const sources = [conference('4971', 'IET-KY', '115/12/23 時間：10 點 0 分'), conference('4971', 'IET-KY', '115/12/23 時間：11 點 0 分')];
    try {
      expect((await service.sync(sources)).map(row => row.status)).toEqual(['synced', 'synced']);
      expect((await service.sync(sources)).map(row => row.status)).toEqual(['existing', 'existing']);
      expect(insert).toHaveBeenCalledTimes(2);
      expect(repositories.conferences.list()).toHaveLength(2);
    } finally { database.close(); }
  });
  it('saves both sessions, syncs future sessions once, and preserves Calendar history after expiry', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    let instant = '2026-12-21T11:00:00.000Z';
    const remote = new Set<string>();
    const hasEvent = vi.fn(async (input) => remote.has(input.start.toISOString()));
    const insert = vi.fn(async (event) => { remote.add(event.start.dateTime); return { id: `event-${remote.size}` }; });
    const service = createConferenceSyncService({ repositories, calendar: { hasEvent, insert }, now: () => instant });
    const sources = [conference('4971', 'IET-KY', '115/12/22 時間：14 點 0 分'), conference('4971', 'IET-KY', '115/12/23 時間：14 點 0 分')];
    try {
      const first = await service.sync(sources);
      expect(first.map(row => row.status)).toEqual(['synced', 'synced']);
      expect(repositories.conferences.list()).toHaveLength(2);
      expect(new Set(repositories.conferences.list().map(row => row.sourceKey)).size).toBe(2);
      expect((await service.sync(sources)).map(row => row.status)).toEqual(['existing', 'existing']);
      expect(insert).toHaveBeenCalledTimes(2);
      const history = repositories.calendarSyncs.find(first[0].conferenceId!)!;
      instant = '2026-12-23T02:00:00.000Z';
      const third = await service.sync(sources);
      expect(third.map(row => row.status)).toEqual(['expired', 'existing']);
      expect(third[0].conferenceId).toBe(first[0].conferenceId);
      expect(repositories.calendarSyncs.find(first[0].conferenceId!)).toEqual(history);
      expect(hasEvent).toHaveBeenCalledTimes(5);
      expect(insert).toHaveBeenCalledTimes(2);
      expect(repositories.conferences.list()).toHaveLength(2);
    } finally { database.close(); }
  });

  it('saves a newly discovered expired session along with a future session without querying its Calendar window', async () => {
    paths = await createTestPaths();
    const database = openDatabase(paths.database);
    const repositories = createRepositories(database);
    const hasEvent = vi.fn(async () => false);
    const insert = vi.fn(async () => ({ id: 'only-future-event' }));
    const service = createConferenceSyncService({ repositories, calendar: { hasEvent, insert }, now: () => '2026-12-23T02:00:00.000Z' });
    try {
      const results = await service.sync([conference('4971', 'IET-KY', '115/12/22 時間：14 點 0 分'), conference('4971', 'IET-KY', '115/12/23 時間：14 點 0 分')]);
      expect(results.map(row => row.status)).toEqual(['expired', 'synced']);
      expect(repositories.conferences.list()).toHaveLength(2);
      expect(results[0].conferenceId).toBeTruthy();
      expect(repositories.calendarSyncs.find(results[0].conferenceId!)).toBeUndefined();
      expect(hasEvent).toHaveBeenCalledOnce();
      expect(insert).toHaveBeenCalledOnce();
    } finally { database.close(); }
  });
});
