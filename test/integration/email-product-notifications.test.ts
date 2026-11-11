import { afterEach, expect, it } from 'vitest';
import { openDatabase } from '../../src/repositories/migrations';
import { createRepositories } from '../../src/repositories';
import { createEmailStore } from '../../src/repositories/email';
import { createAfterHoursEmail } from '../../src/services/after-hours-email';
import { createEmailNotificationChannel } from '../../src/services/email-notification-channel';
import { createMaterialMonitor } from '../../src/services/material-monitor';
import { createDefaultDisclosureMonitor } from '../../src/services/default-disclosure-monitor';
import { queueMarketNotification } from '../../src/main/market-notification-dispatch';
import { createMarketRecordsService } from '../../src/services/market-records';
import { workbook } from '../support/market-xlsx';
const closes: (() => void)[] = [];
afterEach(() => closes.splice(0).forEach(close => close()));
const at = '2026-11-10T10:00:00Z', date = '2026-11-10';
async function setup() {
  const db = openDatabase(':memory:'); closes.push(() => db.close());
  const repositories = createRepositories(db), store = createEmailStore(db);
  const windows: string[] = [], mails: string[] = [];
  const email = createAfterHoursEmail({ store, isolated: false, now: () => new Date(at),
    session: { status: async () => ({ status: 'connected', email: 'self@example.test' }), connect: async () => {}, disconnect: async () => {} },
    send: async (_owner, payload) => { mails.push(payload.title); } });
  email.saveSettings({ enabled: true, start: '18:00', end: '09:00' }); await email.initialize();
  const channel = createEmailNotificationChannel({ windows: { send: async message => { windows.push(message.title); } },
    capture: async (key, payload, createdAt) => { email.record(key, payload, createdAt); }, onFailure: error => { throw error; } });
  const company = repositories.companies.upsert({ market: 'TWSE', stockCode: '2330', name: '測試公司', updatedAt: at });
  repositories.watchlist.upsert({ companyId: company.id, active: true, category: '', notes: '', createdAt: at, updatedAt: at });
  return { db, repositories, store, email, channel, windows, mails };
}
it('routes actual material monitor, soft delete and reacquisition once per new notification version', async () => {
  const s = await setup();
  const record = { source: 'mops' as const, market: 'TWSE' as const, stockCode: '2330', companyName: '測試公司', sourceKey: 'mops:1',
    publishedAt: at, title: '測試公告', content: '完整公告', sourceUrl: 'https://mops.twse.com.tw/mops/web/index', revisionOf: null };
  const monitor = createMaterialMonitor({ repositories: s.repositories, channel: s.channel, now: () => at,
    primary: { fetchForDate: async () => ({ status: 'complete', dataDate: date, events: [record] }) } });
  const first = await monitor.run({ targetDate: date, idempotencyKey: 'material:first' });
  await s.email.drain(); expect(s.windows).toHaveLength(1); expect(s.mails).toHaveLength(1);
  s.repositories.materialEvents.softDelete(first.newEventIds[0], at);
  await monitor.run({ targetDate: date, idempotencyKey: 'material:reacquired' }); await s.email.drain();
  expect(s.windows).toHaveLength(2); expect(s.mails).toHaveLength(2);
  await monitor.run({ targetDate: date, idempotencyKey: 'material:same' }); await s.email.drain();
  expect(s.store.recent()).toHaveLength(2); expect(s.mails).toHaveLength(2);
});
it('routes actual disclosure summaries and the third consecutive source failure', async () => {
  const s = await setup();
  const disclosure = createDefaultDisclosureMonitor({ repositories: s.repositories, channel: s.channel, now: () => at,
    providers: { TWSE: { fetchForDate: async () => ({ market: 'TWSE', dataDate: date, records: [] }) },
      TPEX: { fetchForDate: async () => ({ market: 'TPEX', dataDate: date, records: [] }) } } });
  await disclosure.run({ targetDate: date, idempotencyKey: 'disclosure:today' }); await s.email.drain();
  expect(s.mails).toContain('違約交割揭露');
  const material = createMaterialMonitor({ repositories: s.repositories, channel: s.channel, now: () => at,
    primary: { fetchForDate: async () => { throw new Error('fixture network unavailable'); } } });
  for (const n of [1, 2, 3]) await material.run({ targetDate: date, idempotencyKey: `failure:${n}` });
  await s.email.drain(); expect(s.mails).toContain('資料來源異常'); expect(s.windows).toEqual(s.mails);
});
it('routes real market ranking and manual-import reminders with stable keys across corrections', async () => {
  const s = await setup();
  const pending: Promise<void>[] = [];
  const dispatch = queueMarketNotification({ repositories: s.repositories, channel: s.channel, now: () => at });
  const service = createMarketRecordsService({ db: s.db, now: () => new Date(at),
    fetchTradingDay: async () => true,
    fetchIndex: async () => [{ Date: '1151110', HighestIndex: '120', LowestIndex: '90', ClosingIndex: '110' }],
    notify: (title, body, key) => {
      pending.push(dispatch(key, title, body));
    } });
  service.importFile(workbook([['日期', '開盤價', '最高價', '最低價', '收盤價'], ['20261109', '100', '105', '95', '100']]), 'index');
  await service.refresh(); await s.email.drain();
  expect(s.mails).toContain('盤面紀錄'); expect(s.mails).toContain('法人日資料待更新');
  const count = s.mails.length;
  await service.refresh(); await s.email.drain(); expect(s.mails).toHaveLength(count);
  await Promise.all(pending);
  expect(s.store.recent().every(row => row.key.startsWith('windows:'))).toBe(true);
  expect(s.repositories.notificationOutbox.count()).toBe(count);
  expect(s.windows).toEqual(s.mails);
});
