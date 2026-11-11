import { it, expect } from 'vitest';
import { openDatabase } from '../../src/repositories/migrations';
import { createRepositories } from '../../src/repositories';
import { queueMarketNotification } from '../../src/main/market-notification-dispatch';

it('durably queues market Windows and Gmail intents before claiming the notice, retaining independent failures', async () => {
  const db = openDatabase(':memory:');
  try {
    const repositories = createRepositories(db); let mailRecorded = false;
    const dispatch = queueMarketNotification({ repositories, now: () => '2026-11-10T10:00:00Z',
      channel: { created: () => { mailRecorded = true; }, send: async () => { throw new Error('Windows unavailable'); } },
 });
    const work = dispatch('record:today:index-rise', '盤面紀錄', '今日漲幅前三');
    expect(repositories.notificationOutbox.count()).toBe(1); expect(mailRecorded).toBe(true);
    await work;
    expect(db.prepare('SELECT status FROM notification_outbox').get()).toEqual({ status: 'failed' });
    expect(repositories.jobRuns.list('market-record-notification')[0].status).toBe('failed');
  } finally { db.close(); }
});
