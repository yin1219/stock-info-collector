import { expect, it, vi } from 'vitest';
import { createEmailNotificationChannel } from '../../src/services/email-notification-channel';
import { deliverOutboxNotification } from '../../src/services/notification-delivery';
import { openDatabase } from '../../src/repositories/migrations';
import { createRepositories } from '../../src/repositories';

it('waits for local capture before completing Windows, while preserving its independent success on capture failure', async () => {
  const db = openDatabase(':memory:');
  try {
    const repositories = createRepositories(db);
    const job = repositories.jobRuns.start({ kind: 'test', idempotencyKey: 'durable', startedAt: '2026-11-10T10:00:00Z' });
    let release!: () => void; const gate = new Promise<void>(resolve => { release = resolve; });
    const windows = { send: vi.fn(async () => {}) }, onFailure = vi.fn();
    const capture = vi.fn(async () => { await gate; });
    const channel = createEmailNotificationChannel({ windows, capture, onFailure });
    const input = { jobRunId: job.id, dedupeKey: 'durable', channel: 'windows-toast', payload: { title: 'test', body: 'summary', route: { type: 'source-status' as const } } };
    const operation = deliverOutboxNotification({ repositories, channel }, input);
    await vi.waitFor(() => expect(capture).toHaveBeenCalledOnce());
    expect(windows.send).not.toHaveBeenCalled(); release();
    expect((await operation).status).toBe('sent');
    capture.mockRejectedValueOnce(new Error('local failure'));
    expect((await deliverOutboxNotification({ repositories, channel }, { ...input, dedupeKey: 'failure' })).status).toBe('sent');
    expect(onFailure).toHaveBeenCalledOnce(); expect(windows.send).toHaveBeenCalledTimes(2);
  } finally { db.close(); }
});
