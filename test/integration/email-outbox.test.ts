import { afterEach, describe, expect, it } from 'vitest';
import Database from 'better-sqlite3';
import { createRepositories } from '../../src/repositories';
import { existsSync } from 'node:fs';
import { openDatabase } from '../../src/repositories/migrations';
import { createEmailStore } from '../../src/repositories/email';
import { createTestPaths } from '../support';

const closers: Array<() => void | Promise<void>> = [];
afterEach(async () => { for (const close of closers.splice(0).reverse()) await close(); });
async function setup() {
  const paths = await createTestPaths(); closers.push(paths.cleanup);
  const db = openDatabase(paths.database); closers.push(() => db.close());
  return { db, paths, store: createEmailStore(db) };
}
const input = { key: 'windows:id', createdAt: '2026-11-10T10:00:00Z', eligible: true,
  settingsVersion: 'v1', recipient: 'test@example.test', payload: { title: '公告', body: '摘要' } };

describe('email outbox v7', () => {
  it('persists settings, original eligibility and independent notification identities across reopen', async () => {
    const { db, paths, store } = await setup();
    expect(store.settings().enabled).toBe(false);
    store.saveSettings({ enabled: true, start: '18:00', end: '09:00' }, input.createdAt);
    store.enqueue(input); store.enqueue({ ...input, eligible: false, recipient: 'other@example.test' });
    expect(store.recent()).toHaveLength(1);
    expect(store.recent()[0]).toMatchObject({ eligible: 1, recipient: input.recipient, status: 'pending' });
    const other = new Database(paths.database); closers.push(() => other.close());
    expect(createEmailStore(other).settings()).toMatchObject({ enabled: true });
    expect(createEmailStore(other).claim(input.createdAt)).toMatchObject({ key: input.key, attempts: 1, status: 'sending' });
    expect(store.claim(input.createdAt)).toBeUndefined();
    store.finish(input.key, 'sent', input.createdAt);
    expect(store.claim('2026-11-11T10:00:00Z')).toBeUndefined();
    expect(db.prepare('SELECT count(*) AS n FROM email_attempts').get()).toEqual({ n: 1 });
  });
  it('marks interrupted sends unknown, requires explicit retry and never claims skipped records', async () => {
    const { store } = await setup();
    store.enqueue({ ...input, key: 'skip', eligible: false });
    store.enqueue(input); store.claim(input.createdAt);
    store.recoverInterrupted(input.createdAt);
    expect(store.recent().find(r => r.key === input.key)?.status).toBe('unknown');
    expect(store.claim(input.createdAt)).toBeUndefined();
    store.retryUnknown(input.key, input.recipient);
    expect(store.claim(input.createdAt)?.key).toBe(input.key);
    expect(() => store.retryUnknown('skip', input.recipient)).toThrow();
  });
  it('creates a pre-v7 backup and preserves legacy Windows history without mailing old records', async () => {
    const { db, paths } = await setup();
    const repositories = createRepositories(db);
    const job = repositories.jobRuns.start({ kind: 'test', idempotencyKey: 'legacy', startedAt: input.createdAt });
    const windows = repositories.notificationOutbox.enqueue({ jobRunId: job.id, dedupeKey: 'old-notification', channel: 'windows-toast', createdAt: input.createdAt, payloadJson: JSON.stringify(input.payload) });
    repositories.notificationOutbox.setStatus(windows.id, 'sent', input.createdAt);
    db.exec("DROP TABLE email_attempts; DROP TABLE email_outbox; DELETE FROM schema_migrations WHERE version = 7");
    // Reuse a separate path to ensure the migration writes its backup.
    const target = paths.database + '.v6'; db.prepare('VACUUM INTO ?').run(target);
    const upgraded = openDatabase(target); closers.push(() => upgraded.close());
    expect(existsSync(target + '.pre-v7.backup')).toBe(true);
    expect(upgraded.prepare('SELECT status FROM notification_outbox').get()).toEqual({ status: 'sent' });
    const migrated = createEmailStore(upgraded);
    expect(migrated.recent()[0]).toMatchObject({ key: 'windows:' + windows.id, status: 'skipped' });
    expect(migrated.claim(input.createdAt)).toBeUndefined();
    const backup = new Database(target + '.pre-v7.backup', { readonly: true });
    try { expect(backup.prepare('SELECT MAX(version) AS v FROM schema_migrations').get()).toEqual({ v: 6 }); }
    finally { backup.close(); }
    expect(upgraded.prepare('SELECT MAX(version) AS v FROM schema_migrations').get()).toEqual({ v: 7 });
  });
});
