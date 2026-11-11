import { randomUUID } from 'node:crypto';
import { isAfterHours } from '../domain/after-hours-email';
import { createEmailStore, type EmailPayload, type EmailRecord } from '../repositories/email';
import { classifyGmailError } from '../providers/gmail';
import type { GmailStatus } from './gmail-session';

export function createAfterHoursEmail(deps: {
  store: ReturnType<typeof createEmailStore>;
  session: { status(): Promise<GmailStatus>; connect(): Promise<unknown>; disconnect(): Promise<unknown> };
  send(recipient: string, payload: EmailPayload, createdAt: string): Promise<void>;
  now?: () => Date;
  isolated: boolean;
}) {
  const now = () => (deps.now?.() ?? new Date()).toISOString();
  let draining = false;
  let account: GmailStatus | undefined;
  async function readAccount() {
    account = await deps.session.status();
    return account;
  }
  if (!deps.isolated) deps.store.recoverInterrupted(now());
  async function deliver(item: EmailRecord) {
    try {
      const account = await deps.session.status();
      if (account.status !== 'connected' || account.email !== item.recipient) {
        deps.store.finish(item.key, 'account-review', now(), '寄件帳戶不同或已中斷，待確認原帳戶後處理');
        return;
      }
      await deps.send(item.recipient, JSON.parse(item.payloadJson) as EmailPayload, item.createdAt);
      deps.store.finish(item.key, 'sent', now());
    } catch (error) {
      const failure = classifyGmailError(error);
      const status = failure.kind === 'unknown' ? 'unknown' : failure.kind === 'retryable' ? 'failed' : 'account-review';
      deps.store.finish(item.key, status, now(), failure.message);
    }
  }
  const service = {
    async initialize() {
      try { await readAccount(); }
      catch (error) { account = { status: 'disconnected' }; throw error; }
    },
    record(key: string, payload: EmailPayload, createdAt: string) {
      if (deps.isolated) return;
      if (!account) throw new Error('Gmail 通知服務尚未初始化');
      const settings = deps.store.settings();
      deps.store.enqueue({ key, payload, createdAt, settingsVersion: settings.version, recipient: account.email ?? '',
        eligible: account.status === 'connected' && isAfterHours(new Date(createdAt), settings) });
    },
    async get() {
      return { settings: deps.store.settings(), account: await readAccount(),
        deliveries: deps.store.recent().map(({ payloadJson, settingsVersion, eligible, ...item }) => ({
          ...item, title: (JSON.parse(payloadJson) as EmailPayload).title,
        })), isolated: deps.isolated };
    },
    saveSettings(value: unknown) { return deps.store.saveSettings(value, now()); },
    async connect() {
      if (deps.isolated) throw new Error('隔離模式不連正式 Gmail');
      await deps.session.connect(); return service.get();
    },
    async disconnect() {
      account = { status: 'disconnected' };
      await deps.session.disconnect();
      return service.get();
    },
    async capture(key: string, payload: EmailPayload, createdAt: string) {
      if (deps.isolated) return;
      await readAccount();
      service.record(key, payload, createdAt);
      await service.drain();
    },
    async drain() {
      if (deps.isolated || draining || !deps.store.settings().enabled) return;
      draining = true;
      try {
        if ((await readAccount()).status !== 'connected') return;
        for (let count = 0; count < 20; count += 1) {
          if (!deps.store.settings().enabled) break;
          const item = deps.store.claim(now());
          if (!item) break;
          await deliver(item);
        }
      } finally { draining = false; }
    },
    async sendTest() {
      if (deps.isolated) throw new Error('隔離模式不寄正式 Gmail');
      const account = await deps.session.status();
      if (account.status !== 'connected' || !account.email) throw new Error('請先連線 Gmail 並完成寄信授權');
      const createdAt = now(), key = `test:${randomUUID()}`;
      deps.store.enqueue({ key, createdAt, eligible: true, settingsVersion: deps.store.settings().version,
        recipient: account.email, payload: { title: '股市記者小幫手｜測試郵件', body: '這是一封由你操作發送的測試信。請確認手機 Gmail 通知設定。' } });
      const item = deps.store.claim(now(), key);
      if (item) await deliver(item);
      return service.get();
    },
    async retry(key: string) {
      if (deps.isolated) throw new Error('隔離模式不寄正式 Gmail');
      const account = await deps.session.status();
      if (account.status !== 'connected' || !account.email) throw new Error('請先重新連線 Gmail');
      deps.store.retryUnknown(key, account.email);
      const item = deps.store.claim(now(), key);
      if (item) await deliver(item);
      return service.get();
    },
  };
  return service;
}
