import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDatabase } from '../../src/repositories/migrations';
import { createEmailStore } from '../../src/repositories/email';
import { createAfterHoursEmail } from '../../src/services/after-hours-email';
import { GmailDeliveryError } from '../../src/providers/gmail';
const closers: (() => void)[] = [];
afterEach(() => closers.splice(0).forEach(close => close()));
function setup() {
  const db = openDatabase(':memory:'); closers.push(() => db.close());
  const store = createEmailStore(db);
  let clock = new Date('2026-11-10T10:00:00Z');
  const status = vi.fn(async () => ({ status: 'connected' as const, email: 'self@example.test' }));
  const send = vi.fn(async () => undefined);
  const session = { status, connect: vi.fn(), disconnect: vi.fn() };
  const deps = { store, session, send, now: () => clock, isolated: false };
  const service = createAfterHoursEmail(deps);
  service.saveSettings({ enabled: true, start: '18:00', end: '09:00' });
  return { store, service, send, status, deps, time: (value: string) => { clock = new Date(value); } };
}
const payload = { title: '重大訊息', body: '測試摘要' };
describe('after-hours independent delivery', () => {
  it('retains original window qualification and skips work-time events permanently', async () => {
    const s = setup(); s.time('2026-11-10T09:59:00Z');
    await s.service.capture('work', payload, '2026-11-10T09:59:00Z');
    s.time('2026-11-10T10:01:00Z'); await s.service.capture('work', payload, '2026-11-10T09:59:00Z');
    expect(s.send).not.toHaveBeenCalled();
    await s.service.capture('after', payload, '2026-11-10T10:00:00Z');
    await s.service.drain(); await s.service.capture('after', payload, '2026-11-10T10:00:00Z');
    expect(s.send).toHaveBeenCalledOnce(); expect(s.store.recent().find(r => r.key === 'work')?.status).toBe('skipped');
  });
  it('uses bounded minute retry and resumes eligible mail outside its original interval', async () => {
    const s = setup(); s.send.mockRejectedValueOnce(new GmailDeliveryError('retryable', '稍後重試'));
    await s.service.capture('after', payload, '2026-11-10T10:00:00Z');
    await s.service.drain(); expect(s.send).toHaveBeenCalledOnce();
    s.time('2026-11-11T01:01:00Z'); await createAfterHoursEmail(s.deps).drain();
    expect(s.send).toHaveBeenCalledTimes(2); expect(s.store.recent()[0].status).toBe('sent');
  });
  it('does not send pending mail while disabled or under a changed account', async () => {
    const s = setup(); s.send.mockRejectedValueOnce(new GmailDeliveryError('retryable', '稍後重試'));
    await s.service.capture('pending', payload, '2026-11-10T10:00:00Z');
    s.service.saveSettings({ enabled: false, start: '18:00', end: '09:00' });
    s.time('2026-11-10T10:02:00Z'); await s.service.drain(); expect(s.send).toHaveBeenCalledOnce();
    s.service.saveSettings({ enabled: true, start: '18:00', end: '09:00' });
    s.status.mockResolvedValue({ status: 'connected', email: 'other@example.test' });
    await s.service.drain(); expect(s.send).toHaveBeenCalledOnce();
    expect(s.store.recent()[0].status).toBe('account-review');
  });
  it('requires explicit retry for ambiguous send and avoids concurrent claims', async () => {
    const s = setup(); s.send.mockRejectedValueOnce(new GmailDeliveryError('unknown', '未確認'));
    await s.service.capture('uncertain', payload, '2026-11-10T10:00:00Z');
    await Promise.all([s.service.drain(), s.service.drain()]); expect(s.send).toHaveBeenCalledOnce();
    expect(s.store.recent()[0].status).toBe('unknown');
    await s.service.retry('uncertain'); expect(s.send).toHaveBeenCalledTimes(2);
    expect(s.store.recent()[0].status).toBe('sent');
  });
  it('persists the API result of an explicit out-of-window test and suppresses isolated writes', async () => {
    const s = setup(); s.service.saveSettings({ enabled: false, start: '18:00', end: '09:00' });
    s.time('2026-11-10T01:00:00Z'); await s.service.sendTest();
    expect(s.send).toHaveBeenCalledOnce(); expect(s.store.recent()[0].status).toBe('sent');
    const isolated = createAfterHoursEmail({ ...s.deps, isolated: true });
    await expect(isolated.sendTest()).rejects.toThrow('隔離');
    await isolated.capture('suppressed', payload, '2026-11-10T10:00:00Z');
    expect(s.send).toHaveBeenCalledOnce();
  });
  it('stops after three definite transient rejections', async () => {
    const s = setup(); s.send.mockRejectedValue(new GmailDeliveryError('retryable', '限流'));
    await s.service.capture('limit', payload, '2026-11-10T10:00:00Z');
    for (const minute of ['01', '02', '03']) { s.time(`2026-11-10T10:${minute}:01Z`); await s.service.drain(); }
    expect(s.send).toHaveBeenCalledTimes(3);
  });
});

it('allows explicit recovery after API configuration repair only under the original account', async () => {
  const s = setup(); s.send.mockRejectedValueOnce(new GmailDeliveryError('configuration', 'API尚未啟用'));
  await s.service.capture('repair', payload, '2026-11-10T10:00:00Z');
  expect(s.store.recent()[0].status).toBe('account-review');
  await s.service.retry('repair');
  expect(s.send).toHaveBeenCalledTimes(2); expect(s.store.recent()[0].status).toBe('sent');
});
it('keeps one actual in-flight send across overlapping capture and drain calls', async () => {
  const s = setup(); let release!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; });
  s.send.mockImplementation(async () => { await gate; });
  const first = s.service.capture('overlap', payload, '2026-11-10T10:00:00Z');
  await vi.waitFor(() => expect(s.send).toHaveBeenCalledTimes(1));
  await s.service.capture('overlap', payload, '2026-11-10T10:00:00Z'); await s.service.drain();
  expect(s.store.recent()[0].status).toBe('sending'); expect(s.send).toHaveBeenCalledOnce();
  release(); await first; expect(s.store.recent()[0].status).toBe('sent');
});
it('persists notification intent synchronously after initialization, separately from network work', async () => {
  const s = setup(); await s.service.initialize();
  s.service.record('market:record:today:index-rise', payload, '2026-11-10T10:00:00Z');
  expect(s.store.recent()[0]).toMatchObject({ status: 'pending', recipient: 'self@example.test', eligible: 1 });
  expect(s.send).not.toHaveBeenCalled();
  await s.service.drain(); expect(s.send).toHaveBeenCalledOnce();
});

it('guards disconnected and isolated manual operations and exposes only public status', async () => {
  const s = setup();
  await s.service.connect(); expect(s.deps.session.connect).toHaveBeenCalledOnce();
  s.status.mockResolvedValue({ status: 'disconnected' } as never);
  await s.service.disconnect(); expect(s.deps.session.disconnect).toHaveBeenCalledOnce();
  await expect(s.service.sendTest()).rejects.toThrow('先連線');
  await expect(s.service.retry('anything')).rejects.toThrow('重新連線');
  await s.service.capture('disconnected', payload, '2026-11-10T10:00:00Z');
  expect((await s.service.get()).deliveries[0]).toMatchObject({ recipient: '', status: 'skipped' });
  const isolated = createAfterHoursEmail({ ...s.deps, isolated: true });
  await expect(isolated.connect()).rejects.toThrow('隔離');
  await expect(isolated.retry('x')).rejects.toThrow('隔離');
});
it('keeps local operation safe when encrypted identity cannot load and validates initialization order', async () => {
  const s = setup(); expect(() => s.service.record('early', payload, '2026-11-10T10:00:00Z')).toThrow('初始化');
  s.status.mockRejectedValue(new Error('encrypted identity unavailable'));
  await expect(s.service.initialize()).rejects.toThrow('identity');
  s.service.record('safe-skip', payload, '2026-11-10T10:00:00Z');
  expect(s.store.recent()[0].status).toBe('skipped');
});
it('pauses a batch immediately when disabled and limits each drain to twenty records', async () => {
  const s = setup(); await s.service.initialize();
  for (let n = 0; n < 21; n += 1) s.service.record(`batch:${n}`, payload, '2026-11-10T10:00:00Z');
  s.send.mockImplementationOnce(async () => { s.service.saveSettings({ enabled: false, start: '18:00', end: '09:00' }); });
  await s.service.drain(); expect(s.send).toHaveBeenCalledOnce();
  s.service.saveSettings({ enabled: true, start: '18:00', end: '09:00' });
  await s.service.drain(); expect(s.send).toHaveBeenCalledTimes(21);
});
it('uses the real clock when no injected clock is provided', async () => {
  const s = setup(); const service = createAfterHoursEmail({ ...s.deps, now: undefined });
  await service.initialize(); expect((await service.get()).account.status).toBe('connected');
});
