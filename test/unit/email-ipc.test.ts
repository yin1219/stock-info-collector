import { describe, expect, it, vi } from 'vitest';
import { registerEmailIpc } from '../../src/main/email-ipc';
import { createReporterApi } from '../../src/preload/api';
describe('trusted Gmail IPC', () => {
  it('maps only fixed methods and blocks untrusted senders before side effects', async () => {
    const handlers = new Map<string, (event: unknown, payload?: unknown) => unknown>();
    const service = { get: vi.fn(), saveSettings: vi.fn(), connect: vi.fn(), disconnect: vi.fn(), sendTest: vi.fn(), retry: vi.fn() };
    const unregister = registerEmailIpc({ handle: (key, listener) => { handlers.set(key, listener); }, removeHandler: key => { handlers.delete(key); } }, service, event => event === 'trusted');
    for (const handle of handlers.values()) await expect(Promise.resolve().then(() => handle('bad'))).rejects.toThrow('不受信任');
    expect(service.connect).not.toHaveBeenCalled(); expect(service.sendTest).not.toHaveBeenCalled();
    const calls: string[] = [];
    const api = createReporterApi({ invoke: async (key, payload) => { calls.push(key); return handlers.get(key)!('trusted', payload); } });
    await api.getEmailNotifications(); await api.saveEmailSettings({ enabled: true, start: '18:00', end: '09:00' });
    await api.connectGmail(); await api.disconnectGmail(); await api.sendGmailTest(); await api.retryGmail('unknown-key');
    expect(calls).toEqual(['email:get', 'email:save-settings', 'email:connect', 'email:disconnect', 'email:send-test', 'email:retry']);
    expect(service.retry).toHaveBeenCalledWith('unknown-key');
    await expect(Promise.resolve().then(() => handlers.get('email:retry')!('trusted', {}))).rejects.toThrow('識別');
    unregister(); expect(handlers.size).toBe(0);
  });
});
