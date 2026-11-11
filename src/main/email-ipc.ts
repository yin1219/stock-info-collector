import type { createAfterHoursEmail } from '../services/after-hours-email';
export function registerEmailIpc(ipc: {
  handle(channel: string, listener: (event: unknown, payload?: unknown) => unknown): void;
  removeHandler?(channel: string): void;
}, service: Pick<ReturnType<typeof createAfterHoursEmail>, 'get' | 'saveSettings' | 'connect' | 'disconnect' | 'sendTest' | 'retry'>,
  trusted: (event: unknown) => boolean) {
  const routes: Array<[string, (payload: unknown) => unknown]> = [
    ['email:get', () => service.get()],
    ['email:save-settings', payload => service.saveSettings(payload)],
    ['email:connect', () => service.connect()],
    ['email:disconnect', () => service.disconnect()],
    ['email:send-test', () => service.sendTest()],
    ['email:retry', payload => {
      if (typeof payload !== 'string' || payload.length < 1 || payload.length > 200) throw new Error('寄信紀錄識別無效');
      return service.retry(payload);
    }],
  ];
  for (const [channel, handler] of routes) ipc.handle(channel, (event, payload) => {
    if (!trusted(event)) throw new Error('拒絕不受信任的 renderer IPC 呼叫');
    return handler(payload);
  });
  return () => routes.forEach(([channel]) => ipc.removeHandler?.(channel));
}
