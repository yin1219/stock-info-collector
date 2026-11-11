import { describe, expect, it, vi } from 'vitest';
import { createGmailProvider } from '../../src/providers/gmail';
import { createGmailSession } from '../../src/services/gmail-session';

const scopes = 'https://www.googleapis.com/auth/gmail.send openid https://www.googleapis.com/auth/userinfo.email';
const config = { installed: { client_id: 'fake-client', client_secret: 'fake-secret', redirect_uris: ['http://localhost'] } };
function setup() {
  let stored: string | undefined;
  const client = { generateAuthUrl: vi.fn(), getToken: vi.fn(), setCredentials: vi.fn(),
    identity: vi.fn(async () => ({ email: 'self@example.test', verified: true })), nativeClient: {}, onTokens: vi.fn() };
  const authorize = vi.fn(async () => ({ refresh_token: 'fake-refresh', scope: scopes }));
  const deps = { store: { load: async () => stored, save: async (value: string) => { stored = value; } },
    configuration: config, createClient: () => client, authorize };
  return { session: createGmailSession(deps), deps, client, authorize, stored: () => stored };
}
describe('Gmail separate encrypted session', () => {
  it('connects with send and verified email and restores without exposing tokens', async () => {
    const { session, deps, stored } = setup();
    expect(await session.status()).toEqual({ status: 'disconnected' });
    await session.connect();
    expect(await createGmailSession(deps).status()).toEqual({ status: 'connected', email: 'self@example.test' });
    expect(JSON.stringify(await session.status())).not.toContain('fake-refresh');
    expect(stored()).toContain('fake-refresh'); // In-memory port stands for encrypted store.
  });
  it('rejects missing send permission, unverified identity and offline access', async () => {
    const a = setup(); a.authorize.mockResolvedValue({ refresh_token: 'fake', scope: 'email' });
    await expect(a.session.connect()).rejects.toThrow('寄信權限');
    const b = setup(); b.client.identity.mockResolvedValue({ email: 'self@example.test', verified: false });
    await expect(b.session.connect()).rejects.toThrow('驗證');
    const c = setup(); c.authorize.mockResolvedValue({ scope: scopes } as never);
    await expect(c.session.connect()).rejects.toThrow('離線授權');
  });
  it('preserves a current session on cancel, locally disconnects and rejects invalid credentials', async () => {
    const { session, authorize, client } = setup(); await session.connect();
    authorize.mockRejectedValue(new Error('cancelled'));
    await expect(session.connect()).rejects.toThrow('cancelled');
    expect((await session.status()).status).toBe('connected');
    await session.disconnect(); expect((await session.status()).status).toBe('disconnected');
    expect(client.setCredentials).toHaveBeenCalled();
    await expect(session.run(async () => undefined)).rejects.toThrow('重新授權');
  });
  it('persists rotated tokens and marks refresh failures for reauthorization without leaking details', async () => {
    const { session, client, stored } = setup(); await session.connect();
    await session.run(async () => { client.onTokens.mock.calls.at(-1)![0]({ access_token: 'rotated' }); });
    expect(stored()).toContain('rotated');
    await expect(session.run(async () => { throw { response: { data: { error: 'invalid_grant' } } }; })).rejects.toThrow('重新授權');
    expect((await session.status()).status).toBe('reauthorization-required');
  });
  it('cannot restore a disconnected session from an in-flight refresh', async () => {
    const { session, client } = setup(); await session.connect();
    await session.run(async () => { await session.disconnect(); client.onTokens.mock.calls.at(-1)![0]({ access_token: 'late' }); });
    expect((await session.status()).status).toBe('disconnected');
  });
});

it('marks provider-classified HTTP authorization failures as needing reauthorization', async () => {
  const { session } = setup(); await session.connect();
  const provider = createGmailProvider({ send: async () => { throw { response: { status: 401 } }; } });
  await expect(session.run(() => provider.send('self@example.test', { title: 'test', body: 'test' }, '2026-11-10T10:00:00Z'))).rejects.toThrow('重新授權');
  expect((await session.status()).status).toBe('reauthorization-required');
});
it('serializes a disconnect after an already-started credential write', async () => {
  const { deps } = setup(); let stored: string | undefined;
  let release!: () => void; let started!: () => void;
  const writing = new Promise<void>(resolve => { started = resolve; });
  const gate = new Promise<void>(resolve => { release = resolve; });
  const store = { load: async () => stored, save: async (value: string) => {
    if (JSON.parse(value).tokens) { started(); await gate; } stored = value;
  } };
  const session = createGmailSession({ ...deps, store });
  const connect = session.connect(); await writing;
  const disconnect = session.disconnect(); release();
  await Promise.allSettled([connect, disconnect]);
  expect((await session.status()).status).toBe('disconnected');
});

it('handles absent configuration, corrupt encrypted state and missing granted scopes', async () => {
  const s = setup();
  const absent = createGmailSession({ ...s.deps, configuration: undefined });
  expect(await absent.status()).toEqual({ status: 'not-configured' });
  await expect(absent.connect()).rejects.toThrow('用戶端');
  const corrupt = createGmailSession({ ...s.deps, store: { load: async () => JSON.stringify({ version: 99 }), save: async () => {} } });
  await expect(corrupt.status()).rejects.toThrow('加密授權格式');
  s.authorize.mockResolvedValue({ refresh_token: 'fake' } as never);
  await expect(s.session.connect()).rejects.toThrow('寄信權限');
});
it('blocks overlapping consent and discards an authorization completed after disconnect', async () => {
  const s = setup(); let release!: (tokens: { refresh_token: string; scope: string }) => void;
  s.authorize.mockImplementationOnce(() => new Promise(resolve => { release = resolve; }));
  const operation = s.session.connect();
  await expect(s.session.connect()).rejects.toThrow('正在進行');
  await s.session.disconnect(); release({ refresh_token: 'fake', scope: scopes });
  await expect(operation).rejects.toThrow('已取消');
  expect((await s.session.status()).status).toBe('disconnected');
});
it('survives a failed encrypted write and preserves other errors as unsuccessful operations', async () => {
  const s = setup(); const save = vi.fn(s.deps.store.save).mockRejectedValueOnce(new Error('disk unavailable'));
  const session = createGmailSession({ ...s.deps, store: { ...s.deps.store, save } });
  await expect(session.connect()).rejects.toThrow('disk unavailable');
  await session.connect();
  await expect(session.run(async () => { throw new Error('other failure'); })).rejects.toThrow('other failure');
  expect((await session.status()).status).toBe('connected');
});

it('reports consent processing to a newly opened panel until the grant is saved', async () => {
  const s = setup(); let release!: (tokens: { refresh_token: string; scope: string }) => void;
  s.authorize.mockImplementationOnce(() => new Promise(resolve => { release = resolve; }));
  const operation = s.session.connect();
  expect(await s.session.status()).toEqual({ status: 'disconnected', connecting: true });
  release({ refresh_token: 'fake', scope: scopes }); await operation;
  expect(await s.session.status()).toEqual({ status: 'connected', email: 'self@example.test' });
});
