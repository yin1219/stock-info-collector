import { GmailDeliveryError } from '../providers/gmail';
import { randomUUID } from 'node:crypto';
import type { GoogleOAuthClientPort } from '../providers/google-oauth';
import { readClientConfiguration, type GoogleCredentials } from './google-calendar-session';

export const GMAIL_SCOPES = ['https://www.googleapis.com/auth/gmail.send', 'openid', 'email'];
export interface GmailClient extends GoogleOAuthClientPort {
  nativeClient: unknown;
  identity(): Promise<{ email: string; verified: boolean }>;
  onTokens(listener: (tokens: Record<string, unknown>) => void): void;
}
export interface GmailStatus { status: 'not-configured' | 'disconnected' | 'connected' | 'reauthorization-required'; email?: string; connecting?: boolean }
interface SavedGmail {
  version: 1;
  grant: string;
  email: string;
  tokens: Record<string, unknown> | null;
  reauthorizationRequired: boolean;
}

export function createGmailSession(deps: {
  store: { load(): Promise<string | undefined>; save(value: string): Promise<void> };
  configuration?: unknown;
  createClient(configuration: GoogleCredentials): GmailClient;
  authorize(client: GmailClient): Promise<Record<string, unknown>>;
}) {
  let connecting = false;
  let epoch = 0;
  let writes = Promise.resolve();
  async function load(): Promise<SavedGmail | undefined> {
    await writes;
    const value = await deps.store.load();
    if (!value) return undefined;
    const session = JSON.parse(value) as SavedGmail;
    if (session.version !== 1 || typeof session.grant !== 'string' || typeof session.email !== 'string') {
      throw new Error('Gmail 加密授權格式無效，請重新連線');
    }
    return session;
  }
  async function save(value: SavedGmail): Promise<void> {
    const write = writes.then(() => deps.store.save(JSON.stringify(value)));
    writes = write.catch(() => undefined);
    await write;
  }
  function client() {
    if (!deps.configuration) throw new Error('Google OAuth 用戶端尚未隨應用程式提供，請聯絡維護者');
    return deps.createClient(readClientConfiguration(deps.configuration));
  }
  const api = {
    async status(): Promise<GmailStatus> {
      if (!deps.configuration) return { status: 'not-configured' };
      const saved = await load();
      const progress = connecting ? { connecting: true } : {};
      if (!saved?.tokens) return { status: 'disconnected', ...progress };
      return { status: saved.reauthorizationRequired ? 'reauthorization-required' : 'connected', email: saved.email, ...progress };
    },
    async connect() {
      if (connecting) throw new Error('Gmail 授權正在進行，請稍候');
      connecting = true;
      const started = ++epoch;
      try {
        const oauth = client();
        const tokens = await deps.authorize(oauth);
        const scopes = String(tokens.scope ?? '').split(/\s+/);
        if (!scopes.includes(GMAIL_SCOPES[0]) || !scopes.some(scope => scope === 'email' || scope === 'https://www.googleapis.com/auth/userinfo.email')) {
          throw new Error('Google 未提供寄信權限與本人 email 權限，請重新授權');
        }
        if (!tokens.refresh_token) throw new Error('Google 未提供離線授權，請重新連線 Gmail');
        oauth.setCredentials(tokens);
        const identity = await oauth.identity();
        if (!identity.verified || !/^[^\s<>@,;]+@[^\s<>@,;]+\.[^\s<>@,;]+$/.test(identity.email)) throw new Error('Google 本人 email 驗證失敗');
        if (started !== epoch) throw new Error('Gmail 連線已取消');
        await save({ version: 1, grant: randomUUID(), email: identity.email, tokens, reauthorizationRequired: false });
        return api.status();
      } finally { connecting = false; }
    },
    async disconnect() {
      ++epoch;
      // Local disconnect avoids revoking other grants for the shared desktop client.
      await save({ version: 1, grant: randomUUID(), email: '', tokens: null, reauthorizationRequired: false });
      return api.status();
    },
    async run<T>(work: (client: GmailClient, email: string) => Promise<T>): Promise<T> {
      const saved = await load();
      if (!saved?.tokens || saved.reauthorizationRequired) throw new Error('Gmail 需要重新授權');
      const oauth = client();
      oauth.setCredentials(saved.tokens);
      let refreshed: Record<string, unknown> | undefined;
      oauth.onTokens(tokens => { refreshed = { ...refreshed, ...tokens }; });
      try {
        return await work(oauth, saved.email);
      } catch (error) {
        const detail = error as { response?: { status?: number; data?: { error?: unknown } }; code?: string };
        if (error instanceof GmailDeliveryError && error.kind === 'authorization' || detail.response?.status === 401 || detail.response?.data?.error === 'invalid_grant' || detail.code === 'invalid_grant') {
          const current = await load();
          if (current?.grant === saved.grant) await save({ ...current, reauthorizationRequired: true });
          throw new Error('Gmail 需要重新授權');
        }
        throw error;
      } finally {
        if (refreshed) {
          const current = await load();
          if (current?.grant === saved.grant && current.tokens) await save({ ...current, tokens: { ...current.tokens, ...refreshed } });
        }
      }
    },
  };
  return api;
}
