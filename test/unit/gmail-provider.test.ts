import { describe, expect, it, vi } from 'vitest';
import { createGmailProvider, GmailDeliveryError } from '../../src/providers/gmail';
const email = 'self@example.test';
const payload = { title: '重大訊息｜測試', body: '來源降級，內容仍待核對', sourceUrls: ['https://mops.twse.com.tw/mops/web/index', 'https://evil.test/private'] };
describe('Gmail send contract', () => {
  it('sends a UTF-8 MIME message only to its authorized owner and includes time and official sources', async () => {
    const send = vi.fn(async () => ({ data: { id: 'accepted' } }));
    const provider = createGmailProvider({ send });
    await provider.send(email, payload, '2026-11-10T10:00:00Z');
    const request = send.mock.calls[0][0];
    expect(request.userId).toBe('me');
    const raw = Buffer.from(request.requestBody.raw, 'base64url').toString('utf8');
    expect(raw).toContain(`To: ${email}`); expect(raw).toContain(`From: ${email}`);
    const body = Buffer.from(raw.split('\r\n\r\n')[1], 'base64').toString('utf8');
    expect(body).toContain(payload.body); expect(body).toContain('2026-11-10');
    expect(body).toContain('https://mops.twse.com.tw'); expect(body).not.toContain('evil.test');
  });
  it('rejects header injection and never sends malformed payloads', async () => {
    const send = vi.fn(); const provider = createGmailProvider({ send });
    await expect(provider.send(email + '\r\nBcc: attacker@test.test', payload, '2026-11-10T10:00:00Z')).rejects.toThrow('格式');
    await expect(provider.send(email, { ...payload, title: 'test\nBcc:' }, '2026-11-10T10:00:00Z')).rejects.toThrow('格式');
    expect(send).not.toHaveBeenCalled();
  });
  it.each([
    [{ response: { status: 429 } }, 'retryable'],
    [{ code: 'EAI_AGAIN' }, 'retryable'],
    [{ code: 'ECONNRESET' }, 'unknown'],
    [{ response: { status: 503 } }, 'unknown'],
    [{ response: { status: 401 } }, 'authorization'],
    [{ response: { status: 403, data: { error: { errors: [{ reason: 'accessNotConfigured' }] } } } }, 'configuration'],
    [{ response: { status: 400, data: 'secret' } }, 'rejected'],
  ])('classifies errors without exposing credentials %j', async (error, kind) => {
    const provider = createGmailProvider({ send: async () => { throw error; } });
    const result = await provider.send(email, payload, '2026-11-10T10:00:00Z').catch(e => e);
    expect(result).toBeInstanceOf(GmailDeliveryError); expect(result.kind).toBe(kind);
    expect(result.message).not.toContain('secret');
  });
  it('treats a missing acceptance id as an unknown result', async () => {
    const provider = createGmailProvider({ send: async () => ({ data: {} }) });
    await expect(provider.send(email, payload, '2026-11-10T10:00:00Z')).rejects.toMatchObject({ kind: 'unknown' });
  });
});

it('shows only a validated project number from SERVICE_DISABLED, keeping raw error details private', async () => {
  const provider = createGmailProvider({ send: async () => { throw { response: { status: 403, data: { error: {
    message: 'private diagnostic token=do-not-display', details: [{ reason: 'SERVICE_DISABLED', metadata: { consumer: 'projects/732687907446', service: 'gmail.googleapis.com', activationUrl: 'https://evil.test/private' } }],
  } } } }; } });
  const error = await provider.send(email, payload, '2026-11-10T10:00:00Z').catch(value => value);
  expect(error.message).toContain('Google 回應專案 732687907446');
  expect(error.message).not.toContain('private'); expect(error.message).not.toContain('evil.test');
});
