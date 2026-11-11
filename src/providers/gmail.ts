import type { EmailPayload } from '../repositories/email';

export class GmailDeliveryError extends Error {
  constructor(public readonly kind: 'retryable' | 'unknown' | 'authorization' | 'configuration' | 'rejected', message: string) {
    super(message);
  }
}
export function classifyGmailError(error: unknown): GmailDeliveryError {
  if (error instanceof GmailDeliveryError) return error;
  const value = error as { code?: string; message?: string; response?: { status?: number; data?: { error?: { message?: string; errors?: { reason?: string }[]; details?: { reason?: string; metadata?: { consumer?: string } }[] } } } };
  const status = value?.response?.status;
  const reasons = [...(value?.response?.data?.error?.errors ?? []), ...(value?.response?.data?.error?.details ?? [])].map(item => item.reason);
  if (status === 401 || value?.message === 'Gmail 需要重新授權') return new GmailDeliveryError('authorization', 'Gmail 需要重新授權');
  if (reasons.some(reason => reason === 'accessNotConfigured' || reason === 'SERVICE_DISABLED')) {
    const detail = value?.response?.data?.error?.details?.find(item => item.reason === 'SERVICE_DISABLED');
    const consumer = detail?.metadata?.consumer;
    const project = typeof consumer === 'string' ? /^projects\/(\d{5,30})$/.exec(consumer)?.[1] : undefined;
    const legacyMessage = value?.response?.data?.error?.message;
    const projectNumber = project ?? (typeof legacyMessage === 'string' ? /\bproject\s+(\d{5,30})\b/i.exec(legacyMessage)?.[1] : undefined);
    const context = projectNumber ? `（Google 回應專案 ${projectNumber}）` : '';
    return new GmailDeliveryError('configuration', `Gmail API 尚未啟用${context}，請維護者確認此專案的 Gmail API 已啟用`);
  }
  if (status === 429 || reasons.some(reason => ['rateLimitExceeded', 'userRateLimitExceeded'].includes(reason ?? ''))
    || ['EAI_AGAIN', 'ENOTFOUND', 'ECONNREFUSED'].includes(value?.code ?? '')) {
    return new GmailDeliveryError('retryable', 'Gmail 暫時拒絕或連線未建立，稍後有界重試');
  }
  if (status && status >= 400 && status < 500) return new GmailDeliveryError('rejected', 'Gmail 拒絕寄送，請確認寄信權限與 Google 專案設定後重新測試');
  return new GmailDeliveryError('unknown', 'Gmail 寄送結果未確認，請先檢查信箱，再決定是否重寄');
}

function encodedSubject(title: string): string {
  const words: string[] = [];
  let chunk = '';
  for (const character of title) {
    if (Buffer.byteLength(chunk + character) > 42) { words.push(chunk); chunk = ''; }
    chunk += character;
  }
  if (chunk) words.push(chunk);
  return words.map(word => `=?UTF-8?B?${Buffer.from(word).toString('base64')}?=`).join('\r\n ');
}
function officialSource(value: string): boolean {
  try {
    const url = new URL(value);
    return url.protocol === 'https:' && !url.username && !url.password && (!url.port || url.port === '443')
      && ['twse.com.tw', 'tpex.org.tw'].some(host => url.hostname === host || url.hostname.endsWith('.' + host));
  } catch { return false; }
}

export function createGmailProvider(api: {
  send(input: { userId: 'me'; requestBody: { raw: string } }): Promise<{ data: { id?: string | null } }>;
}) {
  return {
    async send(email: string, payload: EmailPayload, createdAt: string): Promise<void> {
      if (!/^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$/.test(email)
        || /[\r\n\x00]/.test(payload.title) || !payload.title.trim()) {
        throw new GmailDeliveryError('rejected', 'Gmail 收件者或主旨格式無效');
      }
      const time = new Date(createdAt).toLocaleString('zh-TW', { timeZone: 'Asia/Taipei', hour12: false });
      const sources = (payload.sourceUrls ?? []).filter(officialSource);
      const text = `${payload.body}\n\n通知建立時間（Asia/Taipei） ${time}\n原始時間 ${createdAt}${sources.length ? '\n官方來源\n' + sources.join('\n') : ''}\n\n股市記者小幫手`;
      const body = Buffer.from(text).toString('base64').match(/.{1,76}/g)?.join('\r\n') ?? '';
      const mime = [`From: ${email}`, `To: ${email}`, `Subject: ${encodedSubject(payload.title)}`,
        'MIME-Version: 1.0', 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', body].join('\r\n');
      try {
        const response = await api.send({ userId: 'me', requestBody: { raw: Buffer.from(mime).toString('base64url') } });
        if (!response.data.id) throw new GmailDeliveryError('unknown', 'Gmail 寄送結果未確認，請先檢查信箱');
      } catch (error) { throw classifyGmailError(error); }
    },
  };
}
