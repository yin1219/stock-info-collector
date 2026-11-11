import { useEffect, useRef, useState } from 'react';
import { validateEmailSettings } from '../domain/after-hours-email';
import type { EmailNotificationState, EmailSettings, ReporterApi } from '../preload/api';

type EmailApi = Pick<ReporterApi, 'getEmailNotifications' | 'saveEmailSettings' | 'connectGmail' | 'disconnectGmail' | 'sendGmailTest' | 'retryGmail'>;
const labels: Record<string, string> = {
  skipped: '未符合寄信條件', pending: '等待寄送', sending: '寄送中', sent: 'Gmail 已接受寄送',
  failed: '暫時失敗', unknown: '寄送結果未確認', 'account-review': '需要確認帳戶或設定',
};
export function EmailSettingsPanel({ api }: { api: EmailApi }) {
  const [view, setView] = useState<EmailNotificationState>();
  const [settings, setSettings] = useState<EmailSettings>();
  const [busy, setBusy] = useState(false);
  const [connecting, setConnecting] = useState(false);
  const revision = useRef(0);
  const [error, setError] = useState('');
  const [message, setMessage] = useState('');
  useEffect(() => {
    let current = true;
    let loading = false;
    let timer: number | undefined;
    async function load() {
      if (loading) return;
      loading = true;
      window.clearTimeout(timer);
      const request = ++revision.current;
      let delay = 30_000;
      try {
        const value = await api.getEmailNotifications();
        delay = value.account.connecting ? 1000 : 30_000;
        if (current && request === revision.current) {
          setView(value);
          setSettings(previous => previous ?? value.settings);
        }
      } catch (cause) {
        if (current && request === revision.current) setError(cause instanceof Error ? cause.message : 'Gmail 設定讀取失敗');
      } finally {
        loading = false;
        if (current) timer = window.setTimeout(refresh, delay);
      }
    }
    function refresh() {
      if (document.visibilityState !== 'hidden') void load();
    }
    void load();
    window.addEventListener('focus', refresh);
    document.addEventListener('visibilitychange', refresh);
    return () => {
      current = false;
      ++revision.current;
      window.clearTimeout(timer);
      window.removeEventListener('focus', refresh);
      document.removeEventListener('visibilitychange', refresh);
    };
  }, [api]);
  async function run(work: () => Promise<EmailNotificationState>, success = '', resultKey?: string) {
    ++revision.current;
    setBusy(true); setError(''); setMessage('');
    try {
      const value = await work();
      ++revision.current;
      setView(value);
      const result = resultKey === 'latest' ? value.deliveries[0] : value.deliveries.find(item => item.key === resultKey);
      setMessage(result ? `本次${labels[result.status] ?? result.status}，嘗試 ${result.attempts} 次。` : success);
      if (result?.errorMessage) setError(result.errorMessage);
    }
    catch (cause) { setError(cause instanceof Error ? cause.message : 'Gmail 操作失敗'); }
    finally { setBusy(false); }
  }
  async function save() {
    if (!settings) return;
    ++revision.current;
    setBusy(true); setError(''); setMessage('');
    try {
      const value = await api.saveEmailSettings(validateEmailSettings(settings));
      setSettings(value); setMessage('Gmail 設定已儲存');
    } catch (cause) { setError(cause instanceof Error ? cause.message : 'Gmail 設定儲存失敗'); }
    finally { setBusy(false); }
  }
  async function connect() {
    setConnecting(true);
    try { await run(() => api.connectGmail()); }
    finally { setConnecting(false); }
  }
  const connected = view?.account.status === 'connected';
  const authorizationPending = connecting || view?.account.connecting === true;
  return <section className="settings-group email-settings" aria-label="下班 Gmail 通知">
    <header><h2>下班時段 Gmail</h2><span>{authorizationPending ? 'Google 授權處理中…' : connected ? '已連線' : view?.account.status === 'reauthorization-required' ? '需要重新授權' : '尚未連線'}</span></header>
    <p>筆電開機且小幫手留在系統匣時，下班時段的產品通知會加寄到你自己的 Gmail，同時保留 Windows 通知。休眠或關機期間停止處理。</p>
    {error && <p role="alert">{error}</p>}
    {message && <p role="status">{message}</p>}
    {view && <>
      {view.account.email && <p className="email-address">{view.account.email}</p>}
      {view.account.status === 'not-configured' && <p role="alert">應用程式尚未提供 Google OAuth 設定，請聯絡維護者。</p>}
      {view.isolated && <p>隔離預覽停用正式 Gmail 授權與寄信。</p>}
      <div className="button-row">
        <button disabled={busy || authorizationPending || view.isolated || view.account.status === 'not-configured'} onClick={() => void connect()}>{authorizationPending ? 'Google 授權處理中…' : connected ? '重新連線 Gmail' : '連線 Gmail'}</button>
        <button className="secondary" disabled={busy || !view.account.email} onClick={() => void run(() => api.disconnectGmail(), '本機 Gmail 已中斷')}>中斷 Gmail</button>
      </div>
    </>}
    {settings && <>
      <label className="check-field"><input type="checkbox" checked={settings.enabled} disabled={busy}
        onChange={event => setSettings({ ...settings, enabled: event.target.checked })} />下班時段加寄 Gmail</label>
      <div className="two-fields">
        <label>下班開始時間<input type="time" value={settings.start} disabled={busy} onChange={event => setSettings({ ...settings, start: event.target.value })} /></label>
        <label>下班結束時間<input type="time" value={settings.end} disabled={busy} onChange={event => setSettings({ ...settings, end: event.target.value })} /></label>
      </div>
      <p className="field-help">Asia/Taipei，每日適用。支援跨午夜，包含開始時間、排除結束時間。停用時暫停待寄項目。</p>
      <div className="button-row">
        <button disabled={busy} onClick={() => void save()}>儲存 Gmail 設定</button>
        <button className="secondary" disabled={busy || authorizationPending || !connected || view?.isolated} onClick={() => void run(() => api.sendGmailTest(), '', 'latest')}>寄送 Gmail 測試信</button>
        <button className="secondary" disabled={busy} onClick={() => void run(() => api.getEmailNotifications())}>更新寄送狀態</button>
      </div>
    </>}
    <p className="muted">測試信可在下班時段外發送。Gmail API 接受寄送後，手機是否顯示提示仍需確認 Gmail App 與系統通知設定。</p>
    {view && <div className="email-deliveries" aria-label="近期 Gmail 寄送">
      <h3>近期寄送</h3>
      {view.deliveries.length === 0 ? <p className="muted">尚無寄送紀錄</p> : view.deliveries.map(item => {
        const projectNumber = /Google 回應專案 (\d{5,30})/.exec(item.errorMessage ?? '')?.[1];
        return <article key={item.key}>
        <strong>{item.title}</strong><span>{labels[item.status] ?? item.status}</span>
        <small>{new Date(item.createdAt).toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' })} · {item.recipient || '建立時未連線'} · 嘗試 {item.attempts} 次</small>
        <small>最近狀態更新 {new Date(item.updatedAt).toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' })}</small>
        {item.errorMessage && <p>{item.errorMessage}</p>}
        {projectNumber && <a href={`https://console.cloud.google.com/apis/library/gmail.googleapis.com?project=${projectNumber}`} target="_blank" rel="noreferrer">開啟 Google 回應專案的 Gmail API 設定</a>}
        {item.status === 'failed' && item.attempts >= 3 && <p>已達三次自動重試上限，請確認連線後重新測試。</p>}
        {['unknown', 'account-review', 'failed'].includes(item.status) && <button className="secondary" disabled={busy || !connected || item.recipient !== view.account.email || view.isolated}
          onClick={() => { if (window.confirm(item.status === 'unknown' ? '請先檢查信箱。這封信可能已寄出，確定要再次寄送嗎？' : '確認已修正 Gmail 權限或連線，並使用原本人帳戶重試這封信嗎？')) void run(() => api.retryGmail(item.key), '', item.key); }}>{item.status === 'unknown' ? '確認後重寄' : '確認後重試'}</button>}
      </article>;
      })}
    </div>}
  </section>;
}
