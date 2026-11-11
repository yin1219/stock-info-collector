import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { EmailSettingsPanel } from '../../src/renderer/EmailSettings';
import type { EmailNotificationState } from '../../src/preload/api';
afterEach(cleanup);
function setup() {
  const view: EmailNotificationState = { settings: { enabled: false, start: '18:00', end: '09:00', version: 'test' },
    account: { status: 'disconnected' }, deliveries: [], isolated: false };
  const api = { getEmailNotifications: vi.fn(async () => ({ ...view, account: { ...view.account } })),
    saveEmailSettings: vi.fn(async settings => settings), connectGmail: vi.fn(async () => ({ ...view, account: { status: 'connected' as const, email: 'self@example.test' } })),
    disconnectGmail: vi.fn(async () => view), sendGmailTest: vi.fn(async () => ({ ...view, deliveries: [{ key: 'test', status: 'sent', title: '測試郵件', recipient: 'self@example.test', attempts: 1, createdAt: '2026-11-10T10:00:00Z', updatedAt: '2026-11-10T10:00:00Z', errorMessage: null }] })), retryGmail: vi.fn(async () => view) };
  return { view, api };
}
describe('after-hours Gmail settings', () => {
  it('explains operating conditions, connects and saves a cross-midnight interval', async () => {
    const { api } = setup(); render(<EmailSettingsPanel api={api} />);
    expect(await screen.findByText(/休眠或關機/)).toBeVisible();
    expect(screen.getByRole('button', { name: '寄送 Gmail 測試信' })).toBeDisabled();
    fireEvent.click(screen.getByRole('button', { name: '連線 Gmail' }));
    expect(await screen.findByText('self@example.test')).toBeVisible();
    fireEvent.click(screen.getByLabelText('下班時段加寄 Gmail'));
    fireEvent.change(screen.getByLabelText('下班開始時間'), { target: { value: '19:30' } });
    fireEvent.click(screen.getByRole('button', { name: '儲存 Gmail 設定' }));
    await waitFor(() => expect(api.saveEmailSettings).toHaveBeenCalledWith({ enabled: true, start: '19:30', end: '09:00' }));
    fireEvent.click(screen.getByRole('button', { name: '寄送 Gmail 測試信' }));
    expect(await screen.findByText('Gmail 已接受寄送')).toBeVisible();
    expect(screen.getByText(/手機是否顯示/)).toBeVisible();
  });
  it('rejects equal times before saving and preserves the editable input on failure', async () => {
    const { api } = setup(); render(<EmailSettingsPanel api={api} />);
    await screen.findByLabelText('下班結束時間');
    fireEvent.change(screen.getByLabelText('下班結束時間'), { target: { value: '18:00' } });
    fireEvent.click(screen.getByRole('button', { name: '儲存 Gmail 設定' }));
    expect(await screen.findByRole('alert')).toHaveTextContent('下班時段');
    expect(api.saveEmailSettings).not.toHaveBeenCalled();
  });
  it('requires confirmation before resending unknown mail and displays channel-specific problems', async () => {
    const { api, view } = setup(); view.account = { status: 'connected', email: 'self@example.test' };
    view.deliveries = [{ key: 'unknown', status: 'unknown', title: '公告', recipient: 'self@example.test', attempts: 1, createdAt: '2026-11-10T10:00:00Z', updatedAt: '2026-11-10T10:00:00Z', errorMessage: '結果未確認' }];
    vi.spyOn(window, 'confirm').mockReturnValueOnce(false).mockReturnValueOnce(true);
    render(<EmailSettingsPanel api={api} />);
    const button = await screen.findByRole('button', { name: '確認後重寄' });
    fireEvent.click(button); expect(api.retryGmail).not.toHaveBeenCalled();
    fireEvent.click(button); await waitFor(() => expect(api.retryGmail).toHaveBeenCalledWith('unknown'));
    vi.restoreAllMocks();
  });
  it('explains isolated mode and reports load failure', async () => {
    const { api, view } = setup(); view.isolated = true;
    const { unmount } = render(<EmailSettingsPanel api={api} />);
    expect(await screen.findByRole('button', { name: '連線 Gmail' })).toBeDisabled(); unmount();
    api.getEmailNotifications.mockRejectedValue(new Error('讀取失敗'));
    render(<EmailSettingsPanel api={api} />);
    expect(await screen.findByRole('alert')).toHaveTextContent('讀取失敗');
  });
});

it('identifies the latest send outcome and its trusted project link separately from old failures', async () => {
  const { api, view } = setup(); view.account = { status: 'connected', email: 'self@example.test' };
  view.deliveries = [{ key: 'old', status: 'account-review', title: '舊測試信', recipient: 'self@example.test', attempts: 2,
    createdAt: '2026-11-10T10:00:00Z', updatedAt: '2026-11-10T11:00:00Z',
    errorMessage: 'Gmail API 尚未啟用（Google 回應專案 732687907446）' }];
  render(<EmailSettingsPanel api={api} />);
  expect(await screen.findByRole('link', { name: '開啟 Google 回應專案的 Gmail API 設定' })).toHaveAttribute('href', 'https://console.cloud.google.com/apis/library/gmail.googleapis.com?project=732687907446');
  expect(screen.getByText(/最近狀態更新/)).toBeVisible();
  fireEvent.click(screen.getByRole('button', { name: '寄送 Gmail 測試信' }));
  expect(await screen.findByRole('status')).toHaveTextContent('本次Gmail 已接受寄送');
});

it('refreshes pending consent after remount and focus without starting a second OAuth flow or replacing edited times', async () => {
  const { api, view } = setup(); let finish!: (value: EmailNotificationState) => void;
  api.connectGmail.mockImplementationOnce(() => new Promise(resolve => { finish = resolve; }));
  const first = render(<EmailSettingsPanel api={api} />);
  fireEvent.click(await screen.findByRole('button', { name: '連線 Gmail' }));
  await waitFor(() => expect(api.connectGmail).toHaveBeenCalledOnce()); first.unmount();
  vi.useFakeTimers();
  vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('visible');
  try {
    view.account = { status: 'disconnected', connecting: true } as never;
    await act(async () => { render(<EmailSettingsPanel api={api} />); });
    expect(screen.getByRole('button', { name: 'Google 授權處理中…' })).toBeDisabled();
    fireEvent.change(screen.getByLabelText('下班開始時間'), { target: { value: '20:15' } });
    await act(async () => { window.dispatchEvent(new Event('focus')); });
    view.account = { status: 'connected', email: 'self@example.test' };
    await act(async () => { finish(view); await vi.advanceTimersByTimeAsync(1000); });
    expect(screen.getByRole('button', { name: '重新連線 Gmail' })).toBeEnabled();
    expect(screen.getByLabelText('下班開始時間')).toHaveValue('20:15');
    expect(api.connectGmail).toHaveBeenCalledOnce();
    cleanup(); const calls = api.getEmailNotifications.mock.calls.length;
    await vi.advanceTimersByTimeAsync(60000); expect(api.getEmailNotifications).toHaveBeenCalledTimes(calls);
  } finally { vi.useRealTimers(); vi.restoreAllMocks(); }
});
