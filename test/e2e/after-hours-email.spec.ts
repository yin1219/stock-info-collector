import { mkdtemp, rm, mkdir } from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { _electron as electron, test, expect } from '@playwright/test';

test('Gmail settings / isolated persistence, operating boundary and narrow layout', async () => {
  test.setTimeout(120000);
  const userData = await mkdtemp(path.join(os.tmpdir(), 'reporter-email-'));
  const launch = () => electron.launch({ args: [process.cwd()], cwd: process.cwd(), env: { ...process.env,
    REPORTER_USER_DATA_DIR: userData, REPORTER_TEST_TRAY: '0', REPORTER_TEST_LIVE_GMAIL: '', REPORTER_TEST_LIVE_OAUTH: '' } });
  let app = await launch();
  try {
    let page = await app.firstWindow();
    await page.evaluate(() => localStorage.setItem('reporter.guided-onboarding.v1', JSON.stringify({ version: 1, state: 'skipped' })));
    await page.reload();
    await page.getByRole('tab', { name: '設定', exact: true }).click();
    await page.getByRole('tab', { name: '通知', exact: true }).click();
    await expect(page.getByRole('heading', { name: '下班時段 Gmail', exact: true })).toBeVisible();
    await expect(page.getByRole('button', { name: '連線 Gmail', exact: true })).toBeDisabled();
    await page.getByLabel('下班開始時間').fill('19:15');
    await page.getByRole('button', { name: '儲存 Gmail 設定', exact: true }).click();
    await expect(page.getByRole('status').filter({ hasText: 'Gmail 設定已儲存' })).toBeVisible();
    const result = await page.evaluate(() => window.reporterApi.getEmailNotifications());
    expect(result.settings).toMatchObject({ enabled: false, start: '19:15', end: '09:00' });
    expect(result.isolated).toBe(true); expect(result.deliveries).toHaveLength(0);
    await expect(page.evaluate(() => window.reporterApi.sendGmailTest())).rejects.toThrow('隔離');
    await app.close(); app = await launch(); page = await app.firstWindow();
    await page.getByRole('tab', { name: '設定', exact: true }).click();
    await page.getByRole('tab', { name: '通知', exact: true }).click();
    await expect(page.getByLabel('下班開始時間')).toHaveValue('19:15');
    await page.setViewportSize({ width: 390, height: 844 });
    await page.getByRole('button', { name: '儲存 Gmail 設定', exact: true }).scrollIntoViewIfNeeded();
    await expect(page.getByRole('button', { name: '儲存 Gmail 設定', exact: true })).toBeInViewport();
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
    await mkdir('artifacts/after-hours-email', { recursive: true });
    await page.screenshot({ path: 'artifacts/after-hours-email/settings-390.png' });
  } finally { await app.close(); await rm(userData, { recursive: true, force: true }); }
});

test('Gmail consent / switches settings tabs while fake consent completes and updates once', async () => {
  test.setTimeout(120000);
  const userData = await mkdtemp(path.join(os.tmpdir(), 'reporter-email-consent-'));
  const app = await electron.launch({ args: [process.cwd()], cwd: process.cwd(), env: { ...process.env,
    REPORTER_USER_DATA_DIR: userData, REPORTER_TEST_TRAY: '0', REPORTER_TEST_LIVE_GMAIL: '', REPORTER_TEST_LIVE_OAUTH: '' } });
  try {
    const page = await app.firstWindow();
    await app.evaluate(({ ipcMain }) => {
      let connecting = false, connected = false, calls = 0;
      let finishConsent = () => {};
      const state = () => ({ settings: { enabled: false, start: '18:00', end: '09:00', version: 'fake' },
        account: { status: connected ? 'connected' : 'disconnected', ...(connected ? { email: 'self@example.test' } : {}), ...(connecting ? { connecting: true } : {}) },
        deliveries: [], isolated: false });
      ipcMain.removeHandler('email:get'); ipcMain.handle('email:get', state);
      ipcMain.removeHandler('email:connect'); ipcMain.handle('email:connect', async () => {
        calls += 1; connecting = true;
        await new Promise<void>(resolve => {
          finishConsent = () => { connected = true; connecting = false; resolve(); };
        });
        return state();
      });
      (globalThis as unknown as { gmailConsentCalls: () => number }).gmailConsentCalls = () => calls;
      (globalThis as unknown as { finishGmailConsent: () => void }).finishGmailConsent = () => finishConsent();
    });
    await page.evaluate(() => localStorage.setItem('reporter.guided-onboarding.v1', JSON.stringify({ version: 1, state: 'skipped' })));
    await page.reload();
    await page.getByRole('tab', { name: '設定', exact: true }).click();
    await page.getByRole('tab', { name: '通知', exact: true }).click();
    await page.getByRole('button', { name: '連線 Gmail', exact: true }).click();
    await expect(page.getByRole('button', { name: 'Google 授權處理中…', exact: true })).toBeDisabled();
    await page.getByRole('tab', { name: '監控排程', exact: true }).click();
    await page.getByRole('tab', { name: '通知', exact: true }).click();
    await expect(page.getByRole('button', { name: 'Google 授權處理中…', exact: true })).toBeDisabled();
    await page.getByLabel('下班開始時間').fill('20:15');
    await page.evaluate(() => window.dispatchEvent(new Event('focus')));
    await app.evaluate(() => (globalThis as unknown as { finishGmailConsent: () => void }).finishGmailConsent());
    await expect(page.getByRole('button', { name: '重新連線 Gmail', exact: true })).toBeEnabled({ timeout: 10000 });
    await expect(page.getByLabel('下班開始時間')).toHaveValue('20:15');
    expect(await app.evaluate(() => (globalThis as unknown as { gmailConsentCalls: () => number }).gmailConsentCalls())).toBe(1);
  } finally { await app.close(); await rm(userData, { recursive: true, force: true }); }
});
