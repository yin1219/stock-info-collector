# 下班 Gmail Scenario traceability

所有標準測試使用fake Gmail與隔離資料，正式Gmail／手機結果另行記錄。TDD及有界審查證據見after-hours-email-implementation.md。

| Scenario | 驗證證據 | 狀態 |
| --- | --- | --- |
| 一般與跨午夜區間 | unit/after-hours-email.test.ts，六個時間端點、UTC與日間窗口 | Automated |
| 時段格式與舊設定 | unit/after-hours-email.test.ts；integration/email-outbox.test.ts；migrations.test.ts | Automated |
| 新增授權與取消 | unit/google-oauth.test.ts、gmail-session.test.ts；ui/EmailSettings.test.tsx；e2e/after-hours-email.spec.ts授權中切頁／返回自動更新 | Automated＋作者正式授權／收件確認 |
| 中斷與失效 | gmail-session.test.ts，provider401組合、延遲save競態；email-product-notifications.test.ts | Automated |
| 同一事件兩管道 | integration/notification-delivery.test.ts、email-product-notifications.test.ts，含軟刪再取得與四種實際服務入口 | Automated |
| 管道去重與重啟 | email-outbox.test.ts；after-hours-email-delivery.test.ts，實際在途送出；email-channel-durability.test.ts本機落盤 | Automated |
| 以原通知時段判定 | after-hours-email-delivery.test.ts，時段外補送、停用、換帳戶、同帳戶修復重試 | Automated |
| 寄送結果未確認 | gmail-provider.test.ts；email-outbox.test.ts；EmailSettings.test.tsx明確確認 | Automated |
| 測試寄信與手機確認 | after-hours-email-delivery.test.ts、EmailSettings.test.tsx測試信；作者2026-11-10確認已寄出並收到、手機有提示 | Automated＋Manual accepted |
| 開機期間與隔離測試 | scheduler-bootstrap.test.ts；e2e/after-hours-email.spec.ts保存重啟／390px及隔離拒寄 | Automated |


## 人工驗收紀錄

2026-11-10，作者於隔離開發版完成本人Gmail授權，回報「已寄出並收到」，並另確認「手機有提示，開發版已結束」。GMAIL-LIVE-SELF-01接受正式API送出／信箱收件及手機提示三項結果。

初次Gmail API設定失敗曾阻擋寄送。作者提供stock-info-collector專案API已啟用截圖，後續測試已成功；初次失敗的精確原因未另行確定。程式已加入安全公開專案診斷及本次嘗試顯示。

作者另回報第一次授權後連線按鈕延遲更新。先以session／React測試重現，再以Electron fake consent驗證處理中切頁、返回焦點、只發起一次授權及自動更新，GMAIL-OAUTH-UI-01為Automated。
