# 下班 Gmail 實作與驗證

## 使用方式

設定 → 通知 → 下班時段 Gmail。先按「連線 Gmail」完成本人授權，再設定每日開始／結束時間並儲存。初始為關閉，建議時段18:00至翌日09:00。包含開始、排除結束，時區Asia/Taipei。

寄到畫面顯示的本人email。「寄送 Gmail 測試信」可於時段外執行，API接受與手機App顯示提示分開確認。手機請開啟Gmail與系統通知。筆電開機且小幫手留匣時運作，休眠／關機及明確結束期間停止。

重大訊息、違約交割、來源異常與盤面通知各自保留Windows結果並額外依原通知建立時段分流。原先略過的事件維持略過，已成功email去重。停用會暫停待寄項目，換帳戶的舊待寄會要求確認，結果未知需要先看信箱再明確重寄。

## 維護者 Google 專案前置設定

使用既有desktop client。維護者須在其Google Cloud專案啟用Gmail API，於OAuth同意畫面設定gmail.send及本人email身分權限，依發佈狀態核對測試使用者及敏感權限驗證要求。一般使用者只需按連線按鈕完成授權。

Google Gmail授權另外保存至safeStorage加密的gmail-token.enc。Gmail中斷採本機清除以避免同client遠端撤銷連帶影響Calendar。Calendar的既有遠端撤銷可能使Gmail需重新授權，依畫面處理。禁止輸出憑證／token值或將它們提交Git。

API使用users.messages.send、UTF-8純文字MIME、base64url。只將通知摘要、時間與可用官方連結送給本人。429／確定連線未建立採最多三次、間隔至少一分鐘的重試；送出逾時／重設／5xx或中斷屬結果未確認，保留紀錄等待使用者選擇。Gmail API接受不保證手機當下彈出通知。

## 模組與資料

- domain/after-hours-email.ts負責每日與跨午夜規則。
- repositories/email.ts及SQLite v7保存獨立email_outbox、email_attempts與afterHoursEmail設定。升級建立pre-v7備份，舊Windows通知先標email略過。
- gmail-session.ts以獨立session處理授權、身份確認、refresh及中斷。
- providers/gmail.ts處理MIME、寄信與安全錯誤分類，傳送時停用HTTP自動重試。
- after-hours-email.ts處理原資格、去重、背景排送、測試及未知結果重寄。
- main/email-ipc.ts僅接受可信主框架的固定操作，preload只回狀態。
- EmailSettings.tsx呈現設定與最近20筆狀態，另有首次設定與功能導覽入口。

## TDD紀錄

2026-11-10每個新模組先建測試並實際執行Red，再寫最小實作轉Green。

| 範圍 | Red觀測 | Green證據 |
| --- | --- | --- |
| 每日／跨午夜 | 新domain尚不存在 | after-hours-email.test.ts 8項 |
| v7與SQLite | 新email repository尚不存在 | email-outbox.test.ts |
| Gmail scope／session | scope仍為Calendar、新session不存在 | google-oauth.test.ts、gmail-session.test.ts |
| MIME／錯誤 | Gmail provider尚不存在 | gmail-provider.test.ts 10項 |
| 分流／復原 | service與channel尚不存在 | after-hours-email-delivery.test.ts、notification-delivery.test.ts |
| IPC | 新handler尚不存在 | email-ipc.test.ts |
| React設定 | 新元件尚不存在 | EmailSettings.test.tsx 4項 |
| Electron接線 | 新UI缺少主程序回應，找不到連線按鈕 | after-hours-email.spec.ts已過隔離保存／重啟／390px |
| 首次設定 | 找不到Gmail選用區及入口 | SetupChecklist.test.tsx 4項 |

正式Gmail授權、本人測試信與手機提示已由作者明確操作並確認，具體紀錄見下方驗收段落。

## 官方參考

- [權限](https://developers.google.com/workspace/gmail/api/auth/scopes)
- [寄信](https://developers.google.com/workspace/gmail/api/guides/sending)
- [錯誤分類](https://developers.google.com/workspace/gmail/api/guides/handle-errors)
- [Google本人身分](https://developers.google.com/identity/openid-connect/openid-connect)


## 開發版正式寄信驗收

從檔案總管雙擊scripts/launch-gmail-preview.cmd，會使用新的隔離userData開啟開發版，僅允許由按鈕明確啟動Gmail授權／寄信。來源自動檢查、Windows正式工作與市場自動更新仍停用。請在設定 → 通知連線Gmail，再按一次寄送測試信。保留命令視窗直到測試完成，從系統匣結束開發版。

預設launch-dev-preview.cmd保持完全離線。測試旗標只可與隔離userData一起使用，正式安裝版不設定這些旗標。

## 有界review與修正

2026-11-10分別完成一次spec範圍code review與test review。補上實際provider包裝的401辨識、延遲授權寫入與中斷競態、真正在途並行投遞、本機同步intent保存，以及同本人帳戶修復設定後的明確重試。產品服務測試實際經軟刪／重新取得、違約摘要、第三次來源異常與盤面排名／CSV提醒，保留原去重與通知key。舊Windows紀錄與v6備份補為有資料fixture驗證。


## 最終驗證

2026-11-10最終515項Vitest通過，包含250 unit、167 SQLite/provider integration、98 React。54項architecture及4項v1 characterization、TypeScript與5個OpenSpec strict通過。全套19項Electron曾通過，後續修正另外重跑3項Gmail／首次設定Electron回歸。最終npm run build成功。

Coverage lines94.24%、branches84.69%，品質門檻通過。原有品質計算將已完整執行、沒有分支的adapter判為0%，已先測試重現再修正。缺少coverage資料仍失敗，原domain/services line90%及branch85%門檻保留。

完整Vitest曾有單一worker意外退出，限制maxWorkers=2重跑通過。新授權Electron測試以明確完成訊號控制fake consent，取代會隨機器速度提早結束的固定等待。

## 正式Gmail與手機驗收

GMAIL-LIVE-SELF-01於2026-11-10由作者操作隔離開發版授權及本人測試信。作者先回報「已寄出並收到」，再明確確認「手機有提示，開發版已結束」。正式寄送、信箱收件與手機提示均已記錄為通過。

初次寄信曾回Gmail API尚未啟用。作者提供stock-info-collector專案732687907446的Google Cloud已啟用截圖，後續寄送成功。當次問題的精確原因未獨立留證。診斷現在只顯示Google錯誤中的公開consumer專案編號，設定連結由固定Google Cloud網址與數字組成，另顯示本次結果和最近狀態更新時間。

## 授權完成後的畫面更新

作者回報Google callback已顯示completed，但小幫手按鈕仍為連線。原通知面板只在掛載時讀一次狀態，授權期間切頁再返回會保留較早快照。

修正為主程序回報connecting旗標，前端顯示處理中並防止重複啟動授權。返回焦點／可見頁面會重新讀取本機狀態，授權中每秒確認，其餘每30秒讀取。請求序號排除較舊回應，表單草稿保留，卸載會清除timer及listeners。此刷新只讀本機狀態。

GMAIL-OAUTH-UI-01先以session／React失敗測試重現，再以隔離Electron fake consent驗證授權中切頁、返回焦點、單次connect、自動變更為重新連線及保留編輯時間。這項修正採自動化回歸驗收。

## 沿用隔離預覽資料

主程序變更需重開開發版載入。launch-dev-preview.ps1可搭配EnableGmail及PreviewDataDirectory，後者只接受TEMP直屬且名稱符合stock-reporter-dev-preview-加32位GUID的既有資料夾，PowerShell測試驗證正式路徑會被拒絕。

本次專用重開捷徑位於忽略版控的artifacts/after-hours-email/reopen-current-gmail-preview.cmd，沿用本次隔離授權。一般launch-gmail-preview.cmd仍建立新的隔離資料。

## 發佈狀態

本功能已完成OpenSpec 11/11，納入Windows 1.0.25。單檔安裝器、SQLite原生模組、Gmail設定畫面及隔離啟動已通過封裝測試。安裝包沿用作者授權的desktop OAuth client，使用者token經清單檢查排除。安裝檔路徑與SHA256見HANDOFF.md。
