# Design

## Context

1.0.24有SQLite通知outbox與投遞紀錄。notification_outbox的dedupe_key全域UNIQUE，channel目前由Windows使用；盤面紀錄從main直接建立Notification，故同一新入口需覆蓋兩條路徑。現有GoogleOAuth provider硬編Calendar scope，Calendar session使用oauth-token.enc。使用者已選定第一版由保持運作的筆電發信。

## Goals / Non-Goals

目標為開機期間的選用Gmail分流、正常重試去重、可追溯與低權限授權。桌面程式與目前資料庫持續作來源，雲端常駐、NAS、其他推播管道與關機期間抓資料列為後續獨立變更。

## Decisions

### UI與初始值

沿用既有通知分頁與視覺元件，加入Gmail連線、每日區間、儲存、近期結果及測試信。功能初始為關閉，建議初始時間18:00–翌日09:00，可修改。相同起迄拒絕，避免全天與空區間的歧義。第一版寄給本人連線的Gmail，介面顯示實際地址。首次設定清單及通知功能說明補上選用入口。

### OAuth與Gmail provider

沿用googleapis、桌面loopback及state驗證，新增gmail.send與基本email身分權限。寄信採users.messages.send、純文字UTF-8 MIME及base64url，主旨與地址防止header注入。確認本人email使用基本身分資訊，維持最少郵件權限。

Gmail採獨立safeStorage加密session與狀態，授權取消及本機中斷保護Calendar資料。Google同client的遠端撤銷可能影響其他授權，因此Gmail中斷採本機停止與清除；Calendar既有撤銷行為若使Gmail失效，顯示重新授權。Google專案須先啟用Gmail API，發佈者核對敏感權限同意畫面與適用的驗證要求。一般使用者透過按鈕連線。

### 分流與持久化

新增SQLite v7 migration，為email保存獨立投遞資料及索引。保留既有Windows outbox鍵與歷史，使用Windows通知識別或穩定盤面通知鍵關聯email，避免全域dedupe_key衝突。保存建立時間、時段資格、設定版本、寄件帳戶、收件地址、摘要、狀態與嘗試紀錄。以原資格判定後續處理。

共用分流服務接入現有material／disclosure／reconciliation及盤面通知入口。Windows投遞與email入列／送出分開捕捉錯誤，既有Windows通知grouping及軟刪後再通知規則沿用。手動Windows測試與Gmail測試各有明確按鈕。

正式服務啟動先載入本機Gmail身分狀態，再啟動監控。新通知在同一主程序同步保存email意圖，Windows完成前確保持久化，網路寄送另行處理。盤面沿用其穩定通知鍵，並在宣告通知已處理前同步保存email意圖。

session寫入序列化，配合grant／epoch避免進行中的授權或refresh在中斷後恢復token。權限／API設定修復後，只允許原本人帳戶經明確確認重試待確認或失敗信件。未知結果同樣需先查信箱並明確確認。

### 背景與失敗

正式互動程序啟動、每分鐘及resume處理待寄，單一執行個體加上SQLite取得工作狀態避免重疊。Calendar無視窗入口及隔離userData沿用安全界線。取得失敗、授權失效、API未啟用及已知拒絕分開回報，確定未接受的暫時錯誤才做有界重試。HTTP結果不明／sending後崩潰標記unknown，避免假定Gmail提供exactly-once。

停用後暫停待寄，重新啟用不補已略過事件。Gmail帳戶與保存收件者不符時等待使用者處理。既有監控不因Gmail未設定而停止。

## Risks / Trade-offs

- Email發出與手機提示由不同系統處理 → Gmail API結果與手機手動確認分列驗收。
- Google專案未開Gmail或同意畫面限制 → provider contract驗錯誤分類，正式授權時清楚提示維護者處理。
- 送出後崩潰／逾時 → unknown狀態及明確重寄操作，正常成功鍵維持去重。
- 官方來源降級 → 使用原通知摘要與來源狀態，保留現有完整性提示。

## Migration Plan

先完成Red測試與Scenario矩陣，再新增備份保護的v7 migration與新服務，依序接OAuth／IPC、分流、UI與隔離Electron。v6舊資料與Windows通知歷史保留。完成離線驗證與有界review後，使用開發版由作者授權並明確發一封測試信，確認API與手機結果，再考慮新installer。

## Official references

- [Gmail權限分類](https://developers.google.com/workspace/gmail/api/auth/scopes)
- [Gmail寄信格式](https://developers.google.com/workspace/gmail/api/guides/sending)
- [Gmail API啟用](https://developers.google.com/workspace/gmail/api/quickstart/nodejs)
- [Google OAuth與撤銷](https://developers.google.com/identity/protocols/oauth2/web-server)
- [手機Gmail通知設定](https://support.google.com/mail/answer/1075549?hl=zh-Hant)
