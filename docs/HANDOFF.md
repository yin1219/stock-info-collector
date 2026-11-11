# 股市記者小幫手交接手冊

更新日為 2026-11-11，時區為 Asia/Taipei。本手冊整理目前可接手狀態、技術邊界與新增需求，詳細歷史證據保留在各 Scenario 矩陣。

## 1. 一頁摘要

- 專案位於 `F:\SideProject\stock-info-collector`，GitHub為 https://github.com/yin1219/stock-info-collector ，目前分支為master。
- 本機發佈安裝檔為1.0.25，含下班Gmail通知。上一版1.0.24對應 `0a0e47e`。本版提交識別可由 `git log -1` 核對。
- v2主體75/75、介面改版18/18、導覽與首次設定10/10已完成。獨立盤面紀錄變更11/12，剩餘1.4外資分類多日實值核對。
- Goal工具目前回傳無active Goal。工作進度依OpenSpec與Scenario矩陣核對，新增Goal依使用者明確要求建立。
- 最新新增需求為下班時段額外寄Gmail。使用者已選定先限定筆電開機且程式背景運作期間。add-after-hours-gmail-notifications已完成11/11。本人Gmail寄信、收件與手機提示由作者確認通過，授權切頁狀態已修正並通過自動化回歸。本次發佈內容見第9節。
- 使用者重視實際資料與呈現、嚴格TDD、有限範圍sub-agent code/test review、可人工接手的文件，以及足夠的Playwright驗證。

## 2. 安裝檔與發佈狀態

只需分享這個單一EXE給使用者。

```text
F:\SideProject\stock-info-collector\artifacts\forge-out\make\squirrel.windows\x64\StockReporterAssistantSetup.exe
```

| 項目 | 核對結果 |
| --- | --- |
| 版本 | 1.0.25 |
| 檔案大小 | 167804928 bytes |
| SHA256 | 656C4C64476C0FD014B0E37C930D9BF844DB493896573812337295B87BC82124 |
| 簽章 | 未簽章 |
| OAuth client | 已依作者授權封裝desktop client設定 |
| 使用者token | 封裝清單檢查排除 |
| MIT聲明 | Driver.js全文隨assets/third-party-notices.txt帶入 |
| 安裝器檢查 | 單檔wrapper內Squirrel包與產物相符 |
| 程式檢查 | NUPKG內app.asar與隔離smoke通過的app相同 |

安裝器偵測已安裝的v2後會詢問關閉舊版。作者已驗過同意與取消路徑。更新後由捷徑開啟並核對側欄完整版本號，舊背景程序曾造成仍開到舊版的問題。一般使用者的Google登入從程式按鈕啟動，desktop client由發佈者提供。

1.0.25單檔安裝包通過封裝清單與隔離Windows啟動測試，並核對NUPKG內app.asar和受測封裝版一致。

## 3. 已完成的產品功能

### 桌面與七頁介面

正式Electron包含總覽、關注公司、重大訊息、違約交割、法說會、盤面紀錄與設定。介面採白底、淺色側欄與青綠控制，左側導覽與右側內容獨立捲動。設定分為監控排程、通知、啟動與系統匣、資料管理。純瀏覽器demo保留為設計參考，正式介面走ReporterApi與真實SQLite。

### 關注公司、重大訊息與違約交割

- 關注公司支援新增、匯入、編輯、停用與移除。
- 重大訊息預設列啟用中的關注公司，顯示全部公告可查本機其他保存資料。整列可點擊，全文在當列展開。
- 單筆本機公告經確認採軟刪除，保留稽核與通知紀錄。同一官方公告重新取得後可再次通知，作者已實測。
- 來源過期、降級、失敗與當日有效零筆分別顯示。違約交割確認當日有效零筆才顯示「當日無個股達違約資訊揭露標準」。
- 重大訊息主要使用MOPS公告快易查，搭配TWSE／TPEX對帳。出表日期為批次資料日，發言日期／時間為公告發布時間。
- HTTP錯誤、連線錯誤、格式錯誤與備援RSS錯誤有獨立辨識。官方明細不完整仍可能造成來源degraded，應依實際狀態判讀。

### Google Calendar與法說會

v2已使用自身provider與service擷取法說會並同步，保留v1作回退。正式Google已驗過OAuth連線、中斷與重新連線、既有事件查重、刪除未來事件後補建且只有一筆。

每次同步會重新查遠端，也納入SQLite已保存且仍在未來的啟用公司場次。查詢失敗時保留失敗狀態。事件使用primary Calendar、Asia/Taipei、兩小時長度、前一天Email及30分鐘前popup提醒，摘要為 `{股號}-{公司名稱} 法說會`。

### 通知與背景運作

Windows即時通知、點擊返回指定頁、一分鐘後測試通知、close-to-tray、系統匣重開／退出、單一執行個體、登入啟動開／關及睡眠補查已有自動化與作者人工驗收。新正式資料的登入啟動與啟動後縮到系統匣預設啟用，既有偏好保留。

### 盤面紀錄

- 三大法人分別計算連買／連賣至少兩天的累計金額前三名。
- 指數最大漲點為當日最高減前一交易日收盤，最大跌點為前一交易日收盤減當日最低。
- 排名明確標示2020年以來。SQLite保存逐日日資料、來源與修訂，補匯後重算。
- 今日官方日資料出現後才盤後確認，CMoney當日資料本身沒有官方定稿證據。
- 每日指數從TWSE OpenAPI更新，歷史資料仍由CMoney Excel補匯。同日指數採官方優先，跨月資料持續保存。
- 法人日資料目前提供使用者自行下載TWSE CSV再匯入。FinMind的免費適用性與多日核對尚未通過。
- 已知缺日提示來自保存資料日期交叉核對，所有來源一起缺少的日期仍需人工核對。
- 新聞僅作開發者內部研究，介面採計算結果與來源狀態。新聞查核不是定期爬取功能，2020年以來資料也無法證明更早沒有較大紀錄。

### 導覽與首次設定

Driver.js提供五步快速導覽、七頁三步導覽、可略過歡迎卡及側欄使用指南。localStorage `reporter.guided-onboarding.v1`保存導覽schema及complete／skipped，與產品版本分離。

首次設定清單讀取五個既有唯讀IPC，整理關注公司、檢查排程、背景啟動，以及依需要使用的Google、通知測試與歷史資料。狀態由實際資料衍生，個別讀取錯誤分開顯示，可重新檢查並前往精確設定分頁。通知保留人工確認入口。

## 4. 架構與模組

```mermaid
flowchart LR
  UI[React renderer] --> Bridge[preload ReporterApi]
  Bridge --> Main[Electron main與可信IPC]
  Main --> Services[應用服務與domain規則]
  Services --> Providers[MOPS／TWSE／TPEX／Google]
  Services --> DB[(SQLite)]
  Services --> Outbox[通知佇列與投遞紀錄]
  Outbox --> Toast[Windows Toast]
```

| 位置 | 職責 |
| --- | --- |
| src/main/main.ts | Electron啟動、服務組合、隔離模式、排程與視窗生命週期 |
| src/preload/api.ts | renderer可呼叫的IPC白名單與型別 |
| src/renderer/App.tsx | 七頁正式UI、既有操作及設定分頁 |
| src/renderer/ui.tsx／reporter.css | 共用視覺元件與設計系統 |
| src/renderer/MarketRecords.tsx | 盤面UI、快照刷新、匯入與來源說明 |
| src/renderer/Guide.tsx／onboarding.ts | 導覽控制、說明文字與本機偏好 |
| src/renderer/SetupChecklist.tsx | 首次設定狀態與前往設定入口 |
| src/domain/market-records.ts | 日期、連續期間、單位與排名規則 |
| src/providers/market-records.ts | OOXML／CSV解析與官方回應契約 |
| src/services/market-records.ts | 日資料更新、匯入、排名快照與通知判定 |
| src/repositories/market-records.ts | 原子匯入、同日來源優先、修訂與外資分類比對 |
| src/repositories/migrations.ts | 版本化SQLite migration及升級前備份 |
| src/services/conference-sync.ts | 遠端查重、補建、過期及逐筆同步結果 |
| src/providers/google-oauth.ts | loopback OAuth、state驗證及逾時 |
| src/services/google-calendar-session.ts | 加密Google session與授權狀態 |
| src/services/notification-delivery.ts | outbox投遞、嘗試次數、錯誤遮罩 |
| scripts/conference-task.ps1 | Windows工作建立、辨識、遷移與移除 |
| forge.config.ts | Forge／Vite、Squirrel、native SQLite與資源封裝 |

技術使用Electron Forge 7.11.2、Electron44.4.5、Vite8.3.1、React19.3.0、TypeScript7.0.2、Vitest5.0.2、Playwright1.63.0、better-sqlite3 13.0.3及Driver.js1.10.2。以package-lock為安裝依據。專案宣告Node22.x，上次發佈實測環境為Node24.15.0，存在engine差異。

SQLite最新schema為v6。核心資料另有companies、watchlist_entries、material_events、conferences、calendar_syncs、job_runs、source_checks、notification_outbox與notification_deliveries。盤面新增market_days、market_revisions、market_notices及market_foreign_comparisons，日資料鍵為date與kind。migration會保存 `.pre-vN.backup`。

## 5. 三種排程必須分清

| 工作 | 觸發方式 | 設定與界線 |
| --- | --- | --- |
| 重大訊息／違約交割 | Electron啟動、每分鐘、resume | SQLite設定；重大訊息間隔由前次檢查起算 |
| 每日指數更新 | 同一lifecycle每分鐘檢查條件 | Asia/Taipei 15:30起，每個日期＋小時slot最多一次；同時refresh合併 |
| 每日法說會 | Windows Task Scheduler | StockReporterAssistant-ConferenceDaily，每日19:00，封裝程式--conference-scheduled無視窗入口 |

指數的每小時slot不是精確每60分鐘倒數。例15:30首次檢查後，16點的小時slot可再檢查。當程式持續運作，盤面可見頁每分鐘及focus／visibilitychange讀本機快照，避免畫面停在背景更新前。舊回應以請求序號隔離。

v1可能有兩個工作名 `stock-info-collector` 與 `stock-info-collector-daily-work`，接管必須一起辨識。最後正式驗收紀錄為兩者停用、唯一v2工作每日19:00。這是歷史驗收結果，當前機器狀態依必要的唯讀查核更新。

排程能力已採分層驗收，包含隔離近時每日自然觸發、正式唯一工作狀態、正式Google查重／補建及無視窗complete紀錄。正式19:00自然觸發的當日觀測列為補充運行證據。歷史錯誤時間17:45／18:10與漏查第二個v1工作的驗收已在矩陣保留撤回註記。

## 6. 資料與操作邊界

- 保留作者既有 `index.js`、`.agents/`、`token_bak.json`及其他token，修改前先核對授權與diff。當前另有未提交 `.codex-resume.ps1`。
- 正式userData依 `app.getPath('userData')`，SQLite檔為reporter.sqlite3，診斷為logs/application.log，Calendar授權為oauth-token.enc並以safeStorage加密。
- 標準測試使用固定樣本、fake providers與隔離userData，正式網站、Google帳號及Calendar寫入保留opt-in驗收。
- 讀取log以必要事件與狀態為限，credential／token值保持遮罩。標準測試採隔離資料庫，正式公告刪除走既有確認與稽核流程。
- CMoney原始Excel位於本機忽略版控的data，測試用合成OOXML／CSV。Git與installer排除原始工作簿、使用者token與日誌。
- desktop OAuth client僅有封裝進本機installer的既有授權，普通使用者透過登入按鈕授權。開發者檢查client以存在與欄位名稱為限。
- Gmail發信、Google授權、Windows工作修改與正式Calendar寫入各依本次工作範圍處理。功能說明入口只做導航。

## 7. 開發、驗證與封裝

Windows shell使用UTF-8。先讀AGENTS.md及當次OpenSpec。新增可自動化行為依Red–Green–Refactor，Scenario矩陣隨工作更新。code／test sub-agent review依spec各做一次有界查核，處理實際缺口。

### 操作畫面

從檔案總管雙擊 `scripts/launch-dev-preview.cmd`，由使用者互動桌面開啟隔離預覽。每次建立新的暫存userData，所以每次的導覽偏好與資料是新的。測試程序找到視窗與使用者桌面可見是兩項不同證據。

```powershell
npm ci
npm start
npm run demo
```

`npm start`為正常開發啟動，手動操作前確認資料目錄與外部副作用。`npm run demo`為純示意瀏覽器原型，正式IPC驗證使用Electron。

### 測試

```powershell
npm run test:unit
npm run test:integration
npm run test:ui
npm run test:e2e
npm test
npm run coverage
node node_modules/typescript/bin/tsc --noEmit
openspec validate --all --strict
```

最近完整發佈驗證為217 unit、145 integration、92 React、18 Electron、52 architecture、4 v1 characterization通過。coverage lines93.68%、branches83.84%，quality gate通過，四個OpenSpec strict通過。這是1.0.24發佈證據，後續修改依影響範圍補驗。

### 封裝

```powershell
npm run build
npm run make
npm run test:installer-smoke
npm run test:windows-smoke
```

build產生Forge package，make再產生Squirrel與單檔wrapper。封裝client時由維護者將既有授權desktop client暫存為google-oauth-client.json，透過REPORTER_GOOGLE_OAUTH_CLIENT_FILE指定。設REPORTER_EXPECT_OAUTH_CLIENT=1驗證client已帶入，完成後清除暫存。授權檔與token保持Git忽略。

完整程式為StockReporterAssistant.exe，對外安裝入口為StockReporterAssistantSetup.exe。同目錄的SquirrelSetup、NUPKG與RELEASES保留供建置與驗證，單檔wrapper已包含交付內容。

## 8. 規格、證據與接續順序

| 變更 | 進度 | 證據 |
| --- | --- | --- |
| build-stock-reporter-assistant-v2 | 75/75 | docs/scenario-traceability.md |
| redesign-reporter-ui-demo | 18/18 | docs/reporter-ui-traceability.md、docs/reporter-ui-integration.md |
| add-guided-onboarding | 10/10 | docs/onboarding-traceability.md |
| add-market-records | 11/12 | docs/market-records-traceability.md、docs/market-records-news-audit.md |
| add-after-hours-gmail-notifications | 11/11 | docs/after-hours-email-traceability.md |

待辦1.4需要多個重疊日期的真實CMoney與TWSE CSV。現有程式已用合成資料驗證分類辨識與拒絕混接，至少三日一致且可唯一區分含／不含外資自營商才可銜接。真實數值證據補齊後再核對並勾選。

接手先查Git及相關tasks／Scenario，保留既有作者變更，再處理新增需求與使用者實測回報。既有Windows與Google驗收優先引用矩陣，變更涉及其行為時再補針對性驗證。乾淨Windows profile安裝已由作者移出驗收範圍。

## 9. 新增需求——下班時段Gmail

### 使用者已確認

- 設定頁通知分頁新增可設定的下班區間。
- 區間內產生的通知保留Windows Toast，額外透過Gmail寄給使用者。
- 初次討論包含離開筆電時手機收通知，使用者說通常會休眠／關機，後續明確選擇第一版限定筆電開機期間寄信。
- 下班時段支援跨午夜，Asia/Taipei。18:00至翌日09:00可作可修改的初始建議值。

### 技術調查與接手要點

Gmail API可用users.messages.send，gmail.send屬敏感權限，既有Calendar授權不能直接當成寄信授權。需確認Google專案啟用Gmail API、使用者新增授權及發佈者的OAuth同意畫面設定。寄信成功與手機通知實際顯示分別驗證。

現有notification_outbox的dedupe_key為全域UNIQUE，雖有channel欄位，新增email需設計每管道獨立去重與投遞。盤面服務目前直接呼叫Windows Notification，亦需納入新分流。對Windows成功／Gmail失敗採獨立紀錄，補送以原通知時段資格為依據，避免重寄Windows或把上班期間事件補成下班email。

Gmail授權與中斷要評估同client的Google撤銷行為對Calendar的影響。新token採safeStorage，renderer僅取得狀態。標準測試全部使用fake Gmail及隔離SQLite，正式寄信需確認收件者與使用者操作。

獨立變更位於 `openspec/changes/add-after-hours-gmail-notifications/`，含proposal、design、specs及11項TDD tasks。Gmail程式與驗證已完成，作者確認正式本人測試信收到且手機有提示。第一版寄送到本人授權的Gmail，預設關閉。1.0.25安裝版包含本節功能。

### 官方調查來源

- Gmail權限 https://developers.google.com/workspace/gmail/api/auth/scopes
- Gmail寄信 https://developers.google.com/workspace/gmail/api/guides/sending
- Telegram Bot API https://core.telegram.org/bots/api#sendmessage
- ntfy手機通知 https://docs.ntfy.sh/publish/
- Pushover方案 https://pushover.net/pricing

Telegram、ntfy或Pushover可作手機通知替代管道，發送端仍依第一版筆電開機的範圍運作。

## 10. 可貼入新聊天的接手摘要

專案位於F:\SideProject\stock-info-collector，本機發佈版1.0.25，含下班Gmail功能，提交識別以git log為準。先讀AGENTS.md與docs/HANDOFF.md，保留index.js、.agents/、token及.codex-resume.ps1既有變更。v2 75/75、介面18/18、導覽10/10完成，盤面11/12尚待CMoney外資／TWSE真實分類核對。新增下班Gmail已限定筆電開機運作，OpenSpec add-after-hours-gmail-notifications已實作並通過離線驗證、tasks 11/11。正式本人測試信與手機提示已由作者確認，另修正授權切頁後的狀態並通過session／React／Electron回歸。發佈檔案與驗證見第2及第11節。標準測試用fake來源／Gmail及隔離userData，有界code/test sub-agent review各一次。正式Gmail授權與測試信由作者明確操作，Calendar與Windows工作按本次授權範圍處理。先核對實際狀態再接未完成工作。


## 11. Gmail完成檢查點

- 2026-11-10實作以Red–Green逐步完成，有界code／test sub-agent review各一次，四個具體缺陷均補回歸修正。OpenSpec為11/11。
- 最終Vitest515項通過，250 unit、167 integration、98 React。54 architecture＋4 v1 characterization、TypeScript及5個OpenSpec strict通過。
- 全套19項Electron先通過，後續授權狀態修正另重跑Gmail／首次設定3項回歸。最終npm run build成功。
- Coverage lines94.24%、branches84.69%，domain/service及關鍵規則門檻通過。零分支模組的誤判已修正，原90%／85%與關鍵100%標準保留。
- 作者確認本人Gmail已寄出／收到及手機提示，GMAIL-LIVE-SELF-01通過。初次API設定失敗已解除，精確原因未獨立確定。現在有公開consumer專案診斷與本次結果／更新時間。
- 授權期間切頁返回會讀到舊狀態的問題已先失敗測試重現並修正。GMAIL-OAUTH-UI-01以session／React／隔離Electron驗單次connect、自動更新、保留草稿與timer清理。
- Gmail開發入口為scripts/launch-gmail-preview.cmd。主程序變更需重開；可用launch-dev-preview.ps1的PreviewDataDirectory沿用已知TEMP隔離資料，路徑驗證拒絕正式資料。
- 1.0.25單檔安裝器已完成，含原授權desktop OAuth client與Gmail設定，封裝檢查確認使用者token已排除。
- 原使用者index.js、.agents/、.codex-resume.ps1及token檔保留。這次沒有執行正式Calendar寫入或修改Windows工作。
