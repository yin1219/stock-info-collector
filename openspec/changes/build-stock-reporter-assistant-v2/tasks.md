# Tasks

執行規則：除純 scaffolding 與只能在 Windows 人工驗證的 OS 行為外，每個 task 必須先建立會因缺少該行為而失敗的測試，再以最小實作通過並重構；標準測試不得連線至官方站台、真實 Google 帳號或正式 `userData`。完成 task 前須更新 Scenario traceability matrix，且不得以事後補測取代 Red–Green–Refactor。

## 1. 建立回歸基線與專案骨架

- [x] 1.1 為現有法說會解析、Calendar 事件內容及重複判斷建立 characterization tests，並以固定 fixture 驗證測試可重現目前行為
- [x] 1.2 以 Node.js 22 LTS 基準建立 Electron Forge、Vite、React、TypeScript shell 並鎖定相依版本，驗證乾淨安裝後可啟動空白 renderer 及完成 package build
- [x] 1.3 設定 Vitest node／jsdom projects、React Testing Library、user-event、V8 coverage 與 Playwright Electron，並以各層最小 smoke test 驗證 runner 能獨立執行
- [x] 1.4 建立 fake clock、fake HTTP/provider、fake notification、fake Calendar、fixture loader 與暫存 SQLite／userData test helpers，並以防護測試驗證標準 suite 不會使用 live network 或正式使用者路徑
- [x] 1.5 建立 OpenSpec Scenario traceability matrix，列出九項 capability 的每個 Scenario、預定測試層與測試名稱，並驗證沒有未分類 Scenario
- [x] 1.6 建立 `test:unit`、`test:integration`、`test:ui`、`test:e2e`、`test`、`coverage` scripts 與品質門檻，並驗證缺少 Scenario 測試或未達關鍵規則 coverage 時命令失敗
- [x] 1.7 建立 `src/main`、`domain`、`providers`、`repositories`、`services`、`preload`、`renderer` 的模組邊界，並以架構測試或 import 規則驗證 React renderer 不直接引用 Node／資料庫模組
- [x] 1.8 更新 README 的開發啟動、TDD 循環、測試分層與 v1/v2 遷移狀態，並由另一個乾淨工作目錄依文件成功執行快速測試與 Electron shell

## 2. 建立本機資料層與安全儲存

- [x] 2.1 加入 SQLite、WAL、foreign keys、busy timeout 與版本化 migration runner，並以暫存資料庫測試首次建立、重複啟動及 migration rollback
- [x] 2.2 建立 companies、watchlist、material events、default disclosures、conferences、calendar syncs、job runs、source checks、notification outbox、settings schema，並以 schema 測試驗證 unique keys 與 foreign keys
- [x] 2.3 實作各 domain repository 的交易式新增、查詢與 upsert，並以重複資料及中途中斷測試驗證冪等性與原子性
- [x] 2.4 實作不含敏感憑證的版本化備份／匯出流程，並以自動測試驗證匯出內容可讀且沒有 access token 或 refresh token
- [x] 2.5 使用 Electron `safeStorage` 實作 OAuth token 儲存與遮罩 logging，並測試不可用時拒絕明文落地、可用時能加解密且 renderer 無法讀取 token
- [x] 2.6 在 README 與 AGENTS.md 記錄 userData 位置、備份／復原及敏感檔案規則，並確認文件未包含真實憑證或 token 檔內容

## 3. 實作關注清單與既有設定匯入

- [x] 3.1 建立上市櫃公司名錄 provider 與股票代號驗證，並以有效、無效、跨市場及同代號案例測試結果
- [x] 3.2 實作關注公司新增、編輯、啟停、移除、分類與備註 service／IPC，並測試停用或移除後歷史紀錄仍可查詢
- [x] 3.3 實作 `config/default.json` 冪等匯入與預覽摘要，並以重複、無效與部分成功 fixture 驗證新增／略過／失敗計數
- [x] 3.4 以 React 完成關注公司管理頁與首次匯入流程，並先以 React Testing Library 測試定義搜尋、篩選、驗證錯誤、鍵盤操作及儲存後立即生效
- [x] 3.5 在使用者文件加入清單維護與舊設定匯入步驟，並依文件完成一次不修改原檔的匯入驗收
- [x] 3.6 以 Red–Green–Refactor 實作已核對 v1 設定的 `StockNumbers` 回寫：只同步啟用股號、保留其他鍵、備份與原子替換、偵測外部修改／權限失敗；以暫存 JSON、fake 工作資訊、IPC 與 React 狀態測試證明失敗時不報套用成功，且不修改使用者既有 `index.js` 或 token

## 4. 實作重大訊息資料管線

- [x] 4.1 實作 MOPS 當日重大訊息 provider 與正規化模型，並以保存的官方回應 fixture 測試上市、上櫃、特殊字元及空結果
- [x] 4.2 實作 Big5 RSS 備援 provider，並以編碼、項目上限及解析錯誤 fixture 驗證只回報 degraded 而非 complete
- [x] 4.3 實作 TWSE／TPEX OpenAPI 每日對帳 providers，並以兩市場 fixture 驗證資料日期、欄位映射與遺漏補回
- [x] 4.4 實作穩定來源鍵、內容指紋與更正／補充關聯規則，並測試同訊息不重複、內容相同鍵不同及新版本再次通知
- [x] 4.5 實作關注公司篩選、交易式儲存、source check 與 job run 狀態，並以主要成功、降級、過期及完全失敗情境做整合測試
- [x] 4.6 以 React 完成重大訊息列表、點選列原位展開完整內容、預設關注公司與全部公告切換、已讀狀態、篩選、更正關聯及來源健康呈現，並先以 UI 測試定義點擊／鍵盤開啟詳情及降級警示不會顯示成「沒有新資料」
- [x] 4.7 文件化重大訊息來源優先序、對帳與錯誤狀態，並以 provider fixture 測試作為格式變更偵測門檻
- [x] 4.8 以 Red–Green–Refactor 完成正式版單筆公告確認式軟刪除、SQLite v5 稽核、跨來源重抓後單次重測通知、匯出與 IPC／React／Electron 測試，並於實際 Windows 安裝版驗收操作
- [x] 4.9 區分公告快易查明確「查無公告資料」與來源失敗（含 RSS 404），以官方回應 fixture 先建立失敗測試；空結果仍標記可能漏筆並保留每日對帳警示，不宣稱完整零筆

## 5. 實作全市場違約交割監控

- [x] 5.1 實作 TWSE BFIGTU provider，並以多筆、零筆、舊資料日期及格式錯誤 fixture 驗證正規化結果
- [x] 5.2 實作 TPEX 官方違約公告 `bulletin/breach` provider，並以官方 `tables` 空結果、個股列、舊資料日期及格式錯誤 fixture 驗證正規化結果（保留舊 `stockDetail` 契約相容測試）
- [x] 5.3 實作兩市場獨立狀態與交易式保存，並測試單一市場失敗時另一市場資料仍保存且總狀態非完整成功
- [x] 5.4 實作 `complete`、`empty_success`、`stale`、`failed` 判定及 18:30 後 stale 的 19:00 單次重試，並以時鐘測試驗證不會把舊資料判為零筆
- [x] 5.5 完成全市場列表、日期／市場篩選與關注公司強調，並以 UI 測試驗證非關注公司不會被省略
- [x] 5.6 在使用者文件說明資料日期、重試與各狀態含義，並以驗收情境確認使用者可分辨「無揭露」與「來源失敗」

## 6. 實作排程、補查與通知

- [x] 6.1 實作 Asia/Taipei 時區的重大訊息時段及 15／30／60／120 分鐘規則，並以 fake clock 測試全天、一般區間與跨午夜區間
- [x] 6.2 實作每日工作、立即執行、資料庫唯一執行鍵與重疊防護，並以併發測試驗證同類工作只會有一個 active run
- [x] 6.3 實作啟動／resume 補查且每種工作只補一次，並以跨 interval、跨 18:30、跨午夜及未達門檻案例測試
- [x] 6.4 實作 notification outbox 與 channel 介面，並以測試驗證事件與通知意圖同交易提交、投遞失敗不刪資料
- [x] 6.5 實作 Windows 單筆、彙總、違約交割與連續三次來源失敗 Toast，並先以通知 adapter 測試定義內容、零重大訊息保持安靜、可設定無違約揭露通知及異常降噪
- [x] 6.6 實作通知點擊的 single-instance route，並以整合測試驗證單筆進詳情、多筆進該 job run 的篩選列表
- [x] 6.7 完成排程設定與執行狀態 UI，並以 UI 測試驗證儲存、立即檢查、執行中防重複及失敗訊息
- [x] 6.8 在設定頁加入明確標示的 Windows 測試通知，先以通知 adapter／IPC／React UI／隔離 Electron E2E 失敗測試定義內容、點擊返回與無業務副作用，再於實際 Windows 安裝版確認 Toast 外觀與點擊路由
- [x] 6.9 在設定頁加入一次性「一分鐘後發送測試通知」，以 fake timer／IPC／UI／Electron 測試先定義：不抓官方來源、不寫 Calendar、不改公告去重、關窗留在系統匣仍可觸發、明確結束後不觸發；於實際 Windows 驗收 Toast

## 7. 遷移法說會與 Google Calendar

- [x] 7.1 將既有法說會爬取封裝為 provider 且維持既有輸出，並讓第 1 組 characterization tests 在新、舊入口皆通過
- [x] 7.2 實作 conferences 與 calendar sync repository/service，並測試新活動進入待同步、既有活動不重複建立及單筆失敗不中止整批
- [x] 7.3 將 Google OAuth、查重及事件建立移至 main process，並以 mock Google API 測試連線、重授權、失效憑證與部分失敗
- [x] 7.4 實作經使用者確認的舊 token 一次性遷移，並測試成功後使用加密副本、失敗時保留舊檔且不把內容寫入 log
- [x] 7.5 完成法說會列表與 Google 連線／同步狀態 UI，並以 UI 測試驗證待同步、已存在、失敗及重新授權提示
- [x] 7.6 更新 Google Calendar 設定與疑難排解文件；由應用程式提供 OAuth client，使用者只需按連線並在系統瀏覽器完成授權；在隔離 userData 以使用者本人帳號驗收（不執行 Calendar 同步／寫入）
- [x] 7.7 先以失敗測試定義無視窗法說會每日入口：重用既有 MOPS 解析、SQLite 關注清單、v2 加密授權與 Calendar 去重；授權未就緒、過期、既有、新增、來源 reset／超時及逐筆失敗均有可追溯結果，標準測試只用 fixture／fake Calendar
- [x] 7.8 先以 fake 工作排程與並發測試定義單一 Calendar 寫入者：既有 v1 工作共存時不啟動第二個每日工作，手動同步不得與正在執行的 v1／v2 工作並行；UI 說明交由哪個工作處理或未就緒
- [x] 7.9 先以失敗測試重現使用者刪除 Google 上既有未來法說會後無法補回：每次重新查遠端，來源不再列出但本機保存的啟用公司未來場次仍複查；驗證存在不重複、缺少才補建、查詢失敗不寫入、過期／停用不補建（正式 Google 補建另待 `WIN-GCAL-RESTORE-01`）

## 8. 完成桌面生命週期與主要介面

- [x] 8.1 實作安全 BrowserWindow 與白名單 preload IPC，並以安全測試驗證 context isolation 開啟、Node integration 關閉及無效 payload 被拒絕
- [x] 8.2 依核准 mockup 以 React 完成總覽、重大訊息、違約交割、法說會與設定頁，並以 React Testing Library、responsive UI 測試及產品驗收確認資訊層級
- [x] 8.3 實作系統匣、關閉至背景、明確結束與單一執行個體，並在 Windows 手動驗證關窗後工作持續、重複開啟只顯示既有視窗
- [x] 8.4 實作可切換的 Windows 登入啟動與啟動後縮至系統匣，並以實際登出／登入驗證設定開、關皆生效
- [x] 8.5 串接 power resume 到補查 service，並在 Windows 休眠跨過排程後驗證只新增一次補查工作
- [x] 8.6 加入無障礙標籤、鍵盤導覽及錯誤／空白／載入狀態，並以自動 accessibility scan 與鍵盤走查驗證主要流程
- [x] 8.7 依安裝版截圖與作者回報確認控制項目前可點；以 Playwright Electron 驗證窄／寬視窗的點擊區域，改善頻率箭頭離選項過遠及兩組排程交錯的版面；登入啟動切換須立即持久化並回報生效或失敗，不能只在畫面呈現未儲存勾選。新版安裝版的視覺與實際登入驗收仍分別依 8.2／8.4
- [x] 8.8 先以啟動器契約與隔離 Electron 測試定義一鍵開發預覽：由使用者檔案總管啟動、獨立暫存 userData、可辨識視窗、停用正式排程與未授權的 live 行為；作者實際確認可見與可操作後才接受，不用反覆安裝
- [x] 8.9 先以失敗測試定義產品完整版本號：安全 IPC 回傳執行中的應用程式版本，側邊欄持續顯示主／次／修補版號，並以 React UI 與隔離 Electron 驗證不是 Electron runtime 版本（安裝版目視另待 `WIN-VERSION-01`）

## 9. 打包、遷移與發佈驗收

- [x] 9.1 設定 Electron Forge、Squirrel.Windows、native SQLite rebuild/unpack 與應用圖示，並驗證 release build 可在目前 Windows profile 以 per-user 方式安裝啟動（乾淨 profile 不屬本次驗收要求）
- [x] 9.2 建立桌面及開始功能表捷徑與每使用者安裝設定，並驗證使用者不需 Node.js 或系統管理員工具即可啟動
- [x] 9.3 實作資料庫升級前備份、失敗回復及 userData 保留策略，並以故意失敗 migration 測試驗證背景工作停止且舊資料可復原
- [x] 9.4 執行首次安裝、覆蓋升級與移除驗收，並確認升級保留資料、移除政策與畫面／文件揭露一致
- [x] 9.5 以不並行寫入 Calendar 的方式比對同一關注清單的 v1／v2 來源與 Calendar 結果；v1 已停用且無法取得成功自然週期時，依作者確認可用 v2 正式查重與補建作切換前替代證據。正式每日時間維持 19:00；以 GUID 隔離資料夾的一分鐘後**每日**工作自然觸發驗證 Windows trigger 與封裝無視窗入口，結合正式 v2 工作定義／作者畫面、先前正式 Google 查重／補建及 11/3 正式無視窗完成紀錄驗收排程能力。各證據分開記錄，不宣稱已觀測到正式 19:00 自然觸發；兩個已知 v1 工作均停用，rollback 步驟已文件化，狀態無法確認時仍不得切換
- [x] 9.6 更新 README、AGENTS.md 與使用者操作手冊至正式 v2 架構，並逐條驗證安裝、設定、監控、備份及復原指令／操作
- [x] 9.7 在新增的 3.6、6.9、7.7、7.8、8.8、9.8、9.9 完成後重跑全套單元、provider 契約、SQLite 整合、React UI、Electron E2E 與安裝 smoke tests，確認 OpenSpec 九項 capability 的 Scenario traceability 為 100%、關鍵規則 branch coverage 為 100%、domain／services 達 90% line 與 85% branch，且所有未自動化 Scenario 均有具名 Windows 驗收紀錄（1.0.23 完整 `npm test`、coverage gates、TypeScript、installer／packaged／隔離每日工作 smoke 與 OpenSpec strict 通過；矩陣過時的 `Planned` 已依實際證據校正。正式 19:00 自然觸發與官方當次來源完整性保留為運行觀察，不冒充通過結果）
- [x] 9.8 先以 fake Task Scheduler gateway 與封裝契約失敗測試定義首次安裝辨識 v1：精確辨識舊工作時保留動作／時間／設定與 token；確認不存在時才冪等建立每日 19:00、同使用者、禁止平行實例且跨 Squirrel 升級穩定的 v2 工作；權限拒絕或同名異物時停止建立並顯示未就緒
- [x] 9.9 以隔離資料驗證 v2 隨包法說會入口、工作註冊／覆蓋升級／移除政策與無 Node 啟動；只移除可證明由 v2 建立的工作，不動既有 v1 工作、設定及 token；在打 installer 前先完成開發版來源與去重流程驗證，正式 Windows 工作／畫面由作者具名驗收（GUID 註冊／遷移／精確移除與封裝版 `--squirrel-uninstall`、無 Node 封裝啟動、1.0.21→1.0.23 覆蓋升級、1.0.23 作者畫面確認與近時隔離每日自然觸發通過；正式 19:00 自然觸發未觀測，不列為此項完成證據）
- [x] 9.10 以 Red–Green–Refactor 完成單一安裝檔的升級前關閉提醒：只辨識已安裝 v2，拒絕／無法確認／關閉失敗時不執行內層安裝；以隔離程序與包裝解壓驗證，並在互動 Windows 桌面驗收「舊版縮在系統匣」與取消兩條路徑
- [x] 9.11 以 Red–Green–Refactor 將既有精確辨識的 v2 每日 17:45 工作安全遷移回正式 19:00：先備份、核對同使用者與唯一寫入者、原位更新並複查；無法核對、同名異物或 v1 仍啟用時拒絕修改，移除政策仍能辨識可證明由 v2 建立的舊工作；用隔離 Windows 工作與正式版具名驗收確認（GUID 隔離實測啟用的另一 v1 工作拒遷、停用且帶尾端分隔符時備份遷移；作者在 1.0.23 確認 v2 管理每日 19:00，兩個正式 v1 工作均停用。歷史 1.0.21 遷移的唯一寫入者安全結論已撤回）

## 10. 依規格進行獨立審查

兩項審查在本輪功能修正與 9.7 驗證後執行，邊界與停止條件見 `docs/review-scope-v2.md`；Gmail 寄信僅研究可行性，不納入本次 v2 實作或授權範圍。

- [x] 10.1 由獨立 sub-agent 依九項 OpenSpec capability、design 與 Scenario traceability 對 v2 變更做一次有界 code review；回報可重現且影響規格／安全／資料正確性的發現，修正 P0/P1 並驗證，P2 有明確處置紀錄
- [x] 10.2 由另一獨立 sub-agent 依相同規格做一次有界 unit／integration test review；檢查測試是否真正能抓到錯誤、fixture 與時鐘／SQLite／外部隔離是否可信，補齊高風險缺口並驗證，不以無目的覆蓋率或風格重寫延長審查

## 11. 修正同公司多場法說會漏收

- [x] 11.1 先以 4971 的 12/22／12/23 固定樣本重現單場來源漏收，改用官方年度一覽表逐列解析；查本年及次年，一月加查前年度，覆蓋跨月／跨年、明確空結果與無效來源
- [x] 11.2 先以隔離 SQLite／fake Calendar 失敗測試定義先保存全部有效場次，過期場次不查寫 Calendar，未來場次各別查重、重跑不重複且遠端查詢失敗不新增
- [x] 11.3 先以 controller／React／Electron 失敗測試定義過期列顯示「已結束」，仍保留原有 Calendar 同步紀錄；確認同公司多場皆可見
- [x] 11.4 更新 Scenario traceability、README、AGENTS 與交接文件，執行一次有界 code／test review，離線回歸與 opt-in 官方唯讀來源驗證通過後打包新版 installer 並完成隔離封裝 smoke（1.0.26：534 Vitest、20 Electron、coverage gate、TypeScript、五項 strict、4971 官方12場唯讀預覽、installer與隔離Windows smoke皆通過）

## 12. 最外層安裝檔版本資訊

- [x] 12.1 先以 Windows installer smoke 重現外層仍顯示 WEXTRACT 版本，並以合成 PE 測試定義產品文字與數字版號、中文名稱／描述、多語資源及負載保持不變
- [x] 12.2 封裝後依 package.json 自動寫入最外層版本資源，再交付；保留既有內層安裝器與升級前提示，版本錯誤或資源更新失敗不得當作成功
- [x] 12.3 有界 code／test review 各一次，通過針對性離線測試、OpenSpec strict 與外層重建／解壓 smoke；更新 README、AGENTS、traceability 與交接校驗值並提交推送（59項架構含新增3項版本資源測試、五項strict及實際Windows版本／解壓檢查通過，程式本體維持1.0.26）
