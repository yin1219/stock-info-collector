# 多場法說會擷取與同步

## 行為與來源

1.0.26 的 v2 入口使用 `createConferenceListProvider`。MOPS `redirectToOld` 的 apiName 為 `ajax_t100sb02_1`，parameters 包含 co_id、TYPEK=all、民國 year、空白 month。空白月份表示全年；查台北本年及次年，一月另查前年度，避免跨年補查漏失。每檔逐年循序請求，沿用 12 秒逾時與有界 HTTP 重試。此範圍以外不保證自動回填。

2026-12-23 10:42（Asia/Taipei）opt-in 4971 官方唯讀預覽取得 12 筆 2026 年活動，包括 12/22 14:00 中信證券、12/23 14:00 玉山證券；前者當時 expired，後者 candidate。次年查詢為明確無資料。這項觀測沒有讀取 OAuth、正式 userData 或查寫 Calendar，不能視為正式 Calendar 寫入驗收。

單場舊來源 `ajax_t100sb07_1` 在同次調查只列 12/23。v1 與舊單場 parser 保留供回退及 characterization；v2 main 及來源 canary 已改用年度列表。

## 資料與去重

- `parseConferenceListHtml` 核對前六個表頭、公司、日期與時刻，遍歷資料列。明確無資料或有效空表才回零筆；未知頁、封鎖、錯公司與不受支援轉址會回報來源失敗。
- 無效時間以不可被舊日期 regex 再解析的固定標記送入 service，產生單筆失敗；有效列仍可保存與同步。相同 PDF 可用於多場，不能拿 PDF 名稱去重。
- SQLite `source_key` 沿用 `mops-conference:{股號}:{ISO開始時間}`，不需要 migration。同公司不同日期、同日不同時間分開保存。
- service 先保存有效場次，再以開始時間判斷是否過期。過期不查寫 Calendar，也不覆寫既有 calendar_syncs；新抓到的過期活動沒有 Calendar 同步紀錄。
- controller.list 動態推導 ended，保留原同步結果。畫面顯示「已結束」；沒有歷史同步結果時顯示「不需同步」，已有「已存在／已同步」則保留。
- 未來活動每次重新查詢主要 Google Calendar，摘要與精確開始時刻都相符才判 existing。查詢時窗會涵蓋重疊活動，故單看摘要不足；等價時區表示要以時刻比較。查詢失敗不新增。
- 時區 Asia/Taipei、兩小時長度、前一天 Email／30 分鐘 popup 提醒及單一寫入者保護沿用。這次不改正式 Windows 工作、不執行 v1、不自動補寫過去 Calendar 活動。

## TDD 與審查證據

| 切片 | Red | Green 驗證 |
| --- | --- | --- |
| 多場來源、過期保存與 UI | 首輪 99 項中 12 項失敗：缺列表 provider 7、service 保存／歷史 3、controller 與 React 各 1；Electron 缺少「已結束」也失敗 | 來源 fixture、暫存 SQLite、controller／React 與 Electron 回歸 |
| 過期且從未同步 | controller／React 2 項失敗，原狀態仍為 pending／錯誤文案 | expired 衍生狀態與「不需同步」，不新增資料庫狀態 |
| 審查修正 | 4 項失敗：同日重疊被合併、無效時間被重新解析、gateway 錯判重疊、缺時間仍回 existing | 精確開始時刻判重、固定無效標記、缺時間中止新增 |

有界 code review 與 test review 各一次，限本 Requirement 及必要相鄰模組。共同 P1 為重疊時窗誤判，已補真 gateway＋fake Google overlap 回應及 SQLite 重跑測試；Code P2 的錯誤字串重新解析已補回歸；Test P2 的 API 名稱斷言及日期／時刻各別負例已補上。未擴張至無關功能或重做既有 Windows 人工驗收。

完整 fake pipeline 使用年度列表 provider → controller → SQLite → 真 Calendar gateway／fake Google 或 fake Calendar，確認兩場均保存、未來各建立一次、重跑 existing、過期保留歷史、不查寫已過期場次。Electron 使用隔離 userData 核對同公司兩列及已結束／既有／待同步文案，不連正式來源。

重跑指令（Windows UTF-8、先確保 Node 在 PATH）：

```powershell
npm test
npm run coverage
node node_modules/typescript/bin/tsc --noEmit
openspec validate --all --strict
# 額外 opt-in 官方唯讀，非標準測試
$env:REPORTER_CONFERENCE_CANARY_CODES = '4971'
npm run accept:conference-source
```

最終驗證：252 unit、182 integration、100 React、20 Electron、56 architecture與4 v1 characterization通過；coverage lines94.33%、branches84.82%，品質門檻、TypeScript、五項OpenSpec strict通過。原Gmail發佈測試曾硬鎖1.0.25，升版時已重現失敗並改為驗證版本高於1.0.24且lockfile一致，保留其原有升級目的。

1.0.26 installer archive與隔離Windows啟動（無Node PATH）smoke通過；NUPKG內app.asar的SHA256與受測封裝版相同，授權desktop client已包含、無使用者token，臨時client副本已清除。安裝檔及交付校驗值見 `docs/HANDOFF.md`。此驗證不宣稱已安裝到正式profile或新增正式Calendar活動。
