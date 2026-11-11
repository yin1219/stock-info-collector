# Tasks

## 1. 設定、時段與儲存

- [x] 1.1 先失敗測試再實作每日下班時段與設定驗證，覆蓋跨午夜、端點、起迄相同與舊設定預設關閉，更新Scenario矩陣及使用文件
- [x] 1.2 先失敗SQLite integration再加入v7 migration與email投遞資料，驗證備份、v6升級、每管道鍵、原資格保存及原子取得待寄

## 2. Gmail與授權

- [x] 2.1 先失敗provider／session測試再加入寄信與本人email授權，驗證取消、缺scope、refresh失效、加密儲存及Calendar原流程回歸，記錄Google專案前置設定
- [x] 2.2 先失敗Gmail contract再實作本人MIME寄信與錯誤分類，驗證中文／header注入、API未啟用、授權失效、明確拒絕與結果未知

## 3. 分流與背景投遞

- [x] 3.1 先失敗跨模組測試再接入重大訊息、違約、來源異常及盤面通知分流，驗證Windows／Gmail獨立成敗與軟刪後再通知
- [x] 3.2 先失敗fake-clock／重啟SQLite測試再加入待寄處理，驗證並行、timer清理、原時段資格、停用／帳戶變更、結果未知及有界重試

## 4. 設定介面與可觀測性

- [x] 4.1 先失敗IPC／React測試再實作通知設定、連線／中斷、時段及測試信，驗可信主框架、狀態與每管道錯誤，renderer不得取得token
- [x] 4.2 更新首次設定與功能導覽、README／AGENTS／交接手冊，以隔離Electron驗設定保存、三類通知與盤面入口、390px及無正式外部副作用

## 5. 整合驗收

- [x] 5.1 按本spec使用sub-agent各做一次有界code review及test review，補上發現的實際缺陷／測試缺口並保留證據
- [x] 5.2 執行相關unit／integration／UI／Electron、coverage、TypeScript、Scenario完整性、OpenSpec strict及build，核對舊資料與既有Windows／Calendar行為
- [x] 5.3 以開發版完成作者明確操作的Gmail授權及一封本人測試信，分開記錄API寄信與手機實際提示，遇Google專案設定或權限限制時保留明確待處理狀態
