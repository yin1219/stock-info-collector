# Proposal

## Why

記者離開筆電時需要從手機收到重要消息，希望在自己設定的下班區間額外收Gmail。使用者已確認第一版限定筆電開機且小幫手背景運作期間，並維持現有Windows通知。

## What Changes

- 通知設定新增選用的Gmail、每日下班區間與連線／測試入口，支援跨午夜。
- 同一則新通知依建立時的時段資格分流到Windows與Gmail，兩個管道各自去重、投遞及顯示結果。
- 涵蓋重大訊息、違約交割、來源異常與盤面紀錄的既有產品通知。
- 以Gmail API寄給使用者自己授權的Gmail，新增寄信權限與加密session，並保留Calendar授權流程的行為。
- 補上斷線、授權失效、結果未確認、重啟與重試的離線測試及隔離Electron驗證。

## Capabilities

### New Capabilities

- `after-hours-email` — 開機期間依下班時段額外寄Gmail、授權與每管道獨立投遞。

### Modified Capabilities

## Impact

影響notification delivery／recovery、main內盤面通知入口、Google OAuth provider、可信IPC、SQLite migration與設定通知分頁。使用既有googleapis及safeStorage。雲端／NAS執行端及其他手機推播渠道保留為後續獨立需求。1.0.24目前只含Windows通知。
