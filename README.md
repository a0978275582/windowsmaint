# perf-tune — Windows 效能調整工作流

一支選單式 PowerShell 腳本，用來**診斷**與**調整** Windows 效能，並可**移除預裝軟體/遊戲**。
診斷為唯讀；每個會變更系統的動作都要當場確認，並自動備份以便還原。

## 功能

| 編號 | 功能 | 風險 | 可自動還原 |
|---|---|---|---|
| 1 | 診斷報告（系統/CPU/記憶體/磁碟/暫存/啟動項/視覺效果） | 唯讀 | — |
| 2 | 電源方案 → 高效能 | 低 | ✅ |
| 3 | 清理暫存檔 + 回收筒 | 低 | — (刪除的是暫存) |
| 4 | 開機啟動項管理（登錄檔 Run） | 中 | ✅ (.reg 備份) |
| 5 | 清除 DNS 快取 | 低 | — |
| 6 | 停用非必要服務（SysMain/WSearch/Fax/DiagTrack） | 中-高 | ✅ |
| 7 | 視覺效果 → 最佳效能 | 中 | ✅ |
| 8 | 移除預裝軟體/遊戲（debloat） | 中 | ❌ 需手動重裝 |
| 9 | 還原先前變更 | — | — |

所有備份都放在腳本旁邊的 `backup\` 資料夾。

## 環境需求

- Windows 10 / 11
- Windows PowerShell 5.1（內建）
- 進階項目（6、8，以及 HKLM 開機項）需**以系統管理員身分執行**

## 安裝與執行

### 方法 A：git clone（建議，備份會留存）

```powershell
git clone https://github.com/a0978275582/perf-tune.git
cd perf-tune
powershell -ExecutionPolicy Bypass -File .\perf-tune.ps1
```

需要用到進階項目時，改用「以系統管理員身分」開啟 PowerShell 再執行同一行。

### 方法 B：一行下載後執行（下載到固定資料夾）

```powershell
$dir = "$HOME\perf-tune"; New-Item -ItemType Directory -Force $dir | Out-Null
irm "https://raw.githubusercontent.com/a0978275582/perf-tune/main/perf-tune.ps1" -OutFile "$dir\perf-tune.ps1"
powershell -ExecutionPolicy Bypass -File "$dir\perf-tune.ps1"
```

> ⚠️ 安全提醒：執行遠端腳本前，建議先打開看過內容。本專案只對你勾選的項目動作，
> 不會偷偷安裝或連外。請只從你自己信任的 repo 下載。

### 只看診斷報告、不進選單

```powershell
powershell -ExecutionPolicy Bypass -File .\perf-tune.ps1 -ReportOnly
```

## 還原

執行腳本選 `[9]`，會依 `backup\` 內的備份把電源方案、服務、視覺效果、開機項還原回原狀。
部分項目需登出或重開機才完全生效。

**例外**：第 8 項移除的預裝軟體無法自動還原，需從 Microsoft Store 或 `winget install` 重新安裝
（腳本會把移除清單記錄在 `backup\removed-apps.txt`）。

## 注意事項

- 本腳本會變更系統設定，請在了解每項作用後再執行；筆電切高效能會較耗電。
- 停用服務、移除 App 等進階項目請斟酌使用，不確定就先跳過。
- 使用後果請自行評估；建議重要資料先備份。
