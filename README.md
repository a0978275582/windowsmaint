# windowsmaint — Windows 效能調整與軟體管理工作流

一支選單式 PowerShell 腳本：**診斷**與**調整** Windows 效能，並**安裝/更新常用軟體、移除預裝軟體、清理殘留**。
診斷為唯讀；每個會變更系統的動作都要當場確認，並自動備份以便還原。

## 功能（兩層選單）

主選單：`[1]` 系統診斷報告　`[2]` 效能調整 ▶　`[3]` 軟體管理 ▶　`[4]` 還原先前變更　`[0]` 離開

| 分類 | 項目 | 風險 | 可自動還原 |
|---|---|---|---|
| 診斷 | 系統 / CPU / 記憶體 / 磁碟 / 暫存 / 啟動項 / 視覺效果 | 唯讀 | — |
| 效能調整 | 電源方案 → 高效能 | 低 | ✅ |
| 效能調整 | 清理暫存檔 + 回收筒 | 低 | ❌（刪除無法還原） |
| 效能調整 | 開機啟動項管理（登錄檔 Run） | 中 | ✅ |
| 效能調整 | 清除 DNS 快取 | 低 | — |
| 效能調整 | 停用非必要服務（SysMain/WSearch/Fax/DiagTrack） | 中-高 | ✅ |
| 效能調整 | 視覺效果 → 最佳效能 | 中 | ✅ |
| 軟體管理 | 相關軟體安裝/更新（透過 Ninite） | 中 | ❌ |
| 軟體管理 | 移除預裝軟體/遊戲（debloat） | 中 | ❌ 需手動重裝 |
| 軟體管理 | 掃描已移除軟體的殘留資料夾 | 中 | 刪除丟回收筒（非 100% 保證） |
| 還原 | 從 `backup\` 還原電源/服務/視效/開機項 | — | — |

所有可還原項目的備份都放在腳本旁邊的 `backup\` 資料夾。

## 環境需求

- Windows 10 / 11
- Windows PowerShell 5.1（內建）
- 進階項目（6、8，以及 HKLM 開機項）需**以系統管理員身分執行**

## 安裝與執行

### 方法 A：git clone（建議，備份會留存）

```powershell
git clone https://github.com/a0978275582/windowsmaint.git
cd windowsmaint
powershell -ExecutionPolicy Bypass -File .\windowsmaint.ps1
```

需要用到進階項目時，改用「以系統管理員身分」開啟 PowerShell 再執行同一行。

### 方法 B：一行下載後執行（下載到固定資料夾）

```powershell
$dir = "$HOME\windowsmaint"; New-Item -ItemType Directory -Force $dir | Out-Null
irm "https://raw.githubusercontent.com/a0978275582/windowsmaint/main/windowsmaint.ps1" -OutFile "$dir\windowsmaint.ps1"
powershell -ExecutionPolicy Bypass -File "$dir\windowsmaint.ps1"
```

> ⚠️ 安全提醒：執行遠端腳本前，建議先打開看過內容。本專案只對你勾選的項目動作，
> 不會偷偷安裝或連外。請只從你自己信任的 repo 下載。

### 只看診斷報告、不進選單

```powershell
powershell -ExecutionPolicy Bypass -File .\windowsmaint.ps1 -ReportOnly
```

## 還原

執行腳本選 `[9]`，會依 `backup\` 內的備份把電源方案、服務、視覺效果、開機項還原回原狀。
部分項目需登出或重開機才完全生效。

**例外**：第 8 項移除的預裝軟體無法自動還原，需從 Microsoft Store 或 `winget install` 重新安裝
（腳本會把移除清單記錄在 `backup\removed-apps.txt`）。

## 注意事項

- 本腳本會變更系統設定，請在了解每項作用後再執行；筆電切高效能會較耗電。
- 停用服務、移除 App 等進階項目請斟酌使用，不確定就先跳過。
- 「相關軟體安裝」會從 ninite.com 下載並執行官方安裝檔（驗證數位簽章後才執行）；更新＝用記住的清單重跑，Ninite 會自動抓最新版。
- 「掃描殘留資料夾」是猜測、必有誤判：預設只報告；驅動/系統/Program Files 等只報告不給刪；刪除只丟回收筒（資料夾過大或該磁碟停用回收筒時仍可能永久刪）。
- 使用後果請自行評估；建議重要資料先備份。
