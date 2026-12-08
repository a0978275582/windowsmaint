#requires -Version 5.1
<#
.SYNOPSIS
  Windows performance diagnosis & tuning workflow.
.DESCRIPTION
  Menu-driven utility. The diagnosis is read-only.
  Reversible changes (power plan, startup items, services, visual effects) write
  a backup BEFORE applying and can be restored from the .\backup folder.
  Some actions CANNOT be undone and are labeled as such: cleaning temp files,
  emptying the Recycle Bin, flushing DNS, and removing apps (debloat).
  Scanning for leftover folders only reports by default; chosen items are sent
  to the Recycle Bin when possible (large folders or a disabled bin may delete
  permanently) and removal is disabled in non-interactive sessions.
  Installing/updating software via Ninite cannot be undone from the restore menu.
  Every change asks for confirmation; risky items are off by default.
.PARAMETER ReportOnly
  Run the diagnosis once and exit (no menu). Useful for logging.
.NOTES
  Save as UTF-8 with BOM (Windows PowerShell 5.1 reads non-BOM as ANSI/Big5).
  Backups assume the same Windows user account that created them.
#>

[CmdletBinding()]
param(
    [switch]$ReportOnly   # run diagnosis then exit, no menu
)

$ErrorActionPreference = 'Stop'
$script:Root      = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$script:BackupDir = Join-Path $script:Root 'backup'
$script:GuidPat   = '[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}'
# fixed, trusted registry Run paths (restore derives paths from here, never from backup files)
$script:RunKeys = @{
    'HKCU' = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    'HKLM' = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run'
}
# registry value kinds we can back up and restore without data loss
$script:SafeKinds = @('String', 'ExpandString')
# folder names in install locations that are system/shared/driver and must never
# be treated as "leftover software" by the orphan scan
$script:OrphanSkipNames = @(
    'Common Files', 'Microsoft', 'Microsoft.NET', 'Microsoft Shared', 'Microsoft OneDrive',
    'Microsoft SDKs', 'Internet Explorer', 'Windows Defender', 'Windows NT', 'WindowsApps',
    'WindowsPowerShell', 'ModifiableWindowsApps', 'Windows Mail', 'Windows Media Player',
    'Windows Photo Viewer', 'Windows Portable Devices', 'Windows Sidebar', 'Windows Security',
    'Reference Assemblies', 'Uninstall Information', 'dotnet', 'MSBuild', 'Windows Kits',
    'Package Cache', 'Packages', 'Temp', 'Intel', 'NVIDIA Corporation', 'AMD', 'Realtek',
    'Application Verifier'
)
# folder names that look like drivers/system/hardware components: the orphan scan may
# LIST them but must never offer them for deletion (report-only)
$script:OrphanProtectNames = @(
    'driver', 'Windows', 'Microsoft', 'Intel', 'NVIDIA', 'AMD', 'Realtek', 'Synaptics',
    'DIFX', 'Defender', 'WSL', 'Dell', 'HP', 'Lenovo', 'ASUS', 'Qualcomm', 'Conexant',
    'Elan', 'Waves', 'Dolby', 'Killer', 'Broadcom', 'Logitech', 'Logi', 'Dolby', 'ATI',
    'Common Files', 'WindowsPowerShell', 'dotnet'
)

# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
function Test-Admin {
    # true when the current process is elevated
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Ensure-Backup {
    if (-not (Test-Path $script:BackupDir)) {
        New-Item -ItemType Directory -Path $script:BackupDir -Force | Out-Null
    }
}

function Confirm-Action {
    param([string]$Message)
    Write-Host ""
    $ans = Read-Host "$Message  (y = 執行 / 其他鍵 = 取消)"
    return ($ans -eq 'y' -or $ans -eq 'Y')
}

function Write-Title {
    param([string]$Text)
    Write-Host ""
    Write-Host ('=' * 62) -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host ('=' * 62) -ForegroundColor DarkCyan
}

function Select-FromList {
    # let the user TICK items in a checkbox window (clickable boxes), with graceful
    # fallbacks to Out-GridView then typed numbers. Returns the selected objects.
    param([array]$Items, [string]$Title, [string[]]$Display)
    if (@($Items).Count -eq 0) { return @() }

    # --- primary: Windows Forms checkbox dialog (clickable tick boxes) ---
    $guiOk = $false; $res = $null; $checked = @(); $form = $null
    try {
        Add-Type -AssemblyName System.Windows.Forms
        Add-Type -AssemblyName System.Drawing
        $form = New-Object System.Windows.Forms.Form
        $form.Text = $Title
        $form.StartPosition = 'CenterScreen'
        $form.ClientSize = New-Object System.Drawing.Size(640, 480)
        $form.MinimumSize = New-Object System.Drawing.Size(520, 420)
        $form.TopMost = $true
        $form.MinimizeBox = $false
        $form.MaximizeBox = $false

        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = '勾選要處理的項目後，按「確定」；不選就按「取消」。'
        $lbl.Location = New-Object System.Drawing.Point(10, 8)
        $lbl.Size = New-Object System.Drawing.Size(620, 20)
        $form.Controls.Add($lbl)

        $clb = New-Object System.Windows.Forms.CheckedListBox
        $clb.Location = New-Object System.Drawing.Point(10, 32)
        $clb.Size = New-Object System.Drawing.Size(620, 398)
        $clb.Anchor = 'Top,Bottom,Left,Right'
        $clb.CheckOnClick = $true
        $clb.HorizontalScrollbar = $true
        foreach ($it in $Items) {
            $text = ($Display | ForEach-Object { "$($it.$_)" }) -join '  |  '
            [void]$clb.Items.Add($text)
        }
        $form.Controls.Add($clb)

        $ok = New-Object System.Windows.Forms.Button
        $ok.Text = '確定'; $ok.Size = New-Object System.Drawing.Size(90, 30)
        $ok.Location = New-Object System.Drawing.Point(440, 440)
        $ok.Anchor = 'Bottom,Right'; $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Controls.Add($ok)

        $cancel = New-Object System.Windows.Forms.Button
        $cancel.Text = '取消'; $cancel.Size = New-Object System.Drawing.Size(90, 30)
        $cancel.Location = New-Object System.Drawing.Point(540, 440)
        $cancel.Anchor = 'Bottom,Right'; $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $form.Controls.Add($cancel)

        $form.AcceptButton = $ok
        $form.CancelButton = $cancel

        $res = $form.ShowDialog()
        $checked = @($clb.CheckedIndices)
        $guiOk = $true
    } catch {
        Write-Host "(勾選視窗不可用，改用其他方式: $($_.Exception.Message))" -ForegroundColor DarkYellow
    } finally {
        if ($form) { $form.Dispose() }
    }
    if ($guiOk) {
        if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return @() }
        return @(foreach ($idx in $checked) { $Items[$idx] })
    }

    # --- fallback 1: Out-GridView ---
    if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
        try { return @($Items | Out-GridView -Title "$Title ─ Ctrl/Shift 複選，按 OK；取消則不選" -PassThru) }
        catch { Write-Host "(圖形選取不可用，改用輸入編號)" -ForegroundColor DarkYellow }
    }

    # --- fallback 2: typed numbers ---
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $label = ($Display | ForEach-Object { "$($Items[$i].$_)" }) -join '  |  '
        Write-Host ("[{0}] {1}" -f ($i + 1), $label)
    }
    $sel = Read-Host "輸入編號 (逗號分隔，直接 Enter 取消)"
    if ([string]::IsNullOrWhiteSpace($sel)) { return @() }
    $nums = @()
    foreach ($tok in ($sel -split '[,\s]+')) { $n = 0; if ([int]::TryParse($tok, [ref]$n)) { $nums += $n } }
    return @(for ($i = 0; $i -lt $Items.Count; $i++) { if ($nums -contains ($i + 1)) { $Items[$i] } })
}

function Get-FolderSizeMB {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return 0 }
    $sum = (Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction SilentlyContinue |
            Measure-Object -Property Length -Sum -ErrorAction SilentlyContinue).Sum
    if (-not $sum) { return 0 }
    [math]::Round(($sum / 1MB), 1)
}

function Move-Replace {
    # replace destination with source as atomically as Windows allows (same-volume rename)
    param([string]$Source, [string]$Destination)
    if (Test-Path -LiteralPath $Destination) {
        # [NullString]::Value passes a real .NET null; a bare $null can bind as "" on a string param
        [System.IO.File]::Replace($Source, $Destination, [NullString]::Value)
    } else {
        Move-Item -LiteralPath $Source -Destination $Destination -Force
    }
}

function Write-TextBackup {
    # write text then atomically replace the target; unique temp name avoids collisions
    param([string]$Path, [string]$Content)
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    try {
        Set-Content -LiteralPath $tmp -Value $Content -Encoding UTF8
        Move-Replace -Source $tmp -Destination $Path
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}

function Write-CsvBackup {
    # write a CSV then atomically replace; caller projects rows to fixed columns first
    param($Rows, [string]$Path)
    $tmp = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    try {
        $Rows | Export-Csv -LiteralPath $tmp -NoTypeInformation -Encoding UTF8
        Move-Replace -Source $tmp -Destination $Path
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
}

function Remove-TreeNoReparse {
    # delete a directory's contents recursively WITHOUT ever following a
    # junction/symlink at any depth (never uses -Recurse on a reparse point)
    param([string]$Path, [ref]$Fail, [ref]$SkipLink)
    $items = $null
    try { $items = Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop } catch { $Fail.Value++; return }
    foreach ($i in $items) {
        if ($i.Attributes -band [IO.FileAttributes]::ReparsePoint) { $SkipLink.Value++; continue }
        if ($i.PSIsContainer) { Remove-TreeNoReparse -Path $i.FullName -Fail $Fail -SkipLink $SkipLink }
        try { Remove-Item -LiteralPath $i.FullName -Force -ErrorAction Stop } catch { $Fail.Value++ }
    }
}

function Get-RawRegValue {
    # return the unexpanded registry value (ExpandString keeps its %VARS%)
    param($RegKey, [string]$Name)
    $RegKey.GetValue($Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
}

function Test-ReparsePath {
    # true when the path itself is a junction/symlink
    param([string]$Path)
    $it = Get-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    return ($it -and ($it.Attributes -band [IO.FileAttributes]::ReparsePoint))
}

function ConvertTo-NameKey {
    # normalize a name for fuzzy matching: letters/digits only, lowercase
    param([string]$Text)
    if (-not $Text) { return '' }
    ($Text -replace '[^\p{L}\p{Nd}]', '').ToLowerInvariant()
}

function Move-DirToRecycleBin {
    # send a FOLDER to the Recycle Bin (best effort; caller pre-validates the path).
    # NOTE: not guaranteed recoverable -- oversized items or a disabled bin delete permanently.
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { throw "不是資料夾或已不存在: $Path" }
    Add-Type -AssemblyName Microsoft.VisualBasic
    [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($Path, 'OnlyErrorDialogs', 'SendToRecycleBin')
}

function Test-ProtectedName {
    # true when a folder name looks like a driver / system / hardware-vendor component
    # that must never be offered for deletion (report-only)
    param([string]$Name)
    $k = ConvertTo-NameKey $Name
    foreach ($w in $script:OrphanProtectNames) {
        $pk = ConvertTo-NameKey $w
        if ($pk -and ($k -eq $pk -or $k.Contains($pk))) { return $true }
    }
    return $false
}

function Get-InstalledSignatures {
    # normalized name/publisher tokens that indicate an installed program
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    $addName = {
        param($s)
        $k = ConvertTo-NameKey $s
        if ($k.Length -ge 3) { [void]$set.Add($k) }
    }
    $keys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    foreach ($k in $keys) {
        Get-ItemProperty $k -ErrorAction SilentlyContinue | ForEach-Object {
            & $addName $_.DisplayName
            & $addName $_.Publisher
            if ($_.InstallLocation) { & $addName (Split-Path $_.InstallLocation -Leaf) }
        }
    }
    try { Get-AppxPackage -ErrorAction SilentlyContinue | ForEach-Object { & $addName $_.Name; & $addName $_.PublisherDisplayName } } catch { }
    return , $set   # comma keeps the HashSet from being unrolled by PowerShell
}

function Test-KnownFolder {
    # true when a folder name matches something in the installed-signature set
    param([string]$FolderName, $SigSet)
    $n = ConvertTo-NameKey $FolderName
    if ($n.Length -lt 3) { return $true }          # too short to judge -> leave alone
    if ($SigSet.Contains($n)) { return $true }
    foreach ($s in $SigSet) {
        if ($s.Length -ge 4 -and ($s.Contains($n) -or $n.Contains($s))) { return $true }
    }
    return $false
}

# --------------------------------------------------------------------------
# [1] diagnosis (read-only)
# --------------------------------------------------------------------------
function Show-Diagnosis {
    Write-Title "系統診斷報告 (唯讀，不會改任何設定)"

    $os     = Get-CimInstance Win32_OperatingSystem
    $boot   = $os.LastBootUpTime
    $uptime = (Get-Date) - $boot
    Write-Host ("作業系統 : {0} (版本 {1})" -f $os.Caption, $os.Version)
    Write-Host ("開機時間 : {0}" -f $boot)
    Write-Host ("已運行   : {0} 天 {1} 小時 {2} 分" -f $uptime.Days, $uptime.Hours, $uptime.Minutes)

    # CPU load: WMI snapshot is locale-independent (Get-Counter paths are localized)
    $cpu  = Get-CimInstance Win32_Processor
    $load = [math]::Round((($cpu | Measure-Object -Property LoadPercentage -Average).Average), 0)
    Write-Host ("CPU      : {0}  使用率約 {1}%" -f (($cpu | Select-Object -First 1).Name.Trim()), $load)

    # memory (TotalVisibleMemorySize / FreePhysicalMemory are in KB)
    $totalMB = [math]::Round($os.TotalVisibleMemorySize / 1KB, 0)
    $freeMB  = [math]::Round($os.FreePhysicalMemory     / 1KB, 0)
    $usedMB  = $totalMB - $freeMB
    $pct     = if ($totalMB) { [math]::Round($usedMB * 100 / $totalMB, 0) } else { 0 }
    Write-Host ("記憶體   : 已用 {0} MB / 共 {1} MB ({2}%)" -f $usedMB, $totalMB, $pct)

    Write-Host "`n吃記憶體前 5 名程序:"
    Get-Process | Sort-Object WorkingSet64 -Descending | Select-Object -First 5 `
        Name, @{ n = 'Mem(MB)'; e = { [math]::Round($_.WorkingSet64 / 1MB, 0) } } |
        Format-Table -AutoSize | Out-String | Write-Host

    # power plan
    $active = ((powercfg /getactivescheme) -join ' ').Trim()
    Write-Host ("電源方案 : {0}" -f $active)

    # disks (DriveType 3 = local fixed disk)
    Write-Host "`n磁碟空間:"
    Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" | ForEach-Object {
        $free = [math]::Round($_.FreeSpace / 1GB, 1)
        $size = [math]::Round($_.Size / 1GB, 1)
        $fp   = if ($size) { [math]::Round($free * 100 / $size, 0) } else { 0 }
        Write-Host ("  {0}  剩餘 {1} GB / 共 {2} GB  (剩 {3}%)" -f $_.DeviceID, $free, $size, $fp)
    }

    # temp usage
    $tmpUser = Get-FolderSizeMB $env:TEMP
    $tmpWin  = Get-FolderSizeMB (Join-Path $env:WINDIR 'Temp')
    Write-Host "`n暫存檔佔用:"
    Write-Host ("  使用者 TEMP     : {0} MB  ({1})" -f $tmpUser, $env:TEMP)
    Write-Host ("  Windows\Temp    : {0} MB" -f $tmpWin)

    # startup items
    Write-Host "`n開機啟動項:"
    Get-CimInstance Win32_StartupCommand |
        Select-Object Name, Location, Command |
        Format-Table -AutoSize | Out-String | Write-Host

    # visual effects
    $vfx = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects' -ErrorAction SilentlyContinue).VisualFXSetting
    $vfxText = switch ("$vfx") {
        '0' { '系統決定' } '1' { '最佳外觀' } '2' { '最佳效能' } '3' { '自訂' } default { '未設定/預設' }
    }
    Write-Host ("視覺效果 : VisualFXSetting = {0} ({1})" -f "$vfx", $vfxText)
    Write-Host ""
}

# --------------------------------------------------------------------------
# [2] power plan -> high performance
# --------------------------------------------------------------------------
function Invoke-PowerHighPerf {
    Write-Title "電源方案 → 高效能"
    $cur = ((powercfg /getactivescheme) -join ' ').Trim()
    Write-Host "目前: $cur"
    if ($cur -notmatch $script:GuidPat) {
        Write-Host "無法取得目前電源方案 GUID，為避免無法還原，已中止。" -ForegroundColor Red
        return
    }
    $curGuid = $Matches[0]   # extract just the GUID, not the whole line
    Write-Host "風險: 低。筆電會較耗電/發熱。可隨時還原。" -ForegroundColor Green
    if (-not (Confirm-Action "切換到『高效能』電源方案?")) { Write-Host "已取消。"; return }

    Ensure-Backup
    $bak = Join-Path $script:BackupDir 'power.guid'
    # keep an existing VALID backup; (re)write only when missing or corrupt
    $needWrite = $true
    if (Test-Path $bak) {
        $prev = (Get-Content $bak -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($prev -and ($prev -match $script:GuidPat)) { $needWrite = $false }
    }
    if ($needWrite) { Write-TextBackup -Path $bak -Content $curGuid }
    powercfg /setactive scheme_min   # scheme_min = built-in High performance alias
    if ($LASTEXITCODE -eq 0) {
        Write-Host "完成，已切換到高效能。" -ForegroundColor Green
    } else {
        Write-Host "powercfg 回傳非 0，切換可能失敗，請手動確認。" -ForegroundColor Red
    }
}

# --------------------------------------------------------------------------
# [3] clean temp files + recycle bin
# --------------------------------------------------------------------------
function Invoke-CleanTemp {
    Write-Title "清理暫存檔 + 回收筒"
    Write-Host "風險: 低，但『刪除無法還原』。只清暫存資料夾內容；使用中的檔案會自動略過。" -ForegroundColor Yellow

    # only operate on paths that really look like temp folders (never a drive root,
    # and never a junction/symlink target)
    $candidates = @($env:TEMP, (Join-Path $env:WINDIR 'Temp'))
    $targets = @()
    foreach ($t in $candidates) {
        if ([string]::IsNullOrWhiteSpace($t)) { continue }
        $full = $null
        try { $full = (Resolve-Path -LiteralPath $t -ErrorAction Stop).Path }
        catch { Write-Host ("  略過: 無法解析路徑 {0}" -f $t) -ForegroundColor DarkYellow; continue }
        if (($full -match '^[A-Za-z]:\\?$') -or ($full -notmatch '[\\/]Temp[\\/]?$')) {
            Write-Host ("  略過不像暫存目錄的路徑: {0}" -f $full) -ForegroundColor DarkYellow
            continue
        }
        if (Test-ReparsePath $full) {
            Write-Host ("  略過: {0} 本身是連結/重新解析點" -f $full) -ForegroundColor DarkYellow
            continue
        }
        $targets += $full
    }
    if ($targets.Count -eq 0) { Write-Host "沒有安全可清理的暫存目錄。"; return }

    $before = 0; foreach ($t in $targets) { $before += (Get-FolderSizeMB $t) }
    Write-Host ("將清理以下目錄的內容 (目前約 {0} MB):" -f $before)
    foreach ($t in $targets) { Write-Host ("    {0}" -f $t) }
    if (-not (Confirm-Action "開始清理這些暫存目錄? (無法還原)")) { Write-Host "已取消。"; return }

    $fail = [ref]0; $skipLink = [ref]0
    foreach ($t in $targets) { Remove-TreeNoReparse -Path $t -Fail $fail -SkipLink $skipLink }
    $after = 0; foreach ($t in $targets) { $after += (Get-FolderSizeMB $t) }
    $msg = "暫存清理完成，釋放約 {0} MB" -f [math]::Max(0, $before - $after)
    if ($fail.Value -gt 0)     { $msg += "，有 $($fail.Value) 個項目無法刪除(使用中/權限不足/無法列舉)已略過" }
    if ($skipLink.Value -gt 0) { $msg += "，另略過 $($skipLink.Value) 個連結/重新解析點" }
    Write-Host ($msg + "。") -ForegroundColor Green

    # recycle bin is a separate, explicitly-confirmed, irreversible action
    if (Confirm-Action "另外要清空『資源回收筒』嗎? (清空後無法還原)") {
        try { Clear-RecycleBin -Force -ErrorAction Stop; Write-Host "資源回收筒已清空。" -ForegroundColor Green }
        catch { Write-Host ("資源回收筒略過: {0}" -f $_.Exception.Message) -ForegroundColor DarkYellow }
    }
}

# --------------------------------------------------------------------------
# [4] startup item manager (HKCU/HKLM Run keys), per-value backup
# --------------------------------------------------------------------------
function Invoke-StartupManager {
    Write-Title "開機啟動項管理 (登錄檔 Run)"
    $items = New-Object System.Collections.ArrayList
    foreach ($hive in $script:RunKeys.Keys) {
        $psPath = $script:RunKeys[$hive]
        if (-not (Test-Path $psPath)) { continue }
        $regKey = Get-Item -LiteralPath $psPath
        $p = Get-ItemProperty $psPath
        foreach ($prop in $p.PSObject.Properties) {
            if ($prop.Name -match '^PS') { continue }
            $kind = 'Unknown'; $raw = $prop.Value
            try { $kind = $regKey.GetValueKind($prop.Name).ToString() } catch { }
            # store the RAW value so ExpandString keeps %VARS% instead of an expanded path
            try { $raw = Get-RawRegValue -RegKey $regKey -Name $prop.Name } catch { }
            [void]$items.Add([pscustomobject]@{
                Index = $items.Count + 1; Hive = $hive; PsPath = $psPath
                Name = $prop.Name; Value = $raw; Kind = $kind
            })
        }
    }
    if ($items.Count -eq 0) { Write-Host "沒找到登錄檔 Run 開機項目。"; return }

    Write-Host "風險: 中。停用後該程式開機不自動啟動 (仍可手動開)。會逐值備份，可還原。" -ForegroundColor Yellow
    if (-not (Test-Admin)) {
        Write-Host "注意: HKLM 項目需要系統管理員權限，一般身分只能停用 HKCU。" -ForegroundColor DarkYellow
    }
    $picks = @(Select-FromList -Items $items -Title "選擇要停用的開機啟動項 (可複選)" -Display Hive, Name, Value)
    if ($picks.Count -eq 0) { Write-Host "沒有選擇，已取消。"; return }

    # only handle value kinds we can restore losslessly; skip the rest so we never
    # disable something we cannot faithfully put back
    $skip  = @($picks | Where-Object { $script:SafeKinds -notcontains $_.Kind })
    $picks = @($picks | Where-Object { $script:SafeKinds -contains $_.Kind })
    foreach ($s in $skip) {
        Write-Host ("略過 {0} (型別 {1} 無法可靠還原，請手動處理)。" -f $s.Name, $s.Kind) -ForegroundColor DarkYellow
    }
    if ($picks.Count -eq 0) { Write-Host "沒有可安全處理的選擇。"; return }

    Write-Host "`n將停用:"
    foreach ($p in $picks) { Write-Host ("  {0} \ {1}" -f $p.Hive, $p.Name) }
    if (-not (Confirm-Action "確定停用上列開機項?")) { Write-Host "已取消。"; return }

    Ensure-Backup
    $bakFile  = Join-Path $script:BackupDir 'startup.csv'
    $existing = @()
    if (Test-Path $bakFile) { $existing = @(Import-Csv $bakFile) }
    foreach ($it in $picks) {
        if (-not ($existing | Where-Object { $_.Hive -eq $it.Hive -and $_.Name -eq $it.Name })) {
            $existing += [pscustomobject]@{ Hive = $it.Hive; Name = $it.Name; Value = $it.Value; Kind = $it.Kind }
        }
    }
    # project to fixed columns and write backup FIRST (atomically), before removing anything
    $proj = $existing | Select-Object Hive, Name, Value, Kind
    Write-CsvBackup -Rows $proj -Path $bakFile

    foreach ($it in $picks) {
        try {
            Remove-ItemProperty -Path $it.PsPath -Name $it.Name -ErrorAction Stop
            Write-Host ("已停用: {0}" -f $it.Name) -ForegroundColor Green
        } catch {
            Write-Host ("失敗 {0}: {1}" -f $it.Name, $_.Exception.Message) -ForegroundColor Red
        }
    }
    Write-Host "完成。還原請用選單 [9]。"
}

# --------------------------------------------------------------------------
# [5] flush DNS cache
# --------------------------------------------------------------------------
function Invoke-FlushDns {
    Write-Title "清除 DNS 快取 (無還原項目，快取會自動重建)"
    Write-Host "風險: 低。" -ForegroundColor Green
    if (-not (Confirm-Action "清除 DNS 快取?")) { Write-Host "已取消。"; return }
    try {
        Clear-DnsClientCache
        Write-Host "完成。" -ForegroundColor Green
    } catch {
        ipconfig /flushdns | Out-Null
        if ($LASTEXITCODE -eq 0) { Write-Host "完成 (ipconfig)。" -ForegroundColor Green }
        else { Write-Host "DNS 清除可能失敗 (ipconfig 回傳非 0)。" -ForegroundColor Red }
    }
}

# --------------------------------------------------------------------------
# [6] disable non-essential services (advanced)
# --------------------------------------------------------------------------
function Invoke-DisableServices {
    Write-Title "停用非必要服務 (進階)"
    if (-not (Test-Admin)) {
        Write-Host "此功能需要系統管理員權限，請用管理員身分重新執行。" -ForegroundColor Red
        return
    }
    $cands = @(
        @{ Name = 'SysMain';   Desc = 'SysMain/Superfetch：預載常用程式。SSD 上效益低，停用通常無感。' },
        @{ Name = 'WSearch';   Desc = 'Windows Search：檔案索引。停用後搜尋變慢但省資源。' },
        @{ Name = 'Fax';       Desc = '傳真服務。沒有傳真機幾乎用不到。' },
        @{ Name = 'DiagTrack'; Desc = '連線使用者體驗與遙測。停用可減少背景回報。' }
    )
    $avail = @()
    foreach ($c in $cands) {
        $svc = Get-Service -Name $c.Name -ErrorAction SilentlyContinue
        if ($svc) {
            $wmi = Get-CimInstance Win32_Service -Filter "Name='$($c.Name)'"
            $avail += [pscustomobject]@{
                Index = $avail.Count + 1; Name = $c.Name
                Status = $svc.Status; Start = $wmi.StartMode
                Delayed = [bool]$wmi.DelayedAutoStart; Desc = $c.Desc
            }
        }
    }
    if ($avail.Count -eq 0) { Write-Host "找不到可停用的候選服務。"; return }

    foreach ($a in $avail) {
        Write-Host ("  {0}  (目前 {1}/{2})  {3}" -f $a.Name, $a.Status, $a.Start, $a.Desc) -ForegroundColor Gray
    }
    Write-Host "風險: 中-高。停用系統服務可能影響相關功能。會先備份原始啟動類型與狀態，可還原。" -ForegroundColor Yellow
    $toChange = @(Select-FromList -Items $avail -Title "選擇要停用的服務 (可複選)" -Display Name, Desc)
    if ($toChange.Count -eq 0) { Write-Host "沒有選擇，已取消。"; return }

    Write-Host "`n將停用 (並停止) 下列服務:"
    foreach ($a in $toChange) {
        Write-Host ("  {0} ({1}/{2})" -f $a.Name, $a.Status, $a.Start)
        # warn about running dependents that -Force would also stop (not individually backed up)
        $deps = @((Get-Service -Name $a.Name).DependentServices | Where-Object { $_.Status -eq 'Running' })
        if ($deps.Count -gt 0) {
            Write-Host ("     ⚠ 會一併停止相依服務(不會個別還原): {0}" -f (($deps | ForEach-Object { $_.Name }) -join ', ')) -ForegroundColor DarkYellow
        }
    }
    if (-not (Confirm-Action "確定停用上列服務?")) { Write-Host "已取消。"; return }

    Ensure-Backup
    $bakFile  = Join-Path $script:BackupDir 'services.csv'
    $existing = @()
    if (Test-Path $bakFile) { $existing = @(Import-Csv $bakFile) }
    foreach ($a in $toChange) {
        if (-not ($existing | Where-Object { $_.Name -eq $a.Name })) {
            $existing += [pscustomobject]@{ Name = $a.Name; StartMode = $a.Start; Status = $a.Status; Delayed = $a.Delayed }
        }
    }
    # project to fixed columns so an older backup can't drop columns from new rows; write atomically BEFORE changes
    $proj = $existing | Select-Object Name, StartMode, Status, Delayed
    Write-CsvBackup -Rows $proj -Path $bakFile

    foreach ($a in $toChange) {
        try {
            Set-Service -Name $a.Name -StartupType Disabled -ErrorAction Stop
            try { Stop-Service -Name $a.Name -Force -ErrorAction Stop }
            catch { Write-Host ("  (停止 {0} 時: {1})" -f $a.Name, $_.Exception.Message) -ForegroundColor DarkYellow }
            Write-Host ("已停用: {0}" -f $a.Name) -ForegroundColor Green
        } catch {
            Write-Host ("失敗 {0}: {1}" -f $a.Name, $_.Exception.Message) -ForegroundColor Red
        }
    }
    Write-Host "完成。"
}

# --------------------------------------------------------------------------
# [7] visual effects -> best performance (advanced)
# --------------------------------------------------------------------------
function Invoke-VisualEffects {
    Write-Title "視覺效果 → 最佳效能 (進階)"
    $keyP = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects'
    $prop = Get-ItemProperty -Path $keyP -Name 'VisualFXSetting' -ErrorAction SilentlyContinue
    $existed = $null -ne $prop
    $cur = if ($existed) { "$($prop.VisualFXSetting)" } else { '(未設定)' }
    Write-Host ("目前 VisualFXSetting = {0}  (0=系統決定 1=最佳外觀 2=最佳效能 3=自訂)" -f $cur)
    Write-Host "風險: 中。關閉動畫/陰影等特效，畫面較陽春但較省資源。需登出或重啟檔案總管才完全生效。已備份，可還原。" -ForegroundColor Yellow
    Write-Host "說明: 僅切換 VisualFXSetting 設定檔；要套用每一項細部特效，建議再用系統內建『效能選項』對話框確認。" -ForegroundColor Gray
    if (-not (Confirm-Action "設為『最佳效能』?")) { Write-Host "已取消。"; return }

    Ensure-Backup
    $bak = Join-Path $script:BackupDir 'visualfx.json'
    # keep an existing VALID backup; (re)write only when missing or corrupt
    $needWrite = $true
    if (Test-Path $bak) {
        try { $prev = Get-Content $bak -Raw | ConvertFrom-Json } catch { $prev = $null }
        if ($prev -and ($prev.PSObject.Properties.Name -contains 'existed') -and ($prev.existed -is [bool])) { $needWrite = $false }
    }
    if ($needWrite) {
        $state = [pscustomobject]@{ existed = $existed; value = $(if ($existed) { [int]$prop.VisualFXSetting } else { $null }) }
        Write-TextBackup -Path $bak -Content ($state | ConvertTo-Json)
    }
    if (-not (Test-Path $keyP)) { New-Item -Path $keyP -Force | Out-Null }
    Set-ItemProperty -Path $keyP -Name 'VisualFXSetting' -Value 2 -Type DWord
    Write-Host "完成。建議登出再登入，或重新啟動『檔案總管』讓設定生效。" -ForegroundColor Green
}

# --------------------------------------------------------------------------
# [8] remove preinstalled apps / games (debloat, advanced)
# --------------------------------------------------------------------------
function Invoke-Debloat {
    Write-Title "移除預裝軟體/遊戲 (debloat，進階)"
    # curated list of commonly-unwanted preinstalled apps; system/security/runtime
    # packages are intentionally NOT listed. HasLocalData marks apps that may hold
    # un-synced local data worth exporting before removal.
    $catalog = @(
        @{ Id = 'Microsoft.MicrosoftSolitaireCollection'; Desc = '微軟接龍 (遊戲)' },
        @{ Id = 'king.com.CandyCrushSaga';                Desc = 'Candy Crush Saga (遊戲)' },
        @{ Id = 'king.com.CandyCrushSodaSaga';            Desc = 'Candy Crush Soda (遊戲)' },
        @{ Id = 'Microsoft.XboxApp';                      Desc = 'Xbox 主程式 (舊版)' },
        @{ Id = 'Microsoft.GamingApp';                    Desc = 'Xbox (新版 Gaming App)' },
        @{ Id = 'Microsoft.XboxGamingOverlay';            Desc = 'Xbox Game Bar 遊戲列 (移除後部分遊戲錄影/覆蓋會失效)' },
        @{ Id = 'Microsoft.BingNews';                     Desc = 'Microsoft 新聞' },
        @{ Id = 'Microsoft.BingWeather';                  Desc = '天氣' },
        @{ Id = 'Microsoft.GetHelp';                      Desc = '取得協助' },
        @{ Id = 'Microsoft.Getstarted';                   Desc = '使用秘訣 (Tips)' },
        @{ Id = 'Microsoft.People';                       Desc = '連絡人 (People)' },
        @{ Id = 'Microsoft.SkypeApp';                     Desc = 'Skype' },
        @{ Id = 'Microsoft.MicrosoftOfficeHub';           Desc = 'Office 捷徑 (非 Office 本體)' },
        @{ Id = 'Microsoft.Todos';                        Desc = 'Microsoft To Do (清單多同步於帳戶)'; HasLocalData = $true },
        @{ Id = 'Microsoft.PowerAutomateDesktop';         Desc = 'Power Automate 桌面版 (本機流程可能遺失)'; HasLocalData = $true },
        @{ Id = 'Clipchamp.Clipchamp';                    Desc = 'Clipchamp 影片編輯' },
        @{ Id = 'Microsoft.ZuneMusic';                    Desc = '媒體播放器 / Groove 音樂' },
        @{ Id = 'Microsoft.ZuneVideo';                    Desc = '電影與電視' },
        @{ Id = 'MicrosoftTeams';                         Desc = 'Teams (個人版/聊天)' },
        @{ Id = 'Microsoft.MicrosoftStickyNotes';         Desc = '便利貼 (未同步的便條可能遺失)'; HasLocalData = $true }
    )
    $installed = Get-AppxPackage | Select-Object -ExpandProperty Name
    $avail = @()
    foreach ($c in $catalog) {
        if ($installed -contains $c.Id) {
            $avail += [pscustomobject]@{
                Index = ($avail.Count + 1); Id = $c.Id; Desc = $c.Desc
                HasLocalData = [bool]$c.HasLocalData
            }
        }
    }
    if ($avail.Count -eq 0) { Write-Host "找不到清單內可移除的預裝軟體 (可能已移除)。"; return }

    foreach ($a in $avail) {
        $tag = if ($a.HasLocalData) { ' [可能有本機資料]' } else { '' }
        Write-Host ("  {0}{1}  ({2})" -f $a.Desc, $tag, $a.Id) -ForegroundColor Gray
    }
    Write-Host "風險: 中。移除的是『目前使用者』的這些 App，無法自動還原。" -ForegroundColor Yellow
    Write-Host "重裝需從 Microsoft Store 或 winget。標示『本機資料』者請先自行備份。已記錄移除清單供參考。" -ForegroundColor Yellow
    $picks = @(Select-FromList -Items $avail -Title "選擇要移除的軟體 (可複選)" -Display Desc, Id)
    if ($picks.Count -eq 0) { Write-Host "沒有選擇，已取消。"; return }

    Write-Host "`n即將移除 (無法自動還原):" -ForegroundColor Yellow
    foreach ($p in $picks) {
        $tag = if ($p.HasLocalData) { ' [可能有本機資料]' } else { '' }
        Write-Host ("  - {0}{1}  ({2})" -f $p.Desc, $tag, $p.Id)
    }
    if (-not (Confirm-Action "確定移除上列 App?")) { Write-Host "已取消。"; return }

    Ensure-Backup
    $log = Join-Path $script:BackupDir 'removed-apps.txt'
    foreach ($p in $picks) {
        $removed = $false
        try {
            Get-AppxPackage -Name $p.Id | Remove-AppxPackage -ErrorAction Stop
            $removed = $true
        } catch {
            Write-Host ("移除失敗 {0}: {1}" -f $p.Desc, $_.Exception.Message) -ForegroundColor Red
        }
        if ($removed) {
            Write-Host ("已移除: {0}" -f $p.Desc) -ForegroundColor Green
            try { Add-Content -Path $log -Value ("{0}  {1}  ({2})" -f (Get-Date -Format 'yyyy-MM-dd HH:mm'), $p.Id, $p.Desc) }
            catch { Write-Host ("  (寫入移除紀錄失敗: {0})" -f $_.Exception.Message) -ForegroundColor DarkYellow }
        }
    }
    Write-Host ("完成。移除清單記錄於 {0}" -f $log)
    Write-Host "要重裝可開 Microsoft Store 搜尋，或用 winget install 安裝。" -ForegroundColor Cyan
}

# --------------------------------------------------------------------------
# [9] restore previous changes (each section isolated)
# --------------------------------------------------------------------------
function Invoke-Restore {
    Write-Title "還原先前的變更"
    if (-not (Test-Path $script:BackupDir)) {
        Write-Host "沒有找到備份 (backup 資料夾不存在)，表示尚未做過任何變更。"
        return
    }
    # warn about legacy-format backups this version no longer reads
    if (Test-Path (Join-Path $script:BackupDir 'visualfx.txt')) {
        Write-Host "偵測到舊版 visualfx.txt，本版不會自動處理，請手動還原。" -ForegroundColor DarkYellow
    }
    if (@(Get-ChildItem $script:BackupDir -Filter 'startup_*.reg' -ErrorAction SilentlyContinue).Count -gt 0) {
        Write-Host "偵測到舊版 startup_*.reg 備份，本版不會自動匯入，可手動 reg import。" -ForegroundColor DarkYellow
    }
    Write-Host "注意: 還原使用本資料夾的備份，且以『建立備份的同一 Windows 帳戶』為準。" -ForegroundColor DarkYellow
    if (-not (Confirm-Action "要把備份過的設定還原回原狀?")) { Write-Host "已取消。"; return }

    # --- power plan ---
    $pg = Join-Path $script:BackupDir 'power.guid'
    if (Test-Path $pg) {
        try {
            $raw = (Get-Content $pg -ErrorAction SilentlyContinue | Select-Object -First 1)
            if ($raw -and ($raw -match $script:GuidPat)) {
                $g = $Matches[0]
                powercfg /setactive $g
                if ($LASTEXITCODE -eq 0) { Write-Host ("已還原電源方案 ({0})。" -f $g) -ForegroundColor Green }
                else { Write-Host "電源方案還原回傳非 0。" -ForegroundColor Red }
            } else { Write-Host "電源備份內容無效，略過。" -ForegroundColor DarkYellow }
        } catch { Write-Host ("還原電源失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red }
    }

    # --- visual effects ---
    $vf = Join-Path $script:BackupDir 'visualfx.json'
    if (Test-Path $vf) {
        try {
            $o  = Get-Content $vf -Raw | ConvertFrom-Json
            $kp = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects'
            if (($null -eq $o) -or (-not ($o.PSObject.Properties.Name -contains 'existed')) -or ($o.existed -isnot [bool])) {
                Write-Host "視覺效果備份內容無效，略過。" -ForegroundColor DarkYellow
            } elseif (-not $o.existed) {
                if (Test-Path $kp) {
                    Remove-ItemProperty -Path $kp -Name 'VisualFXSetting' -ErrorAction SilentlyContinue
                    $chk = Get-ItemProperty -Path $kp -Name 'VisualFXSetting' -ErrorAction SilentlyContinue
                    if ($null -eq $chk) { Write-Host "已還原視覺效果 (回到原本未設定狀態)。" -ForegroundColor Green }
                    else { Write-Host "視覺效果還原未完成 (值仍存在)。" -ForegroundColor Red }
                } else { Write-Host "已還原視覺效果 (原本就未設定)。" -ForegroundColor Green }
            } elseif ($null -ne $o.value) {
                if (-not (Test-Path $kp)) { New-Item -Path $kp -Force | Out-Null }
                Set-ItemProperty -Path $kp -Name 'VisualFXSetting' -Value ([int]$o.value) -Type DWord
                Write-Host ("已還原視覺效果 (=$($o.value))。") -ForegroundColor Green
            } else { Write-Host "視覺效果備份值缺失，略過。" -ForegroundColor DarkYellow }
        } catch { Write-Host ("還原視覺效果失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red }
    }

    # --- services ---
    $sc = Join-Path $script:BackupDir 'services.csv'
    if (Test-Path $sc) {
        if (-not (Test-Admin)) {
            Write-Host "還原服務需要系統管理員權限，請用管理員身分重新執行。" -ForegroundColor Red
        } else {
            try {
                $rows = Import-Csv $sc
                foreach ($r in $rows) {
                    $mode = switch ($r.StartMode) {
                        'Auto'     { 'Automatic' }
                        'Manual'   { 'Manual' }
                        'Disabled' { 'Disabled' }
                        default    { $null }
                    }
                    if (-not $mode) {
                        Write-Host ("跳過服務 {0}: 不支援自動還原的啟動類型 '{1}'，請手動處理。" -f $r.Name, $r.StartMode) -ForegroundColor DarkYellow
                        continue
                    }
                    try {
                        Set-Service -Name $r.Name -StartupType $mode -ErrorAction Stop
                        # restore delayed-auto-start flag explicitly for Automatic services
                        if (($mode -eq 'Automatic') -and ($r.PSObject.Properties.Name -contains 'Delayed') -and ($r.Delayed -eq 'True' -or $r.Delayed -eq 'False')) {
                            $startArg = if ($r.Delayed -eq 'True') { 'delayed-auto' } else { 'auto' }
                            & sc.exe config $r.Name start= $startArg | Out-Null
                            if ($LASTEXITCODE -ne 0) { Write-Host ("  ({0} 延遲啟動旗標設定回傳非 0)" -f $r.Name) -ForegroundColor DarkYellow }
                        }
                        if (($r.PSObject.Properties.Name -contains 'Status') -and ($r.Status -eq 'Running')) {
                            try { Start-Service -Name $r.Name -ErrorAction Stop } catch {
                                Write-Host ("  ({0} 無法重新啟動: {1})" -f $r.Name, $_.Exception.Message) -ForegroundColor DarkYellow
                            }
                        }
                        Write-Host ("已還原服務 {0} → {1}" -f $r.Name, $mode) -ForegroundColor Green
                    } catch {
                        Write-Host ("還原服務失敗 {0}: {1}" -f $r.Name, $_.Exception.Message) -ForegroundColor Red
                    }
                }
            } catch { Write-Host ("讀取服務備份失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red }
        }
    }

    # --- startup items (per-value; path rebuilt from trusted map) ---
    $sf = Join-Path $script:BackupDir 'startup.csv'
    if (Test-Path $sf) {
        try {
            $rows = Import-Csv $sf
            foreach ($r in $rows) {
                $path = $script:RunKeys[$r.Hive]
                if (-not $path) { Write-Host ("跳過開機項 {0}: 未知的 Hive '{1}'。" -f $r.Name, $r.Hive) -ForegroundColor DarkYellow; continue }
                if (-not (($r.PSObject.Properties.Name -contains 'Kind') -and ($script:SafeKinds -contains $r.Kind))) {
                    Write-Host ("跳過開機項 {0}: 型別 '{1}' 無法可靠還原。" -f $r.Name, $r.Kind) -ForegroundColor DarkYellow
                    continue
                }
                try {
                    if (-not (Test-Path $path)) { New-Item -Path $path -Force | Out-Null }
                    Set-ItemProperty -Path $path -Name $r.Name -Value $r.Value -Type $r.Kind
                    Write-Host ("已還原開機項 {0} \ {1}" -f $r.Hive, $r.Name) -ForegroundColor Green
                } catch {
                    Write-Host ("還原開機項失敗 {0}: {1}" -f $r.Name, $_.Exception.Message) -ForegroundColor Red
                }
            }
        } catch { Write-Host ("讀取開機項備份失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red }
    }

    # --- removed apps: cannot auto-restore ---
    if (Test-Path (Join-Path $script:BackupDir 'removed-apps.txt')) {
        Write-Host "注意: 曾移除的預裝軟體無法自動還原，需從 Microsoft Store 或 winget 重裝 (清單見 removed-apps.txt)。" -ForegroundColor DarkYellow
    }

    if (Test-Path (Join-Path $script:BackupDir 'orphans-removed.txt')) {
        Write-Host "注意: orphans-removed.txt 只是過去刪除的『紀錄』。若當時成功送入回收筒且未清空，可到回收筒還原；本功能無法自動還原。" -ForegroundColor DarkYellow
    }

    Write-Host "還原完成。部分項目需登出或重開機才完全生效。"
}

# --------------------------------------------------------------------------
# [10] scan for leftover folders of uninstalled software (report; delete -> Recycle Bin)
# --------------------------------------------------------------------------
function Invoke-OrphanScan {
    Write-Title "掃描已移除軟體的殘留資料夾 (疑似，需人工判斷)"
    Write-Host "原理: 比對『已安裝程式/發行者清單』與常見安裝位置的最上層資料夾，列出對不上的『疑似殘留』。" -ForegroundColor Gray
    Write-Host "⚠ 這是猜測，一定會有誤判。預設只報告；要刪只能逐個選號(無『全部』)，丟回收筒(非100%保證:過大或停用回收筒會永久刪)。驅動/系統/共用路徑只報告不給刪。" -ForegroundColor Yellow

    # roots to scan. Machine-wide roots (Program Files / ProgramData) hold drivers and
    # shared components, so their candidates are report-only; only per-user roots can be deleted.
    $rootDefs = @(
        @{ Raw = $env:ProgramFiles;                        Machine = $true },
        @{ Raw = ${env:ProgramFiles(x86)};                 Machine = $true },
        @{ Raw = $env:ProgramData;                         Machine = $true },
        @{ Raw = $env:LOCALAPPDATA;                        Machine = $false },
        @{ Raw = $env:APPDATA;                             Machine = $false },
        @{ Raw = (Join-Path $env:LOCALAPPDATA 'Programs'); Machine = $false }
    )
    $roots = @()
    $seenRoots = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($rd in $rootDefs) {
        if (-not $rd.Raw) { continue }
        $full = $null
        try { $full = (Resolve-Path -LiteralPath $rd.Raw -ErrorAction Stop).Path } catch { continue }
        if ($seenRoots.Add($full.TrimEnd('\'))) { $roots += [pscustomobject]@{ Path = $full; Machine = $rd.Machine } }
    }

    Write-Host "`n建立已安裝清單中..."
    $sigs = Get-InstalledSignatures
    $inventoryOk = ($sigs.Count -ge 20)   # too few -> inventory likely incomplete; do not offer deletion
    $skip = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($w in $script:OrphanSkipNames) { [void]$skip.Add((ConvertTo-NameKey $w)) }

    Write-Host "掃描資料夾並計算大小中 (只看最上層，稍候)..."
    $cands = @()
    foreach ($r in $roots) {
        Get-ChildItem -LiteralPath $r.Path -Directory -Force -ErrorAction SilentlyContinue | ForEach-Object {
            if ($_.Attributes -band [IO.FileAttributes]::ReparsePoint) { return }   # skip junctions
            $norm = ConvertTo-NameKey $_.Name
            if ($skip.Contains($norm)) { return }
            if (Test-KnownFolder -FolderName $_.Name -SigSet $sigs) { return }
            $cands += [pscustomobject]@{
                Index = 0; Name = $_.Name; Path = $_.FullName
                Protected = ($r.Machine -or (Test-ProtectedName $_.Name))   # machine-wide roots -> report-only
                SizeMB = (Get-FolderSizeMB $_.FullName)
                LastWrite = $_.LastWriteTime.ToString('yyyy-MM-dd')
            }
        }
    }
    if ($cands.Count -eq 0) { Write-Host "`n沒有找到明顯的疑似殘留資料夾。" -ForegroundColor Green; return }

    $cands = @($cands | Sort-Object SizeMB -Descending)
    for ($i = 0; $i -lt $cands.Count; $i++) { $cands[$i].Index = $i + 1 }
    Write-Host ("`n找到 {0} 個疑似殘留 (依大小排序):" -f $cands.Count) -ForegroundColor Yellow
    $cands | Select-Object Index,
        @{ n = '大小(MB)'; e = { $_.SizeMB } },
        @{ n = '最後修改'; e = { $_.LastWrite } },
        @{ n = '可刪'; e = { if ($_.Protected) { '只報告' } else { '可選刪' } } },
        Path | Format-Table -AutoSize | Out-String | Write-Host
    Write-Host "⚠ 再次提醒: 清單一定含誤判。標『只報告』(驅動/系統/共用)不開放刪除；不確定的『不要刪』。" -ForegroundColor Yellow

    if (-not [Environment]::UserInteractive) {
        Write-Host "非互動工作階段，為安全起見只報告、不刪除。" -ForegroundColor DarkYellow; return
    }
    if (-not $inventoryOk) {
        Write-Host "已安裝清單偏少、可能不完整，為避免誤刪只報告、不開放刪除。" -ForegroundColor DarkYellow; return
    }
    Write-Host "接著勾選/輸入要刪的項目；不刪就直接取消視窗或按 Enter。標『只報告』(驅動/系統/共用)的即使選了也不會刪。" -ForegroundColor Gray
    $picks = @(Select-FromList -Items $cands -Title "勾選要丟回收筒的資料夾 (可複選)" -Display SizeMB, LastWrite, Path)
    if (@($picks).Count -eq 0) { Write-Host "只報告，未刪除任何東西。" -ForegroundColor Green; return }
    $refused = @($picks | Where-Object { $_.Protected })
    foreach ($r in $refused) { Write-Host ("拒絕刪除(只報告項目): {0}" -f $r.Path) -ForegroundColor DarkYellow }
    $picks = @($picks | Where-Object { -not $_.Protected })
    if (@($picks).Count -eq 0) { Write-Host "沒有可刪除的有效選擇。"; return }

    Write-Host "`n即將丟到『資源回收筒』(通常可救回，但過大或停用回收筒時可能永久刪):"
    foreach ($p in $picks) { Write-Host ("  - {0}  ({1} MB)" -f $p.Path, $p.SizeMB) }
    if (-not (Confirm-Action "確定把上列資料夾丟到資源回收筒?")) { Write-Host "已取消，未刪除。"; return }

    Ensure-Backup
    $log = Join-Path $script:BackupDir 'orphans-removed.txt'
    $ok = 0; $bad = 0; $skipped = 0; $logfail = 0
    foreach ($p in $picks) {
        # re-validate just before deleting (guard against time-of-check/time-of-use changes)
        if (-not (Test-Path -LiteralPath $p.Path -PathType Container)) {
            Write-Host ("略過(已不存在或非資料夾): {0}" -f $p.Path) -ForegroundColor DarkYellow; $skipped++; continue
        }
        if (Test-ReparsePath $p.Path) {
            Write-Host ("略過(已變成連結/重新解析點): {0}" -f $p.Path) -ForegroundColor DarkYellow; $skipped++; continue
        }
        $moved = $false
        try { Move-DirToRecycleBin -Path $p.Path; $moved = $true }
        catch { Write-Host ("失敗 {0}: {1}" -f $p.Path, $_.Exception.Message) -ForegroundColor Red; $bad++ }
        if ($moved) {
            Write-Host ("已刪除(通常在回收筒；若回收筒停用/過大則為永久刪除): {0}" -f $p.Path) -ForegroundColor Green
            $ok++
            try { Add-Content -Path $log -Value ("{0}  {1}  ({2} MB)" -f (Get-Date -Format 'yyyy-MM-dd HH:mm'), $p.Path, $p.SizeMB) }
            catch { Write-Host ("  (寫入紀錄失敗: {0})" -f $_.Exception.Message) -ForegroundColor DarkYellow; $logfail++ }
        }
    }
    Write-Host ("完成。刪除 {0}、失敗 {1}、略過 {2}、紀錄失敗 {3}。回收筒可檢視/還原 (紀錄見 {4})。" -f $ok, $bad, $skipped, $logfail, $log) -ForegroundColor Cyan
}

# --------------------------------------------------------------------------
# [11] install / update common software via Ninite
# --------------------------------------------------------------------------
function Invoke-SoftwareInstall {
    Write-Title "相關軟體安裝 (透過 Ninite)"
    Write-Host "說明: 用 Ninite 一次安裝/更新多個常用軟體 (自動抓最新版、自動拒絕工具列)。" -ForegroundColor Gray
    Write-Host "⚠ 會從 ninite.com 下載並執行一支安裝程式 .exe；需連網，可能跳出 UAC。" -ForegroundColor Yellow

    # Ninite URL slugs (lowercase names joined by '-' -> https://ninite.com/<combo>/ninite.exe)
    $catalog = @(
        @{ Slug = 'chrome';          Name = 'Google Chrome' },
        @{ Slug = 'firefox';         Name = 'Mozilla Firefox' },
        @{ Slug = 'brave';           Name = 'Brave' },
        @{ Slug = 'vlc';             Name = 'VLC' },
        @{ Slug = '7zip';            Name = '7-Zip' },
        @{ Slug = 'spotify';         Name = 'Spotify' },
        @{ Slug = 'discord';         Name = 'Discord' },
        @{ Slug = 'zoom';            Name = 'Zoom' },
        @{ Slug = 'notepadplusplus'; Name = 'Notepad++' },
        @{ Slug = 'vscode';          Name = 'VS Code' },
        @{ Slug = 'git';             Name = 'Git' },
        @{ Slug = 'python';          Name = 'Python' },
        @{ Slug = 'nodejs';          Name = 'Node.js (LTS)' },
        @{ Slug = 'filezilla';       Name = 'FileZilla' },
        @{ Slug = 'putty';           Name = 'PuTTY' },
        @{ Slug = 'winscp';          Name = 'WinSCP' },
        @{ Slug = 'gimp';            Name = 'GIMP' },
        @{ Slug = 'inkscape';        Name = 'Inkscape' },
        @{ Slug = 'audacity';        Name = 'Audacity' },
        @{ Slug = 'handbrake';       Name = 'HandBrake' },
        @{ Slug = 'sharex';          Name = 'ShareX' },
        @{ Slug = 'greenshot';       Name = 'Greenshot' },
        @{ Slug = 'libreoffice';     Name = 'LibreOffice' },
        @{ Slug = 'foxit';           Name = 'Foxit Reader' },
        @{ Slug = 'sumatrapdf';      Name = 'SumatraPDF' },
        @{ Slug = 'thunderbird';     Name = 'Thunderbird' },
        @{ Slug = 'keepass2';        Name = 'KeePass 2' },
        @{ Slug = 'everything';      Name = 'Everything (檔案搜尋)' },
        @{ Slug = 'teamviewer15';    Name = 'TeamViewer 15' },
        @{ Slug = 'malwarebytes';    Name = 'Malwarebytes' },
        @{ Slug = 'dropbox';         Name = 'Dropbox' },
        @{ Slug = 'googledrivefordesktop'; Name = 'Google Drive' },
        @{ Slug = 'steam';           Name = 'Steam' }
    )
    Ensure-Backup
    $cfg = Join-Path $script:BackupDir 'ninite-apps.txt'
    $saved = @()
    if (Test-Path $cfg) { $saved = @(Get-Content $cfg -ErrorAction SilentlyContinue | Where-Object { $_ -and $_.Trim() }) }

    Write-Host ""
    Write-Host "  [1] 選擇軟體並安裝"
    if ($saved.Count -gt 0) {
        Write-Host ("  [2] 更新上次選的軟體 → 重新抓最新版  ({0})" -f ($saved -join ', '))
    } else {
        Write-Host "  [2] 更新上次選的軟體 (尚無紀錄)"
    }
    Write-Host "  [3] 貼自訂 Ninite 網址"
    Write-Host "  [0] 返回"
    $mode = Read-Host "請選擇"

    $slugs = @()
    switch ($mode) {
        '1' {
            $catObjs = $catalog | ForEach-Object { [pscustomobject]@{ '軟體' = $_.Name; 'Slug' = $_.Slug } }
            $picked  = @(Select-FromList -Items $catObjs -Title "選擇要安裝/更新的軟體 (可複選)" -Display '軟體', 'Slug')
            $slugs   = @($picked | ForEach-Object { $_.Slug })
        }
        '2' {
            if ($saved.Count -eq 0) { Write-Host "尚無上次紀錄。"; return }
            $slugs = $saved
        }
        '3' {
            $url = Read-Host "貼上 Ninite 網址 (例如 https://ninite.com/chrome-vlc/ninite.exe)"
            if ($url -match '^https://ninite\.com/([A-Za-z0-9.\-]+)/(ninite\.exe)?$') {
                $slugs = $Matches[1] -split '-' | Where-Object { $_ }
            } else {
                Write-Host "網址格式不正確，應像 https://ninite.com/chrome-vlc/ninite.exe" -ForegroundColor Red; return
            }
        }
        default { return }
    }
    $slugs = @($slugs | Where-Object { $_ -match '^[A-Za-z0-9]+$' } | Select-Object -Unique)
    if (@($slugs).Count -eq 0) { Write-Host "沒有選擇任何軟體。"; return }

    $combo = ($slugs -join '-')
    $niniteUrl = "https://ninite.com/$combo/ninite.exe"
    Write-Host "`n將從以下網址下載 Ninite 安裝檔:"
    Write-Host ("  $niniteUrl") -ForegroundColor Cyan
    Write-Host ("軟體: {0}" -f ($slugs -join ', '))
    if (-not (Confirm-Action "下載並執行? (會把上列軟體裝/更新到最新版)")) { Write-Host "已取消。"; return }

    $dest = Join-Path $env:TEMP ("ninite-{0}.exe" -f ([guid]::NewGuid().ToString('N')))
    $prevTls  = [Net.ServicePointManager]::SecurityProtocol
    $prevProg = $ProgressPreference
    try {
        Write-Host "下載中..."
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = 'SilentlyContinue'
        try { Invoke-WebRequest -Uri $niniteUrl -OutFile $dest -UseBasicParsing -ErrorAction Stop }
        catch { Write-Host ("下載失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red; return }

        if (-not (Test-Path -LiteralPath $dest) -or ((Get-Item -LiteralPath $dest).Length -lt 10000)) {
            Write-Host "下載的檔案異常(太小)，可能是軟體代碼錯誤，已中止。" -ForegroundColor Red; return
        }
        # verify the installer's Authenticode signature BEFORE running it
        $sig = Get-AuthenticodeSignature -LiteralPath $dest
        if ($sig.Status -ne 'Valid') {
            Write-Host ("下載檔數位簽章無效 ({0})，為安全起見中止、不執行。" -f $sig.Status) -ForegroundColor Red; return
        }
        $subject = if ($sig.SignerCertificate) { $sig.SignerCertificate.Subject } else { '(未知)' }
        Write-Host ("數位簽章有效。簽署者: {0}" -f $subject) -ForegroundColor Gray
        if ($subject -notmatch '(?i)ninite|secure by design') {
            Write-Host "⚠ 簽署者看起來不像 Ninite(通常含 'Ninite' 或 'Secure By Design')，請特別確認後再繼續。" -ForegroundColor Red
        }
        if (-not (Confirm-Action "確認上面簽署者看起來是 Ninite 後才執行?")) { Write-Host "已取消，未執行。"; return }

        Write-Host "執行 Ninite 安裝檔 (依畫面/UAC 進行，安裝會在背景自動完成)..." -ForegroundColor Cyan
        try {
            $proc = Start-Process -FilePath $dest -PassThru -Wait -ErrorAction Stop
            $col = if ($proc.ExitCode -eq 0) { 'Green' } else { 'Yellow' }
            Write-Host ("Ninite 已結束 (exit {0})。" -f $proc.ExitCode) -ForegroundColor $col
            if ($proc.ExitCode -eq 0) {
                # remember this selection only after a successful run, so [2] can re-run it as an update
                Write-TextBackup -Path $cfg -Content ($slugs -join "`r`n")
                Write-Host "已記住這次清單，下次進本功能選 [2] 即可一鍵更新。" -ForegroundColor Cyan
            } else {
                Write-Host "安裝未回傳成功，未更新記住的清單。" -ForegroundColor DarkYellow
            }
        } catch {
            Write-Host ("執行失敗: {0}" -f $_.Exception.Message) -ForegroundColor Red
        }
    } finally {
        [Net.ServicePointManager]::SecurityProtocol = $prevTls
        $ProgressPreference = $prevProg
        Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
    }
}

# --------------------------------------------------------------------------
# menu
# --------------------------------------------------------------------------
function Show-Menu {
    Write-Title "Windows 效能調整工作流"
    if (Test-Admin) {
        Write-Host "權限: 系統管理員  (進階項目可用)" -ForegroundColor Green
    } else {
        Write-Host "權限: 一般使用者  (部分進階項目需系統管理員)" -ForegroundColor Yellow
    }
    Write-Host "備份位置: $script:BackupDir"
    Write-Host ""
    Write-Host "  [1] 系統診斷報告 (唯讀)"
    Write-Host "  [2] 效能調整  ▶  (電源/暫存/啟動項/DNS/服務/視覺效果)"
    Write-Host "  [3] 軟體管理  ▶  (安裝更新/移除預裝/殘留清理)"
    Write-Host "  [4] 還原先前變更"
    Write-Host "  [0] 離開"
    Write-Host ""
}

function Invoke-SubMenu {
    # generic two-level submenu runner; each item is @{ Key; Label; Action = <scriptblock> }
    param([string]$Title, [array]$Items)
    do {
        Write-Title $Title
        foreach ($it in $Items) { Write-Host ("  [{0}] {1}" -f $it.Key, $it.Label) }
        Write-Host "  [0] 返回上層"
        Write-Host ""
        $c = Read-Host "請選擇"
        if ($c -eq '0') { return }
        $match = $Items | Where-Object { $_.Key -eq $c } | Select-Object -First 1
        if ($match) {
            try { & $match.Action } catch { Write-Host ("發生錯誤: {0}" -f $_.Exception.Message) -ForegroundColor Red }
            Write-Host ""; Read-Host "按 Enter 繼續" | Out-Null
        } else {
            Write-Host "無效的選項。" -ForegroundColor Red
        }
    } while ($true)
}

function Invoke-PerfMenu {
    Invoke-SubMenu -Title "效能調整" -Items @(
        @{ Key = '1'; Label = '電源方案 → 高效能';         Action = { Invoke-PowerHighPerf } },
        @{ Key = '2'; Label = '清理暫存檔 + 回收筒';        Action = { Invoke-CleanTemp } },
        @{ Key = '3'; Label = '開機啟動項管理';             Action = { Invoke-StartupManager } },
        @{ Key = '4'; Label = '清除 DNS 快取';              Action = { Invoke-FlushDns } },
        @{ Key = '5'; Label = '停用非必要服務 (進階)';      Action = { Invoke-DisableServices } },
        @{ Key = '6'; Label = '視覺效果 → 最佳效能 (進階)'; Action = { Invoke-VisualEffects } }
    )
}

function Invoke-SoftwareMenu {
    Invoke-SubMenu -Title "軟體管理" -Items @(
        @{ Key = '1'; Label = '相關軟體安裝/更新 (Ninite)';        Action = { Invoke-SoftwareInstall } },
        @{ Key = '2'; Label = '移除預裝軟體/遊戲 (debloat，進階)'; Action = { Invoke-Debloat } },
        @{ Key = '3'; Label = '掃描已移除軟體的殘留資料夾 (進階)'; Action = { Invoke-OrphanScan } }
    )
}

# --------------------------------------------------------------------------
# entry point
# --------------------------------------------------------------------------
if ($ReportOnly) { Show-Diagnosis; return }

do {
    Show-Menu
    $choice = Read-Host "請選擇"
    try {
        switch ($choice) {
            '1' { Show-Diagnosis; Write-Host ""; Read-Host "按 Enter 回到主選單" | Out-Null }
            '2' { Invoke-PerfMenu }
            '3' { Invoke-SoftwareMenu }
            '4' { Invoke-Restore; Write-Host ""; Read-Host "按 Enter 回到主選單" | Out-Null }
            '0' { Write-Host "再見。" }
            default { Write-Host "無效的選項，請重新輸入。" -ForegroundColor Red }
        }
    } catch {
        Write-Host ("發生錯誤: {0}" -f $_.Exception.Message) -ForegroundColor Red
    }
} while ($choice -ne '0')
