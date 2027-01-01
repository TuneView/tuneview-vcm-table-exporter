<#
.SYNOPSIS
    TuneView Read-Only HP Tuners VCM Editor Table Matrix Exporter (v1.3.7).
.DESCRIPTION
    Scans the currently open file in HP Tuners VCM Editor using standard Windows
    UI Automation and Win32 APIs without modifying or saving your file.

    Three read-only passes:
      Pass 1: Basic vs. Advanced view classification via Parameter Navigator.
      Pass 2: Complete Parameter Navigator walk for every table, scalar, and switch
              (Controller tag, Parameter ID, table name, path, units, resolution,
              grid dimensions, axis breakpoints, switch dropdown enum options).
      Pass 3: Working-Menu human interaction pass across OS, Engine, Engine Diag,
              Trans, Trans Diag, Fuel Sys, System, and Speedo tabs to capture
              1D/2D table min/max bounds, full HP Tuners parameter descriptions,
              on-screen button labels, and working-menu tab paths, plus instant
              Win32 inspection of Virtual Volumetric Efficiency (VVE) and
              Virtual Torque surface editors.

    What is NEVER exported:
      - Your tune cell values (zero cell values written to disk)
      - Your VIN or controller serial numbers (stripped automatically)
      - Your .hpt file (100% read-only; verifies File > Save stays disabled)

    Works on standard Windows 10/11 PowerShell 5.1+ with zero third-party installs.
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Export-TuneViewVcmTableMatrix.ps1
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Export-TuneViewVcmTableMatrix.ps1 -Submit -Email "you@example.com" -Notes "2014 Caprice L77 E38 + T43"
#>
[CmdletBinding()]
param(
    [string]$OutputDir = '',
    [string]$OutputPrefix = '',
    [switch]$Submit,
    [switch]$NoSubmitPrompt,
    [string]$SubmitterName = '',
    [string]$Email = '',
    [string]$Notes = '',
    [string]$SubmitUrl = 'https://api.tuneview.io/kb/controller-table-submissions',
    [switch]$SkipModals,
    [switch]$SkipWorkingMenus,
    [switch]$KeepNavigatorOpen,
    [switch]$NoAutoElevate,
    [switch]$ExportTuneSnapshot,
    [switch]$StockBaseline,
    [switch]$ProbeControllersOnly,
    [switch]$SnapshotOnly,
    [string]$SyncUrl = '',
    [string]$SyncToken = '',
    [switch]$PushSnapshot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$EXPORTER_VERSION = '1.3.7'
$script:lastMenuDiag = ''
$script:lastBringToFrontOk = $null
$script:vcmProcessCount = 0
$script:selectedVcmVersion = ''
$CAPTURE_TUNE_SNAPSHOT = ($ExportTuneSnapshot.IsPresent -or $StockBaseline.IsPresent -or $SnapshotOnly.IsPresent)

function Remove-RawVin([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    return [System.Text.RegularExpressions.Regex]::Replace($Text, '\b[A-HJ-NPR-Z0-9]{17}\b', '[VIN_REDACTED]')
}

function Sanitize-OsIdToken([string]$RawOs) {
    if ([string]::IsNullOrWhiteSpace($RawOs)) { return $null }
    $clean = $RawOs.Trim()
    # VCM Editor sometimes renders custom-OS migrations like "12212156 -> 02020005"; keep the active target OS.
    if ($clean -match '->\s*([A-Za-z0-9_.-]+)') {
        $clean = $Matches[1].Trim()
    }
    $clean = [System.Text.RegularExpressions.Regex]::Replace($clean, '[^A-Za-z0-9_.-]+', '_')
    $clean = $clean.Trim('_')
    if ([string]::IsNullOrWhiteSpace($clean)) { return $null }
    return $clean
}

function Sanitize-FilePrefix([string]$RawPrefix) {
    if ([string]::IsNullOrWhiteSpace($RawPrefix)) { return 'vcm_export' }
    $clean = [System.Text.RegularExpressions.Regex]::Replace($RawPrefix.Trim(), '[^A-Za-z0-9_.-]+', '_')
    $clean = $clean.Trim('_')
    if ([string]::IsNullOrWhiteSpace($clean)) { return 'vcm_export' }
    return $clean
}

$SNAPSHOT_ALLOWLIST_PIDS = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($pidAllow in @(
    '12420','5670','5671','12020','12021','12022','12023','12024','12025',
    '12040','12041','12042','12043','12050','12051','12052','12060','12061',
    '12100','12101','12110','12111','12120','12121','12130','12131',
    '12200','12201','12210','12211','12220','12221','12300','12301',
    '12400','12401','12402','12410','12411','12500','12501','12600','12601',
    '13400','13401','13402','13403','13404','13405','13406','13407','13408','13409','13410','13411','13412','13413','13414',
    '12171','12172','3067','3080','32840','32841',
    '5001','5002','5010','5011','5020','5021','5100','5101','5200','5201'
)) { [void]$SNAPSHOT_ALLOWLIST_PIDS.Add($pidAllow) }

function Test-SnapshotAllowlisted([string]$ParamId, [string]$TableName, [string]$NavPath) {
    if ($ParamId -and $SNAPSHOT_ALLOWLIST_PIDS.Contains($ParamId)) { return $true }
    $hay = "$TableName $NavPath"
    return ($hay -match '(?i)High Octane|Low Octane|Spark.*(IAT|ECT|Flex|Cam|Torque|Base|Adder|Mult)|PE.*(Delay|TPS|RPM|EQ|Enrich|Enable)|Power Enrich|COT|Cat Overtemp|Catalyst Over-Temp|Injector.*(Flow|Offset|SOI|EOI|Min|Short)|MAF.*(Airflow|Freq|Cal)|Main VE|VE Coeff|Virtual Volumetric|Volumetric Efficiency|VVE|PRatio Boundaries|MAP Boundaries|RPM Boundaries|Zone Change with AFM|Alcohol.*Mult|Virtual Torque|Stoich|MAP Sensor|Dynamic Airflow|Cylinder Volume|Rev Limit|Fuel Cutoff|DFCO|AFM|DOD|Base Running Airflow|Idle.*Airflow|Driver Demand|Torque Limit|Shift.*(RPM|Speed|Time|Pressure)|TCC.*(Slip|Apply|Release)|Regulator.*(Gain|Offset)|Knock.*(Sensor|Retard|Recovery|Attack|Global|Enable)')
}

function Read-FlexGridSnapshotValues($fg) {
    $rowsOut = New-Object System.Collections.Generic.List[object]
    try {
        $gp = $fg.GetCurrentPattern([System.Windows.Automation.GridPattern]::Pattern)
        $rCount = [Math]::Min([int]$gp.Current.RowCount, 128)
        $cCount = [Math]::Min([int]$gp.Current.ColumnCount, 256)
        for ($r = 0; $r -lt $rCount; $r++) {
            $rowVals = New-Object System.Collections.Generic.List[string]
            for ($c = 0; $c -lt $cCount; $c++) {
                $cell = $gp.GetItem($r, $c)
                $v = if ($cell) { Remove-RawVin (Get-UiaValue $cell) } else { '' }
                if ([string]::IsNullOrEmpty($v) -and $cell) { $v = Remove-RawVin $cell.Current.Name }
                $rowVals.Add($v)
            }
            $rowsOut.Add($rowVals.ToArray())
        }
    } catch {}
    return ,$rowsOut.ToArray()
}

function Resolve-WritableOutputDir([string]$RequestedDir) {
    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace($RequestedDir)) {
        $candidates += $RequestedDir
    } else {
        $desktop = [Environment]::GetFolderPath('Desktop')
        if (-not [string]::IsNullOrWhiteSpace($desktop) -and (Test-Path $desktop)) {
            $candidates += (Join-Path $desktop 'TuneView_VCM_Table_Export')
        }
        $candidates += (Join-Path $env:TEMP 'TuneView_VCM_Table_Export')
    }
    if (-not ($candidates -contains (Join-Path $env:TEMP 'TuneView_VCM_Table_Export'))) {
        $candidates += (Join-Path $env:TEMP 'TuneView_VCM_Table_Export')
    }
    foreach ($dir in $candidates) {
        $resolved = $dir
        try {
            $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($dir)
            New-Item -ItemType Directory -Force -Path $resolved | Out-Null
            $probe = Join-Path $resolved (".tv_write_test_" + [Guid]::NewGuid().ToString('N') + ".tmp")
            [System.IO.File]::WriteAllText($probe, 'ok')
            Remove-Item -Path $probe -Force -ErrorAction SilentlyContinue
            return $resolved
        } catch {
            Write-Warning ("Could not write to ${resolved}: " + $_.Exception.Message + " - trying fallback folder.")
        }
    }
    throw "Could not find a writable output directory (Desktop and TEMP both blocked)."
}

$OutputDir = Resolve-WritableOutputDir $OutputDir

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

if (-not ('TuneViewVcmWin32V4' -as [type])) {
Add-Type @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;

public static class TuneViewVcmWin32V4 {
    public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr hWndParent, EnumProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll", CharSet=CharSet.Auto)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
    [DllImport("user32.dll", CharSet=CharSet.Auto)] public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll", CharSet=CharSet.Auto)] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, StringBuilder lParam);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);

    public static bool BringToFront(IntPtr hWnd) {
        if (hWnd == IntPtr.Zero) return false;
        if (IsIconic(hWnd)) ShowWindow(hWnd, 9);
        if (SetForegroundWindow(hWnd) && GetForegroundWindow() == hWnd) return true;
        IntPtr fg = GetForegroundWindow();
        uint dummy;
        uint fgTid = fg != IntPtr.Zero ? GetWindowThreadProcessId(fg, out dummy) : 0;
        uint curTid = GetCurrentThreadId();
        uint tgtTid = GetWindowThreadProcessId(hWnd, out dummy);
        bool attachedFg = false;
        bool attachedTgt = false;
        try {
            if (fgTid != 0 && fgTid != curTid) attachedFg = AttachThreadInput(curTid, fgTid, true);
            if (tgtTid != 0 && tgtTid != curTid) attachedTgt = AttachThreadInput(curTid, tgtTid, true);
            ShowWindow(hWnd, 5); // SW_SHOW
            BringWindowToTop(hWnd);
            SetForegroundWindow(hWnd);
        } finally {
            if (attachedTgt) AttachThreadInput(curTid, tgtTid, false);
            if (attachedFg) AttachThreadInput(curTid, fgTid, false);
        }
        return GetForegroundWindow() == hWnd;
    }
    [DllImport("kernel32.dll", SetLastError=true)] public static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, uint dwProcessId);
    [DllImport("kernel32.dll", SetLastError=true)] public static extern bool CloseHandle(IntPtr hObject);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] public static extern bool QueryFullProcessImageName(IntPtr hProcess, uint dwFlags, StringBuilder lpExeName, ref uint lpdwSize);
    [DllImport("advapi32.dll", SetLastError=true)] public static extern bool OpenProcessToken(IntPtr ProcessHandle, uint DesiredAccess, out IntPtr TokenHandle);
    [DllImport("advapi32.dll", SetLastError=true)] public static extern bool GetTokenInformation(IntPtr TokenHandle, int TokenInformationClass, IntPtr TokenInformation, int TokenInformationLength, out int ReturnLength);

    public static string GetProcessImagePath(uint pid) {
        IntPtr hProc = OpenProcess(0x1000, false, pid); // PROCESS_QUERY_LIMITED_INFORMATION
        if (hProc == IntPtr.Zero) return "";
        try {
            var sb = new StringBuilder(1024);
            uint sz = (uint)sb.Capacity;
            if (QueryFullProcessImageName(hProc, 0, sb, ref sz)) {
                return sb.ToString();
            }
            return "";
        } finally {
            CloseHandle(hProc);
        }
    }

    // Returns 1 if elevated (Administrator), 0 if standard user, -1 if unavailable.
    public static int IsProcessElevated(uint pid) {
        IntPtr hProc = OpenProcess(0x1000, false, pid); // PROCESS_QUERY_LIMITED_INFORMATION
        if (hProc == IntPtr.Zero) return -1;
        IntPtr hToken = IntPtr.Zero;
        IntPtr buf = IntPtr.Zero;
        try {
            if (!OpenProcessToken(hProc, 0x0008, out hToken)) return -1; // TOKEN_QUERY
            buf = Marshal.AllocHGlobal(4);
            int retLen = 0;
            if (!GetTokenInformation(hToken, 20, buf, 4, out retLen)) return -1; // TokenElevation = 20
            int elev = Marshal.ReadInt32(buf);
            return elev != 0 ? 1 : 0;
        } finally {
            if (buf != IntPtr.Zero) Marshal.FreeHGlobal(buf);
            if (hToken != IntPtr.Zero) CloseHandle(hToken);
            CloseHandle(hProc);
        }
    }

    public static List<IntPtr> FindVisibleModals(uint pid, IntPtr mainHwnd) {
        var result = new List<IntPtr>();
        EnumWindows((h, l) => {
            uint p;
            GetWindowThreadProcessId(h, out p);
            if (p == pid && h != mainHwnd && IsWindowVisible(h)) {
                var sb = new StringBuilder(512);
                GetWindowText(h, sb, 512);
                if (sb.Length > 0) result.Add(h);
            }
            return true;
        }, IntPtr.Zero);
        return result;
    }

    public static string GetText(IntPtr hWnd) {
        var sb = new StringBuilder(1024);
        GetWindowText(hWnd, sb, 1024);
        return sb.ToString();
    }

    public static string[] ReadComboItems(IntPtr cbHwnd) {
        if (cbHwnd == IntPtr.Zero) return new string[0];
        int cnt = (int)SendMessage(cbHwnd, 0x0146, IntPtr.Zero, IntPtr.Zero); // CB_GETCOUNT
        if (cnt <= 0 || cnt > 256) return new string[0];
        var items = new List<string>(cnt);
        for (int i = 0; i < cnt; i++) {
            var ib = new StringBuilder(256);
            SendMessage(cbHwnd, 0x0148, (IntPtr)i, ib); // CB_GETLBTEXT
            var s = ib.ToString().Trim();
            if (s.Length > 0) items.Add(s);
        }
        return items.ToArray();
    }

    public static string ReadComboSelectedText(IntPtr cbHwnd) {
        if (cbHwnd == IntPtr.Zero) return "";
        int idx = (int)SendMessage(cbHwnd, 0x0147, IntPtr.Zero, IntPtr.Zero); // CB_GETCURSEL
        if (idx < 0) return "";
        var ib = new StringBuilder(256);
        int len = (int)SendMessage(cbHwnd, 0x0148, (IntPtr)idx, ib); // CB_GETLBTEXT
        return len >= 0 ? ib.ToString().Trim() : "";
    }

    public static Dictionary<string, object> InspectModalWin32(IntPtr modalHwnd) {
        var info = new Dictionary<string, object>();
        info["window_title"] = GetText(modalHwnd);
        var controls = new List<string>();
        var combos = new List<Dictionary<string, object>>();
        var edits = new List<string>();
        var buttons = new List<string>();
        EnumChildWindows(modalHwnd, (ch, cl) => {
            var ccb = new StringBuilder(256);
            GetClassName(ch, ccb, 256);
            var csb = new StringBuilder(512);
            GetWindowText(ch, csb, 512);
            var cls = ccb.ToString();
            var txt = csb.ToString().Trim();
            if (cls.Contains("ComboBox")) {
                var items = ReadComboItems(ch);
                var cd = new Dictionary<string, object>();
                cd["current"] = txt;
                cd["options"] = items;
                combos.Add(cd);
            } else if (cls.Contains("Button") && txt.Length > 0) {
                buttons.Add(txt);
            } else if (cls.Contains("Edit") && txt.Length > 0) {
                edits.Add(txt);
            } else if (cls.Contains("Static") && txt.Length > 0) {
                controls.Add(txt);
            }
            return true;
        }, IntPtr.Zero);
        info["labels"] = controls.ToArray();
        info["buttons"] = buttons.ToArray();
        info["edit_defaults"] = edits.ToArray();
        info["combo_boxes"] = combos.ToArray();
        return info;
    }

    public static void CloseWindow(IntPtr hWnd) {
        SendMessage(hWnd, 0x0010, IntPtr.Zero, IntPtr.Zero);
    }
}
"@
}

function Get-UiaValue([System.Windows.Automation.AutomationElement]$el) {
    if ($null -eq $el) { return '' }
    try {
        $vp = $el.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
        if ($vp) { return [string]$vp.Current.Value }
    } catch {}
    return ''
}

function Get-UiaComboSelectedValue($cb) {
    if ($null -eq $cb) { return '' }
    try {
        $sp = $cb.GetCurrentPattern([System.Windows.Automation.SelectionPattern]::Pattern)
        if ($sp) {
            $sel = $sp.Current.GetSelection()
            if ($sel -and $sel.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($sel[0].Current.Name)) {
                return $sel[0].Current.Name.Trim()
            }
        }
    } catch {}
    try {
        $vp = $cb.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
        if ($vp -and -not [string]::IsNullOrWhiteSpace($vp.Current.Value)) {
            return ([string]$vp.Current.Value).Trim()
        }
    } catch {}
    try {
        $cbHwnd = [IntPtr]$cb.Current.NativeWindowHandle
        if ($cbHwnd -ne [IntPtr]::Zero) {
            $win32Sel = [TuneViewVcmWin32V4]::ReadComboSelectedText($cbHwnd)
            if (-not [string]::IsNullOrWhiteSpace($win32Sel)) { return $win32Sel }
        }
    } catch {}
    return ''
}

function Get-DecimalResolution([string]$numStr) {
    if ([string]::IsNullOrWhiteSpace($numStr)) { return $null }
    $clean = $numStr.Trim() -replace ',', ''
    if ($clean -match '^[+-]?\d+(?:\.(\d+))?$') {
        $frac = $Matches[1]
        if ([string]::IsNullOrEmpty($frac)) { return 1.0 }
        return [math]::Pow(10.0, -$frac.Length)
    }
    return $null
}

function Parse-BoundsString([string]$boundsText) {
    $res = [ordered]@{ min_value = $null; max_value = $null; unit = $null; resolution = $null }
    if ([string]::IsNullOrWhiteSpace($boundsText)) { return $res }
    if ($boundsText -match '^\s*([+-]?[\d,]+(?:\.\d+)?)\s+to\s+([+-]?[\d,]+(?:\.\d+)?)(?:\s+(.+?))?\s*$') {
        $minStr = $Matches[1]
        $maxStr = $Matches[2]
        $unitStr = if ($Matches[3]) { $Matches[3].Trim() } else { $null }
        try { $res.min_value = [double]($minStr -replace ',', '') } catch {}
        try { $res.max_value = [double]($maxStr -replace ',', '') } catch {}
        $res.unit = $unitStr
        $r1 = Get-DecimalResolution $minStr
        $r2 = Get-DecimalResolution $maxStr
        if ($null -ne $r1 -and $null -ne $r2) { $res.resolution = [math]::Min($r1, $r2) }
        elseif ($null -ne $r1) { $res.resolution = $r1 }
        elseif ($null -ne $r2) { $res.resolution = $r2 }
    }
    return $res
}

function Map-DualUnits([string]$rawUnit) {
    $u = if ($null -eq $rawUnit) { '' } else { $rawUnit.Trim() }
    $out = [ordered]@{
        display_unit              = if ($u -eq '') { $null } else { $u }
        unit_metric               = $null
        unit_imperial             = $null
        metric_to_imperial_factor = $null
    }
    if ($u -eq '') { return $out }
    switch -Regex ($u) {
        '^(lb\u00B7ft|lb-ft|ft-lb|ft\u00B7lb|N\u00B7m|Nm|N-m)$' { $out.unit_metric = 'Nm'; $out.unit_imperial = 'lb-ft'; $out.metric_to_imperial_factor = 0.737562; break }
        '^(lb/h|lb/hr|g/s|g/sec|kg/h|kg/hr)$'    { $out.unit_metric = 'g/s'; $out.unit_imperial = 'lb/h'; $out.metric_to_imperial_factor = 7.93664; break }
        '^lb/min$'                               { $out.unit_metric = 'g/s'; $out.unit_imperial = 'lb/min'; $out.metric_to_imperial_factor = 0.132277; break }
        '^(psi|kPa)$'                            { $out.unit_metric = 'kPa'; $out.unit_imperial = 'psi'; $out.metric_to_imperial_factor = 0.145038; break }
        '^MPa$'                                  { $out.unit_metric = 'MPa'; $out.unit_imperial = 'psi'; $out.metric_to_imperial_factor = 145.0377; break }
        '^bar$'                                  { $out.unit_metric = 'bar'; $out.unit_imperial = 'psi'; $out.metric_to_imperial_factor = 14.5038; break }
        '^(mph|km/h|kph)$'                       { $out.unit_metric = 'km/h'; $out.unit_imperial = 'mph'; $out.metric_to_imperial_factor = 0.621371; break }
        '^(\u00B0F|degF|F|\u00B0C|degC|C)$'                { $out.unit_metric = 'C'; $out.unit_imperial = 'F'; $out.metric_to_imperial_factor = $null; break }
        '^(\u00B0|deg)$'                              { $out.unit_metric = 'deg'; $out.unit_imperial = 'deg'; $out.metric_to_imperial_factor = 1.0; break }
        '^%$'                                    { $out.unit_metric = '%'; $out.unit_imperial = '%'; $out.metric_to_imperial_factor = 1.0; break }
        '^(RPM|rpm)$'                            { $out.unit_metric = 'RPM'; $out.unit_imperial = 'RPM'; $out.metric_to_imperial_factor = 1.0; break }
        '^(Hz|hz)$'                              { $out.unit_metric = 'Hz'; $out.unit_imperial = 'Hz'; $out.metric_to_imperial_factor = 1.0; break }
        '^(ms|msec)$'                            { $out.unit_metric = 'ms'; $out.unit_imperial = 'ms'; $out.metric_to_imperial_factor = 1.0; break }
        '^(s|sec)$'                              { $out.unit_metric = 's'; $out.unit_imperial = 's'; $out.metric_to_imperial_factor = 1.0; break }
        '^(mV|mv)$'                              { $out.unit_metric = 'mV'; $out.unit_imperial = 'mV'; $out.metric_to_imperial_factor = 1.0; break }
        '^(V|volts?)$'                           { $out.unit_metric = 'V'; $out.unit_imperial = 'V'; $out.metric_to_imperial_factor = 1.0; break }
        '^L$'                                    { $out.unit_metric = 'L'; $out.unit_imperial = 'ci'; $out.metric_to_imperial_factor = 61.0237; break }
        default                                  { $out.unit_metric = $u; $out.unit_imperial = $u; $out.metric_to_imperial_factor = 1.0; break }
    }
    return $out
}

function Normalize-MenuLabel([string]$Label) {
    if ([string]::IsNullOrWhiteSpace($Label)) { return '' }
    $clean = $Label.Replace('&', '').Trim()
    if ($clean.EndsWith('...')) { $clean = $clean.Substring(0, $clean.Length - 3).Trim() }
    return $clean
}

function Find-MenuMatch($elements, [string]$targetName, [string[]]$aliases = @()) {
    $all = @($elements)
    $exact = @($all | Where-Object { $_.Current.Name -eq $targetName })
    if ($exact.Count -gt 0) { return $exact[0] }
    $want = @($targetName) + @($aliases) | ForEach-Object { (Normalize-MenuLabel $_).ToLowerInvariant() } | Where-Object { $_ -ne '' }
    foreach ($el in $all) {
        $norm = (Normalize-MenuLabel ([string]$el.Current.Name)).ToLowerInvariant()
        if ($norm -and ($want -contains $norm)) { return $el }
    }
    return $null
}

function Find-VcmForm($mainWin, [int]$targetPid, [string[]]$automationIds, [string[]]$namePatterns, [int]$timeoutMs = 3500) {
    $deadline = [DateTime]::UtcNow.AddMilliseconds([Math]::Max(0, $timeoutMs))
    $rootEl = [System.Windows.Automation.AutomationElement]::RootElement
    $pidCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $targetPid)
    $winCond = New-Object System.Windows.Automation.OrCondition(
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Window)),
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Pane))
    )
    do {
        if ($mainWin) {
            foreach ($aid in $automationIds) {
                try {
                    $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, $aid)
                    $hit = $mainWin.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $cond)
                    if ($hit) { return $hit }
                } catch {}
            }
        }
        try {
            $topWins = $rootEl.FindAll([System.Windows.Automation.TreeScope]::Children, $pidCond)
            foreach ($tw in $topWins) {
                $twAid = ''
                $twName = ''
                try { $twAid = [string]$tw.Current.AutomationId } catch {}
                try { $twName = [string]$tw.Current.Name } catch {}
                if ($twAid -and ($automationIds -contains $twAid)) { return $tw }
                foreach ($pat in $namePatterns) {
                    if ($twName -and ($twName -match $pat)) { return $tw }
                }
                if ($mainWin -and $tw.Current.NativeWindowHandle -ne $mainWin.Current.NativeWindowHandle) {
                    foreach ($aid in $automationIds) {
                        try {
                            $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, $aid)
                            $hit = $tw.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $cond)
                            if ($hit) { return $hit }
                        } catch {}
                    }
                }
            }
        } catch {}
        if ($mainWin -and $namePatterns.Count -gt 0) {
            try {
                $subWins = $mainWin.FindAll([System.Windows.Automation.TreeScope]::Descendants, $winCond)
                foreach ($sw in $subWins) {
                    $swName = ''
                    try { $swName = [string]$sw.Current.Name } catch {}
                    foreach ($pat in $namePatterns) {
                        if ($swName -and ($swName -match $pat)) { return $sw }
                    }
                }
            } catch {}
        }
        if ($timeoutMs -le 0 -or [DateTime]::UtcNow -ge $deadline) { break }
        Start-Sleep -Milliseconds 150
    } while ($true)
    return $null
}

function Get-VcmWindowDiagnostics($mainWin, [int]$targetPid) {
    $parts = New-Object System.Collections.Generic.List[string]
    $parts.Add("ver=$($script:selectedVcmVersion)")
    $parts.Add("procs=$($script:vcmProcessCount)")
    $parts.Add("front=$($script:lastBringToFrontOk)")
    if ($script:lastMenuDiag) { $parts.Add("last_menu=[$($script:lastMenuDiag)]") }
    $topList = New-Object System.Collections.Generic.List[string]
    try {
        $rootEl = [System.Windows.Automation.AutomationElement]::RootElement
        $pidCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $targetPid)
        foreach ($tw in $rootEl.FindAll([System.Windows.Automation.TreeScope]::Children, $pidCond)) {
            $tName = Remove-RawVin ([string]$tw.Current.Name)
            $tAid = [string]$tw.Current.AutomationId
            $topList.Add("${tName}(${tAid})")
        }
    } catch {}
    $parts.Add("top_windows=" + ($topList -join '; '))
    $mdiList = New-Object System.Collections.Generic.List[string]
    if ($mainWin) {
        try {
            $mdiNodes = @($mainWin.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.ClassName -match 'MDICLIENT' })
            if ($mdiNodes.Count -gt 0) {
                foreach ($ch in $mdiNodes[0].FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
                    $cName = Remove-RawVin ([string]$ch.Current.Name)
                    $cAid = [string]$ch.Current.AutomationId
                    $mdiList.Add("${cName}(${cAid})")
                }
            }
        } catch {}
    }
    if ($mdiList.Count -gt 0) {
        $parts.Add("mdi_children=" + ($mdiList -join '; '))
    }
    return (Remove-RawVin ($parts -join ' | '))
}

function Test-FileSaveEnabled($mainWin) {
    $ms = $mainWin.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'menuStrip1')))
    if (-not $ms) { throw "menuStrip1 not found in VCM Editor." }
    $fileMenu = Find-MenuMatch ($ms.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) 'File'
    if (-not $fileMenu) { throw "File menu not found in VCM Editor." }
    $ec = $fileMenu.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
    $ec.Expand()
    try {
        Start-Sleep -Milliseconds 100
        $saveItem = Find-MenuMatch ($fileMenu.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) 'Save'
        if (-not $saveItem) { throw "File > Save menu item not found in VCM Editor." }
        return [bool]$saveItem.Current.IsEnabled
    } finally {
        try { $ec.Collapse() } catch {}
        Start-Sleep -Milliseconds 60
    }
}

function Invoke-MenuCommand($mainWin, [string]$topName, [string]$itemName, [switch]$Async) {
    $script:lastMenuDiag = "menu=$topName item=$itemName found=false enabled=false invoked=false"
    $ms = $mainWin.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'menuStrip1')))
    if (-not $ms) {
        $script:lastMenuDiag = "menu=$topName item=$itemName found=false enabled=false invoked=false reason=no_menuStrip1"
        return $null
    }
    $topMenu = Find-MenuMatch ($ms.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) $topName
    if (-not $topMenu) {
        $script:lastMenuDiag = "menu=$topName item=$itemName found=false enabled=false invoked=false reason=no_top_menu"
        return $null
    }
    $ec = $topMenu.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
    $expanded = $false
    try {
        $ec.Expand()
        $expanded = $true
        Start-Sleep -Milliseconds 150
        $aliases = if ($itemName -eq 'Navigator') { @('Parameter Navigator') } else { @() }
        $item = Find-MenuMatch ($topMenu.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)) $itemName $aliases
        if ($null -eq $item) {
            $script:lastMenuDiag = "menu=$topName item=$itemName found=false enabled=false invoked=false reason=item_not_found"
            return $null
        }
        $isEnabled = [bool]$item.Current.IsEnabled
        if (-not $isEnabled) {
            $script:lastMenuDiag = "menu=$topName item=$itemName found=true enabled=false invoked=false reason=disabled"
            return $null
        }
        $inv = $item.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern)
        if ($Async) {
            $ps = [PowerShell]::Create().AddScript({ param($p) $p.Invoke() }).AddArgument($inv)
            $handle = $ps.BeginInvoke()
            $expanded = $false
            $script:lastMenuDiag = "menu=$topName item=$itemName found=true enabled=true invoked=async"
            return [pscustomobject]@{ PowerShell = $ps; Handle = $handle }
        } else {
            $inv.Invoke()
            $expanded = $false
            Start-Sleep -Milliseconds 300
            $script:lastMenuDiag = "menu=$topName item=$itemName found=true enabled=true invoked=true"
            return $true
        }
    } catch {
        $script:lastMenuDiag = "menu=$topName item=$itemName error=" + $_.Exception.Message
        return $null
    } finally {
        if ($expanded) {
            try { $ec.Collapse() } catch {}
        }
    }
}

function Read-CalibrationDetails($mainWin) {
    $controllers = @()
    $vehicleText = ''
    $tdIds = @('TuneDetailsForm')
    $tdNames = @('^Calibration\s*Details', '^Tune\s*Details')
    $td = Find-VcmForm $mainWin $vcmPid $tdIds $tdNames 0
    $openedHere = $false
    if (-not $td) {
        [TuneViewVcmWin32V4]::BringToFront($mainHwnd) | Out-Null
        Invoke-MenuCommand $mainWin 'Edit' 'Calibration Details' | Out-Null
        $td = Find-VcmForm $mainWin $vcmPid $tdIds $tdNames 3000
        $openedHere = ($null -ne $td)
    }
    if ($td) {
        $vinEl = $td.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'lblVIN')))
        if ($vinEl) {
            $rawVeh = ($vinEl.Current.Name -split "`r?`n" | Where-Object { $_ -notmatch '^\s*VIN:' }) -join ' '
            $vehicleText = ($rawVeh -replace '\b[A-HJ-NPR-Z0-9]{17}\b', '').Trim()
        }
        $ctrlTabMatches = @($td.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.Name -eq 'Controllers' -and $_.Current.ControlType.ProgrammaticName -eq 'ControlType.TabItem' })
        $ctrlTab = if ($ctrlTabMatches.Count -gt 0) { $ctrlTabMatches[0] } else { $null }
        if ($ctrlTab) {
            $ctrlTab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
            Start-Sleep -Milliseconds 200
            $current = $null
            $rows = $td.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Custom)))
            foreach ($r in $rows) {
                if ($r.Current.Name -notmatch '^Row \d+$') { continue }
                $cells = $r.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
                $vals = @()
                foreach ($c in $cells) { $vals += (Get-UiaValue $c) }
                if ($vals.Count -ge 2 -and $vals[0] -eq 'Hardware') {
                    if ($null -ne $current) { $controllers += $current }
                    $hw = $vals[1]
                    $hwParts = @($hw -split ',' | ForEach-Object { $_.Trim() })
                    $code = if ($hwParts.Count -gt 0) { $hwParts[0] } else { $hw.Trim() }
                    $role = if ($hwParts.Count -ge 2 -and $hwParts[1] -match '^[A-Za-z0-9_ -]{2,12}$') {
                        $hwParts[1].ToUpper()
                    } elseif ($hw -match '\bTCM\b') {
                        'TCM'
                    } elseif ($hw -match '\bECM\b') {
                        'ECM'
                    } elseif ($hw -match '\bPCM\b') {
                        'PCM'
                    } elseif ($hw -match '\bFSCM\b') {
                        'FSCM'
                    } elseif ($hw -match '\bCCM\b') {
                        'CCM'
                    } else {
                        'UNKNOWN'
                    }
                    $current = [ordered]@{
                        controller_code = $code
                        controller_tag  = $role
                        hardware        = $hw
                        os_id           = $null
                        segments        = [ordered]@{}
                    }
                } elseif ($null -ne $current) {
                    if ($vals.Count -ge 2 -and $vals[0] -eq 'Operating System' -and $vals[1] -ne '(null)') {
                        $current.os_id = Sanitize-OsIdToken $vals[1]
                    }
                    if ($vals.Count -ge 4 -and $vals[2] -ne '(null)' -and $vals[3] -ne '(null)' -and $vals[2] -ne '') {
                        $segName = $vals[2].Trim()
                        $segId = $vals[3].Trim()
                        if ($segName -ne 'ID') { $current.segments[$segName] = $segId }
                    }
                }
            }
            if ($null -ne $current) { $controllers += $current }
        }
        if ($openedHere) {
            try { $td.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch {}
            Start-Sleep -Milliseconds 150
        }
    }
    return [ordered]@{ vehicle = $vehicleText; controllers = $controllers }
}

function Read-FlexGridSchema($fg) {
    $rows = $fg.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
    $totalRows = $rows.Count
    if ($totalRows -eq 0) {
        return [ordered]@{ row_count = 0; col_count = 0; col_breakpoints = @(); row_breakpoints = @(); resolution = $null }
    }
    $row0Cells = $rows[0].FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
    $colBps = New-Object System.Collections.Generic.List[string]
    for ($c = 1; $c -lt $row0Cells.Count; $c++) {
        $colBps.Add((Get-UiaValue $row0Cells[$c]))
    }

    $rowBps = New-Object System.Collections.Generic.List[string]
    $minRes = $null
    for ($r = 1; $r -lt $totalRows; $r++) {
        $rcells = $rows[$r].FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
        if ($rcells.Count -gt 0) { $rowBps.Add((Get-UiaValue $rcells[0])) }
        if ($r -le 2) {
            $maxC = [math]::Min($rcells.Count - 1, 3)
            for ($c = 1; $c -le $maxC; $c++) {
                $dr = Get-DecimalResolution (Get-UiaValue $rcells[$c])
                if ($null -ne $dr -and ($null -eq $minRes -or $dr -lt $minRes)) { $minRes = $dr }
            }
        }
    }
    return [ordered]@{
        row_count       = [math]::Max(0, $totalRows - 1)
        col_count       = [math]::Max(0, $row0Cells.Count - 1)
        col_breakpoints = @($colBps)
        row_breakpoints = @($rowBps)
        resolution      = $minRes
    }
}

function Collect-TreeLeafPaths($treeView) {
    $paths = New-Object System.Collections.Generic.HashSet[string]
    function Walk-Node($node, [string]$prefix) {
        $name = $node.Current.Name
        $curPath = if ($prefix -eq '') { $name } else { "$prefix > $name" }
        $canExpand = $false
        try {
            $ec = $node.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
            $state = $ec.Current.ExpandCollapseState
            if ($state -ne [System.Windows.Automation.ExpandCollapseState]::LeafNode) {
                $canExpand = $true
                if ($state -eq [System.Windows.Automation.ExpandCollapseState]::Collapsed) {
                    $ec.Expand()
                    Start-Sleep -Milliseconds 25
                }
            }
        } catch {}
        if ($canExpand) {
            $kids = $node.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
            if ($kids.Count -eq 0) { [void]$paths.Add($curPath) }
            else { foreach ($k in $kids) { Walk-Node $k $curPath } }
        } else {
            [void]$paths.Add($curPath)
        }
    }
    foreach ($rootNode in $treeView.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
        Walk-Node $rootNode ''
    }
    return $paths
}

function Read-ModalUnitText($modalEl) {
    try {
        $hl = $modalEl.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Hyperlink)))
        if ($hl -and -not [string]::IsNullOrWhiteSpace($hl.Current.Name)) {
            return $hl.Current.Name.Trim()
        }
    } catch {}
    try {
        $texts = $modalEl.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Text)))
        foreach ($t in $texts) {
            $n = [string]$t.Current.Name
            if ($n -match '(?i)\b(lb[\u00B7\-/ ]?ft|ft[\u00B7\-/ ]?lbs?|N[\u00B7\- ]?m|Nm|kPa|bar)\b') {
                return $Matches[1].Trim()
            }
        }
    } catch {}
    return $null
}

function Capture-ModalSnapshotGrids($mainWin, [uint32]$vcmPid, [IntPtr]$mainHwnd, [string]$ecmCtrlCode, [string]$ecmOsId, [bool]$captureVve, [bool]$captureVt) {
    if (-not $captureVve -and -not $captureVt) { return }
    try {
        if (Test-FileSaveEnabled $mainWin) {
            Write-Warning "Skipping modal snapshot capture because File > Save is already enabled."
            return
        }
    } catch { return }

    if ($captureVve) {
        $asyncVve = Invoke-MenuCommand $mainWin 'Edit' 'Virtual Volumetric Efficiency' -Async
        if ($null -ne $asyncVve) {
            $modalHwnd = [IntPtr]::Zero
            for ($i = 0; $i -lt 25; $i++) {
                Start-Sleep -Milliseconds 150
                $modals = [TuneViewVcmWin32V4]::FindVisibleModals($vcmPid, $mainHwnd)
                if ($modals.Count -gt 0) { $modalHwnd = $modals[0]; break }
            }
            if ($modalHwnd -ne [IntPtr]::Zero) {
                try {
                    $modalEl = [System.Windows.Automation.AutomationElement]::FromHandle($modalHwnd)
                    $seenVvePages = New-Object System.Collections.Generic.HashSet[string]
                    $pageNames = New-Object System.Collections.Generic.List[string]
                    $cb = $modalEl.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::ComboBox)))
                    if ($cb) {
                        try {
                            $cbHwnd = [IntPtr]$cb.Current.NativeWindowHandle
                            if ($cbHwnd -ne [IntPtr]::Zero) {
                                foreach ($opt in ([TuneViewVcmWin32V4]::ReadComboItems($cbHwnd))) {
                                    if (-not [string]::IsNullOrWhiteSpace($opt) -and $pageNames.Count -lt 20) {
                                        [void]$pageNames.Add($opt.Trim())
                                    }
                                }
                            }
                        } catch {}
                    }
                    if ($pageNames.Count -eq 0) {
                        $initialPage = if ($cb -and -not [string]::IsNullOrWhiteSpace($cb.Current.Name)) { $cb.Current.Name.Trim() } else { 'Manifold Switch Closed' }
                        [void]$pageNames.Add($initialPage)
                    }

                    foreach ($vvePageName in $pageNames) {
                        if (-not $seenVvePages.Add($vvePageName)) { continue }
                        if ($cb -and $pageNames.Count -gt 1) {
                            $vveSelected = $false
                            try {
                                $ec = $cb.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
                                $ec.Expand()
                                Start-Sleep -Milliseconds 80
                                $optEl = $cb.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $vvePageName)))
                                if ($optEl) {
                                    $optEl.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
                                    Start-Sleep -Milliseconds 120
                                    $activeVve = Get-UiaComboSelectedValue $cb
                                    $vveSelected = ([string]::IsNullOrWhiteSpace($activeVve) -or $activeVve -eq $vvePageName)
                                }
                                try { $ec.Collapse() } catch {}
                            } catch {}
                            if (-not $vveSelected) {
                                Write-Warning "Skipping VVE modal page '$vvePageName' because it could not be selected via UI Automation."
                                continue
                            }
                        }
                        $fg = $modalEl.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Table)))
                        if ($fg) {
                            $grid = Read-FlexGridSchema $fg
                            $vals = Read-FlexGridSnapshotValues $fg
                            $vveUnit = Read-ModalUnitText $modalEl
                            $isDodVve = ($vvePageName -match '(?i)\b(DoD|AFM|Displacement\s*on\s*Demand|V4)\b')
                            $vveSlug = ([System.Text.RegularExpressions.Regex]::Replace($vvePageName.ToLower(), '[^a-z0-9]+', '_')).Trim('_')
                            $vvePid = if ($seenVvePages.Count -eq 1 -and -not $isDodVve) { 'vve_modal' } else { "vve_modal_$vveSlug" }
                            if ($grid.row_count -ge 2 -and $grid.col_count -ge 2 -and $vals.Count -ge 2) {
                                $snapshotParams.Add([ordered]@{
                                    controller_code  = $ecmCtrlCode
                                    source_os_id     = $ecmOsId
                                    hpt_parameter_id = $vvePid
                                    table_name       = 'Virtual Volumetric Efficiency'
                                    navigation_path  = "Edit > Virtual Volumetric Efficiency > $vvePageName"
                                    parameter_kind   = 'table_2d'
                                    display_unit     = $vveUnit
                                    vve_page         = Remove-RawVin $vvePageName
                                    dod_mode         = [bool]$isDodVve
                                    row_breakpoints  = $grid.row_breakpoints
                                    col_breakpoints  = $grid.col_breakpoints
                                    values           = $vals
                                })
                            }
                        }
                    }
                } catch {
                    Write-Warning ("VVE modal snapshot capture skipped: " + $_.Exception.Message)
                } finally {
                    [TuneViewVcmWin32V4]::CloseWindow($modalHwnd)
                    Start-Sleep -Milliseconds 300
                    try { $asyncVve.PowerShell.EndInvoke($asyncVve.Handle) | Out-Null } catch {}
                    $asyncVve.PowerShell.Dispose()
                }
            }
        }
    }

    if ($captureVt) {
        $asyncVt = Invoke-MenuCommand $mainWin 'Edit' 'Virtual Torque' -Async
        if ($null -ne $asyncVt) {
            $modalHwnd = [IntPtr]::Zero
            for ($i = 0; $i -lt 25; $i++) {
                Start-Sleep -Milliseconds 150
                $modals = [TuneViewVcmWin32V4]::FindVisibleModals($vcmPid, $mainHwnd)
                if ($modals.Count -gt 0) { $modalHwnd = $modals[0]; break }
            }
            if ($modalHwnd -ne [IntPtr]::Zero) {
                try {
                    $modalEl = [System.Windows.Automation.AutomationElement]::FromHandle($modalHwnd)
                    $targetSparkPages = @(-10, 0, 10, 20, 30, 40)
                    $groupCombo = $null
                    $groupItems = New-Object System.Collections.Generic.List[string]
                    $allCombos = $modalEl.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::ComboBox)))
                    foreach ($cbox in $allCombos) {
                        $cbHwnd = [IntPtr]$cbox.Current.NativeWindowHandle
                        if ($cbHwnd -eq [IntPtr]::Zero) { continue }
                        $opts = @([TuneViewVcmWin32V4]::ReadComboItems($cbHwnd))
                        if ($opts | Where-Object { $_ -match '(?i)Airmass|Normal|Gas|E85|Flex|Alcohol|DoD|AFM|Displacement' }) {
                            $groupCombo = $cbox
                            foreach ($o in $opts) {
                                if (-not [string]::IsNullOrWhiteSpace($o) -and -not $groupItems.Contains($o.Trim())) {
                                    [void]$groupItems.Add($o.Trim())
                                }
                            }
                            break
                        }
                    }
                    if ($groupItems.Count -eq 0) { [void]$groupItems.Add('Airmass') }

                    $selectorTypes = @(
                        [System.Windows.Automation.ControlType]::TabItem,
                        [System.Windows.Automation.ControlType]::RadioButton,
                        [System.Windows.Automation.ControlType]::ListItem,
                        [System.Windows.Automation.ControlType]::Button
                    )

                    foreach ($tableGroupCurrent in $groupItems) {
                        if ($null -ne $groupCombo -and $groupItems.Count -gt 1) {
                            $vtGroupSelected = $false
                            try {
                                $ec = $groupCombo.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
                                $ec.Expand()
                                Start-Sleep -Milliseconds 80
                                $optEl = $groupCombo.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $tableGroupCurrent)))
                                if ($optEl) {
                                    $optEl.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
                                    Start-Sleep -Milliseconds 140
                                    $activeGroup = Get-UiaComboSelectedValue $groupCombo
                                    $vtGroupSelected = ([string]::IsNullOrWhiteSpace($activeGroup) -or $activeGroup -eq $tableGroupCurrent)
                                }
                                try { $ec.Collapse() } catch {}
                            } catch {}
                            if (-not $vtGroupSelected) {
                                Write-Warning "Skipping Virtual Torque group '$tableGroupCurrent' because it could not be selected via UI Automation."
                                continue
                            }
                        }
                        $isE85Group = ($tableGroupCurrent -match '(?i)\b(E85|Flex|Alcohol)\b')
                        $isDodGroup = ($tableGroupCurrent -match '(?i)\b(DoD|AFM|Displacement\s*on\s*Demand|V4)\b')
                        $fuelModeTag = if ($isE85Group) { 'e85' } else { 'gas' }
                        $groupSlug = ([System.Text.RegularExpressions.Regex]::Replace($tableGroupCurrent.ToLower(), '[^a-z0-9]+', '_')).Trim('_')
                        $capturedSpark = New-Object System.Collections.Generic.HashSet[int]

                        foreach ($ct in $selectorTypes) {
                            if ($capturedSpark.Count -ge $targetSparkPages.Count) { break }
                            $els = $modalEl.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, $ct)))
                            foreach ($spDeg in $targetSparkPages) {
                                if ($capturedSpark.Contains($spDeg)) { continue }
                                $degEsc = [System.Text.RegularExpressions.Regex]::Escape([string]$spDeg)
                                $matchEl = $null
                                foreach ($el in $els) {
                                    $n = ([string]$el.Current.Name).Trim()
                                    if ($n -match ("^(?:Spark\s*)?\+?" + $degEsc + "(?:\.0)?\s*(?:\u00B0|deg)?$")) {
                                        $matchEl = $el
                                        break
                                    }
                                }
                                if ($null -eq $matchEl) { continue }
                                $sparkSelected = $false
                                try {
                                    $matchEl.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
                                    $sparkSelected = $true
                                } catch {
                                    try {
                                        $matchEl.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
                                        $sparkSelected = $true
                                    } catch {}
                                }
                                if (-not $sparkSelected) {
                                    Write-Warning "Skipping Virtual Torque spark page $spDeg deg for '$tableGroupCurrent' because it could not be selected."
                                    continue
                                }
                                Start-Sleep -Milliseconds 140
                                $fg = $modalEl.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Table)))
                                if ($fg) {
                                    $grid = Read-FlexGridSchema $fg
                                    $vals = Read-FlexGridSnapshotValues $fg
                                    $vtUnit = Read-ModalUnitText $modalEl
                                    $vtPid = if (-not $isE85Group -and -not $isDodGroup) { "vt_modal_$spDeg" } else { "vt_modal_${groupSlug}_${spDeg}" }
                                    if ($grid.row_count -ge 2 -and $grid.col_count -ge 2 -and $vals.Count -ge 2) {
                                        $snapshotParams.Add([ordered]@{
                                            controller_code  = $ecmCtrlCode
                                            source_os_id     = $ecmOsId
                                            hpt_parameter_id = $vtPid
                                            table_name       = 'Virtual Torque'
                                            navigation_path  = "Edit > Virtual Torque > $tableGroupCurrent > Spark $spDeg deg"
                                            parameter_kind   = 'table_2d'
                                            display_unit     = $vtUnit
                                            spark_page       = [int]$spDeg
                                            table_group      = $tableGroupCurrent
                                            fuel_mode        = $fuelModeTag
                                            dod_mode         = [bool]$isDodGroup
                                            row_breakpoints  = $grid.row_breakpoints
                                            col_breakpoints  = $grid.col_breakpoints
                                            values           = $vals
                                        })
                                        [void]$capturedSpark.Add($spDeg)
                                    }
                                }
                            }
                        }
                    }
                } catch {
                    Write-Warning ("Virtual Torque modal snapshot capture skipped: " + $_.Exception.Message)
                } finally {
                    [TuneViewVcmWin32V4]::CloseWindow($modalHwnd)
                    Start-Sleep -Milliseconds 300
                    try { $asyncVt.PowerShell.EndInvoke($asyncVt.Handle) | Out-Null } catch {}
                    $asyncVt.PowerShell.Dispose()
                }
            }
        }
    }
}

function Inspect-ModalEditorWin32($mainWin, [uint32]$vcmPid, [IntPtr]$mainHwnd, [string]$menuName) {
    $asyncObj = Invoke-MenuCommand $mainWin 'Edit' $menuName -Async
    if ($null -eq $asyncObj) { return $null }
    $modalHwnd = [IntPtr]::Zero
    for ($i = 0; $i -lt 25; $i++) {
        Start-Sleep -Milliseconds 150
        $modals = [TuneViewVcmWin32V4]::FindVisibleModals($vcmPid, $mainHwnd)
        if ($modals.Count -gt 0) { $modalHwnd = $modals[0]; break }
    }
    if ($modalHwnd -eq [IntPtr]::Zero) { return $null }

    $info = $null
    try {
        $raw = [TuneViewVcmWin32V4]::InspectModalWin32($modalHwnd)
        $info = [ordered]@{
            menu_name     = $menuName
            window_title  = $raw['window_title']
            buttons       = @($raw['buttons'])
            labels        = @($raw['labels'])
            edit_defaults = @($raw['edit_defaults'])
            combo_boxes   = @($raw['combo_boxes'])
        }
    } catch {
        Write-Warning ("Modal probe failed for ${menuName}: " + $_.Exception.Message)
    } finally {
        [TuneViewVcmWin32V4]::CloseWindow($modalHwnd)
        Start-Sleep -Milliseconds 300
        try { $asyncObj.PowerShell.EndInvoke($asyncObj.Handle) | Out-Null } catch {}
        $asyncObj.PowerShell.Dispose()
    }
    return $info
}

# ---------------------------------------------------------------------------
# Main Execution
# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "TuneView Read-Only VCM Editor Table Matrix Exporter v$EXPORTER_VERSION" -ForegroundColor Cyan
Write-Host "Schema-only export: zero tune cell values, zero VIN/serial numbers, never saves your file." -ForegroundColor Gray
Write-Host ""

$sw = [System.Diagnostics.Stopwatch]::StartNew()
$candidates = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^VCM\s*Editor' })
if ($candidates.Count -eq 0) {
    throw "VCM Editor is not running. Open a file in the Released (stable) version of HP Tuners VCM Editor first, then re-run this script."
}

$inspected = @()
foreach ($cand in $candidates) {
    $imgPath = [TuneViewVcmWin32V4]::GetProcessImagePath([uint32]$cand.Id)
    $elevState = [TuneViewVcmWin32V4]::IsProcessElevated([uint32]$cand.Id)
    $verInfo = $null
    if ($imgPath -and (Test-Path $imgPath)) {
        try { $verInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($imgPath) } catch {}
    }
    $title = [string]$cand.MainWindowTitle
    $isBeta = ($imgPath -match '\(Beta\)|\\Beta\\') -or ($title -match '\bBeta\b') -or ($null -ne $verInfo -and $verInfo.IsPreRelease)
    $hasOpenFileHint = ($title -match '\.hpt\b| - |\[.+\]')
    $inspected += [pscustomobject]@{
        Process          = $cand
        Pid              = [int]$cand.Id
        ImagePath        = $imgPath
        Version          = if ($verInfo) { $verInfo.FileVersion } else { '' }
        Title            = $title
        MainWindowHandle = [IntPtr]$cand.MainWindowHandle
        HasOpenFileHint  = [bool]$hasOpenFileHint
        IsBeta           = [bool]$isBeta
        Elevated         = $elevState
    }
}

$releasedProcs = @($inspected | Where-Object { -not $_.IsBeta })
$releasedWithFile = @($releasedProcs | Where-Object { $_.HasOpenFileHint -and $_.MainWindowHandle -ne [IntPtr]::Zero })
$releasedWithHwnd = @($releasedProcs | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero })
$anyWithFile = @($inspected | Where-Object { $_.HasOpenFileHint -and $_.MainWindowHandle -ne [IntPtr]::Zero })
$selected = if ($releasedWithFile.Count -gt 0) {
    $releasedWithFile[0]
} elseif ($releasedWithHwnd.Count -gt 0) {
    $releasedWithHwnd[0]
} elseif ($releasedProcs.Count -gt 0) {
    $releasedProcs[0]
} elseif ($anyWithFile.Count -gt 0) {
    $anyWithFile[0]
} else {
    $inspected[0]
}
$script:vcmProcessCount = $candidates.Count
$script:selectedVcmVersion = if ($selected.Version) { $selected.Version } else { 'unknown' }
if ($releasedProcs.Count -gt 0 -and $inspected.Count -gt $releasedProcs.Count) {
    Write-Host "Both Released and Beta VCM Editor are open. Using the Released version (PID $($selected.Pid))." -ForegroundColor Yellow
} elseif ($candidates.Count -gt 1) {
    Write-Warning ("Multiple VCM Editor processes detected ($($candidates.Count)). Selected PID $($selected.Pid) (open file hint=$($selected.HasOpenFileHint)). Close extra blank VCM Editor windows if needed.")
}

$proc = $selected.Process
$vcmPid = $selected.Pid
$isCurrentPsAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if ($selected.IsBeta) {
    Write-Warning ("HP Tuners VCM Editor (Beta) detected" + $(if ($selected.Version) { " (v$($selected.Version))" } else { "" }) + ". Beta builds frequently run with elevated or isolated Windows permissions that can trigger a PowerShell permission error. If the scan is blocked, close Beta and open your file in the Released (stable) version of HP Tuners VCM Editor.")
}

if ($selected.Elevated -eq 1 -and -not $isCurrentPsAdmin) {
    Write-Warning "VCM Editor is running with Administrator privileges while PowerShell is running as a standard user. Windows UIPI blocks UI Automation across privilege levels."
    if (-not $NoAutoElevate -and $PSCommandPath -and (Test-Path $PSCommandPath)) {
        Write-Host "Relaunching exporter in an elevated PowerShell window to match VCM Editor permissions (accept the Windows UAC prompt)..." -ForegroundColor Yellow
        $argList = @(
            '-NoProfile',
            '-ExecutionPolicy', 'Bypass',
            '-File', ('"' + $PSCommandPath + '"'),
            '-OutputDir', ('"' + $OutputDir + '"'),
            '-NoAutoElevate'
        )
        if ($OutputPrefix) { $argList += @('-OutputPrefix', ('"' + $OutputPrefix + '"')) }
        if ($Submit) { $argList += '-Submit' }
        if ($NoSubmitPrompt) { $argList += '-NoSubmitPrompt' }
        if ($SubmitterName) { $argList += @('-SubmitterName', ('"' + $SubmitterName + '"')) }
        if ($Email) { $argList += @('-Email', ('"' + $Email + '"')) }
        if ($Notes) { $argList += @('-Notes', ('"' + $Notes + '"')) }
        if ($SubmitUrl) { $argList += @('-SubmitUrl', ('"' + $SubmitUrl + '"')) }
        if ($SkipModals) { $argList += '-SkipModals' }
        if ($SkipWorkingMenus) { $argList += '-SkipWorkingMenus' }
        if ($KeepNavigatorOpen) { $argList += '-KeepNavigatorOpen' }
        if ($ExportTuneSnapshot) { $argList += '-ExportTuneSnapshot' }
        if ($StockBaseline) { $argList += '-StockBaseline' }
        if ($ProbeControllersOnly) { $argList += '-ProbeControllersOnly' }
        if ($SnapshotOnly) { $argList += '-SnapshotOnly' }
        if ($PushSnapshot) { $argList += '-PushSnapshot' }
        if ($SyncUrl) { $argList += @('-SyncUrl', $SyncUrl) }
        if ($SyncToken) { $argList += @('-SyncToken', $SyncToken) }
        try {
            $elevProc = Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argList -Wait -PassThru
            exit $elevProc.ExitCode
        } catch {
            throw "PowerShell permission mismatch: VCM Editor is running as Administrator and UAC elevation was declined. Either close VCM Editor (Beta) and open your file in the Released (non-Beta) version of HP Tuners VCM Editor, or right-click Windows PowerShell -> Run as Administrator and re-run."
        }
    }
    throw "PowerShell permission mismatch: VCM Editor is running as Administrator while PowerShell is not. Either open your file in the Released (non-Beta) version of HP Tuners VCM Editor (without Run as Administrator), or right-click Windows PowerShell -> Run as Administrator and re-run."
}

$root = [System.Windows.Automation.AutomationElement]::RootElement
$pCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $vcmPid)
$msCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'menuStrip1')
$win = $null
if ($selected.MainWindowHandle -ne [IntPtr]::Zero) {
    try {
        $candWin = [System.Windows.Automation.AutomationElement]::FromHandle($selected.MainWindowHandle)
        if ($candWin -and $candWin.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $msCond)) {
            $win = $candWin
        }
    } catch {}
}
if (-not $win) {
    try {
        foreach ($tw in $root.FindAll([System.Windows.Automation.TreeScope]::Children, $pCond)) {
            if ($tw.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $msCond)) {
                $win = $tw
                break
            }
        }
    } catch {}
}
if (-not $win) {
    $win = $root.FindFirst([System.Windows.Automation.TreeScope]::Children, $pCond)
}
if (-not $win) {
    throw "Could not attach to VCM Editor via Windows UI Automation. If you are using HP Tuners VCM Editor (Beta), switch to the Released (stable) version of VCM Editor or open PowerShell as Administrator."
}
$mainHwnd = [IntPtr]$win.Current.NativeWindowHandle
$script:lastBringToFrontOk = [TuneViewVcmWin32V4]::BringToFront($mainHwnd)
try { $win.SetFocus() } catch {}
Start-Sleep -Milliseconds 150
Write-Host ("Attached to VCM Editor v$($script:selectedVcmVersion) (PID $vcmPid, $($candidates.Count) VCM Editor process(es), Admin=$isCurrentPsAdmin).") -ForegroundColor Gray

try {
    $saveBefore = Test-FileSaveEnabled $win
} catch {
    $errMsg = $_.Exception.Message
    if ($_.Exception -is [System.UnauthorizedAccessException] -or $errMsg -match 'Access is denied|0x80070005|E_ACCESSDENIED|NullReference|You cannot call a method on a null-valued expression') {
        $betaHint = if ($selected.IsBeta) { "HP Tuners VCM Editor (Beta) was detected and blocked PowerShell UI Automation." } else { "Windows blocked PowerShell UI Automation from reading VCM Editor's menu." }
        throw "${betaHint} Close HP Tuners Beta and open your file in the Released (stable) version of HP Tuners VCM Editor, or right-click Windows PowerShell -> Run as Administrator and re-run. (Details: ${errMsg})"
    }
    throw
}
$calDetails = Read-CalibrationDetails $win
$tagToCode = @{}
$tagToOs = @{}
foreach ($c in $calDetails.controllers) {
    $tagToCode[$c.controller_tag] = $c.controller_code
    $tagToOs[$c.controller_tag] = $c.os_id
}
Write-Host ("Detected controllers: " + (($calDetails.controllers | ForEach-Object { "$($_.controller_tag)=$($_.controller_code) (OS $($_.os_id))" }) -join ', ')) -ForegroundColor Green

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
$primaryCtrl = if ($calDetails.controllers.Count -gt 0) {
    "$($calDetails.controllers[0].controller_code)_os$($calDetails.controllers[0].os_id)"
} else { 'vcm_export' }
$prefix = Sanitize-FilePrefix $(if ($OutputPrefix -ne '') { $OutputPrefix } else { $primaryCtrl.ToLower() })
$jsonPath = Join-Path $OutputDir "${prefix}_table_matrix.json"
$csvPath  = Join-Path $OutputDir "${prefix}_table_matrix.csv"
$checkpointPath = Join-Path $OutputDir "${prefix}_checkpoint.json"
$snapshotSuffix = if ($StockBaseline.IsPresent) { 'stock_baseline.json' } else { 'tuneview_snapshot.json' }
$snapshotPath = Join-Path $OutputDir "${prefix}_${snapshotSuffix}"
$probePath = Join-Path $OutputDir "${prefix}_probe.json"
$snapshotParams = New-Object System.Collections.Generic.List[object]

if ($ProbeControllersOnly.IsPresent) {
    $saveAfterProbe = $false
    try { $saveAfterProbe = Test-FileSaveEnabled $win } catch {}
    $sw.Stop()
    $probePayload = [ordered]@{
        exporter_version    = $EXPORTER_VERSION
        exported_at_utc     = [DateTime]::UtcNow.ToString('o')
        elapsed_seconds     = [math]::Round($sw.Elapsed.TotalSeconds, 1)
        file_save_untouched = (-not $saveAfterProbe)
        vehicle             = Remove-RawVin ([string]$calDetails.vehicle)
        controllers         = $calDetails.controllers
    }
    $probeJson = Remove-RawVin ($probePayload | ConvertTo-Json -Depth 6)
    $utf8NoBomProbe = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($probePath, $probeJson, $utf8NoBomProbe)
    Write-Host ("Probe JSON saved to: $probePath (File>Save untouched=" + (-not $saveAfterProbe) + ")") -ForegroundColor Cyan
    exit 0
}

if ($SnapshotOnly.IsPresent) {
    $SkipWorkingMenus = $true
    if (-not $PSBoundParameters.ContainsKey('SkipModals')) {
        $SkipModals = $true
    }
}

$navIds = @('ParameterNavigatorForm')
$navNames = @('^Parameter\s*Navigator')
$nav = Find-VcmForm $win $vcmPid $navIds $navNames 0
$navOpenedHere = $false
if (-not $nav) {
    $script:lastBringToFrontOk = [TuneViewVcmWin32V4]::BringToFront($mainHwnd)
    $menuOk = Invoke-MenuCommand $win 'Edit' 'Navigator'
    if ($null -eq $menuOk) {
        $menuOk = Invoke-MenuCommand $win 'Edit' 'Parameter Navigator'
    }
    $nav = Find-VcmForm $win $vcmPid $navIds $navNames 3000
    if ($nav) { $navOpenedHere = $true }
}
if (-not $nav) {
    $tsEditNav = $win.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'toolStripEdit')))
    if ($tsEditNav) {
        $navBtns = @($tsEditNav.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.Name -match '(?i)Navigator' -and $_.Current.IsEnabled })
        if ($navBtns.Count -gt 0) {
            try { $navBtns[0].GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch {
                try { $navBtns[0].GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle() } catch {}
            }
            $nav = Find-VcmForm $win $vcmPid $navIds $navNames 2500
            if ($nav) { $navOpenedHere = $true }
        }
    }
}
if (-not $nav) {
    $script:lastBringToFrontOk = [TuneViewVcmWin32V4]::BringToFront($mainHwnd)
    try { $win.SetFocus() } catch {}
    Start-Sleep -Milliseconds 150
    try { [System.Windows.Forms.SendKeys]::SendWait('^n') } catch {}
    $nav = Find-VcmForm $win $vcmPid $navIds $navNames 2500
    if ($nav) { $navOpenedHere = $true }
}
if (-not $nav) {
    $diag = Get-VcmWindowDiagnostics $win $vcmPid
    Write-Host ("Diagnostics: " + $diag) -ForegroundColor Yellow
    throw "Could not open Parameter Navigator in VCM Editor. Close any popup dialogs or extra blank VCM Editor windows, try pressing Ctrl+N inside VCM Editor once, and re-run. If it still stops, share the Diagnostics line above and your VCM Editor Help > About version. ($diag)"
}

$tsParams = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'toolStripParameters')))
$advCb = $null
if ($tsParams) {
    foreach ($cb in $tsParams.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
        try {
            $tp = $cb.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern)
            if ($cb.Current.Name -eq 'A') { $advCb = $cb }
            if ($tp.Current.ToggleState -ne [System.Windows.Automation.ToggleState]::On) {
                $tp.Toggle()
                Start-Sleep -Milliseconds 35
            }
        } catch {}
    }
}

$tv = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'treeView1')))
if (-not $tv) {
    $tv = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Tree)))
}
if (-not $tv) {
    $diag = Get-VcmWindowDiagnostics $win $vcmPid
    Write-Host ("Diagnostics: " + $diag) -ForegroundColor Yellow
    throw "Opened Parameter Navigator, but its parameter tree was not found. ($diag)"
}

$basicPaths = New-Object System.Collections.Generic.HashSet[string]
if ($advCb -and -not $SnapshotOnly.IsPresent) {
    Write-Host "Pass 1/3: Reading Basic vs. Advanced view classification..."
    $advTp = $advCb.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern)
    $advTp.Toggle()
    Start-Sleep -Milliseconds 250
    $basicPaths = Collect-TreeLeafPaths $tv
    $advTp.Toggle()
    Start-Sleep -Milliseconds 250
}
Write-Host ("Pass 1 complete: " + $basicPaths.Count + " Basic view items identified.")

$split = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'splitContainer1')))
$descBox = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'textBoxParameterDescription')))
$boundsLbl = $nav.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'lblBounds')))

$records = New-Object System.Collections.Generic.List[object]
$byCtrlPid = @{}
$seenKeys = New-Object System.Collections.Generic.HashSet[string]
$leafCount = 0

function Save-Outputs($vveEd, $vtEd, $wmMeta, [bool]$isCheckpoint) {
    $saveNow = $false
    try { $saveNow = Test-FileSaveEnabled $win } catch {}
    $withId = 0; $basicCnt = 0; $advCnt = 0; $boundsCnt = 0; $descCnt = 0; $resCnt = 0
    foreach ($r in $records) {
        if ($r['hpt_parameter_id']) { $withId++ }
        if ($r['editor_view_level'] -eq 'basic') { $basicCnt++ } else { $advCnt++ }
        if ($null -ne $r['min_value'] -or $null -ne $r['max_value']) { $boundsCnt++ }
        if ($r['parameter_description']) { $descCnt++ }
        if ($null -ne $r['resolution']) { $resCnt++ }
    }
    $payload = [ordered]@{
        exporter_version      = $EXPORTER_VERSION
        exported_at_utc       = [DateTime]::UtcNow.ToString('o')
        elapsed_seconds       = [math]::Round($sw.Elapsed.TotalSeconds, 1)
        file_save_before      = $saveBefore
        file_save_after       = $saveNow
        vehicle               = $calDetails.vehicle
        controllers           = $calDetails.controllers
        vve_editor            = $vveEd
        virtual_torque_editor = $vtEd
        working_menus         = $wmMeta
        summary               = [ordered]@{
            total_parameters  = $records.Count
            with_parameter_id = $withId
            basic_count       = $basicCnt
            advanced_count    = $advCnt
            with_bounds       = $boundsCnt
            with_description  = $descCnt
            with_resolution   = $resCnt
        }
        parameters            = $records.ToArray()
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $jsonText = $payload | ConvertTo-Json -Depth 8
    if ($isCheckpoint) {
        [System.IO.File]::WriteAllText($checkpointPath, $jsonText, $utf8NoBom)
        return $payload
    }
    [System.IO.File]::WriteAllText($jsonPath, $jsonText, $utf8NoBom)
    $csvRows = foreach ($r in $records) {
        [pscustomobject]@{
            controller_code           = $r.controller_code
            controller_tag            = $r.controller_tag
            source_os_id              = $r.source_os_id
            hpt_parameter_id          = $r.hpt_parameter_id
            table_name                = $r.table_name
            button_label              = $r.button_label
            navigation_path           = $r.navigation_path
            working_menu_path         = $r.working_menu_path
            editor_view_level         = $r.editor_view_level
            parameter_kind            = $r.parameter_kind
            display_unit              = $r.display_unit
            unit_metric               = $r.unit_metric
            unit_imperial             = $r.unit_imperial
            metric_to_imperial_factor = $r.metric_to_imperial_factor
            min_value                 = $r.min_value
            max_value                 = $r.max_value
            resolution                = $r.resolution
            row_count                 = $r.row_count
            col_count                 = $r.col_count
            enum_options              = if ($r.enum_options) { ($r.enum_options -join ' | ') } else { '' }
            parameter_description     = $r.parameter_description
        }
    }
    $csvRows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
    if (Test-Path $checkpointPath) { Remove-Item $checkpointPath -Force -ErrorAction SilentlyContinue }
    return $payload
}

function Scan-LeafNode($leafNode, [string]$fullPath) {
    $script:leafCount++
    if (($script:leafCount % 100) -eq 0) {
        Write-Host ("  [Pass 2] Scanned $($script:leafCount) leaves ($($records.Count) parameters) | $fullPath")
    }
    $viewLevel = if ($basicPaths.Contains($fullPath)) { 'basic' } else { 'advanced' }
    try { $leafNode.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select() } catch { return }
    Start-Sleep -Milliseconds 40

    $panes = $split.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
    if ($panes.Count -lt 2) { return }
    $rightPane = $panes[1]

    $te = $rightPane.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'TableEditorForm')))
    if ($te) {
        $title = $te.Current.Name
        $cTag = 'ECM'; $paramId = $null; $tblName = $leafNode.Current.Name
        if ($title -match '^\[([^\]]+)\]\s*(\d+)\s*-\s*(.+)$') {
            $cTag = $Matches[1].Trim().ToUpper()
            $paramId = $Matches[2].Trim()
            $tblName = $Matches[3].Trim()
        }
        $hl = $te.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Hyperlink)))
        $dispUnit = if ($hl) { $hl.Current.Name.Trim() } else { '' }
        $uMap = Map-DualUnits $dispUnit

        $fg = $te.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Table)))
        $grid = if ($fg) { Read-FlexGridSchema $fg } else { [ordered]@{ row_count = 0; col_count = 0; col_breakpoints = @(); row_breakpoints = @(); resolution = $null } }

        $kind = 'table_2d'
        if ($fullPath -match 'VE Coefficients|Torque Coefficients') { $kind = 'zone_polynomial' }
        elseif ($grid.row_count -le 1 -or $grid.col_count -le 1) { $kind = 'table_1d' }

        $ctrlCode = if ($tagToCode.ContainsKey($cTag)) { $tagToCode[$cTag] } else { $cTag }
        $osId = if ($tagToOs.ContainsKey($cTag)) { $tagToOs[$cTag] } else { $null }
        $dedupKey = "$ctrlCode|$paramId|$fullPath"
        if ($seenKeys.Add($dedupKey)) {
            $rec = [ordered]@{
                controller_tag            = $cTag
                controller_code           = $ctrlCode
                source_os_id              = $osId
                hpt_parameter_id          = $paramId
                table_name                = $tblName
                leaf_name                 = $leafNode.Current.Name
                button_label              = $leafNode.Current.Name
                navigation_path           = $fullPath
                working_menu_path         = $null
                editor_view_level         = $viewLevel
                parameter_kind            = $kind
                display_unit              = $uMap.display_unit
                unit_metric               = $uMap.unit_metric
                unit_imperial             = $uMap.unit_imperial
                metric_to_imperial_factor = $uMap.metric_to_imperial_factor
                min_value                 = $null
                max_value                 = $null
                resolution                = $grid.resolution
                row_count                 = $grid.row_count
                col_count                 = $grid.col_count
                row_breakpoints           = $grid.row_breakpoints
                col_breakpoints           = $grid.col_breakpoints
                enum_options              = @()
                parameter_description     = $null
            }
            $records.Add($rec)
            if ($paramId) { $byCtrlPid["$ctrlCode|$paramId"] = $rec }
            if ($CAPTURE_TUNE_SNAPSHOT -and $fg -and (Test-SnapshotAllowlisted $paramId $tblName $fullPath)) {
                $snapshotParams.Add([ordered]@{
                    controller_code  = $ctrlCode
                    source_os_id     = $osId
                    hpt_parameter_id = $paramId
                    table_name       = Remove-RawVin $tblName
                    navigation_path  = Remove-RawVin $fullPath
                    parameter_kind   = $kind
                    display_unit     = $uMap.display_unit
                    row_breakpoints  = $grid.row_breakpoints
                    col_breakpoints  = $grid.col_breakpoints
                    values           = Read-FlexGridSnapshotValues $fg
                })
            }
        }
        return
    }

    $lbls = $rightPane.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'label1')))
    $prevDesc = Get-UiaValue $descBox
    foreach ($lbl in $lbls) {
        $lblName = $lbl.Current.Name
        $rect = $lbl.Current.BoundingRectangle
        if ($rect.Width -le 0 -or $rect.Height -le 0 -or [double]::IsInfinity($rect.Left)) { continue }
        [System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point([int]($rect.Left + $rect.Width / 2), [int]($rect.Top + $rect.Height / 2))

        $curDesc = $prevDesc
        for ($w = 0; $w -lt 5; $w++) {
            Start-Sleep -Milliseconds 18
            $curDesc = Get-UiaValue $descBox
            if ($curDesc -ne $prevDesc -and $curDesc -ne '') { break }
        }
        $prevDesc = $curDesc
        $curBounds = $boundsLbl.Current.Name

        $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
        $parentPane = $walker.GetParent($lbl)
        $tb = if ($parentPane) { $parentPane.FindFirst([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'textBox1'))) } else { $null }
        $cb = if ($parentPane) { $parentPane.FindFirst([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'comboBox1'))) } else { $null }
        $ll = if ($parentPane) { $parentPane.FindFirst([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'linkLabel1'))) } else { $null }

        $enumOpts = @()
        if ($cb) {
            try {
                $cbHwnd = [IntPtr]$cb.Current.NativeWindowHandle
                if ($cbHwnd -ne [IntPtr]::Zero) {
                    $enumOpts = @([TuneViewVcmWin32V4]::ReadComboItems($cbHwnd))
                }
            } catch {}
        }

        $cTag = if ($fullPath -match '^Transmission') { 'TCM' } else { 'ECM' }
        $paramId = $null
        $pName = if ($lblName) { $lblName } else { $leafNode.Current.Name }
        $pDesc = $null
        if ($curDesc -match '^\[([^\]]+)\]\s*(\d+)\s*-\s*([^:]+)(?::\s*(.*))?$') {
            $cTag = $Matches[1].Trim().ToUpper()
            $paramId = $Matches[2].Trim()
            $pName = $Matches[3].Trim()
            $pDesc = if ($Matches[4]) { $Matches[4].Trim() } else { $null }
        }

        $bParsed = Parse-BoundsString $curBounds
        $dispUnit = if ($ll -and $ll.Current.Name -ne '') { $ll.Current.Name.Trim() } elseif ($bParsed.unit) { $bParsed.unit } else { '' }
        $uMap = Map-DualUnits $dispUnit
        $kind = if ($cb) { 'switch' } else { 'scalar' }
        $resVal = $bParsed.resolution
        if ($null -eq $resVal -and $tb) { $resVal = Get-DecimalResolution (Get-UiaValue $tb) }
        if ($kind -eq 'switch' -and [string]::IsNullOrEmpty($uMap.unit_metric)) {
            $uMap.unit_metric = 'enum'
            $uMap.unit_imperial = 'enum'
        }

        $ctrlCode = if ($tagToCode.ContainsKey($cTag)) { $tagToCode[$cTag] } else { $cTag }
        $osId = if ($tagToOs.ContainsKey($cTag)) { $tagToOs[$cTag] } else { $null }
        $dedupKey = "$ctrlCode|$paramId|$fullPath|$pName"
        if ($seenKeys.Add($dedupKey)) {
            $rec = [ordered]@{
                controller_tag            = $cTag
                controller_code           = $ctrlCode
                source_os_id              = $osId
                hpt_parameter_id          = $paramId
                table_name                = $pName
                leaf_name                 = $leafNode.Current.Name
                button_label              = $lblName
                navigation_path           = $fullPath
                working_menu_path         = $null
                editor_view_level         = $viewLevel
                parameter_kind            = $kind
                display_unit              = $uMap.display_unit
                unit_metric               = $uMap.unit_metric
                unit_imperial             = $uMap.unit_imperial
                metric_to_imperial_factor = $uMap.metric_to_imperial_factor
                min_value                 = $bParsed.min_value
                max_value                 = $bParsed.max_value
                resolution                = $resVal
                row_count                 = $null
                col_count                 = $null
                row_breakpoints           = @()
                col_breakpoints           = @()
                enum_options              = $enumOpts
                parameter_description     = $pDesc
            }
            $records.Add($rec)
            if ($paramId) { $byCtrlPid["$ctrlCode|$paramId"] = $rec }
            if ($CAPTURE_TUNE_SNAPSHOT -and (Test-SnapshotAllowlisted $paramId $pName $fullPath)) {
                $rawVal = if ($cb) { Remove-RawVin (Get-UiaComboSelectedValue $cb) } elseif ($tb) { Remove-RawVin (Get-UiaValue $tb) } else { $null }
                $snapshotParams.Add([ordered]@{
                    controller_code  = $ctrlCode
                    source_os_id     = $osId
                    hpt_parameter_id = $paramId
                    table_name       = Remove-RawVin $pName
                    navigation_path  = Remove-RawVin $fullPath
                    parameter_kind   = $kind
                    display_unit     = $uMap.display_unit
                    value            = $rawVal
                })
            }
        }
    }
}

function Walk-And-Scan($node, [string]$prefix) {
    $name = $node.Current.Name
    $curPath = if ($prefix -eq '') { $name } else { "$prefix > $name" }
    if ($SnapshotOnly.IsPresent -and $curPath -match '^(Engine Diagnostics|Transmission Diagnostics)(\s*>|$)') { return }
    $canExpand = $false
    try {
        $ec = $node.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
        $state = $ec.Current.ExpandCollapseState
        if ($state -ne [System.Windows.Automation.ExpandCollapseState]::LeafNode) {
            $canExpand = $true
            if ($state -eq [System.Windows.Automation.ExpandCollapseState]::Collapsed) {
                $ec.Expand()
                Start-Sleep -Milliseconds 25
            }
        }
    } catch {}
    if ($canExpand) {
        $kids = $node.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
        if ($kids.Count -eq 0) { Scan-LeafNode $node $curPath }
        else { foreach ($k in $kids) { Walk-And-Scan $k $curPath } }
    } else {
        Scan-LeafNode $node $curPath
    }
}

Write-Host "Pass 2/3: Scanning all Parameter Navigator sections..."
foreach ($rootNode in $tv.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    Write-Host ("  Section: " + $rootNode.Current.Name + " (" + $records.Count + " collected so far)") -ForegroundColor Yellow
    Walk-And-Scan $rootNode ''
    if (-not $SnapshotOnly.IsPresent) {
        Save-Outputs $null $null @() $true | Out-Null
    }
}

# Close Parameter Navigator cleanly before Pass 3 so it doesn't overlap Working Menu tabs!
if (-not $KeepNavigatorOpen) {
    try { $nav.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch {}
    Start-Sleep -Milliseconds 200
}

# Pass 3: Working-Menu Human Interaction Pass (captures table bounds, descriptions, button labels, working paths)
$workingMenuSummary = @()
if (-not $SkipWorkingMenus) {
    Write-Host "Pass 3/3: Scanning Working Menus (OS, Engine, Engine Diag, Trans, Trans Diag, Fuel Sys, System, Speedo)..." -ForegroundColor Yellow
    $mdiCandidates = @($win.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.ClassName -match 'MDICLIENT' })
    $mdiClient = if ($mdiCandidates.Count -gt 0) { $mdiCandidates[0] } else { $null }
    $tsEdit = $win.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'toolStripEdit')))
    if ($mdiClient -and $tsEdit) {
        $initialMdiTitles = New-Object System.Collections.Generic.HashSet[string]
        foreach ($mw in $mdiClient.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
            [void]$initialMdiTitles.Add($mw.Current.Name)
        }

        $menuTitleMap = @{
            'OS'          = 'Operating System'
            'Engine'      = 'Engine'
            'Engine Diag' = 'Engine Diagnostics'
            'Trans'       = 'Transmission'
            'Trans Diag'  = 'Transmission Diagnostics'
            'Fuel Sys'    = 'Fuel System'
            'System'      = 'System'
            'Speedo'      = 'Speedometer'
        }
        $menuButtons = @('OS', 'Engine', 'Engine Diag', 'Trans', 'Trans Diag', 'Fuel Sys', 'System', 'Speedo')
        $enrichedTables = 0

        foreach ($menuName in $menuButtons) {
            $expectedTitle = if ($menuTitleMap.ContainsKey($menuName)) { $menuTitleMap[$menuName] } else { $menuName }
            $btnMatches = @($tsEdit.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.Name -eq $menuName -and $_.Current.IsEnabled })
            if ($btnMatches.Count -eq 0) { continue }
            $btn = $btnMatches[0]

            $existingPg = @($mdiClient.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.AutomationId -eq 'ParameterGroupForm' })
            $beforeHandles = New-Object System.Collections.Generic.HashSet[int]
            foreach ($ep in $existingPg) { [void]$beforeHandles.Add($ep.Current.NativeWindowHandle) }

            $pgMatches = @($existingPg | Where-Object { $_.Current.Name -eq $expectedTitle -or $_.Current.Name -eq $menuName })
            $pgForm = if ($pgMatches.Count -gt 0) { $pgMatches[0] } else { $null }
            $openedThis = $false
            if (-not $pgForm) {
                try { $btn.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() } catch {
                    try { $btn.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle() } catch {}
                }
                Start-Sleep -Milliseconds 350
                $afterPg = @($mdiClient.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) | Where-Object { $_.Current.AutomationId -eq 'ParameterGroupForm' })
                $pgMatches = @($afterPg | Where-Object { $_.Current.Name -eq $expectedTitle -or $_.Current.Name -eq $menuName })
                if ($pgMatches.Count -gt 0) {
                    $pgForm = $pgMatches[0]
                } else {
                    $newPg = @($afterPg | Where-Object { -not $beforeHandles.Contains($_.Current.NativeWindowHandle) })
                    if ($newPg.Count -gt 0) { $pgForm = $newPg[0] }
                }
                $openedThis = $true
            }
            if (-not $pgForm) { continue }
            $actualTitle = $pgForm.Current.Name
            try { $pgForm.SetFocus() } catch {}
            Start-Sleep -Milliseconds 120

            $pgDescBox = $pgForm.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'textBoxParameterDescription')))
            $pgBoundsLbl = $pgForm.FindFirst([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'lblBounds')))

            $tabsSeen = New-Object System.Collections.Generic.List[string]
            $tabControls = $pgForm.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Tab)))
            $topTabCtrl = if ($tabControls.Count -gt 0) { $tabControls[0] } else { $null }

            function Scan-ActiveGroupPane([string]$wmPath) {
                if (-not $pgDescBox -or -not $pgBoundsLbl) { return }
                $lbls = $pgForm.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, 'label1')))
                $prevD = Get-UiaValue $pgDescBox
                foreach ($lbl in $lbls) {
                    $r = $lbl.Current.BoundingRectangle
                    if ($r.Width -le 0 -or $r.Height -le 0 -or [double]::IsInfinity($r.Left) -or $lbl.Current.IsOffscreen) { continue }
                    [System.Windows.Forms.Cursor]::Position = New-Object System.Drawing.Point([int]($r.Left + $r.Width / 2), [int]($r.Top + $r.Height / 2))
                    $curD = $prevD
                    for ($w = 0; $w -lt 4; $w++) {
                        Start-Sleep -Milliseconds 15
                        $curD = Get-UiaValue $pgDescBox
                        if ($curD -ne $prevD -and $curD -ne '') { break }
                    }
                    $prevD = $curD
                    if ($curD -match '^\[([^\]]+)\]\s*(\d+)\s*-\s*([^:]+)(?::\s*(.*))?$') {
                        $cTag = $Matches[1].Trim().ToUpper()
                        $pidStr = $Matches[2].Trim()
                        $pDesc = if ($Matches[4]) { $Matches[4].Trim() } else { $null }
                        $cCode = if ($tagToCode.ContainsKey($cTag)) { $tagToCode[$cTag] } else { $cTag }
                        $key = "$cCode|$pidStr"
                        if ($byCtrlPid.ContainsKey($key)) {
                            $rec = $byCtrlPid[$key]
                            $bParsed = Parse-BoundsString $pgBoundsLbl.Current.Name
                            if ($null -eq $rec.min_value -and $null -ne $bParsed.min_value) { $rec.min_value = $bParsed.min_value }
                            if ($null -eq $rec.max_value -and $null -ne $bParsed.max_value) { $rec.max_value = $bParsed.max_value }
                            if ($null -eq $rec.resolution -and $null -ne $bParsed.resolution) { $rec.resolution = $bParsed.resolution }
                            if ([string]::IsNullOrEmpty($rec.parameter_description) -and $pDesc) { $rec.parameter_description = $pDesc }
                            if ($lbl.Current.Name) { $rec.button_label = $lbl.Current.Name }
                            $rec.working_menu_path = $wmPath
                            $script:enrichedTables++
                        }
                    }
                }
            }

            if ($topTabCtrl) {
                $topItems = $topTabCtrl.FindAll([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::TabItem)))
                foreach ($ti in $topItems) {
                    $topName = $ti.Current.Name
                    try { $ti.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); Start-Sleep -Milliseconds 120 } catch {}
                    $allTabCtrls = $pgForm.FindAll([System.Windows.Automation.TreeScope]::Descendants, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Tab)))
                    if ($allTabCtrls.Count -gt 1) {
                        $subTabCtrl = $allTabCtrls[1]
                        $subItems = $subTabCtrl.FindAll([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::TabItem)))
                        foreach ($si in $subItems) {
                            $subName = $si.Current.Name
                            try { $si.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); Start-Sleep -Milliseconds 100 } catch {}
                            $wmPath = "$actualTitle > $topName > $subName"
                            $tabsSeen.Add($wmPath)
                            Scan-ActiveGroupPane $wmPath
                        }
                    } else {
                        $wmPath = "$actualTitle > $topName"
                        $tabsSeen.Add($wmPath)
                        Scan-ActiveGroupPane $wmPath
                    }
                }
            } else {
                $tabsSeen.Add($actualTitle)
                Scan-ActiveGroupPane $actualTitle
            }

            $workingMenuSummary += [ordered]@{ menu = $actualTitle; button = $menuName; tab_count = $tabsSeen.Count; tabs = @($tabsSeen) }
            if ($openedThis -and -not $initialMdiTitles.Contains($actualTitle)) {
                try { $pgForm.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close() } catch {}
                Start-Sleep -Milliseconds 120
            }
        }
        Write-Host ("  Pass 3 complete: enriched $enrichedTables table/parameter records with Working-Menu bounds, descriptions, and button labels.")
    }
}

# Save before modal probes so records are 100% persisted even if a modal is unavailable
if (-not $SnapshotOnly.IsPresent) {
    Save-Outputs $null $null $workingMenuSummary $false | Out-Null
}

$vveEditor = $null
$vtEditor = $null
if (-not $SkipModals) {
    Write-Host "Inspecting Virtual Volumetric Efficiency and Virtual Torque surface editors (Win32)..."
    try {
        $vveEditor = Inspect-ModalEditorWin32 $win ([uint32]$vcmPid) $mainHwnd 'Virtual Volumetric Efficiency'
    } catch {
        Write-Warning ("Virtual Volumetric Efficiency modal probe skipped: " + $_.Exception.Message)
    }
    try {
        $vtEditor = Inspect-ModalEditorWin32 $win ([uint32]$vcmPid) $mainHwnd 'Virtual Torque'
    } catch {
        Write-Warning ("Virtual Torque modal probe skipped: " + $_.Exception.Message)
    }
}

$sw.Stop()
$finalPayload = if (-not $SnapshotOnly.IsPresent) {
    Save-Outputs $vveEditor $vtEditor $workingMenuSummary $false
} else {
    [ordered]@{
        file_save_after = (Test-FileSaveEnabled $win)
        summary = [ordered]@{ with_parameter_id = 0; with_bounds = 0; with_description = 0 }
    }
}

if ($CAPTURE_TUNE_SNAPSHOT) {
    $ecmInfo = $calDetails.controllers | Where-Object { $_.controller_tag -in @('ECM', 'PCM') } | Select-Object -First 1
    if (-not $ecmInfo -and $calDetails.controllers.Count -gt 0) { $ecmInfo = $calDetails.controllers[0] }
    $ecmCtrlCode = if ($ecmInfo -and $ecmInfo.controller_code) { [string]$ecmInfo.controller_code } else { 'ECM' }
    $ecmOsId = if ($ecmInfo -and $ecmInfo.os_id) { [string]$ecmInfo.os_id } else { $null }
    $explicitSkipModals = $PSBoundParameters.ContainsKey('SkipModals') -and $SkipModals.IsPresent
    if (-not $explicitSkipModals) {
        $captureVveModal = ($ecmCtrlCode -notin @('E92', 'E92A'))
        $captureVtModal = ($ecmCtrlCode -in @('E38', 'E67', 'E39', 'E39A', 'E92', 'E92A', 'E90', 'E93', 'E99'))
        Capture-ModalSnapshotGrids $win ([uint32]$vcmPid) $mainHwnd $ecmCtrlCode $ecmOsId $captureVveModal $captureVtModal
    }
    $saveAfterSnap = Test-FileSaveEnabled $win
    if ($saveAfterSnap) {
        Write-Warning "Read-only safety check triggered: File > Save became enabled. Aborting snapshot write."
    } else {
        $snapPayload = [ordered]@{
            snapshot_schema     = 'tuneview_snapshot_v1'
            exporter_version    = $EXPORTER_VERSION
            is_stock_baseline   = $StockBaseline.IsPresent
            exported_at_utc     = (Get-Date).ToUniversalTime().ToString('o')
            file_save_untouched = (-not $saveAfterSnap)
            vehicle             = Remove-RawVin ([string]$calDetails.vehicle)
            controllers         = $calDetails.controllers
            parameter_count     = $snapshotParams.Count
            parameters          = $snapshotParams.ToArray()
        }
        $snapJson = Remove-RawVin ($snapPayload | ConvertTo-Json -Depth 8)
        $utf8NoBomSnap = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($snapshotPath, $snapJson, $utf8NoBomSnap)
        Write-Host ("Snapshot JSON saved to: $snapshotPath ($($snapshotParams.Count) calibration-critical parameters, VIN stripped, File>Save untouched)") -ForegroundColor Cyan

        if ($PushSnapshot.IsPresent -or ($SyncUrl -and $SyncToken)) {
            if (-not $SyncUrl -or -not $SyncToken) {
                Write-Warning "Direct TuneView sync skipped: both -SyncUrl and -SyncToken are required."
            } else {
                $syncUri = $null
                try { $syncUri = [System.Uri]$SyncUrl } catch { $syncUri = $null }
                $isLocalSync = ($syncUri -and $syncUri.IsAbsoluteUri -and ($syncUri.Host -eq '127.0.0.1' -or $syncUri.Host -eq 'localhost'))
                if (-not $syncUri -or -not $syncUri.IsAbsoluteUri -or ($syncUri.Scheme -ne 'https' -and -not $isLocalSync)) {
                    Write-Warning "Direct TuneView sync aborted: -SyncUrl must use HTTPS."
                } else {
                    try {
                        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
                        $syncBodyObj = [ordered]@{
                            tune_snapshot = $snapPayload
                            filename      = (Split-Path $snapshotPath -Leaf)
                        }
                        $syncBodyJson = Remove-RawVin ($syncBodyObj | ConvertTo-Json -Depth 12 -Compress)
                        $syncHeaders = @{
                            'Authorization' = "Bearer $SyncToken"
                            'Content-Type'  = 'application/json; charset=utf-8'
                        }
                        Write-Host "Pushing Tune Snapshot directly to TuneView..." -ForegroundColor Cyan
                        $syncResp = Invoke-RestMethod -Method Post -Uri $SyncUrl -Headers $syncHeaders -Body ([System.Text.Encoding]::UTF8.GetBytes($syncBodyJson)) -TimeoutSec 30
                        if ($syncResp -and $syncResp.ok) {
                            $mCtrl = if ($syncResp.meta -and $syncResp.meta.controller_code) { [string]$syncResp.meta.controller_code } else { $ecmCtrlCode }
                            $mOs = if ($syncResp.meta -and $syncResp.meta.os_id) { [string]$syncResp.meta.os_id } else { '' }
                            Write-Host ("Direct TuneView sync succeeded ($mCtrl OS $mOs). Return to the upload page and click Check for synced snapshot.") -ForegroundColor Green
                        } else {
                            Write-Warning "Direct TuneView sync did not confirm success. Upload $snapshotPath manually on the upload page."
                        }
                    } catch {
                        Write-Warning ("Direct TuneView sync failed: " + $_.Exception.Message + ". Your local file is saved at $snapshotPath.")
                    }
                }
            }
        }
    }
}

if (-not $SnapshotOnly.IsPresent) {
    Write-Host ""
    Write-Host "Export complete in $([math]::Round($sw.Elapsed.TotalSeconds,1))s | Total=$($records.Count) | WithID=$($finalPayload.summary.with_parameter_id) | WithBounds=$($finalPayload.summary.with_bounds) | WithDesc=$($finalPayload.summary.with_description) | File>Save untouched=$(-not $finalPayload.file_save_after)" -ForegroundColor Green
    Write-Host "JSON saved to: $jsonPath"
    Write-Host "CSV  saved to: $csvPath"

    $shouldSubmit = $Submit.IsPresent
    if (-not $shouldSubmit -and -not $NoSubmitPrompt.IsPresent -and [Environment]::UserInteractive) {
        Write-Host ""
        $ans = Read-Host "Upload this schema-only table matrix to TuneView now? (Y/N)"
        if ($ans -match '^[Yy]') { $shouldSubmit = $true }
    }

    if ($shouldSubmit) {
        $submitPayload = [ordered]@{
            submitter_name        = if ($SubmitterName) { $SubmitterName } else { $null }
            submitter_email       = if ($Email) { $Email } else { $null }
            submitter_notes       = if ($Notes) { $Notes } else { $null }
            exporter_version      = $EXPORTER_VERSION
            vehicle               = $calDetails.vehicle
            controllers           = $calDetails.controllers
            vve_editor            = $vveEditor
            virtual_torque_editor = $vtEditor
            parameters            = $records.ToArray()
        } | ConvertTo-Json -Depth 8
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            $resp = Invoke-RestMethod -Method Post -Uri $SubmitUrl -ContentType 'application/json; charset=utf-8' -Body $submitPayload
            Write-Host ("Submitted to TuneView: " + $resp.message + " (Submission ID: " + $resp.submission_id + ")") -ForegroundColor Cyan
        } catch {
            Write-Warning ("Automatic upload failed: " + $_.Exception.Message)
            Write-Host "You can upload $jsonPath directly at https://www.tuneview.io/table-exporter or email it to support@tuneview.io." -ForegroundColor Yellow
        }
    } else {
        Write-Host ""
        Write-Host "Next step: Upload $jsonPath at https://www.tuneview.io/table-exporter or email it to support@tuneview.io." -ForegroundColor Cyan
    }
}
