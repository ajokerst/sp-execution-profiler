<#
.SYNOPSIS
  SP Execution Profiler: a Windows GUI that runs an Azure SQL Database stored procedure and profiles it.

.DESCRIPTION
  Workflow
    1. Sign in to Azure (Microsoft Entra ID)
    2. Choose subscription
    3. Choose Azure SQL server
    4. Choose database
    5. Choose stored procedure
    6. Run with STATISTICS PROFILE / IO / TIME (optional actual plan XML) using typed parameters
    7. View merged results, live execution, script-position progress, live and final plans,
       waits and IO, messages, run history and comparisons, and exports

  The procedure really runs. Read the safety notes in README.md before using it on data you care about.

  Requires Windows PowerShell 5.1 (WinForms charting is not available in PowerShell 7).

.PARAMETER TenantId
  Optional Microsoft Entra tenant ID or domain to sign in to. Leave it out to use your default tenant.

.EXAMPLE
  .\SP-ExecutionProfiler.ps1

.EXAMPLE
  .\SP-ExecutionProfiler.ps1 -TenantId contoso.onmicrosoft.com
#>
param(
    [string]$TenantId = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

try {
    Import-Module Az.Accounts -ErrorAction Stop
    Import-Module Az.Sql -ErrorAction Stop
}
catch {
    Write-Host "Error importing required modules: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
Add-Type -AssemblyName System.IO.Compression.FileSystem

# LoadWithPartialName returns $null (it does not throw) when the assembly is missing,
# so the result has to be checked explicitly.
$script:ChartingAvailable = $false
try {
    $chartAsm = [Reflection.Assembly]::LoadWithPartialName('System.Windows.Forms.DataVisualization')
    if ($null -ne $chartAsm) { $script:ChartingAvailable = $true }
    else { Write-Host 'WARNING: Charting assembly not available. Charts will be disabled.' -ForegroundColor Yellow }
}
catch {
    Write-Host 'WARNING: Charting assembly not available. Charts will be disabled.' -ForegroundColor Yellow
}

[System.Windows.Forms.Application]::EnableVisualStyles()

# Compiled helper for building TSV/CSV text. Formatting every cell through a PowerShell function is very
# slow on large result sets (this was the long pause before the diagnostic bundle saved). If compiling
# fails (e.g. policy blocks csc.exe), the PowerShell implementation in ConvertTo-DelimitedText is used.
$script:FastTextAvailable = $false
try {
    if (-not ('SPProfilerFastText' -as [type])) {
        Add-Type -ReferencedAssemblies System.Data, System.Xml -TypeDefinition @'
using System;
using System.Collections;
using System.Data;
using System.Globalization;
using System.Text;
public static class SPProfilerFastText
{
    // Collapse each run of CR/LF characters into one space (same result as -replace '[\r\n]+', ' ').
    private static string CollapseNewLines(string s)
    {
        if (s.IndexOf('\r') < 0 && s.IndexOf('\n') < 0) return s;
        StringBuilder b = new StringBuilder(s.Length);
        bool inRun = false;
        foreach (char ch in s)
        {
            if (ch == '\r' || ch == '\n') { if (!inRun) { b.Append(' '); inRun = true; } }
            else { b.Append(ch); inRun = false; }
        }
        return b.ToString();
    }
    public static string FormatCell(object value, bool tab)
    {
        if (value == null || value == DBNull.Value) return "";
        string s = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
        s = CollapseNewLines(s);
        if (tab) return s.Replace('\t', ' ');
        bool quote = s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 ||
                     (s.Length > 0 && (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[s.Length - 1])));
        return quote ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;
    }
    public static string TableToDelimited(DataTable table, bool tab)
    {
        string sep = tab ? "\t" : ",";
        StringBuilder sb = new StringBuilder();
        for (int c = 0; c < table.Columns.Count; c++) { if (c > 0) sb.Append(sep); sb.Append(FormatCell(table.Columns[c].ColumnName, tab)); }
        sb.Append("\r\n");
        foreach (DataRow row in table.Rows)
        {
            for (int c = 0; c < table.Columns.Count; c++) { if (c > 0) sb.Append(sep); sb.Append(FormatCell(row[c], tab)); }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }
    public static string RowsToDelimited(IEnumerable rows, string[] columns, bool tab)
    {
        string sep = tab ? "\t" : ",";
        StringBuilder sb = new StringBuilder();
        for (int c = 0; c < columns.Length; c++) { if (c > 0) sb.Append(sep); sb.Append(FormatCell(columns[c], tab)); }
        sb.Append("\r\n");
        foreach (object o in rows)
        {
            IDictionary d = o as IDictionary;
            for (int c = 0; c < columns.Length; c++)
            {
                if (c > 0) sb.Append(sep);
                object v = (d != null && d.Contains(columns[c])) ? d[columns[c]] : null;
                sb.Append(FormatCell(v, tab));
            }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }
}
'@
    }
    $script:FastTextAvailable = $true
}
catch {
    Write-Host ("WARNING: fast export helper could not be compiled ({0}); exports use the slower PowerShell path." -f $_.Exception.Message) -ForegroundColor Yellow
}

# ----- Constants -----
$script:TenantId               = $TenantId   # empty = the account's default tenant
$script:AppDataRoot            = Join-Path $env:APPDATA 'SPProfiler'
$script:HistoryFolder          = Join-Path $script:AppDataRoot 'history'
$script:ParamSetsFile          = Join-Path $script:AppDataRoot 'paramsets.json'
$script:LastRunSetName         = '(last run)'
$script:CommandTimeoutSeconds  = 43200
$script:MaxActualPlans         = 250
$script:CancelRetrySeconds     = 3
$script:KillDelaySeconds       = 8
$script:LivePlanRefreshSeconds = 5
$script:QpVersion              = '2.6.1'
$script:MaxMessagesChars       = 2000000

$script:SessionStamp = Get-Date -Format 'yyyyMMddHHmmss'
$script:DiagFolder = Join-Path $env:TEMP "SPProfilerDiag_$script:SessionStamp"
$null = New-Item -ItemType Directory -Path $script:DiagFolder -Force
$script:DiagLogFile = Join-Path $script:DiagFolder 'session.log'
try { $null = New-Item -ItemType Directory -Path $script:HistoryFolder -Force } catch {}
try { Start-Transcript -Path (Join-Path $script:DiagFolder 'transcript.txt') -Force | Out-Null } catch {}

$script:State = @{
    Context            = $null
    Subscription       = $null
    Server             = $null
    Database           = $null
    Subscriptions      = @()
    Servers            = @()
    Databases          = @()
    Procedures         = @()      # display names "schema.name"
    ProcMap            = @{}      # display name -> @{ ObjectId; Quoted }
    SelectedProcedure  = $null
    ParamLoadFailed    = $false
    RollbackOutcome    = $null    # Confirmed / Unverified / Incomplete for rollback-mode runs
    SuppressEvents     = $false
    ProfileInProgress  = $false
    ProfileResults     = $null
    BackgroundRunspace = $null
    BackgroundPower    = $null
    ProgressToken      = $null    # synchronized hashtable shared with the background runspaces
    LastLoginTime      = $null
    LastPlanXml        = $null    # best plan available (final actual > live > cached)
    LastPlanKind       = $null
    LastPlanFilePath   = $null
    LastLivePlanXml    = $null
    LastActualPlanXml  = $null
    LivePlanDirty      = $false
    LiveStatsTable     = $null
    LiveSamplesRaw     = [System.Collections.Generic.List[hashtable]]::new()
    ProfileStartTime   = $null
    ProfileEndTime     = $null
    MonitorRunspace    = $null
    MonitorPower       = $null
    RunInfo            = $null    # snapshot of what was run (server/db/proc/params) taken at Run time
    RunStatus          = $null
    RunTotals          = $null
    RunTotalsError     = $null
    WaitStats          = @()
    WaitStatsError     = $null
    OutputValues       = $null
    ProcResultSets     = @()
    IoTotals           = @{}      # table name -> @{ 'scan count'=..; 'logical reads'=..; ... }
    CompileTotals      = @{ CpuMs = 0; ElapsedMs = 0; Count = 0; LastHeader = '' }
    PositionHighWater  = 0.0
    PositionText       = ''
    PositionLast       = $null    # @{ Line; Total; Pct } of the last sample inside the profiled proc
    LastMonitorSample  = $null
    LastHistoryRecord  = $null
    KillJobs           = [System.Collections.Generic.List[hashtable]]::new()
    ChartControls      = [System.Collections.Generic.List[object]]::new()
}

# ----- Control references (StrictMode needs every one declared up front) -----
$script:Form = $null
$script:rtbLog = $null
$script:txtLogFind = $null
$script:cbSubscription = $null
$script:cbServer = $null
$script:cbDatabase = $null
$script:cbProcedure = $null
$script:txtProcFilter = $null
$script:lblProcCount = $null
$script:btnRefreshSub = $null
$script:btnRefreshServer = $null
$script:btnRefreshDb = $null
$script:btnRefreshProc = $null
$script:dgvParameters = $null
$script:cbParamSets = $null
$script:btnSaveParamSet = $null
$script:btnDeleteParamSet = $null
$script:chkRollback = $null
$script:chkActualPlan = $null
$script:btnLogin = $null
$script:lblLoginStatus = $null
$script:btnRunProfile = $null
$script:btnStopProfile = $null
$script:progressBar = $null
$script:lblStatus = $null
$script:dgvResults = $null
$script:tabResults = $null
$script:tabPlan = $null
$script:panelCharts = $null
$script:ProgressTimer = $null
$script:LoginTimer = $null
$script:dgvLiveExecution = $null
$script:lblStmtCaption = $null
$script:txtCurrentStmt = $null
$script:lblCurrentStmtStatus = $null
$script:txtLivePlan = $null
$script:lblLivePlan = $null
$script:btnCapturePlan = $null
$script:btnViewGraphicalPlan = $null
$script:lblRunTotals = $null
$script:dgvWaits = $null
$script:dgvIo = $null
$script:rtbMessages = $null
$script:dgvHistory = $null
$script:chkHistoryThisProc = $null
$script:ssUser = $null
$script:ssSub = $null
$script:ssServer = $null
$script:ssDb = $null
$script:ssRun = $null
$script:splitOuter = $null
$script:splitMain = $null
$script:BusyForm = $null
$script:BusyLabel = $null
$script:BusyBar = $null

function Write-FileLine {
    param([string]$Text)
    try { Add-Content -Path $script:DiagLogFile -Value $Text -Encoding UTF8 } catch {}
}

function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','SUCCESS','WARN','ERROR','DEBUG')]
        [string]$Level = 'INFO'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
    $line = "[$timestamp] [$Level] $Message"
    Write-FileLine $line

    if (-not $script:rtbLog) {
        Write-Host $line
        return
    }

    # Level colors come from the active theme (see the Theme section; light = original colors).
    $logPal = if ($script:DarkMode) { $script:LogColorsDark } else { $script:LogColorsLight }
    if ($null -eq $logPal) { $color = [System.Drawing.Color]::FromArgb(50, 50, 50) }
    elseif ($logPal.ContainsKey([string]$Level)) { $color = $logPal[[string]$Level] }
    else { $color = $logPal['DEFAULT'] }

    try {
        $script:rtbLog.SelectionStart = $script:rtbLog.TextLength
        $script:rtbLog.SelectionLength = 0
        $script:rtbLog.SelectionColor = $color
        $script:rtbLog.AppendText($line + "`r`n")
        $script:rtbLog.SelectionColor = $script:rtbLog.ForeColor
        $script:rtbLog.ScrollToCaret()
        # Refresh repaints just the log box; DoEvents was removed because it re-entered timer ticks.
        $script:rtbLog.Refresh()
    }
    catch {
        Write-Host $line
    }
}

function Show-ErrorDialog {
    param([string]$Message)
    [System.Windows.Forms.MessageBox]::Show($Message, 'SP Execution Profiler', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
}

function Show-InfoDialog {
    param([string]$Message)
    [System.Windows.Forms.MessageBox]::Show($Message, 'SP Execution Profiler', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
}

function Write-DebugError {
    param(
        [Parameter(Mandatory = $true)][System.Management.Automation.ErrorRecord]$ErrorRecord,
        [string]$Context = 'Unhandled'
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("===== ERROR BEGIN: $Context =====")
    try { $lines.Add("Time: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff')") } catch {}
    try { $lines.Add("Message: $($ErrorRecord.Exception.Message)") } catch {}
    try { $lines.Add("Type: $($ErrorRecord.Exception.GetType().FullName)") } catch {}
    try { $lines.Add("Line: $($ErrorRecord.InvocationInfo.Line)") } catch {}
    try { $lines.Add("StackTrace: $($ErrorRecord.ScriptStackTrace)") } catch {}
    $lines.Add('===== ERROR END =====')

    foreach ($line in $lines) { Write-Log $line 'ERROR' }
}

function Convert-SecureStringToPlainText {
    param([Parameter(Mandatory = $true)][System.Security.SecureString]$SecureString)
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
    try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
    finally {
        if ($bstr -ne [IntPtr]::Zero) {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        }
    }
}

function Get-PlainTextToken {
    param([Parameter(Mandatory = $true)][object]$TokenObject)
    if ($null -eq $TokenObject) { throw 'Token object is null.' }
    if ($TokenObject -is [System.Security.SecureString]) { return (Convert-SecureStringToPlainText -SecureString $TokenObject) }
    return [string]$TokenObject
}

function Get-SqlAccessToken {
    try {
        Write-Log 'Getting SQL access token (Get-AzAccessToken)...' 'DEBUG'
        $swTok = [Diagnostics.Stopwatch]::StartNew()
        $tokenObj = (Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
        Write-Log ("SQL access token acquired ({0:N0} ms)." -f $swTok.ElapsedMilliseconds) 'DEBUG'
        $plainToken = Get-PlainTextToken -TokenObject $tokenObj
        if ([string]::IsNullOrWhiteSpace($plainToken)) { throw 'Received empty or null token from Azure AD.' }
        return $plainToken
    }
    catch {
        Write-Log ("Failed to acquire SQL access token: {0}" -f $_.Exception.Message) 'ERROR'
        throw "Failed to acquire Azure AD token for SQL.`n$($_.Exception.Message)"
    }
}

function Format-Duration {
    param([long]$Milliseconds)
    if ($Milliseconds -lt 0) { $Milliseconds = 0 }
    $ts = [TimeSpan]::FromMilliseconds($Milliseconds)
    if ($ts.TotalHours -ge 1) {
        return ('{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds)
    }
    return ('{0:00}:{1:00}' -f $ts.Minutes, $ts.Seconds)
}

function Get-WaitTypeExplanation {
    param(
        [string]$WaitType,
        [int]$BlockingSpid,
        [int]$Dop,
        [string]$Status
    )
    if ($Status -eq 'rollback') { return 'Rolling back after KILL — do not interrupt' }
    if ($BlockingSpid -gt 0)    { return "Blocked by SPID $BlockingSpid — waiting for lock to be released" }
    $dopSuffix = if ($Dop -gt 1) { " | parallel plan DOP $Dop" } else { '' }
    if ([string]::IsNullOrWhiteSpace($WaitType)) {
        if ($Status -eq 'running') { return "Actively running on CPU$dopSuffix" }
        return $Status
    }
    $text = switch -Wildcard ($WaitType) {
        'ASYNC_NETWORK_IO'   { 'Client is reading results (network backpressure — normal during large result sets)' }
        'PAGEIOLATCH_SH'     { 'Reading data pages from disk (shared latch)' }
        'PAGEIOLATCH_EX'     { 'Reading or writing data pages from disk (exclusive latch)' }
        'PAGEIOLATCH_UP'     { 'Reading data pages from disk (update latch)' }
        'PAGEIOLATCH_*'      { 'I/O latch — reading/writing pages from storage' }
        'PAGELATCH_*'        { 'Contention on an in-memory data page (hot page)' }
        'LCK_M_S'            { 'Waiting for a shared (read) lock' }
        'LCK_M_X'            { 'Waiting for an exclusive (write) lock' }
        'LCK_M_U'            { 'Waiting for an update lock' }
        'LCK_M_*'            { 'Waiting for a row/table/object lock' }
        'WRITELOG'           { 'Waiting for transaction log to flush to disk' }
        'CXPACKET'           { 'Parallel thread synchronization (normal for parallel queries)' }
        'CXCONSUMER'         { 'Parallel consumer waiting for producer thread' }
        'CXSYNC_*'           { 'Parallel thread barrier synchronization' }
        'RESOURCE_SEMAPHORE' { 'Waiting for memory grant (query needs more RAM than available)' }
        'SOS_SCHEDULER_YIELD'{ 'Voluntarily yielding CPU to allow other sessions to run' }
        'SLEEP_TASK'         { 'Worker sleeping between retries or batch delimiters' }
        'IO_COMPLETION'      { 'Waiting for an asynchronous I/O to complete' }
        'NETWORK_IO'         { 'Waiting on a network send/receive operation' }
        'OLEDB'              { 'Waiting for linked server or OLEDB provider response' }
        'WAIT_XTP_*'         { 'In-Memory OLTP (Hekaton) operation in progress' }
        'DBMIRROR_*'         { 'Database mirroring or log shipping wait' }
        'HADR_*'             { 'Always On Availability Group synchronization wait' }
        'BROKER_*'           { 'Service Broker message queue wait' }
        default              { "Wait: $WaitType" }
    }
    return "$text$dopSuffix"
}

# Step 1 visual state: green button + "Connected to Azure as ..." when signed in.
function Set-LoginState {
    param([bool]$Connected, [string]$Account, [switch]$Failed)
    try {
        if ($null -eq $script:btnLogin -or $null -eq $script:lblLoginStatus) { return }
        if ($Connected) {
            $script:btnLogin.BackColor = [System.Drawing.Color]::FromArgb(22, 128, 61)
            $script:LoginStatusBaseColor = [System.Drawing.Color]::ForestGreen
            $script:lblLoginStatus.ForeColor = Get-ThemedFore $script:LoginStatusBaseColor
            $script:lblLoginStatus.Text = 'Connected to Azure as ' + $Account
        }
        else {
            $script:btnLogin.BackColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
            if ($Failed) {
                $script:LoginStatusBaseColor = [System.Drawing.Color]::Firebrick
                $script:lblLoginStatus.ForeColor = Get-ThemedFore $script:LoginStatusBaseColor
                $script:lblLoginStatus.Text = 'Sign-in failed. See the log.'
            }
            else {
                $script:LoginStatusBaseColor = [System.Drawing.Color]::DimGray
                $script:lblLoginStatus.ForeColor = Get-ThemedFore $script:LoginStatusBaseColor
                $script:lblLoginStatus.Text = 'Not connected'
            }
        }
    }
    catch { Write-DebugError $_ 'Set-LoginState' }
}


# ===== Connection strings =====
# Built with SqlConnectionStringBuilder so server/database names are escaped correctly.
function Get-ConnStr {
    param(
        [Parameter(Mandatory = $true)]$Server,
        [Parameter(Mandatory = $true)]$Database,
        [string]$AppName = 'SPProfiler_Meta',
        [switch]$NoPooling,
        [int]$ConnectTimeout = 15
    )
    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $b['Data Source']            = "tcp:$($Server.FullyQualifiedDomainName),1433"
    $b['Initial Catalog']        = [string]$Database.DatabaseName
    $b['Encrypt']                = $true
    $b['TrustServerCertificate'] = $false
    $b['Connect Timeout']        = $ConnectTimeout
    $b['Application Name']       = $AppName
    $b['Pooling']                = (-not $NoPooling)
    return $b.ConnectionString
}

# Dedicated connection string for the background monitor loop: non-pooled with a short connect
# timeout, so it never competes with (or is starved by) the long-running profile connection.
function Get-MonitorConnStr {
    param([Parameter(Mandatory = $true)]$Server, [Parameter(Mandatory = $true)]$Database)
    Get-ConnStr -Server $Server -Database $Database -AppName 'SPProfiler_Monitor' -NoPooling -ConnectTimeout 5
}

function Get-SafeFileName {
    param([AllowNull()][string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return 'Unknown' }
    return ($Name -replace '[^A-Za-z0-9_.-]', '_')
}

# ===== Live execution grid =====
function Ensure-LiveStatsTable {
    if ($null -eq $script:State.LiveStatsTable) {
        $dt = New-Object System.Data.DataTable
        foreach ($c in @('Time', 'SPID', "What's Happening", 'Line', 'Script %', 'Status', 'Wait Type', 'Blocked By',
                         'Elapsed', 'CPU Used', 'Logical Reads', 'Disk Reads', 'Writes', 'Rows', 'Mem MB', 'DOP', 'DMV %')) {
            [void]$dt.Columns.Add($c, [string])
        }
        $script:State.LiveStatsTable = $dt
    }
}

function Reset-LiveViews {
    Ensure-LiveStatsTable
    $script:State.LiveStatsTable.Rows.Clear()
    $script:State.LiveSamplesRaw = [System.Collections.Generic.List[hashtable]]::new()
    $script:State.PositionHighWater = 0.0
    $script:State.PositionText = ''
    $script:State.LastMonitorSample = $null
    $script:State.PositionLast = $null
    if ($script:dgvLiveExecution -and $null -eq $script:dgvLiveExecution.DataSource) {
        $script:dgvLiveExecution.DataSource = $script:State.LiveStatsTable
    }
    if ($script:txtCurrentStmt)       { $script:txtCurrentStmt.Text = '' }
    if ($script:lblStmtCaption)       { $script:lblStmtCaption.Text = 'Currently Executing Statement' }
    if ($script:lblCurrentStmtStatus) { $script:lblCurrentStmtStatus.Text = 'Waiting for query to start...' }
    if ($script:txtLivePlan)          { $script:txtLivePlan.Text = '' }
    if ($script:lblLivePlan)          { $script:lblLivePlan.Text = 'No plan yet. A live plan appears automatically while the query runs.' }
    if ($script:rtbMessages)          { $script:rtbMessages.Clear() }
    if ($script:lblRunTotals)         { $script:lblRunTotals.Text = 'Run in progress...' }
    if ($script:dgvWaits)             { $script:dgvWaits.DataSource = $null }
    if ($script:dgvIo)                { $script:dgvIo.DataSource = $null }
}

# Sample = hashtable produced by the monitor runspace (see $script:MonitorScript).
function Add-LiveExecutionRow {
    param([Parameter(Mandatory = $true)][hashtable]$Sample)

    Ensure-LiveStatsTable
    $s = $Sample
    $explanation = Get-WaitTypeExplanation -WaitType ([string]$s['WaitType']) -BlockingSpid ([int]$s['BlockingSpid']) -Dop ([int]$s['Dop']) -Status ([string]$s['Status'])
    $sampleTime = if ($s['AsOf']) { ([datetime]$s['AsOf']).ToLocalTime() } else { Get-Date }
    $inTarget = [bool]$s['InTargetProc']
    $lineText = ''
    $pctText = ''
    if ($inTarget -and [int]$s['TotalLines'] -gt 0) {
        $lineText = '{0}/{1}' -f $s['CurrentLine'], $s['TotalLines']
        $pctText = '{0:N1}' -f [double]$s['ScriptPct']
        $script:State.PositionLast = @{ Line = [int]$s['CurrentLine']; Total = [int]$s['TotalLines']; Pct = [double]$s['ScriptPct'] }
    }
    else {
        # Not inside the procedure's own text: keep the last known position (marked held) and say why.
        $reason = Get-PositionReason -Sample $s
        $last = $script:State.PositionLast
        if ($null -ne $last) {
            $lineText = '{0}/{1} held: {2}' -f $last['Line'], $last['Total'], $reason
            $pctText = '{0:N1} held' -f [double]$last['Pct']
        }
        else { $lineText = $reason }
    }

    $script:State.LiveSamplesRaw.Add(@{
        Time         = $sampleTime.ToString('yyyy-MM-dd HH:mm:ss')
        SPID         = $s['SessionId']
        Status       = $s['Status']
        WaitType     = $s['WaitType']
        BlockingSpid = $s['BlockingSpid']
        CpuMs        = $s['CpuMs']
        ElapsedMs    = $s['ElapsedMs']
        Reads        = $s['Reads']
        LogicalReads = $s['LogicalReads']
        Writes       = $s['Writes']
        RowCount     = $s['RowCount']
        MemoryMB     = $s['MemoryMB']
        Dop          = $s['Dop']
        PctComplete  = $s['PercentComplete']
        CurrentLine  = $s['CurrentLine']
        TotalLines   = $s['TotalLines']
        ScriptPct    = $s['ScriptPct']
        Module       = $s['ModuleName']
        ObjectId     = $s['ObjectId']
        StmtOffset   = $s['StmtOffset']
        TextBytes    = $s['TextBytes']
        CurrentStmt  = $s['CurrentStatement']
    })

    $table = $script:State.LiveStatsTable
    $row = $table.NewRow()
    $row['Time']             = $sampleTime.ToString('HH:mm:ss')
    $row['SPID']             = [string]$s['SessionId']
    $row["What's Happening"] = $explanation
    $row['Line']             = $lineText
    $row['Script %']         = $pctText
    $row['Status']           = [string]$s['Status']
    $row['Wait Type']        = [string]$s['WaitType']
    $row['Blocked By']       = if ([int]$s['BlockingSpid'] -gt 0) { [string]$s['BlockingSpid'] } else { '' }
    $row['Elapsed']          = Format-Duration -Milliseconds ([long]$s['ElapsedMs'])
    $row['CPU Used']         = Format-Duration -Milliseconds ([long]$s['CpuMs'])
    $row['Logical Reads']    = ('{0:N0}' -f [long]$s['LogicalReads'])
    $row['Disk Reads']       = ('{0:N0}' -f [long]$s['Reads'])
    $row['Writes']           = ('{0:N0}' -f [long]$s['Writes'])
    $row['Rows']             = ('{0:N0}' -f [long]$s['RowCount'])
    $row['Mem MB']           = if ([int]$s['MemoryMB'] -gt 0) { [string]$s['MemoryMB'] } else { '' }
    $row['DOP']              = if ([int]$s['Dop'] -gt 1) { [string]$s['Dop'] } else { '' }
    $row['DMV %']            = if ([int]$s['PercentComplete'] -gt 0) { [string]$s['PercentComplete'] } else { '' }

    # The grid stays bound to the DataTable (bound once), so adding a row updates it directly.
    # Only auto-scroll when the user is already looking at the newest rows.
    $grid = $script:dgvLiveExecution
    $follow = $true
    if ($grid -and $grid.RowCount -gt 0) {
        try { $follow = (($grid.FirstDisplayedScrollingRowIndex + $grid.DisplayedRowCount($false)) -ge ($grid.RowCount - 1)) } catch { $follow = $true }
    }
    $table.Rows.Add($row)
    while ($table.Rows.Count -gt 500) { $table.Rows.RemoveAt(0) }
    if ($grid -and $follow -and $grid.RowCount -gt 0) {
        try { $grid.FirstDisplayedScrollingRowIndex = $grid.RowCount - 1 } catch {}
    }

    $stmt = [string]$s['CurrentStatement']
    if ($script:txtCurrentStmt -and -not [string]::IsNullOrWhiteSpace($stmt)) {
        $trimmed = $stmt.Trim()
        if ($script:txtCurrentStmt.Text -ne $trimmed) { $script:txtCurrentStmt.Text = $trimmed }
    }
    if ($script:lblCurrentStmtStatus) { $script:lblCurrentStmtStatus.Text = $explanation }
}

# ===== Script-position progress =====
# Why a sample is not inside the profiled procedure's own text. Each case is checked explicitly
# from what SQL Server returned (see the ObjectId / TextBytes / Module columns in live_samples.csv).
function Get-PositionReason {
    param([Parameter(Mandatory = $true)][hashtable]$Sample)
    $module = [string]$Sample['ModuleName']
    $stmt = [string]$Sample['CurrentStatement']
    if (-not [string]::IsNullOrWhiteSpace($module)) { return ('in nested module ' + $module) }
    if ([long]$Sample['TextBytes'] -le 0) { return 'SQL Server returned no statement text' }
    if ([int]$Sample['ObjectId'] -gt 0) { return ('in object id {0} (name not visible)' -f $Sample['ObjectId']) }
    if ($stmt -match '__spprofiler_|SET STATISTICS|EXEC @__rc|BEGIN TRANSACTION|ROLLBACK TRANSACTION') { return 'profiler setup / wrap-up' }
    return 'dynamic SQL or ad hoc batch run by the procedure'
}

# Position = statement_start_offset of the running statement / length of the procedure text.
# The bar shows the furthest point reached (high-water mark) so loops don't make it jump backwards.
function Update-PositionProgress {
    param([Parameter(Mandatory = $true)][hashtable]$Sample)

    $hw = [double]$script:State.PositionHighWater
    $text = ''
    if ([bool]$Sample['InTargetProc'] -and [int]$Sample['TotalLines'] -gt 0) {
        $pct = [double]$Sample['ScriptPct']
        if ($pct -gt $hw) { $hw = $pct; $script:State.PositionHighWater = $hw }
        $text = 'Line {0} of {1} ({2:N0}% of script)' -f $Sample['CurrentLine'], $Sample['TotalLines'], $pct
        if (($pct + 0.5) -lt $hw) { $text += (' | looped back, furthest {0:N0}%' -f $hw) }
    }
    else {
        $reason = Get-PositionReason -Sample $Sample
        $last = $script:State.PositionLast
        if ($null -ne $last) { $text = 'Held at line {0} of {1} ({2:N0}%): {3}' -f $last['Line'], $last['Total'], $hw, $reason }
        else { $text = 'Starting... (' + $reason + ')' }
    }
    $script:State.PositionText = $text

    if ($script:progressBar) {
        if ($hw -gt 0) {
            if ($script:progressBar.Style -ne [System.Windows.Forms.ProgressBarStyle]::Continuous) {
                $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
            }
            $script:progressBar.Value = [int][Math]::Max(0, [Math]::Min(100, [Math]::Floor($hw)))
        }
        else {
            $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
            $script:progressBar.MarqueeAnimationSpeed = 25
        }
    }
    if ($script:lblStmtCaption) {
        $script:lblStmtCaption.Text = 'Currently Executing Statement  |  ' + $text
    }
}

# ===== Run button / selection state =====
function Enable-RunButtonIfReady {
    if ($script:State.ProfileInProgress) { return }
    if ($null -ne $script:btnRunProfile) {
        $proc = $script:State.SelectedProcedure
        $ready = ($null -ne $script:State.Server) -and ($null -ne $script:State.Database) -and
                 (-not [string]::IsNullOrWhiteSpace($proc)) -and $script:State.ProcMap.ContainsKey($proc) -and
                 (-not $script:State.ParamLoadFailed)
        $script:btnRunProfile.Enabled = $ready
    }
}

function Set-SelectionLocked {
    param([bool]$Locked)
    $enabled = -not $Locked
    foreach ($c in @($script:btnLogin, $script:cbSubscription, $script:cbServer, $script:cbDatabase, $script:cbProcedure,
                     $script:txtProcFilter, $script:btnRefreshSub, $script:btnRefreshServer, $script:btnRefreshDb,
                     $script:btnRefreshProc, $script:dgvParameters, $script:cbParamSets, $script:btnSaveParamSet,
                     $script:btnDeleteParamSet, $script:chkRollback, $script:chkActualPlan)) {
        if ($null -ne $c) { $c.Enabled = $enabled }
    }
}

function Clear-Downstream {
    param([ValidateSet('Subscription', 'Server', 'Database')][string]$From)
    $script:State.SuppressEvents = $true
    try {
        if ($From -eq 'Subscription') { $script:cbServer.Items.Clear(); $script:State.Server = $null }
        if ($From -in @('Subscription', 'Server')) { $script:cbDatabase.Items.Clear(); $script:State.Database = $null }
        $script:cbProcedure.Items.Clear()
        $script:State.Procedures = @()
        $script:State.ProcMap = @{}
        $script:State.SelectedProcedure = $null
        $script:dgvParameters.Rows.Clear()
        if ($script:cbParamSets) { $script:cbParamSets.Items.Clear() }
        if ($script:lblProcCount) { $script:lblProcCount.Text = '' }
    }
    finally { $script:State.SuppressEvents = $false }
    Enable-RunButtonIfReady
}

function Update-StatusStrip {
    if ($null -eq $script:ssUser) { return }
    try {
        $ctx = $script:State.Context
        $user = '(not signed in)'
        if ($null -ne $ctx) { try { if ($ctx.Account) { $user = [string]$ctx.Account.Id } } catch {} }
        $script:ssUser.Text   = 'User: ' + $user
        $script:ssSub.Text    = 'Subscription: ' + $(if ($script:State.Subscription) { $script:State.Subscription.Name } else { '-' })
        $script:ssServer.Text = 'Server: ' + $(if ($script:State.Server) { $script:State.Server.ServerName } else { '-' })
        $script:ssDb.Text     = 'Database: ' + $(if ($script:State.Database) { $script:State.Database.DatabaseName } else { '-' })
        $ri = $script:State.RunInfo
        if ($script:State.ProfileInProgress -and $null -ne $ri) { $script:ssRun.Text = 'Running: ' + $ri['Procedure'] }
        elseif ($null -ne $ri) { $script:ssRun.Text = ('Last run: {0} ({1})' -f $ri['Procedure'], $script:State.RunStatus) }
        else { $script:ssRun.Text = 'Idle' }
    }
    catch { Write-Log ("Status strip update failed: {0}" -f $_.Exception.Message) 'DEBUG' }
}

# ===== Parameter grid helpers =====
# Cell text rules: blank = omit (use the proc default), NULL = pass NULL,
# 'text' (wrapped in single quotes) = literal text with '' unescaped to ', anything else = the text as typed.
function ConvertFrom-ParamCellText {
    param([AllowNull()][object]$Text)
    if ($null -eq $Text -or $Text -is [System.DBNull]) { return @{ Mode = 'Omit'; Value = $null } }
    $raw = [string]$Text
    if ([string]::IsNullOrWhiteSpace($raw)) { return @{ Mode = 'Omit'; Value = $null } }
    $t = $raw.Trim()
    if ($t -ieq 'NULL') { return @{ Mode = 'Null'; Value = $null } }
    if ($t.Length -ge 2 -and $t.StartsWith("'") -and $t.EndsWith("'")) {
        return @{ Mode = 'Value'; Value = ($t.Substring(1, $t.Length - 2) -replace "''", "'") }
    }
    return @{ Mode = 'Value'; Value = $t }
}

function ConvertTo-ByteArrayFromHex {
    param([Parameter(Mandatory = $true)][string]$Hex)
    $h = $Hex.Trim()
    if ($h -match '^0[xX]') { $h = $h.Substring(2) }
    if (($h.Length % 2) -ne 0 -or $h -notmatch '^[0-9A-Fa-f]*$') {
        throw "Value '$Hex' is not valid hex. Use the form 0x0A1B..."
    }
    $bytes = New-Object byte[] ([int]($h.Length / 2))
    for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($h.Substring($i * 2, 2), 16) }
    return ,$bytes
}

# Returns an array of parameter spec hashtables for the background runspace. Throws on invalid binary input.
function Get-ParameterSpecsFromGrid {
    $specs = New-Object System.Collections.Generic.List[hashtable]
    foreach ($row in $script:dgvParameters.Rows) {
        if ($row.IsNewRow) { continue }
        $meta = $row.Tag
        if ($null -eq $meta -or [bool]$meta['IsTvp']) { continue }
        $name = [string]$row.Cells['ParamName'].Value
        if (-not $name.StartsWith('@')) { $name = '@' + $name }
        $parsed = ConvertFrom-ParamCellText $row.Cells['ParamValue'].Value
        $sysType = [string]$meta['SystemTypeName']
        $spec = @{
            Name        = $name
            Mode        = $parsed['Mode']
            Value       = $parsed['Value']
            IsOutput    = [bool]$meta['IsOutput']
            SqlTypeName = $sysType
            MaxLength   = [int]$meta['MaxLength']
            Precision   = [int]$meta['Precision']
            Scale       = [int]$meta['Scale']
            IsBinary    = ($sysType -in @('binary', 'varbinary', 'image', 'timestamp', 'rowversion'))
            Bytes       = $null
        }
        if ($spec['IsBinary'] -and $spec['Mode'] -eq 'Value') {
            try { $spec['Bytes'] = ConvertTo-ByteArrayFromHex -Hex ([string]$spec['Value']) }
            catch { throw ("Parameter {0}: {1}" -f $name, $_.Exception.Message) }
        }
        $specs.Add($spec)
    }
    return ,$specs.ToArray()
}

function Format-ParamSpecsForDisplay {
    param([AllowNull()][object[]]$Specs)
    if ($null -eq $Specs) { return '' }
    $parts = foreach ($s in $Specs) {
        if ($s['Mode'] -eq 'Omit' -and -not $s['IsOutput']) { continue }
        $v = 'NULL'
        if ($s['Mode'] -eq 'Value') {
            if ($s['IsBinary']) { $v = [string]$s['Value'] } else { $v = "N'" + ([string]$s['Value'] -replace "'", "''") + "'" }
        }
        if ($s['IsOutput']) { "$($s['Name']) = $v OUTPUT" } else { "$($s['Name']) = $v" }
    }
    return (@($parts) -join ', ')
}

function Get-ParamValuesFromGrid {
    $values = @{}
    if ($null -eq $script:dgvParameters) { return $values }
    foreach ($row in $script:dgvParameters.Rows) {
        if ($row.IsNewRow) { continue }
        $meta = $row.Tag
        if ($null -ne $meta -and [bool]$meta['IsTvp']) { continue }
        $name = [string]$row.Cells['ParamName'].Value
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $v = $row.Cells['ParamValue'].Value
        $values[$name] = if ($null -eq $v -or $v -is [System.DBNull]) { '' } else { [string]$v }
    }
    return $values
}

function Set-ParamGridValues {
    param([AllowNull()][hashtable]$Values)
    if ($null -eq $Values -or $null -eq $script:dgvParameters) { return }
    foreach ($row in $script:dgvParameters.Rows) {
        if ($row.IsNewRow) { continue }
        $meta = $row.Tag
        if ($null -ne $meta -and [bool]$meta['IsTvp']) { continue }
        $name = [string]$row.Cells['ParamName'].Value
        if ($Values.ContainsKey($name)) { $row.Cells['ParamValue'].Value = [string]$Values[$name] }
    }
}

# ===== Result analysis helpers =====
function Get-CellDouble {
    param($Row, [string]$Column)
    if (-not $Row.Table.Columns.Contains($Column)) { return 0.0 }
    $v = $Row[$Column]
    if ($null -eq $v -or $v -is [System.DBNull]) { return 0.0 }
    try { return [double]$v } catch { return 0.0 }
}

# Groups profile rows by StmtId. The first row of each profile result set (Exec#) is that
# statement's root row, so no assumption is made about NodeId numbering.
function Get-StatementSummary {
    param([AllowNull()][System.Data.DataTable]$Table)
    # Returns items on the pipeline: callers wrap the call in @() to always get an array.
    if ($null -eq $Table -or $Table.Rows.Count -eq 0) { return }
    if (-not $Table.Columns.Contains('StmtId') -or -not $Table.Columns.Contains('Exec#')) { return }
    $byStmt = @{}
    $lastExec = $null
    foreach ($row in $Table.Rows) {
        $exec = $row['Exec#']
        if ($null -ne $lastExec -and $exec -eq $lastExec) { continue }
        $lastExec = $exec
        $sid = [string]$row['StmtId']
        if (-not $byStmt.ContainsKey($sid)) {
            $text = ''
            if ($Table.Columns.Contains('StmtText')) { $text = ([string]$row['StmtText']).Trim() }
            $byStmt[$sid] = @{ StmtId = $sid; Executions = 0; TotalCost = 0.0; ActualRows = 0.0; EstRows = 0.0; Text = $text }
        }
        $g = $byStmt[$sid]
        $g['Executions'] = [int]$g['Executions'] + 1
        $g['TotalCost']  = [double]$g['TotalCost'] + (Get-CellDouble $row 'TotalSubtreeCost')
        $g['ActualRows'] = [double]$g['ActualRows'] + (Get-CellDouble $row 'Rows')
        $g['EstRows']    = [double]$g['EstRows'] + (Get-CellDouble $row 'EstimateRows')
    }
    $byStmt.Values | Sort-Object -Property @{ Expression = { $n = 0L; if ([long]::TryParse([string]$_['StmtId'], [ref]$n)) { $n } else { [long]::MaxValue } } }
}

function Get-FlagCounts {
    param([AllowNull()][System.Data.DataTable]$Table)
    $counts = @{ Misestimate = 0; Warning = 0; Lookup = 0; Sort = 0; Scan = 0 }
    if ($null -eq $Table -or -not $Table.Columns.Contains('Flags')) { return $counts }
    foreach ($row in $Table.Rows) {
        $f = [string]$row['Flags']
        if ([string]::IsNullOrEmpty($f)) { continue }
        foreach ($k in @('Misestimate', 'Warning', 'Lookup', 'Sort', 'Scan')) {
            if ($f -like "*$k*") { $counts[$k] = [int]$counts[$k] + 1 }
        }
    }
    return $counts
}

# ===== STATISTICS IO / TIME message parsing =====
# IO message example: "Table 'Orders'. Scan count 1, logical reads 123, physical reads 0, page server reads 0, read-ahead reads 0, ..."
# Parsed generically as "<words> <number>" pairs so newer/older message formats both work.
function Update-IoTotalsFromMessage {
    param([AllowNull()][string]$Message, [Parameter(Mandatory = $true)][hashtable]$Totals)
    if ([string]::IsNullOrWhiteSpace($Message)) { return $false }
    $m = [regex]::Match($Message, "^\s*Table '(?<table>[^']+)'\.\s*(?<rest>.*)$", [System.Text.RegularExpressions.RegexOptions]::Singleline)
    if (-not $m.Success) { return $false }
    $table = $m.Groups['table'].Value
    if (-not $Totals.ContainsKey($table)) { $Totals[$table] = @{} }
    $entry = $Totals[$table]
    foreach ($pair in [regex]::Matches($m.Groups['rest'].Value, '(?<k>[A-Za-z][A-Za-z \-]*?)\s+(?<v>\d+)')) {
        $k = $pair.Groups['k'].Value.Trim().ToLowerInvariant()
        $v = [long]$pair.Groups['v'].Value
        if ($entry.ContainsKey($k)) { $entry[$k] = [long]$entry[$k] + $v } else { $entry[$k] = $v }
    }
    return $true
}

# TIME messages arrive as "SQL Server parse and compile time:" / "SQL Server Execution Times:" followed by
# "CPU time = X ms, elapsed time = Y ms." (same message or the next one). Only compile time is totaled;
# execution times are nested per statement and would double count.
function Update-TimeTotalsFromMessage {
    param([AllowNull()][string]$Message, [Parameter(Mandatory = $true)][hashtable]$Totals)
    if ([string]::IsNullOrWhiteSpace($Message)) { return $false }
    $handled = $false
    if ($Message -match 'parse and compile time') { $Totals['LastHeader'] = 'compile'; $handled = $true }
    elseif ($Message -match 'Execution Times') { $Totals['LastHeader'] = 'exec'; $handled = $true }
    $m = [regex]::Match($Message, 'CPU time = (?<cpu>\d+) ms,\s*elapsed time = (?<el>\d+) ms')
    if ($m.Success) {
        if ($Totals['LastHeader'] -eq 'compile') {
            $Totals['CpuMs']     = [long]$Totals['CpuMs'] + [long]$m.Groups['cpu'].Value
            $Totals['ElapsedMs'] = [long]$Totals['ElapsedMs'] + [long]$m.Groups['el'].Value
            $Totals['Count']     = [int]$Totals['Count'] + 1
        }
        $Totals['LastHeader'] = ''
        $handled = $true
    }
    return $handled
}

function Get-IoRows {
    $rows = foreach ($t in @($script:State.IoTotals.Keys)) {
        $e = $script:State.IoTotals[$t]
        $get = { param($k) if ($e.ContainsKey($k)) { [long]$e[$k] } else { 0L } }
        @{
            Table           = [string]$t
            ScanCount       = (& $get 'scan count')
            LogicalReads    = (& $get 'logical reads')
            PhysicalReads   = (& $get 'physical reads')
            ReadAheadReads  = (& $get 'read-ahead reads')
            LobLogicalReads = (& $get 'lob logical reads')
        }
    }
    # Returns items on the pipeline: callers wrap the call in @() to always get an array.
    if ($null -eq $rows) { return }
    @($rows) | Sort-Object -Property @{ Expression = { [long]$_['LogicalReads'] }; Descending = $true }
}

# ===== Plan XML helpers =====
function Format-XmlPretty {
    param([AllowNull()][string]$Xml)
    if ([string]::IsNullOrWhiteSpace($Xml)) { return $Xml }
    try {
        $doc = New-Object System.Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.LoadXml($Xml)
        $sw = New-Object System.IO.StringWriter
        $settings = New-Object System.Xml.XmlWriterSettings
        $settings.Indent = $true
        $settings.IndentChars = '  '
        $settings.OmitXmlDeclaration = $true
        $xw = [System.Xml.XmlWriter]::Create($sw, $settings)
        try { $doc.Save($xw) } finally { $xw.Close() }
        return $sw.ToString()
    }
    catch { return $Xml }
}

# STATISTICS XML returns one ShowPlanXML document per executed statement. Merge the statements
# into one document so a single .sqlplan opens in SSMS with every statement.
function Merge-ShowPlanXml {
    param([AllowNull()][string[]]$Plans)
    if ($null -eq $Plans -or $Plans.Count -eq 0) { return $null }
    if ($Plans.Count -eq 1) { return $Plans[0] }
    $nsUri = 'http://schemas.microsoft.com/sqlserver/2004/07/showplan'
    try {
        $base = New-Object System.Xml.XmlDocument
        $base.XmlResolver = $null
        $base.LoadXml($Plans[0])
        $ns = New-Object System.Xml.XmlNamespaceManager($base.NameTable)
        $ns.AddNamespace('sp', $nsUri)
        $target = $base.SelectSingleNode('//sp:BatchSequence/sp:Batch/sp:Statements', $ns)
        if ($null -eq $target) { return $Plans[0] }
        for ($i = 1; $i -lt $Plans.Count; $i++) {
            try {
                $d = New-Object System.Xml.XmlDocument
                $d.XmlResolver = $null
                $d.LoadXml($Plans[$i])
                $nsD = New-Object System.Xml.XmlNamespaceManager($d.NameTable)
                $nsD.AddNamespace('sp', $nsUri)
                foreach ($stmt in @($d.SelectNodes('//sp:BatchSequence/sp:Batch/sp:Statements/*', $nsD))) {
                    [void]$target.AppendChild($base.ImportNode($stmt, $true))
                }
            }
            catch { }
        }
        return $base.OuterXml
    }
    catch { return $Plans[0] }
}

# ===== Busy indicator (step progress window for long UI-thread work such as the diagnostic bundle) =====
# The work runs on the UI thread, so an animated (marquee) bar could not animate. Instead this shows
# "Step N of M: <what>" with a bar that fills per step, repainted after every step.
function Show-BusyIndicator {
    param([string]$Title, [int]$TotalSteps)
    try {
        Close-BusyIndicator
        $f = New-Object System.Windows.Forms.Form
        $f.Text = $Title
        $f.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedToolWindow
        $f.ControlBox = $false
        $f.ShowInTaskbar = $false
        $f.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
        $f.Size = New-Object System.Drawing.Size(460, 110)
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Location = New-Object System.Drawing.Point(12, 12)
        $lbl.Size = New-Object System.Drawing.Size(420, 20)
        $lbl.Text = 'Starting...'
        $bar = New-Object System.Windows.Forms.ProgressBar
        $bar.Location = New-Object System.Drawing.Point(12, 40)
        $bar.Size = New-Object System.Drawing.Size(420, 20)
        $bar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        $bar.Minimum = 0
        $bar.Maximum = [Math]::Max(1, $TotalSteps)
        $f.Controls.Add($lbl)
        $f.Controls.Add($bar)
        if ($script:DarkMode) { Set-ThemeOnTree $f $true }
        if ($script:Form) {
            $f.Location = New-Object System.Drawing.Point(
                ($script:Form.Left + [int](($script:Form.Width - $f.Width) / 2)),
                ($script:Form.Top + [int](($script:Form.Height - $f.Height) / 2)))
            $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            $script:Form.Enabled = $false
            $f.Show($script:Form)
        }
        else { $f.Show() }
        $script:BusyForm = $f
        $script:BusyLabel = $lbl
        $script:BusyBar = $bar
        $f.Refresh()
    }
    catch { Write-DebugError $_ 'Show-BusyIndicator' }
}

function Update-BusyIndicator {
    param([int]$Step, [string]$Text)
    if ($null -eq $script:BusyForm) { return }
    try {
        $script:BusyLabel.Text = ('Step {0} of {1}: {2}' -f $Step, $script:BusyBar.Maximum, $Text)
        $script:BusyBar.Value = [Math]::Max(0, [Math]::Min($script:BusyBar.Maximum, $Step))
        $script:BusyForm.Refresh()
    }
    catch { Write-DebugError $_ 'Update-BusyIndicator' }
}

function Close-BusyIndicator {
    try {
        if ($null -ne $script:BusyForm) {
            try { $script:BusyForm.Close() } catch {}
            try { $script:BusyForm.Dispose() } catch {}
        }
    }
    finally {
        $script:BusyForm = $null
        $script:BusyLabel = $null
        $script:BusyBar = $null
        if ($script:Form) {
            $script:Form.Enabled = $true
            $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default
            try { $script:Form.Activate() } catch {}
        }
    }
}

function Invoke-AzureLogin {
    $tokenMaxAgeMinutes = 60
    Write-Log 'Starting Azure login...' 'INFO'
    try {
        $context         = Get-AzContext -ErrorAction SilentlyContinue
        $lastLogin       = $script:State.LastLoginTime
        $tokenAgeMinutes = if ($lastLogin) { ([datetime]::UtcNow - $lastLogin).TotalMinutes } else { $null }
        $needsFreshLogin = (-not $context -or -not $context.Account -or $null -eq $tokenAgeMinutes -or $tokenAgeMinutes -ge $tokenMaxAgeMinutes)

        if ($needsFreshLogin) {
            $ageDesc = if ($null -eq $tokenAgeMinutes) { 'no cached token' } else { ('{0:N0} min old' -f $tokenAgeMinutes) }
            Write-Log ("Token is {0} (max {1} min) — launching browser login..." -f $ageDesc, $tokenMaxAgeMinutes) 'INFO'
            Write-Log 'After signing in, your browser may show a brief localhost error page — that is normal and can be closed.' 'INFO'

            # Run Connect-AzAccount in a background runspace so the UI does not freeze
            $syncHash = [hashtable]::Synchronized(@{ Done = $false; Success = $false; Error = $null; Account = $null })
            $tenantId = $script:TenantId

            $runspace = [RunspaceFactory]::CreateRunspace($Host)
            $runspace.Open()
            $ps = [PowerShell]::Create()
            $ps.Runspace = $runspace
            [void]$ps.AddScript({
                param($SyncHash, $TenantId)
                try {
                    Import-Module Az.Accounts -ErrorAction Stop
                    $connect = @{ ErrorAction = 'Stop' }
                    if ($TenantId) { $connect['TenantId'] = $TenantId }
                    Connect-AzAccount @connect | Out-Null
                    $ctx = Get-AzContext -ErrorAction Stop
                    $SyncHash.Account  = $ctx.Account.Id
                    $SyncHash.Success  = $true
                } catch {
                    $SyncHash.Error    = $_.Exception.Message
                    $SyncHash.Success  = $false
                } finally {
                    $SyncHash.Done     = $true
                }
            })
            [void]$ps.AddParameter('SyncHash', $syncHash)
            [void]$ps.AddParameter('TenantId', $tenantId)

            $asyncResult = $ps.BeginInvoke()

            if ($null -ne $script:LoginTimer) { try { $script:LoginTimer.Stop() } catch {} }
            $script:LoginTimer          = New-Object System.Windows.Forms.Timer
            $script:LoginTimer.Interval = 500
            $script:LoginTimer.Tag      = @{ SyncHash = $syncHash; AsyncResult = $asyncResult; PS = $ps; Runspace = $runspace }
            $script:LoginTimer.Add_Tick({
                $td = $script:LoginTimer.Tag
                $sh = $td.SyncHash
                if (-not $sh.Done) { return }

                $script:LoginTimer.Stop()
                try { $td.PS.EndInvoke($td.AsyncResult) } catch {}
                try { $td.PS.Dispose() } catch {}
                try { $td.Runspace.Close(); $td.Runspace.Dispose() } catch {}

                $script:btnLogin.Enabled = $true

                if ($sh.Success) {
                    $script:State.LastLoginTime = [datetime]::UtcNow
                    $script:State.Context       = Get-AzContext -ErrorAction SilentlyContinue
                    Write-Log ("Successfully connected to Azure as {0}" -f $sh.Account) 'SUCCESS'
                    Set-LoginState -Connected $true -Account ([string]$sh.Account)
                    Invoke-LoadSubscriptions | Out-Null
                    Update-StatusStrip
                } else {
                    Write-Log ("Azure login failed: {0}" -f $sh.Error) 'ERROR'
                    Set-LoginState -Connected $false -Account '' -Failed
                    Show-ErrorDialog ("Azure login failed:`n{0}" -f $sh.Error)
                }
            })

            $script:btnLogin.Enabled  = $false
            $script:lblStatus.Text    = 'Status: Waiting for Azure login...'
            $script:LoginTimer.Start()

        } else {
            Write-Log ("Using cached token ({0:N0} min old, max {1} min)." -f $tokenAgeMinutes, $tokenMaxAgeMinutes) 'INFO'
            $script:State.Context = $context
            Write-Log ("Connected to Azure as {0}" -f $context.Account.Id) 'SUCCESS'
            Set-LoginState -Connected $true -Account ([string]$context.Account.Id)
            Invoke-LoadSubscriptions | Out-Null
            Update-StatusStrip
        }
    }
    catch {
        $script:btnLogin.Enabled = $true
        Write-DebugError $_ 'Invoke-AzureLogin'
        Show-ErrorDialog ("Azure login failed:`n{0}" -f $_.Exception.Message)
    }
}


# Picks the index to select after a list reload: the preferred item if present, otherwise the first item.
# (The first item is selected silently and the next step waits for the user to choose.)
function Get-PreferredIndex {
    param($ComboBox, [string]$PreferName)
    $idx = -1
    if (-not [string]::IsNullOrWhiteSpace($PreferName)) { $idx = $ComboBox.Items.IndexOf($PreferName) }
    if ($idx -lt 0 -and $ComboBox.Items.Count -gt 0) { $idx = 0 }
    return $idx
}

function Invoke-LoadSubscriptions {
    param([string]$PreferName)
    Write-Log 'Loading Azure subscriptions...' 'INFO'
    $script:lblStatus.Text = 'Status: Loading subscriptions...'
    $script:lblStatus.Refresh()
    $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $query = @{ ErrorAction = 'Stop' }
        if ($script:TenantId) { $query['TenantId'] = $script:TenantId }
        $script:State.Subscriptions = @(Get-AzSubscription @query | Sort-Object -Property Name)
        $script:State.SuppressEvents = $true
        try {
            $script:cbSubscription.Items.Clear()
            foreach ($sub in $script:State.Subscriptions) { [void]$script:cbSubscription.Items.Add($sub.Name) }
            if ($script:cbSubscription.Items.Count -gt 0) {
                $script:cbSubscription.SelectedIndex = Get-PreferredIndex -ComboBox $script:cbSubscription -PreferName $PreferName
                $script:State.Subscription = $script:State.Subscriptions[$script:cbSubscription.SelectedIndex]
                $script:lblStatus.Text = 'Status: Subscriptions loaded.'
                return $true
            }
            $script:lblStatus.Text = 'Status: No subscriptions found.'
            return $false
        }
        finally { $script:State.SuppressEvents = $false }
    }
    catch {
        Write-DebugError $_ 'Invoke-LoadSubscriptions'
        Show-ErrorDialog ("Failed to load subscriptions:`n{0}" -f $_.Exception.Message)
        return $false
    }
    finally {
        $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default
        Update-StatusStrip
    }
}

function Invoke-LoadServers {
    param([string]$PreferName)
    if ($null -eq $script:State.Subscription) { return $false }
    Write-Log ("Loading SQL servers for subscription {0}..." -f $script:State.Subscription.Name) 'INFO'
    $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        Write-Log 'Servers: Set-AzContext...' 'DEBUG'
        $setContext = @{ SubscriptionId = $script:State.Subscription.Id; ErrorAction = 'Stop' }
        if ($script:TenantId) { $setContext['TenantId'] = $script:TenantId }
        Set-AzContext @setContext | Out-Null
        Write-Log ("Servers: Set-AzContext done ({0:N0} ms). Calling Get-AzSqlServer..." -f $sw.ElapsedMilliseconds) 'DEBUG'
        $sw.Restart()
        $script:State.Servers = @(Get-AzSqlServer -ErrorAction Stop | Sort-Object -Property ServerName)
        Write-Log ("Servers: Get-AzSqlServer returned {0} server(s) ({1:N0} ms)." -f $script:State.Servers.Count, $sw.ElapsedMilliseconds) 'DEBUG'
        $script:State.SuppressEvents = $true
        try {
            $script:cbServer.Items.Clear()
            foreach ($srv in $script:State.Servers) { [void]$script:cbServer.Items.Add($srv.ServerName) }
            if ($script:cbServer.Items.Count -gt 0) {
                $script:cbServer.SelectedIndex = Get-PreferredIndex -ComboBox $script:cbServer -PreferName $PreferName
                $script:State.Server = $script:State.Servers | Where-Object { $_.ServerName -eq $script:cbServer.SelectedItem } | Select-Object -First 1
                return $true
            }
            return $false
        }
        finally { $script:State.SuppressEvents = $false }
    }
    catch {
        Write-DebugError $_ 'Invoke-LoadServers'
        Show-ErrorDialog ("Failed to load SQL servers:`n{0}" -f $_.Exception.Message)
        return $false
    }
    finally {
        $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default
        Update-StatusStrip
    }
}

function Invoke-LoadDatabases {
    param([string]$PreferName)
    if ($null -eq $script:State.Server) { return $false }
    Write-Log ("Loading databases from server {0}..." -f $script:State.Server.ServerName) 'INFO'
    $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        Write-Log 'Databases: calling Get-AzSqlDatabase...' 'DEBUG'
        $script:State.Databases = @(Get-AzSqlDatabase -ResourceGroupName $script:State.Server.ResourceGroupName -ServerName $script:State.Server.ServerName -ErrorAction Stop | Where-Object { $_.DatabaseName -ne 'master' } | Sort-Object -Property DatabaseName)
        Write-Log ("Databases: Get-AzSqlDatabase returned {0} database(s) ({1:N0} ms)." -f $script:State.Databases.Count, $sw.ElapsedMilliseconds) 'DEBUG'
        $script:State.SuppressEvents = $true
        try {
            $script:cbDatabase.Items.Clear()
            foreach ($db in $script:State.Databases) { [void]$script:cbDatabase.Items.Add($db.DatabaseName) }
            if ($script:cbDatabase.Items.Count -gt 0) {
                $script:cbDatabase.SelectedIndex = Get-PreferredIndex -ComboBox $script:cbDatabase -PreferName $PreferName
                $script:State.Database = $script:State.Databases | Where-Object { $_.DatabaseName -eq $script:cbDatabase.SelectedItem } | Select-Object -First 1
                return $true
            }
            return $false
        }
        finally { $script:State.SuppressEvents = $false }
    }
    catch {
        Write-DebugError $_ 'Invoke-LoadDatabases'
        Show-ErrorDialog ("Failed to load databases:`n{0}" -f $_.Exception.Message)
        return $false
    }
    finally {
        $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default
        Update-StatusStrip
    }
}

# Fills the procedure combo from $script:State.Procedures using the filter box (substring, case-insensitive).
# Returns $true when a procedure ends up selected.
function Update-ProcedureList {
    param([string]$PreferName, [switch]$SelectFirstIfNoMatch)
    $filter = ''
    if ($script:txtProcFilter) { $filter = $script:txtProcFilter.Text.Trim() }
    $all = @($script:State.Procedures)
    if ([string]::IsNullOrWhiteSpace($filter)) { $items = $all }
    else { $items = @($all | Where-Object { ([string]$_).IndexOf($filter, [StringComparison]::OrdinalIgnoreCase) -ge 0 }) }

    $script:State.SuppressEvents = $true
    try {
        $script:cbProcedure.BeginUpdate()
        try {
            $script:cbProcedure.Items.Clear()
            foreach ($p in $items) { [void]$script:cbProcedure.Items.Add($p) }
        }
        finally { $script:cbProcedure.EndUpdate() }
        $idx = -1
        if (-not [string]::IsNullOrWhiteSpace($PreferName)) { $idx = $script:cbProcedure.Items.IndexOf($PreferName) }
        if ($idx -lt 0 -and $SelectFirstIfNoMatch -and $script:cbProcedure.Items.Count -gt 0) { $idx = 0 }
        $script:cbProcedure.SelectedIndex = $idx
        if ($idx -ge 0) { $script:State.SelectedProcedure = [string]$script:cbProcedure.SelectedItem }
        else { $script:State.SelectedProcedure = $null }
    }
    finally { $script:State.SuppressEvents = $false }
    if ($script:lblProcCount) { $script:lblProcCount.Text = ('{0} of {1}' -f $items.Count, $all.Count) }
    return ($null -ne $script:State.SelectedProcedure)
}

function Invoke-LoadProcedures {
    param([string]$PreferName)
    if ($null -eq $script:State.Database) { return $false }
    $conn = $null; $reader = $null
    $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    try {
        $token = Get-SqlAccessToken
        $conn = New-Object System.Data.SqlClient.SqlConnection((Get-ConnStr -Server $script:State.Server -Database $script:State.Database))
        $conn.AccessToken = $token
        Write-Log ("Opening SQL connection to {0} / {1}..." -f $script:State.Server.FullyQualifiedDomainName, $script:State.Database.DatabaseName) 'DEBUG'
        $swOpen = [Diagnostics.Stopwatch]::StartNew()
        $conn.Open()
        Write-Log ("SQL connection open ({0:N0} ms)." -f $swOpen.ElapsedMilliseconds) 'DEBUG'
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 30
        $cmd.CommandText = @"
SELECT p.object_id,
       CONCAT(s.name, '.', p.name)                 AS DisplayName,
       QUOTENAME(s.name) + '.' + QUOTENAME(p.name) AS QuotedName
FROM sys.procedures p
JOIN sys.schemas s ON p.schema_id = s.schema_id
WHERE p.is_ms_shipped = 0
ORDER BY s.name, p.name;
"@
        $swQuery = [Diagnostics.Stopwatch]::StartNew()
        $reader = $cmd.ExecuteReader()
        $list = New-Object System.Collections.Generic.List[string]
        # Ordinal (case-sensitive) keys: case-sensitive databases can hold procs that differ only by case.
        $map = New-Object System.Collections.Hashtable ([StringComparer]::Ordinal)
        while ($reader.Read()) {
            $display = $reader['DisplayName'].ToString()
            # Dots inside names can make two procedures look the same ("a.b" + "c" and "a" + "b.c").
            if ($map.ContainsKey($display)) { $display = $reader['QuotedName'].ToString() }
            $list.Add($display)
            $map[$display] = @{ ObjectId = [int]$reader['object_id']; Quoted = $reader['QuotedName'].ToString() }
        }
        $reader.Close(); $reader = $null
        $script:State.Procedures = $list.ToArray()
        $script:State.ProcMap = $map
        Write-Log ("Loaded {0} stored procedures ({1:N0} ms query)." -f $list.Count, $swQuery.ElapsedMilliseconds) 'INFO'

        $selected = Update-ProcedureList -PreferName $PreferName -SelectFirstIfNoMatch
        if ($selected) { Invoke-LoadParameters | Out-Null }
        else {
            $script:dgvParameters.Rows.Clear()
            Update-ParamSetList
        }
        Enable-RunButtonIfReady
        return ($list.Count -gt 0)
    }
    catch {
        Write-DebugError $_ 'Invoke-LoadProcedures'
        Show-ErrorDialog ("Failed to load stored procedures:`n{0}" -f $_.Exception.Message)
        return $false
    }
    finally {
        try { if ($reader) { $reader.Close() } } catch {}
        try { if ($conn) { $conn.Dispose() } } catch {}
        $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

function Invoke-LoadParameters {
    $proc = $script:State.SelectedProcedure
    # Empty the grid first, so a failed load can never show another procedure's parameters.
    $script:State.ParamLoadFailed = $false
    $script:dgvParameters.Rows.Clear()
    if ([string]::IsNullOrWhiteSpace($proc) -or $null -eq $script:State.Server -or $null -eq $script:State.Database -or -not $script:State.ProcMap.ContainsKey($proc)) {
        $script:dgvParameters.Rows.Clear()
        Enable-RunButtonIfReady
        return $false
    }
    $objectId = [int]$script:State.ProcMap[$proc]['ObjectId']

    $conn = $null; $reader = $null
    try {
        $token = Get-SqlAccessToken
        $conn = New-Object System.Data.SqlClient.SqlConnection((Get-ConnStr -Server $script:State.Server -Database $script:State.Database))
        $conn.AccessToken = $token
        Write-Log ("Opening SQL connection to {0} / {1}..." -f $script:State.Server.FullyQualifiedDomainName, $script:State.Database.DatabaseName) 'DEBUG'
        $swOpen = [Diagnostics.Stopwatch]::StartNew()
        $conn.Open()
        Write-Log ("SQL connection open ({0:N0} ms)." -f $swOpen.ElapsedMilliseconds) 'DEBUG'
        $cmd = $conn.CreateCommand()
        $cmd.CommandTimeout = 60
        $cmd.CommandText = @"
SELECT p.name                        AS ParamName,
       TYPE_NAME(p.user_type_id)     AS TypeName,
       TYPE_NAME(p.system_type_id)   AS SystemTypeName,
       p.max_length, p.precision, p.scale, p.is_output,
       CAST(ISNULL(t.is_table_type, 0) AS bit) AS is_table_type
FROM sys.parameters p
LEFT JOIN sys.types t ON t.user_type_id = p.user_type_id
WHERE p.object_id = @ObjectId
  AND p.parameter_id > 0
ORDER BY p.parameter_id;
"@
        $objParam = New-Object System.Data.SqlClient.SqlParameter('@ObjectId', [System.Data.SqlDbType]::Int)
        $objParam.Value = $objectId
        [void]$cmd.Parameters.Add($objParam)
        $swQuery = [Diagnostics.Stopwatch]::StartNew()
        $reader = $cmd.ExecuteReader()
        $script:dgvParameters.Rows.Clear()
        while ($reader.Read()) {
            $paramName = $reader['ParamName'].ToString()
            $typeName  = $reader['TypeName'].ToString()
            $sysType   = if ($reader.IsDBNull($reader.GetOrdinal('SystemTypeName'))) { $typeName } else { $reader['SystemTypeName'].ToString() }
            $maxLen    = [int]$reader['max_length']
            $precision = [int]$reader['precision']
            $scale     = [int]$reader['scale']
            $isOutput  = [bool]$reader['is_output']
            $isTvp     = [bool]$reader['is_table_type']

            $typeDisplay = switch ($typeName) {
                { $_ -in @('varchar', 'nvarchar', 'char', 'nchar', 'varbinary', 'binary') } {
                    $lenDisplay = if ($maxLen -eq -1) { 'MAX' } elseif ($typeName -like 'n*') { [string]($maxLen / 2) } else { [string]$maxLen }
                    "$typeName($lenDisplay)"
                }
                { $_ -in @('decimal', 'numeric') } { "$typeName($precision,$scale)" }
                default { $typeName }
            }
            if ($isTvp) { $typeDisplay = "$typeName (table-valued)" }
            elseif ($isOutput) { $typeDisplay = "$typeDisplay OUTPUT" }

            $valueText = if ($isTvp) { '(not supported)' } else { '' }
            $rowIdx = $script:dgvParameters.Rows.Add($paramName, $typeDisplay, $valueText)
            $row = $script:dgvParameters.Rows[$rowIdx]
            $row.Tag = @{
                TypeName       = $typeName
                SystemTypeName = $sysType
                MaxLength      = $maxLen
                Precision      = $precision
                Scale          = $scale
                IsOutput       = $isOutput
                IsTvp          = $isTvp
            }
            if ($isTvp) {
                $row.Cells['ParamValue'].ReadOnly = $true
                $row.DefaultCellStyle.ForeColor = [System.Drawing.Color]::Gray
                $row.Cells['ParamValue'].ToolTipText = 'Table-valued parameters cannot be entered here. The procedure default (if any) is used.'
            }
        }
        $reader.Close(); $reader = $null
        Write-Log ("Parameters: {0} loaded for {1} ({2:N0} ms query)." -f $script:dgvParameters.Rows.Count, $proc, $swQuery.ElapsedMilliseconds) 'DEBUG'

        Update-ParamSetList
        if (Invoke-ApplyParamSet -Name $script:LastRunSetName) {
            Write-Log ("Restored last-run parameter values for {0}." -f $proc) 'INFO'
        }
        Enable-RunButtonIfReady
        return $true
    }
    catch {
        Write-DebugError $_ 'Invoke-LoadParameters'
        $script:State.ParamLoadFailed = $true
        $script:dgvParameters.Rows.Clear()
        Update-ParamSetList
        Enable-RunButtonIfReady
        Show-ErrorDialog ("Could not load the parameters for {0}:`n{1}`n`nRun is turned off. Click the reload button next to the procedure list to try again." -f $proc, $_.Exception.Message)
        return $false
    }
    finally {
        try { if ($reader) { $reader.Close() } } catch {}
        try { if ($conn) { $conn.Dispose() } } catch {}
    }
}


# =====================================================================================
# Background runspace scripts. These run OFF the UI thread and only talk to the UI via
# the synchronized hashtable ($SyncHash). They cannot call functions defined in this file.
# =====================================================================================

# Runs the procedure once with STATISTICS PROFILE / IO / TIME (and optionally XML) ON.
# The EXEC is parameterized: every value is sent as a SqlParameter (nvarchar(max) and converted
# by SQL Server exactly like a typed-in literal would be, varbinary for binary types), so there is
# no string building of values and no quoting/escaping problem.
$script:BackgroundProfileScript = {
    param(
        [string]$ConnStr,
        [string]$ProcQuoted,
        [object[]]$ParamSpecs,
        [bool]$RollbackMode,
        [bool]$CaptureActualPlan,
        [int]$CommandTimeout,
        [int]$MaxActualPlans,
        [hashtable]$SyncHash
    )

    $conn = $null
    $reader = $null
    $cmd = $null
    $allData = New-Object System.Data.DataTable
    $longCols   = @('Rows', 'Executes', 'StmtId', 'NodeId', 'Parent')
    $doubleCols = @('EstimateRows', 'EstimateIO', 'EstimateCPU', 'AvgRowSize', 'TotalSubtreeCost', 'EstimateExecutions')
    $actualPlans = New-Object System.Collections.Generic.List[string]
    $actualPlanCount = 0
    $procResultSets = New-Object System.Collections.Generic.List[hashtable]

    # Problem flags for one profile row (kept inline: runspaces can't see script functions).
    $getFlags = {
        param($r)
        $t = $r.Table
        $act = 0.0; $est = 0.0; $estExec = 1.0
        if ($t.Columns.Contains('Rows') -and $r['Rows'] -isnot [System.DBNull]) { $act = [double]$r['Rows'] }
        if ($t.Columns.Contains('EstimateRows') -and $r['EstimateRows'] -isnot [System.DBNull]) { $est = [double]$r['EstimateRows'] }
        if ($t.Columns.Contains('EstimateExecutions') -and $r['EstimateExecutions'] -isnot [System.DBNull]) { $estExec = [Math]::Max(1.0, [double]$r['EstimateExecutions']) }
        $estTotal = $est * $estExec
        $flags = New-Object System.Collections.Generic.List[string]
        $hi = [Math]::Max($act, $estTotal)
        $lo = [Math]::Min($act, $estTotal)
        if ($hi -ge 100) {
            $ratio = ($hi + 1) / ($lo + 1)
            if ($ratio -ge 10) { $flags.Add(('Misestimate x{0:N0}' -f $ratio)) }
        }
        if ($t.Columns.Contains('Warnings')) {
            if (-not [string]::IsNullOrWhiteSpace([string]$r['Warnings'])) { $flags.Add('Warning') }
        }
        if ($t.Columns.Contains('PhysicalOp')) {
            $op = [string]$r['PhysicalOp']
            $arg = ''
            if ($t.Columns.Contains('Argument')) { $arg = [string]$r['Argument'] }
            # Text plans show key lookups as "Clustered Index Seek(... LOOKUP ...)"
            if ($op -in @('Key Lookup', 'RID Lookup') -or ($op -eq 'Clustered Index Seek' -and $arg -match '\bLOOKUP\b')) { $flags.Add('Lookup') }
            elseif ($op -eq 'Sort') { $flags.Add('Sort') }
            elseif ($op -in @('Table Scan', 'Clustered Index Scan', 'Index Scan') -and $act -ge 1000) { $flags.Add('Scan') }
        }
        return ($flags -join ', ')
    }

    $typeMap = @{
        bigint = 'BigInt'; binary = 'Binary'; bit = 'Bit'; char = 'Char'; date = 'Date'; datetime = 'DateTime'
        datetime2 = 'DateTime2'; datetimeoffset = 'DateTimeOffset'; decimal = 'Decimal'; numeric = 'Decimal'
        float = 'Float'; int = 'Int'; money = 'Money'; nchar = 'NChar'; nvarchar = 'NVarChar'; real = 'Real'
        smalldatetime = 'SmallDateTime'; smallint = 'SmallInt'; smallmoney = 'SmallMoney'; time = 'Time'
        tinyint = 'TinyInt'; uniqueidentifier = 'UniqueIdentifier'; varbinary = 'VarBinary'; varchar = 'VarChar'
        xml = 'Xml'; sql_variant = 'Variant'; sysname = 'NVarChar'
    }

    try {
        $conn = New-Object System.Data.SqlClient.SqlConnection($ConnStr)
        $conn.AccessToken = $SyncHash['Token']

        # PRINT, RAISERROR(..,0-10,..), STATISTICS IO and STATISTICS TIME all arrive as info messages.
        $queue = $SyncHash['MessageQueue']
        $onInfo = {
            param($sender, $e)
            try { foreach ($err in $e.Errors) { $queue.Enqueue([string]$err.Message) } } catch {}
        }.GetNewClosure()
        $conn.add_InfoMessage([System.Data.SqlClient.SqlInfoMessageEventHandler]$onInfo)
        # Build the command before opening the connection (CreateCommand works on a closed connection),
        # so a connection failure still exercises and reports the command-building code.
        # ---- Build the parameterized EXEC ----
        $cmd = $conn.CreateCommand()
        $cmd.CommandType = [System.Data.CommandType]::Text
        $cmd.CommandTimeout = $CommandTimeout
        $rcParam = New-Object System.Data.SqlClient.SqlParameter('@__rc', [System.Data.SqlDbType]::Int)
        $rcParam.Direction = [System.Data.ParameterDirection]::Output
        [void]$cmd.Parameters.Add($rcParam)

        $assignments = New-Object System.Collections.Generic.List[string]
        $outputMap = @{}
        $i = 0
        foreach ($spec in $ParamSpecs) {
            if ($spec['Mode'] -eq 'Omit' -and -not $spec['IsOutput']) { continue }
            $pn = '@__p' + $i
            $i++
            $sp = $null
            $tn = [string]$spec['SqlTypeName']
            if ($spec['IsOutput'] -and $spec['Mode'] -ne 'Value' -and $typeMap.ContainsKey($tn)) {
                # OUTPUT with no input value: declare the real type so the returned value keeps full precision.
                $sp = New-Object System.Data.SqlClient.SqlParameter($pn, [System.Data.SqlDbType]$typeMap[$tn])
                if ($tn -in @('varchar', 'char', 'varbinary', 'binary')) { $sp.Size = [int]$spec['MaxLength'] }
                elseif ($tn -in @('nvarchar', 'nchar', 'sysname')) { if ([int]$spec['MaxLength'] -eq -1) { $sp.Size = -1 } else { $sp.Size = [int]([int]$spec['MaxLength'] / 2) } }
                elseif ($tn -in @('decimal', 'numeric')) { $sp.Precision = [byte]$spec['Precision']; $sp.Scale = [byte]$spec['Scale'] }
                elseif ($tn -in @('time', 'datetime2', 'datetimeoffset')) { $sp.Scale = [byte]$spec['Scale'] }
            }
            elseif ($spec['IsBinary']) {
                $sp = New-Object System.Data.SqlClient.SqlParameter($pn, [System.Data.SqlDbType]::VarBinary, -1)
            }
            else {
                $size = -1
                # SQL Server refuses to convert nvarchar(max) to sql_variant, so send a sized string.
                if ($tn -eq 'sql_variant' -and ([string]$spec['Value']).Length -le 4000) { $size = 4000 }
                $sp = New-Object System.Data.SqlClient.SqlParameter($pn, [System.Data.SqlDbType]::NVarChar, $size)
            }

            if ($spec['Mode'] -eq 'Value') {
                if ($spec['IsBinary']) { $sp.Value = [byte[]]$spec['Bytes'] } else { $sp.Value = [string]$spec['Value'] }
            }
            else { $sp.Value = [System.DBNull]::Value }

            if ($spec['IsOutput']) {
                $sp.Direction = [System.Data.ParameterDirection]::InputOutput
                $outputMap[$pn] = [string]$spec['Name']
                $assignments.Add(('{0} = {1} OUTPUT' -f $spec['Name'], $pn))
            }
            else {
                $assignments.Add(('{0} = {1}' -f $spec['Name'], $pn))
            }
            [void]$cmd.Parameters.Add($sp)
        }

        $sb = New-Object System.Text.StringBuilder
        if ($RollbackMode) {
            [void]$sb.AppendLine('BEGIN TRANSACTION;')
            # Remembered so we can tell afterwards whether the procedure ended this transaction itself.
            [void]$sb.AppendLine('DECLARE @__spprofiler_tx bigint = CURRENT_TRANSACTION_ID();')
        }
        [void]$sb.AppendLine('SET STATISTICS IO ON;')
        [void]$sb.AppendLine('SET STATISTICS TIME ON;')
        if ($CaptureActualPlan) { [void]$sb.AppendLine('SET STATISTICS XML ON;') }
        [void]$sb.AppendLine('SET STATISTICS PROFILE ON;')
        $execLine = 'EXEC @__rc = ' + $ProcQuoted
        if ($assignments.Count -gt 0) { $execLine += ' ' + ($assignments -join ', ') }
        [void]$sb.AppendLine($execLine + ';')
        [void]$sb.AppendLine('SET STATISTICS PROFILE OFF;')
        if ($CaptureActualPlan) { [void]$sb.AppendLine('SET STATISTICS XML OFF;') }
        [void]$sb.AppendLine('SET STATISTICS TIME OFF;')
        [void]$sb.AppendLine('SET STATISTICS IO OFF;')
        if ($RollbackMode) {
            [void]$sb.AppendLine('SELECT CASE WHEN @@TRANCOUNT > 0 AND CURRENT_TRANSACTION_ID() = @__spprofiler_tx THEN 1 ELSE 0 END AS __spprofiler_rollback_intact;')
            [void]$sb.AppendLine('IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;')
        }
        # Run totals for this request (the whole batch) and this session's waits. Wrapped in TRY so a
        # missing VIEW DATABASE STATE permission can't turn a successful run into a failure.
        [void]$sb.AppendLine(@'
BEGIN TRY
    SELECT r.cpu_time AS __spprofiler_run_cpu_ms, r.total_elapsed_time AS __spprofiler_run_elapsed_ms,
           r.logical_reads AS __spprofiler_run_logical_reads, r.reads AS __spprofiler_run_physical_reads, r.writes AS __spprofiler_run_writes
    FROM sys.dm_exec_requests r WHERE r.session_id = @@SPID;
END TRY
BEGIN CATCH
    SELECT ERROR_MESSAGE() AS __spprofiler_run_totals_error;
END CATCH;
BEGIN TRY
    SELECT w.wait_type AS __spprofiler_wait_type, w.waiting_tasks_count, w.wait_time_ms, w.signal_wait_time_ms
    FROM sys.dm_exec_session_wait_stats w
    WHERE w.session_id = @@SPID AND w.wait_time_ms > 0
    ORDER BY w.wait_time_ms DESC;
END TRY
BEGIN CATCH
    SELECT ERROR_MESSAGE() AS __spprofiler_wait_stats_error;
END CATCH;
'@)
        $cmd.CommandText = $sb.ToString()
        $SyncHash['BatchText'] = $cmd.CommandText

        $conn.Open()

        # SPID + login_time identify this exact session later (for a verified KILL).
        $sidCmd = $conn.CreateCommand()
        $sidCmd.CommandTimeout = 10
        $sidCmd.CommandText = 'SELECT CAST(@@SPID AS int) AS spid, s.login_time FROM sys.dm_exec_sessions s WHERE s.session_id = @@SPID;'
        $r0 = $sidCmd.ExecuteReader()
        try {
            if ($r0.Read()) {
                $SyncHash['LoginTime'] = $r0.GetDateTime(1)
                $SyncHash['SPID'] = [int]$r0.GetValue(0)
            }
        }
        finally { $r0.Close() }
        if (-not $SyncHash['SPID']) {
            $sidCmd.CommandText = 'SELECT CAST(@@SPID AS int);'
            $SyncHash['SPID'] = [int]$sidCmd.ExecuteScalar()
        }


        # Publish the command BEFORE checking Cancelled. The Stop button sets Cancelled first and then
        # reads ActiveCommand, so either we see Cancelled here or Stop sees the command and cancels it.
        $SyncHash['ActiveCommand'] = $cmd
        if ($SyncHash['Cancelled']) {
            $SyncHash['CancelledBeforeStart'] = $true
            return
        }

        $reader = $cmd.ExecuteReader()
        $profileSetCount = 0
        do {
            $fieldCount = $reader.FieldCount
            if ($fieldCount -le 0) { continue }
            $colNames = @(for ($c = 0; $c -lt $fieldCount; $c++) { $reader.GetName($c) })
            $first = [string]$colNames[0]
            $isProfile = ($fieldCount -ge 3) -and ($colNames[0] -eq 'Rows') -and ($colNames[1] -eq 'Executes') -and ($colNames[2] -eq 'StmtText')

            if ($isProfile) {
                $profileSetCount++
                if ($allData.Columns.Count -eq 0) {
                    [void]$allData.Columns.Add('Exec#', [int])
                    [void]$allData.Columns.Add('Flags', [string])
                    foreach ($cn in $colNames) {
                        if ($allData.Columns.Contains($cn)) { continue }
                        if ($longCols -contains $cn) { [void]$allData.Columns.Add($cn, [long]) }
                        elseif ($doubleCols -contains $cn) { [void]$allData.Columns.Add($cn, [double]) }
                        else { [void]$allData.Columns.Add($cn, [string]) }
                    }
                }
                while ($reader.Read()) {
                    $newRow = $allData.NewRow()
                    $newRow['Exec#'] = $profileSetCount
                    for ($c = 0; $c -lt $fieldCount; $c++) {
                        $cn = $colNames[$c]
                        if (-not $allData.Columns.Contains($cn) -or $reader.IsDBNull($c)) { continue }
                        $raw = $reader.GetValue($c)
                        $dtype = $allData.Columns[$cn].DataType
                        try {
                            if ($dtype -eq [long]) { $newRow[$cn] = [Convert]::ToInt64($raw) }
                            elseif ($dtype -eq [double]) { $newRow[$cn] = [Convert]::ToDouble($raw) }
                            else { $newRow[$cn] = [string]$raw }
                        }
                        catch { $newRow[$cn] = [System.DBNull]::Value }
                    }
                    $newRow['Flags'] = (& $getFlags $newRow)
                    $allData.Rows.Add($newRow)
                    # Keep shared results current so a mid-read cancel/failure still shows collected rows.
                    $SyncHash['Results'] = $allData
                    $SyncHash['ProfileSetCount'] = $profileSetCount
                }
            }
            elseif ($fieldCount -eq 1 -and $first -like '*XML Showplan*') {
                while ($reader.Read()) {
                    $actualPlanCount++
                    if (-not $reader.IsDBNull(0) -and $actualPlans.Count -lt $MaxActualPlans) { $actualPlans.Add([string]$reader.GetValue(0)) }
                }
                $SyncHash['ActualPlanCount'] = $actualPlanCount
            }
            elseif ($first -eq '__spprofiler_run_cpu_ms') {
                if ($reader.Read()) {
                    $SyncHash['RunTotals'] = @{
                        CpuMs         = [Convert]::ToInt64($reader.GetValue(0))
                        ElapsedMs     = [Convert]::ToInt64($reader.GetValue(1))
                        LogicalReads  = [Convert]::ToInt64($reader.GetValue(2))
                        PhysicalReads = [Convert]::ToInt64($reader.GetValue(3))
                        Writes        = [Convert]::ToInt64($reader.GetValue(4))
                        Source        = 'server'
                    }
                }
                while ($reader.Read()) {}
            }
            elseif ($first -eq '__spprofiler_rollback_intact') {
                if ($reader.Read()) { $SyncHash['RollbackIntact'] = ([int]$reader.GetValue(0) -eq 1) }
                while ($reader.Read()) {}
            }
            elseif ($first -eq '__spprofiler_run_totals_error') {
                if ($reader.Read()) { $SyncHash['RunTotalsError'] = [string]$reader.GetValue(0) }
                while ($reader.Read()) {}
            }
            elseif ($first -eq '__spprofiler_wait_type') {
                $waits = New-Object System.Collections.Generic.List[hashtable]
                while ($reader.Read()) {
                    $waits.Add(@{
                        WaitType     = [string]$reader.GetValue(0)
                        WaitingTasks = [Convert]::ToInt64($reader.GetValue(1))
                        WaitTimeMs   = [Convert]::ToInt64($reader.GetValue(2))
                        SignalWaitMs = [Convert]::ToInt64($reader.GetValue(3))
                    })
                }
                $SyncHash['WaitStats'] = $waits.ToArray()
            }
            elseif ($first -eq '__spprofiler_wait_stats_error') {
                if ($reader.Read()) { $SyncHash['WaitStatsError'] = [string]$reader.GetValue(0) }
                while ($reader.Read()) {}
            }
            else {
                # A result set returned by the procedure itself: count rows, don't keep data.
                $n = 0
                while ($reader.Read()) { $n++ }
                $procResultSets.Add(@{ Index = $procResultSets.Count + 1; Columns = ($colNames -join ', '); Rows = $n })
                $SyncHash['ProcResultSets'] = $procResultSets.ToArray()
            }
        } while ($reader.NextResult())

        # OUTPUT parameter values are only available after the reader is closed.
        $reader.Close()
        $reader = $null
        $outs = @{}
        $outs['@RETURN_VALUE'] = if ($null -eq $rcParam.Value -or $rcParam.Value -is [System.DBNull]) { 'NULL' } else { [string]$rcParam.Value }
        foreach ($pn in $outputMap.Keys) {
            $v = $cmd.Parameters[$pn].Value
            $outs[$outputMap[$pn]] = if ($null -eq $v -or $v -is [System.DBNull]) { 'NULL' }
                                     elseif ($v -is [byte[]]) { '0x' + [BitConverter]::ToString($v).Replace('-', '') }
                                     else { [string]$v }
        }
        $SyncHash['OutputValues'] = $outs
    }
    catch {
        $SyncHash['Error'] = $_.Exception.Message
        if ($_.Exception.InnerException) { $SyncHash['Error'] += "`nInner: $($_.Exception.InnerException.Message)" }

        # The top-level message is often misleading (e.g. "Execution Timeout Expired" when the real
        # cause is tempdb full). SqlException.Errors has the real server messages.
        $sqlEx = $_.Exception
        while ($sqlEx -and -not ($sqlEx -is [System.Data.SqlClient.SqlException])) { $sqlEx = $sqlEx.InnerException }
        if ($sqlEx -and $sqlEx -is [System.Data.SqlClient.SqlException]) {
            $serverLines = foreach ($e in $sqlEx.Errors) {
                "  Msg {0}, Level {1}, State {2}, Line {3}: {4}" -f $e.Number, $e.Class, $e.State, $e.LineNumber, $e.Message
            }
            if ($serverLines) { $SyncHash['ServerErrors'] = (@($serverLines) -join "`n") }
        }
    }
    finally {
        # Clear the shared command so Stop can never Cancel() a finished command.
        try { $SyncHash['ActiveCommand'] = $null } catch {}
        try { if ($reader) { $reader.Close() } } catch {}
        # Pooling is off for this connection, so closing it ends the session (and rolls back any
        # open transaction from rollback mode).
        try { if ($conn) { $conn.Dispose() } } catch {}
        if ($allData.Rows.Count -gt 0) { $SyncHash['Results'] = $allData }
        $SyncHash['ActualPlans'] = $actualPlans.ToArray()
        $SyncHash['ActualPlanCount'] = $actualPlanCount
        $SyncHash['Done'] = $true
    }
}

# Polls progress + live plan every ~2s on ONE dedicated connection. The UI timer only reads
# $SyncHash, so a slow or failed poll here can never freeze the window.
$script:MonitorScript = {
    param(
        [string]$ConnStr,
        [string]$Token,
        [int]$ProcObjectId,
        [int]$LivePlanRefreshSeconds,
        [hashtable]$SyncHash
    )

    $conn = $null
    $currentToken = $Token
    $tokenMintedAt = Get-Date
    $lastPlanAt = [datetime]::MinValue
    try {
        $conn = New-Object System.Data.SqlClient.SqlConnection($ConnStr)
        $conn.AccessToken = $currentToken

        while (-not $SyncHash['Done'] -and -not $SyncHash['StopMonitor']) {
            if (-not $SyncHash['SPID'] -or [int]$SyncHash['SPID'] -le 0) {
                Start-Sleep -Milliseconds 300
                continue
            }
            $sessionId = [int]$SyncHash['SPID']

            # AAD tokens for Azure SQL expire after ~60 minutes. Mint a fresh one well before that so a
            # reconnect never uses a dead token.
            if (((Get-Date) - $tokenMintedAt).TotalMinutes -ge 45) {
                try {
                    $tokenObj = (Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
                    $freshToken = if ($tokenObj -is [System.Security.SecureString]) {
                        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($tokenObj)
                        try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
                        finally { if ($bstr -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) } }
                    } else { [string]$tokenObj }
                    if (-not [string]::IsNullOrWhiteSpace($freshToken)) {
                        $currentToken = $freshToken
                        if ($conn.State -ne [System.Data.ConnectionState]::Open) { $conn.AccessToken = $currentToken }
                        $tokenMintedAt = Get-Date
                    }
                }
                catch { }
            }

            try {
                if ($conn.State -ne [System.Data.ConnectionState]::Open) {
                    $conn.AccessToken = $currentToken
                    $conn.Open()
                }

                $progCmd = $conn.CreateCommand()
                $progCmd.CommandTimeout = 5
                $progCmd.CommandText = @"
SELECT
    r.status,
    ISNULL(r.wait_type, '')            AS wait_type,
    ISNULL(r.blocking_session_id, 0)   AS blocking_session_id,
    r.cpu_time,
    r.total_elapsed_time,
    r.reads,
    r.writes,
    r.logical_reads,
    r.row_count,
    ISNULL(CAST(CEILING(r.granted_query_memory * 8.0 / 1024) AS int), 0) AS memory_mb,
    ISNULL(r.dop, 1)                   AS dop,
    ISNULL(r.percent_complete, 0)      AS percent_complete,
    ISNULL(
        SUBSTRING(st.text,
            (r.statement_start_offset / 2) + 1,
            ((CASE r.statement_end_offset WHEN -1 THEN DATALENGTH(st.text)
              ELSE r.statement_end_offset END - r.statement_start_offset) / 2) + 1
        ), ''
    ) AS current_statement,
    r.statement_start_offset,
    ISNULL(st.objectid, 0) AS objectid,
    ISNULL(OBJECT_SCHEMA_NAME(st.objectid, st.dbid) + N'.' + OBJECT_NAME(st.objectid, st.dbid), N'') AS module_name,
    ISNULL(DATALENGTH(st.text), 0) AS text_bytes,
    CASE WHEN st.text IS NULL THEN 0 ELSE
        (DATALENGTH(LEFT(st.text, (r.statement_start_offset / 2) + 1))
         - DATALENGTH(REPLACE(LEFT(st.text, (r.statement_start_offset / 2) + 1), NCHAR(10), N''))) / 2 + 1
    END AS current_line,
    CASE WHEN st.text IS NULL THEN 0 ELSE
        (DATALENGTH(st.text) - DATALENGTH(REPLACE(st.text, NCHAR(10), N''))) / 2 + 1
    END AS total_lines
FROM sys.dm_exec_requests r
OUTER APPLY sys.dm_exec_sql_text(r.sql_handle) st
WHERE r.session_id = $sessionId;
"@
                $reader = $progCmd.ExecuteReader()
                try {
                    if ($reader.Read()) {
                        $objId     = [int]$reader['objectid']
                        $textBytes = [long]$reader['text_bytes']
                        $offset    = [long]$reader['statement_start_offset']
                        $inTarget  = ($ProcObjectId -gt 0 -and $objId -eq $ProcObjectId)
                        $scriptPct = 0.0
                        if ($inTarget -and $textBytes -gt 0) { $scriptPct = [Math]::Min(100.0, [Math]::Max(0.0, $offset * 100.0 / $textBytes)) }
                        $pctRaw = $reader['percent_complete']
                        $SyncHash['MonitorProgress'] = @{
                            SessionId        = $sessionId
                            Found            = $true
                            Status           = $reader['status'].ToString()
                            WaitType         = $reader['wait_type'].ToString()
                            BlockingSpid     = [int]$reader['blocking_session_id']
                            CpuMs            = [long]$reader['cpu_time']
                            ElapsedMs        = [long]$reader['total_elapsed_time']
                            Reads            = [long]$reader['reads']
                            Writes           = [long]$reader['writes']
                            LogicalReads     = [long]$reader['logical_reads']
                            RowCount         = [long]$reader['row_count']
                            MemoryMB         = [int]$reader['memory_mb']
                            Dop              = [int]$reader['dop']
                            PercentComplete  = if ($pctRaw -isnot [System.DBNull]) { [Math]::Min([int]$pctRaw, 100) } else { 0 }
                            CurrentStatement = $reader['current_statement'].ToString()
                            InTargetProc     = $inTarget
                            ModuleName       = if ($inTarget) { '' } else { $reader['module_name'].ToString() }
                            CurrentLine      = [int]$reader['current_line']
                            TotalLines       = [int]$reader['total_lines']
                            ScriptPct        = $scriptPct
                            ObjectId         = $objId
                            StmtOffset       = $offset
                            TextBytes        = $textBytes
                            AsOf             = [datetime]::UtcNow
                        }
                    }
                    else {
                        $SyncHash['MonitorProgress'] = @{ Found = $false; SessionId = $sessionId; AsOf = [datetime]::UtcNow }
                    }
                }
                finally { $reader.Close() }

                # Live plan: in-flight actual plan (lightweight profiling, current statement) when available,
                # otherwise the cached plan for the whole procedure. dm_exec_text_query_plan is used for the
                # fallback because dm_exec_query_plan returns NULL for deeply nested plans.
                $needPlan = [bool]$SyncHash['ForcePlanRefresh'] -or (((Get-Date) - $lastPlanAt).TotalSeconds -ge $LivePlanRefreshSeconds)
                if ($needPlan) {
                    $SyncHash['ForcePlanRefresh'] = $false
                    $lastPlanAt = Get-Date
                    $planXml = $null
                    $kind = $null
                    try {
                        $c1 = $conn.CreateCommand()
                        $c1.CommandTimeout = 5
                        $c1.CommandText = 'SELECT TOP (1) CONVERT(nvarchar(max), q.query_plan) FROM sys.dm_exec_query_statistics_xml(@SessionId) q WHERE q.query_plan IS NOT NULL;'
                        $sp1 = New-Object System.Data.SqlClient.SqlParameter('@SessionId', [System.Data.SqlDbType]::Int); $sp1.Value = $sessionId; [void]$c1.Parameters.Add($sp1)
                        $v = $c1.ExecuteScalar()
                        if ($null -ne $v -and $v -isnot [System.DBNull]) { $planXml = [string]$v; $kind = 'Live actual plan (in-flight, current statement)' }
                    }
                    catch { $SyncHash['LivePlanStatsError'] = $_.Exception.Message }
                    if (-not $planXml) {
                        $c2 = $conn.CreateCommand()
                        $c2.CommandTimeout = 5
                        $c2.CommandText = 'SELECT TOP (1) qp.query_plan FROM sys.dm_exec_requests r CROSS APPLY sys.dm_exec_text_query_plan(r.plan_handle, 0, -1) qp WHERE r.session_id = @SessionId AND qp.query_plan IS NOT NULL;'
                        $sp2 = New-Object System.Data.SqlClient.SqlParameter('@SessionId', [System.Data.SqlDbType]::Int); $sp2.Value = $sessionId; [void]$c2.Parameters.Add($sp2)
                        $v2 = $c2.ExecuteScalar()
                        if ($null -ne $v2 -and $v2 -isnot [System.DBNull]) { $planXml = [string]$v2; $kind = 'Cached estimated plan (whole procedure)' }
                    }
                    if ($planXml) {
                        $SyncHash['MonitorPlanXml']  = $planXml
                        $SyncHash['MonitorPlanKind'] = $kind
                        $SyncHash['MonitorPlanAsOf'] = [datetime]::UtcNow
                    }
                }

                $SyncHash['MonitorError'] = $null
            }
            catch {
                # A single failed poll must not kill the loop or the run.
                $SyncHash['MonitorError'] = $_.Exception.Message
                try { if ($conn.State -eq [System.Data.ConnectionState]::Open) { $conn.Close() } } catch {}
            }

            Start-Sleep -Milliseconds 2000
        }
    }
    catch {
        $SyncHash['MonitorError'] = $_.Exception.Message
    }
    finally {
        try { if ($conn) { $conn.Dispose() } } catch {}
    }
}

# Verified KILL: only kills the SPID if it is still running a request AND still belongs to this run
# (same program_name, which is unique per run, and same login_time). Prevents killing a reused SPID.
$script:KillScript = {
    param(
        [string]$ConnStr,
        [string]$Token,
        [int]$SessionId,
        [string]$AppName,
        [object]$LoginTime,
        [hashtable]$SyncHash
    )
    $kc = $null
    try {
        $kc = New-Object System.Data.SqlClient.SqlConnection($ConnStr)
        if (-not $kc.GetType().GetProperty('AccessToken')) {
            throw "This runspace resolved SqlConnection to $($kc.GetType().AssemblyQualifiedName), which has no AccessToken property (a second/older System.Data.SqlClient assembly got loaded into the process). This is a script/environment issue, not a permissions problem. Restart the profiler before the next run."
        }
        $kc.AccessToken = $Token
        $kc.Open()
        $k = $kc.CreateCommand()
        $k.CommandTimeout = 15
        $k.CommandText = @'
DECLARE @canSeeOthers bit = CASE WHEN HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'VIEW DATABASE STATE') = 1 THEN 1 ELSE 0 END;
DECLARE @matched bit = 0;
IF EXISTS (SELECT 1
           FROM sys.dm_exec_sessions s
           JOIN sys.dm_exec_requests r ON r.session_id = s.session_id
           WHERE s.session_id = @SessionId
             AND s.program_name = @AppName
             AND (@LoginTime IS NULL OR s.login_time = @LoginTime))
BEGIN
    SET @matched = 1;
    DECLARE @sql nvarchar(64) = N'KILL ' + CAST(@SessionId AS nvarchar(12)) + N';';
    EXEC sys.sp_executesql @sql;
END
SELECT @matched AS matched, @canSeeOthers AS can_see_others;
'@
        $p1 = New-Object System.Data.SqlClient.SqlParameter('@SessionId', [System.Data.SqlDbType]::Int); $p1.Value = $SessionId
        $p2 = New-Object System.Data.SqlClient.SqlParameter('@AppName', [System.Data.SqlDbType]::NVarChar, 128); $p2.Value = $AppName
        $p3 = New-Object System.Data.SqlClient.SqlParameter('@LoginTime', [System.Data.SqlDbType]::DateTime)
        if ($null -eq $LoginTime) { $p3.Value = [System.DBNull]::Value } else { $p3.Value = [datetime]$LoginTime }
        [void]$k.Parameters.Add($p1); [void]$k.Parameters.Add($p2); [void]$k.Parameters.Add($p3)
        $rd = $k.ExecuteReader()
        try {
            if ($rd.Read()) {
                if ([bool]$rd.GetValue(0)) { $SyncHash['KillResult'] = 'Sent' }
                elseif (-not [bool]$rd.GetValue(1)) { $SyncHash['KillResult'] = 'Unverified' }
                else { $SyncHash['KillResult'] = 'NotRunning' }
            }
        }
        finally { $rd.Close() }
    }
    catch {
        $SyncHash['KillError'] = $_.Exception.Message
    }
    finally {
        try { if ($kc) { $kc.Dispose() } } catch {}
    }
}


# ===== Merged results grid =====
function Invoke-DisplayProfileResults {
    try {
        if ($null -eq $script:State.ProfileResults) { return }
        $dt = $script:State.ProfileResults
        $grid = $script:dgvResults
        $grid.DataSource = $null
        $grid.DataSource = $dt
        foreach ($col in $grid.Columns) {
            $name = $col.DataPropertyName
            if (-not $dt.Columns.Contains($name)) { continue }
            $type = $dt.Columns[$name].DataType
            if ($type -eq [long] -or $type -eq [int]) {
                $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight
                $col.DefaultCellStyle.Format = 'N0'
            }
            elseif ($type -eq [double]) {
                $col.DefaultCellStyle.Alignment = [System.Windows.Forms.DataGridViewContentAlignment]::MiddleRight
                if ($name -in @('EstimateIO', 'EstimateCPU', 'TotalSubtreeCost')) { $col.DefaultCellStyle.Format = 'N4' }
                elseif ($name -eq 'AvgRowSize') { $col.DefaultCellStyle.Format = 'N0' }
                else { $col.DefaultCellStyle.Format = 'N1' }
            }
        }
        if ($grid.Columns.Contains('Flags')) {
            $grid.Columns['Flags'].Width = 150
            $grid.Columns['Flags'].ToolTipText = "Misestimate = actual rows vs estimated (EstimateRows x EstimateExecutions) off by 10x or more (ignored under 100 rows).`nWarning = plan warning (spill, implicit conversion, no stats, ...).`nLookup = key or RID lookup.`nSort = sort operator.`nScan = scan returning 1,000+ rows."
        }
        if ($grid.Columns.Contains('Exec#')) {
            $grid.Columns['Exec#'].ToolTipText = 'Which statement execution this plan row belongs to. A statement inside a loop shows up once per execution.'
        }
        # DisplayedCells only measures visible rows, so this stays fast on very large result sets.
        $grid.AutoResizeColumns([System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells)
        if ($grid.Columns.Contains('StmtText') -and $grid.Columns['StmtText'].Width -gt 600) { $grid.Columns['StmtText'].Width = 600 }
        $grid.ReadOnly = $true

        $fc = Get-FlagCounts $dt
        Write-Log ("Plan flags: {0} misestimate, {1} warning, {2} lookup, {3} sort, {4} large scan rows." -f $fc['Misestimate'], $fc['Warning'], $fc['Lookup'], $fc['Sort'], $fc['Scan']) 'INFO'
    }
    catch { Write-DebugError $_ 'Invoke-DisplayProfileResults' }
}

function dgvResults_CellFormatting {
    param($Sender, $EventArgs)
    try {
        if ($EventArgs.RowIndex -lt 0) { return }
        if (-not $Sender.Columns.Contains('Flags')) { return }
        $flags = [string]$Sender.Rows[$EventArgs.RowIndex].Cells['Flags'].Value
        if ([string]::IsNullOrEmpty($flags)) { return }
        if ($script:DarkMode) {
            if ($flags -like '*Misestimate*') { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(110, 40, 40) }
            elseif ($flags -like '*Warning*') { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(110, 75, 25) }
            else { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(85, 75, 25) }
        }
        else {
            if ($flags -like '*Misestimate*') { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 221, 221) }
            elseif ($flags -like '*Warning*') { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 236, 204) }
            else { $EventArgs.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 249, 214) }
        }
    }
    catch { }
}

# ===== Cost Analysis tab =====
function Get-TextSnippet {
    param([AllowNull()][string]$Text, [int]$Max = 90)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    $t = ($Text -replace '\s+', ' ').Trim()
    if ($t.Length -gt $Max) { $t = $t.Substring(0, $Max - 3) + '...' }
    return $t
}

function Invoke-CreateAndDisplayCharts {
    try {
        $script:State.ChartControls.Clear()
        $script:panelCharts.Controls.Clear()
        if ($null -eq $script:State.ProfileResults) { return }
        $dt = $script:State.ProfileResults
        $summary = @(Get-StatementSummary $dt)

        $container = New-Object System.Windows.Forms.FlowLayoutPanel
        $container.Dock = [System.Windows.Forms.DockStyle]::Fill
        $container.AutoScroll = $true
        $container.WrapContents = $false
        $container.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight

        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add('Statement summary (totals across executions)')
        $lines.Add('--------------------------------------------')
        foreach ($s in $summary) {
            $lines.Add(("Stmt {0,-4} | Execs {1,5:N0} | Cost {2,12:N4} | Actual Rows {3,12:N0} | Est Rows {4,12:N0} | {5}" -f $s['StmtId'], $s['Executions'], $s['TotalCost'], $s['ActualRows'], $s['EstRows'], (Get-TextSnippet $s['Text'] 90)))
        }
        if ($summary.Count -eq 0) { $lines.Add('(no statement rows found)') }
        $fc = Get-FlagCounts $dt
        $lines.Add('')
        $lines.Add(("Flags: {0} misestimate | {1} warning | {2} lookup | {3} sort | {4} large scan" -f $fc['Misestimate'], $fc['Warning'], $fc['Lookup'], $fc['Sort'], $fc['Scan']))

        if ($script:ChartingAvailable -and $summary.Count -gt 0) {
            $chart1 = New-Object System.Windows.Forms.DataVisualization.Charting.Chart
            $chart1.Size = New-Object System.Drawing.Size(600, 300)
            $chart1.BackColor = [System.Drawing.Color]::White
            $area1 = New-Object System.Windows.Forms.DataVisualization.Charting.ChartArea('Area1')
            $area1.AxisX.LabelStyle.Angle = -45
            $chart1.ChartAreas.Add($area1)
            $series1 = New-Object System.Windows.Forms.DataVisualization.Charting.Series('TotalSubtreeCost')
            $series1.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Column
            foreach ($s in $summary) { [void]$series1.Points.AddXY([string]$s['StmtId'], [double]$s['TotalCost']) }
            $chart1.Series.Add($series1)
            [void]$chart1.Titles.Add('Cost by Statement')
            $container.Controls.Add($chart1)
            $script:State.ChartControls.Add($chart1)

            $chart2 = New-Object System.Windows.Forms.DataVisualization.Charting.Chart
            $chart2.Size = New-Object System.Drawing.Size(600, 300)
            $chart2.BackColor = [System.Drawing.Color]::White
            $area2 = New-Object System.Windows.Forms.DataVisualization.Charting.ChartArea('Area2')
            $area2.AxisX.LabelStyle.Angle = -45
            $chart2.ChartAreas.Add($area2)
            $series2a = New-Object System.Windows.Forms.DataVisualization.Charting.Series('ActualRows')
            $series2a.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Column
            $series2b = New-Object System.Windows.Forms.DataVisualization.Charting.Series('EstimateRows')
            $series2b.ChartType = [System.Windows.Forms.DataVisualization.Charting.SeriesChartType]::Line
            $series2b.BorderWidth = 3
            foreach ($s in $summary) {
                [void]$series2a.Points.AddXY([string]$s['StmtId'], [double]$s['ActualRows'])
                [void]$series2b.Points.AddXY([string]$s['StmtId'], [double]$s['EstRows'])
            }
            $chart2.Series.Add($series2a)
            $chart2.Series.Add($series2b)
            [void]$chart2.Titles.Add('Estimate vs Actual Rows')
            $container.Controls.Add($chart2)
            $script:State.ChartControls.Add($chart2)
        }

        $summaryBox = New-Object System.Windows.Forms.TextBox
        $summaryBox.Multiline = $true
        $summaryBox.ScrollBars = 'Both'
        $summaryBox.WordWrap = $false
        $summaryBox.ReadOnly = $true
        $summaryBox.Font = New-Object System.Drawing.Font('Consolas', 9)
        $summaryBox.Size = New-Object System.Drawing.Size(900, 300)
        $summaryBox.Text = ($lines -join "`r`n")
        $container.Controls.Add($summaryBox)
        # Theme before parenting, so the snapshot holds the light colors (see Set-ThemeOnTree).
        if ($script:DarkMode) { Set-ThemeOnTree $container $true }
        $script:panelCharts.Controls.Add($container)
    }
    catch { Write-DebugError $_ 'Invoke-CreateAndDisplayCharts' }
}

# ===== Waits & IO tab =====
function Invoke-DisplayWaitsAndIo {
    try {
        # Waits
        $waits = @($script:State.WaitStats)
        $wt = New-Object System.Data.DataTable
        [void]$wt.Columns.Add('Wait Type', [string])
        [void]$wt.Columns.Add('Tasks', [long])
        [void]$wt.Columns.Add('Wait ms', [long])
        [void]$wt.Columns.Add('Signal ms', [long])
        [void]$wt.Columns.Add('% of Waits', [double])
        [void]$wt.Columns.Add('Meaning', [string])
        $totalWait = 0L
        foreach ($w in $waits) { if ($null -ne $w) { $totalWait += [long]$w['WaitTimeMs'] } }
        foreach ($w in $waits) {
            if ($null -eq $w) { continue }
            $r = $wt.NewRow()
            $r['Wait Type']  = [string]$w['WaitType']
            $r['Tasks']      = [long]$w['WaitingTasks']
            $r['Wait ms']    = [long]$w['WaitTimeMs']
            $r['Signal ms']  = [long]$w['SignalWaitMs']
            $r['% of Waits'] = if ($totalWait -gt 0) { [Math]::Round(([long]$w['WaitTimeMs'] * 100.0) / $totalWait, 1) } else { 0.0 }
            $r['Meaning']    = Get-WaitTypeExplanation -WaitType ([string]$w['WaitType']) -BlockingSpid 0 -Dop 0 -Status ''
            $wt.Rows.Add($r)
        }
        if ($script:dgvWaits) {
            $script:dgvWaits.DataSource = $wt
            foreach ($c in @('Tasks', 'Wait ms', 'Signal ms')) { if ($script:dgvWaits.Columns.Contains($c)) { $script:dgvWaits.Columns[$c].DefaultCellStyle.Format = 'N0' } }
        }

        # IO by table
        $ioRows = @(Get-IoRows)
        $it = New-Object System.Data.DataTable
        [void]$it.Columns.Add('Table', [string])
        foreach ($c in @('Scan Count', 'Logical Reads', 'Physical Reads', 'Read-Ahead Reads', 'LOB Logical Reads')) { [void]$it.Columns.Add($c, [long]) }
        [void]$it.Columns.Add('% of Logical Reads', [double])
        $totalLr = 0L
        foreach ($x in $ioRows) { $totalLr += [long]$x['LogicalReads'] }
        foreach ($x in $ioRows) {
            $r = $it.NewRow()
            $r['Table']             = [string]$x['Table']
            $r['Scan Count']        = [long]$x['ScanCount']
            $r['Logical Reads']     = [long]$x['LogicalReads']
            $r['Physical Reads']    = [long]$x['PhysicalReads']
            $r['Read-Ahead Reads']  = [long]$x['ReadAheadReads']
            $r['LOB Logical Reads'] = [long]$x['LobLogicalReads']
            $r['% of Logical Reads'] = if ($totalLr -gt 0) { [Math]::Round(([long]$x['LogicalReads'] * 100.0) / $totalLr, 1) } else { 0.0 }
            $it.Rows.Add($r)
        }
        if ($script:dgvIo) {
            $script:dgvIo.DataSource = $it
            foreach ($c in @('Scan Count', 'Logical Reads', 'Physical Reads', 'Read-Ahead Reads', 'LOB Logical Reads')) { if ($script:dgvIo.Columns.Contains($c)) { $script:dgvIo.Columns[$c].DefaultCellStyle.Format = 'N0' } }
        }

        # Totals label
        $parts = New-Object System.Collections.Generic.List[string]
        $t = $script:State.RunTotals
        if ($null -ne $t) {
            $src = if ($t['Source'] -eq 'monitor') { ' (last live sample)' } else { '' }
            $parts.Add(("CPU {0:N0} ms | Elapsed {1:N0} ms | Logical reads {2:N0} | Physical reads {3:N0} | Writes {4:N0}{5}" -f $t['CpuMs'], $t['ElapsedMs'], $t['LogicalReads'], $t['PhysicalReads'], $t['Writes'], $src))
        }
        elseif ($script:State.RunTotalsError) { $parts.Add('Run totals unavailable: ' + $script:State.RunTotalsError) }
        $ct = $script:State.CompileTotals
        $parts.Add(("Compile CPU {0:N0} ms over {1} compile(s)" -f $ct['CpuMs'], $ct['Count']))
        if ($script:State.WaitStatsError) { $parts.Add('Wait stats unavailable: ' + $script:State.WaitStatsError) }
        $ov = $script:State.OutputValues
        if ($null -ne $ov) {
            $ovText = @(foreach ($k in ($ov.Keys | Sort-Object)) { '{0}={1}' -f $k, $ov[$k] }) -join ', '
            $parts.Add('Outputs: ' + $ovText)
        }
        $rs = @($script:State.ProcResultSets)
        if ($rs.Count -gt 0) {
            $parts.Add(('Procedure result sets: {0} (rows: {1})' -f $rs.Count, (@($rs | ForEach-Object { $_['Rows'] }) -join ', ')))
        }
        if ($script:lblRunTotals) { $script:lblRunTotals.Text = ($parts -join "`r`n") }
    }
    catch { Write-DebugError $_ 'Invoke-DisplayWaitsAndIo' }
}

# ===== Messages (PRINT / STATISTICS IO / STATISTICS TIME) =====
function Receive-RunMessages {
    param([Parameter(Mandatory = $true)][hashtable]$SyncHash)
    $q = $SyncHash['MessageQueue']
    if ($null -eq $q) { return 0 }
    $batch = New-Object System.Collections.Generic.List[string]
    $msg = $null
    while ($batch.Count -lt 5000 -and $q.TryDequeue([ref]$msg)) { $batch.Add([string]$msg) }
    if ($batch.Count -eq 0) { return 0 }

    foreach ($m in $batch) {
        if (-not (Update-IoTotalsFromMessage -Message $m -Totals $script:State.IoTotals)) {
            [void](Update-TimeTotalsFromMessage -Message $m -Totals $script:State.CompileTotals)
        }
    }
    $text = ($batch -join "`r`n") + "`r`n"
    $ri = $script:State.RunInfo
    if ($null -ne $ri -and $ri['MessagesFile']) {
        try { [System.IO.File]::AppendAllText([string]$ri['MessagesFile'], $text, [System.Text.Encoding]::UTF8) } catch {}
    }
    if ($script:rtbMessages) {
        try {
            if (($script:rtbMessages.TextLength + $text.Length) -gt $script:MaxMessagesChars) {
                $keep = $script:rtbMessages.Text
                $cut = [Math]::Min($keep.Length, [int]($script:MaxMessagesChars / 2))
                $script:rtbMessages.Text = '[... older messages trimmed from view; the full log is in the diagnostic bundle ...]' + "`r`n" + $keep.Substring($cut)
            }
            $script:rtbMessages.AppendText($text)
        }
        catch {}
    }
    return $batch.Count
}

# ===== Plan XML tab =====
function Set-PlanView {
    param([AllowNull()][string]$Xml, [string]$Kind, [switch]$IsLive)
    if ([string]::IsNullOrWhiteSpace($Xml)) { return }
    if ($IsLive) { $script:State.LastLivePlanXml = $Xml }
    # Once the final actual plan exists, a late live snapshot must not replace it.
    if ($IsLive -and $script:State.LastActualPlanXml) { return }
    $script:State.LastPlanXml = $Xml
    $script:State.LastPlanKind = $Kind
    $script:State.LastPlanFilePath = $null
    if ($script:lblLivePlan) { $script:lblLivePlan.Text = ('{0} | {1:N0} KB | as of {2}' -f $Kind, ($Xml.Length / 1024), (Get-Date -Format 'HH:mm:ss')) }
    # Pretty-printing big plans is not free, so only render when the Plan tab is on screen.
    if ($script:tabResults -and $script:tabPlan -and $script:tabResults.SelectedTab -eq $script:tabPlan) {
        $script:txtLivePlan.Text = Format-XmlPretty $Xml
        $script:State.LivePlanDirty = $false
    }
    else { $script:State.LivePlanDirty = $true }
}

function tabResults_SelectedIndexChanged {
    try {
        if ($script:tabResults.SelectedTab -eq $script:tabPlan -and $script:State.LivePlanDirty -and $script:State.LastPlanXml) {
            $script:txtLivePlan.Text = Format-XmlPretty $script:State.LastPlanXml
            $script:State.LivePlanDirty = $false
        }
    }
    catch { Write-DebugError $_ 'tabResults_SelectedIndexChanged' }
}

# Asks the monitor runspace to grab a fresh live plan on its next poll (within ~2s). No SQL on the UI thread.
function btnCapturePlan_Click {
    try {
        $sh = $script:State.ProgressToken
        if (-not $script:State.ProfileInProgress -or $null -eq $sh) {
            Show-InfoDialog 'No query is running. The final actual plan (if enabled) appears here when a run finishes.'
            return
        }
        $sh['ForcePlanRefresh'] = $true
        Write-Log 'Live plan refresh requested; it will appear within a few seconds.' 'INFO'
    }
    catch { Write-DebugError $_ 'btnCapturePlan_Click' }
}


# ===== Run / monitor / stop =====

function New-RunSyncHash {
    param([string]$Token, [string]$ConnStr, [string]$AppName)
    return [hashtable]::Synchronized(@{
        Token                = $Token
        ConnStr              = $ConnStr
        AppName              = $AppName
        Results              = $null
        Error                = $null
        ServerErrors         = $null
        Done                 = $false
        SPID                 = $null
        LoginTime            = $null
        ProfileSetCount      = 0
        Cancelled            = $false
        CancelledBeforeStart = $false
        StopRequestedAt      = $null
        CancelRetried        = $false
        KillIssued           = $false
        KillResult           = $null
        KillError            = $null
        ActiveCommand        = $null
        BatchText            = $null
        MonitorProgress      = $null
        MonitorPlanXml       = $null
        MonitorPlanKind      = $null
        MonitorPlanAsOf      = $null
        ForcePlanRefresh     = $false
        MonitorError         = $null
        LivePlanStatsError   = $null
        StopMonitor          = $false
        MessageQueue         = (New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]')
        ActualPlans          = @()
        ActualPlanCount      = 0
        RunTotals            = $null
        RunTotalsError       = $null
        WaitStats            = @()
        WaitStatsError       = $null
        OutputValues         = $null
        ProcResultSets       = @()
        RollbackIntact       = $null
    })
}

# What can honestly be said about a rollback-mode run.
#   Confirmed  - the transaction opened by the profiler was still there at the end and was rolled back.
#   Incomplete - the procedure ended that transaction itself, so some changes may be permanent.
#   Unverified - the run failed or was stopped before the check.
function Get-RollbackOutcome {
    param([AllowNull()][object]$Intact, [AllowNull()][string]$ServerErrors)
    if ($ServerErrors -match '\bMsg 266,') { return 'Incomplete' }
    if ($null -eq $Intact) { return 'Unverified' }
    if ([bool]$Intact) { return 'Confirmed' }
    return 'Incomplete'
}

function Invoke-RunProfileWithProgress {
    Write-Log 'Starting stored procedure profile...' 'INFO'
    $procDisplay = $script:State.SelectedProcedure
    if ([string]::IsNullOrWhiteSpace($procDisplay) -or -not $script:State.ProcMap.ContainsKey($procDisplay)) { Show-ErrorDialog 'Please select a stored procedure first.'; return }
    if ($null -eq $script:State.Server -or $null -eq $script:State.Database) { Show-ErrorDialog 'Please select a server and database first.'; return }

    # F5 can arrive while a value is still being typed; commit it first or the old value is used.
    [void]$script:dgvParameters.EndEdit()

    $specs = $null
    try { $specs = Get-ParameterSpecsFromGrid }
    catch { Show-ErrorDialog ("Parameter problem:`n{0}" -f $_.Exception.Message); return }

    try {
        $procInfo    = $script:State.ProcMap[$procDisplay]
        $server      = $script:State.Server
        $database    = $script:State.Database
        $rollback    = [bool]$script:chkRollback.Checked
        $actualPlan  = [bool]$script:chkActualPlan.Checked
        $paramDisplay = Format-ParamSpecsForDisplay $specs

        Save-LastRunParamSet

        $script:State.ProfileInProgress = $true
        $script:State.ProfileStartTime  = Get-Date
        $script:State.ProfileEndTime    = $null
        $script:State.RunStatus         = $null
        $script:State.ProfileResults    = $null
        $script:State.LastPlanXml       = $null
        $script:State.LastPlanKind      = $null
        $script:State.LastPlanFilePath  = $null
        $script:State.LastLivePlanXml   = $null
        $script:State.LastActualPlanXml = $null
        $script:State.LivePlanDirty     = $false
        $script:State.RunTotals         = $null
        $script:State.RunTotalsError    = $null
        $script:State.WaitStats         = @()
        $script:State.WaitStatsError    = $null
        $script:State.OutputValues      = $null
        $script:State.ProcResultSets    = @()
        $script:State.IoTotals          = @{}
        $script:State.CompileTotals     = @{ CpuMs = 0; ElapsedMs = 0; Count = 0; LastHeader = '' }
        $script:State.LastHistoryRecord = $null
        $script:State.RollbackOutcome   = $null
        Set-SelectionLocked $true
        $script:btnRunProfile.Enabled  = $false
        $script:btnStopProfile.Enabled = $true
        $script:progressBar.Value = 0
        $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $script:progressBar.MarqueeAnimationSpeed = 25
        $script:lblStatus.Text = 'Status: Connecting...'
        Reset-LiveViews
        $script:dgvResults.DataSource = $null
        $script:State.ChartControls.Clear()
        if ($script:panelCharts) { $script:panelCharts.Controls.Clear() }

        $runId   = Get-Date -Format 'yyyyMMdd_HHmmss_fff'
        # Unique Application Name per run: lets the KILL fallback prove the SPID is still ours.
        $appName = 'SPProfiler_Run_' + ([guid]::NewGuid().ToString('N').Substring(0, 8))
        $token   = Get-SqlAccessToken
        $connStr = Get-ConnStr -Server $server -Database $database -AppName $appName -NoPooling

        $script:State.RunInfo = @{
            RunId        = $runId
            Subscription = if ($script:State.Subscription) { [string]$script:State.Subscription.Name } else { '' }
            Server       = [string]$server.FullyQualifiedDomainName
            ServerName   = [string]$server.ServerName
            Database     = [string]$database.DatabaseName
            Procedure    = $procDisplay
            ProcQuoted   = [string]$procInfo['Quoted']
            ProcObjectId = [int]$procInfo['ObjectId']
            Parameters   = $paramDisplay
            ParamValues  = (Get-ParamValuesFromGrid)
            RollbackMode = $rollback
            ActualPlan   = $actualPlan
            AppName      = $appName
            StartTime    = $script:State.ProfileStartTime
            MessagesFile = (Join-Path $script:DiagFolder ("messages_{0}.txt" -f $runId))
        }
        Update-StatusStrip

        Write-Log ("Connection: {0} / {1} (app {2})" -f $server.FullyQualifiedDomainName, $database.DatabaseName, $appName) 'DEBUG'
        Write-Log ("Executing: EXEC {0} {1}" -f $procInfo['Quoted'], $paramDisplay) 'INFO'
        if ($rollback) { Write-Log 'Rollback mode ON: the run is wrapped in BEGIN TRAN ... ROLLBACK.' 'WARN' }

        $syncHash = New-RunSyncHash -Token $token -ConnStr $connStr -AppName $appName
        $script:State.ProgressToken = $syncHash

        $runspace = [RunspaceFactory]::CreateRunspace()
        $runspace.Open()
        $ps = [PowerShell]::Create()
        $ps.Runspace = $runspace
        [void]$ps.AddScript($script:BackgroundProfileScript)
        [void]$ps.AddParameter('ConnStr', $connStr)
        [void]$ps.AddParameter('ProcQuoted', [string]$procInfo['Quoted'])
        [void]$ps.AddParameter('ParamSpecs', [object[]]$specs)
        [void]$ps.AddParameter('RollbackMode', $rollback)
        [void]$ps.AddParameter('CaptureActualPlan', $actualPlan)
        [void]$ps.AddParameter('CommandTimeout', $script:CommandTimeoutSeconds)
        [void]$ps.AddParameter('MaxActualPlans', $script:MaxActualPlans)
        [void]$ps.AddParameter('SyncHash', $syncHash)
        $script:State.BackgroundPower = $ps
        $script:State.BackgroundRunspace = $runspace
        $asyncResult = $ps.BeginInvoke()
        $script:lblStatus.Text = 'Status: Running... waiting for SPID'

        $monitorRunspace = [RunspaceFactory]::CreateRunspace()
        $monitorRunspace.Open()
        $monitorPs = [PowerShell]::Create()
        $monitorPs.Runspace = $monitorRunspace
        [void]$monitorPs.AddScript($script:MonitorScript)
        [void]$monitorPs.AddParameter('ConnStr', (Get-MonitorConnStr -Server $server -Database $database))
        [void]$monitorPs.AddParameter('Token', $token)
        [void]$monitorPs.AddParameter('ProcObjectId', [int]$procInfo['ObjectId'])
        [void]$monitorPs.AddParameter('LivePlanRefreshSeconds', $script:LivePlanRefreshSeconds)
        [void]$monitorPs.AddParameter('SyncHash', $syncHash)
        $script:State.MonitorPower    = $monitorPs
        $script:State.MonitorRunspace = $monitorRunspace
        $monitorAsyncResult = $monitorPs.BeginInvoke()

        if ($null -ne $script:ProgressTimer) { try { $script:ProgressTimer.Stop(); $script:ProgressTimer.Dispose() } catch {} }
        $script:ProgressTimer = New-Object System.Windows.Forms.Timer
        $script:ProgressTimer.Interval = 500
        $script:ProgressTimer.Tag = @{
            SyncHash           = $syncHash
            AsyncResult        = $asyncResult
            PS                 = $ps
            Runspace           = $runspace
            MonitorAsyncResult = $monitorAsyncResult
            MonitorPS          = $monitorPs
            MonitorRunspace    = $monitorRunspace
            TickCount          = 0
            LastDisplayedAsOf  = $null
            LastPlanAsOf       = $null
        }
        $script:ProgressTimer.Add_Tick({ Invoke-ProgressTick })
        $script:ProgressTimer.Start()
    }
    catch {
        Write-DebugError $_ 'Invoke-RunProfileWithProgress'
        Show-ErrorDialog ("Failed to start profile:`n{0}" -f $_.Exception.Message)
        $script:State.ProfileInProgress = $false
        $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
        $script:progressBar.Value = 0
        Set-SelectionLocked $false
        $script:btnStopProfile.Enabled = $false
        Enable-RunButtonIfReady
        Update-StatusStrip
    }
}

# One UI timer tick (every 500ms). Reads only in-memory data from the sync hashtable; never touches SQL.
function Invoke-ProgressTick {
    $timerData = $script:ProgressTimer.Tag
    $sh = $timerData['SyncHash']
    $ar = $timerData['AsyncResult']
    $timerData['TickCount'] = [int]$timerData['TickCount'] + 1
    try {
        [void](Receive-RunMessages -SyncHash $sh)

        if ($sh['SPID'] -and [int]$sh['SPID'] -gt 0) {
            $sessionId = [int]$sh['SPID']
            $mp = $sh['MonitorProgress']
            $sampleAgeSec = $null
            if ($null -ne $mp -and $mp['AsOf']) { $sampleAgeSec = ([datetime]::UtcNow - [datetime]$mp['AsOf']).TotalSeconds }
            $isFresh = ($null -ne $sampleAgeSec) -and ($null -eq $timerData['LastDisplayedAsOf'] -or $mp['AsOf'] -ne $timerData['LastDisplayedAsOf'])

            if ($null -ne $mp -and $mp['Found'] -and $isFresh) {
                $timerData['LastDisplayedAsOf'] = $mp['AsOf']
                $script:State.LastMonitorSample = $mp
                Add-LiveExecutionRow -Sample $mp
                Update-PositionProgress -Sample $mp
                $waitLine = if ([string]::IsNullOrWhiteSpace([string]$mp['WaitType'])) { '' } else { "  Wait: $($mp['WaitType'])" }
                $line1 = ("Running   Elapsed: {0}   CPU: {1}{2}" -f (Format-Duration ([long]$mp['ElapsedMs'])), (Format-Duration ([long]$mp['CpuMs'])), $waitLine)
                $line2 = ("Logical Reads: {0:N0}   Disk: {1:N0}   Writes: {2:N0}" -f [long]$mp['LogicalReads'], [long]$mp['Reads'], [long]$mp['Writes'])
                $script:lblStatus.Text = "$line1`r`n$line2`r`n$($script:State.PositionText)"
            }
            elseif ($null -ne $mp -and $mp['Found'] -and $sampleAgeSec -gt 8) {
                $err = if ($sh['MonitorError']) { " | $($sh['MonitorError'])" } else { '' }
                $script:lblStatus.Text = ("Running... (live stats stalled, last update {0:N0}s ago{1})" -f $sampleAgeSec, $err)
            }
            elseif ($null -ne $mp -and -not $mp['Found']) {
                $script:lblStatus.Text = ("Running... (SPID {0} has no active request; finishing up)" -f $sessionId)
            }
            elseif ($sh['MonitorError']) {
                $script:lblStatus.Text = 'Running... (progress poll unavailable: ' + $sh['MonitorError'] + ')'
            }
            elseif ($null -eq $mp) {
                $script:lblStatus.Text = ("Running... waiting for first progress sample (SPID {0})" -f $sessionId)
            }

            if ($sh['MonitorPlanAsOf'] -and $sh['MonitorPlanAsOf'] -ne $timerData['LastPlanAsOf']) {
                $timerData['LastPlanAsOf'] = $sh['MonitorPlanAsOf']
                Set-PlanView -Xml ([string]$sh['MonitorPlanXml']) -Kind ([string]$sh['MonitorPlanKind']) -IsLive
            }
        }
        else {
            $script:lblStatus.Text = ("Running... waiting for background SPID (tick #{0})" -f $timerData['TickCount'])
        }

        Invoke-StopEscalation -SyncHash $sh
        Show-KillFeedback -SyncHash $sh

        if ($ar.IsCompleted -or $sh['Done']) {
            $script:ProgressTimer.Stop()
            try { $timerData['PS'].EndInvoke($ar) | Out-Null } catch {}
            Complete-ProfileRun -TimerData $timerData
        }
    }
    catch {
        Write-Log ("Timer tick error: {0}" -f $_.Exception.Message) 'ERROR'
    }
}

# After Stop: re-send Cancel() once if the query is still running, then send a verified KILL.
function Invoke-StopEscalation {
    param([Parameter(Mandatory = $true)][hashtable]$SyncHash)
    if (-not $SyncHash['Cancelled'] -or $SyncHash['Done'] -or $null -eq $SyncHash['StopRequestedAt']) { return }
    $since = ((Get-Date) - [datetime]$SyncHash['StopRequestedAt']).TotalSeconds
    if (-not $SyncHash['CancelRetried'] -and $since -ge $script:CancelRetrySeconds) {
        $SyncHash['CancelRetried'] = $true
        $cmd = $SyncHash['ActiveCommand']
        if ($null -ne $cmd) {
            try { $cmd.Cancel(); Write-Log 'Query still running; re-sent SqlCommand.Cancel().' 'WARN' }
            catch { Write-Log ("SqlCommand.Cancel() retry threw: {0}" -f $_.Exception.Message) 'WARN' }
        }
    }
    if (-not $SyncHash['KillIssued'] -and $since -ge $script:KillDelaySeconds -and $SyncHash['SPID'] -and [int]$SyncHash['SPID'] -gt 0) {
        $SyncHash['KillIssued'] = $true
        Start-VerifiedKill -SyncHash $SyncHash
    }
}

function Start-VerifiedKill {
    param([Parameter(Mandatory = $true)][hashtable]$SyncHash)
    try {
        $spid = [int]$SyncHash['SPID']
        $token = Get-SqlAccessToken     # fresh token: the run's token may be over an hour old
        $ri = $script:State.RunInfo
        $killConnStr = Get-ConnStr -Server $script:State.Server -Database $script:State.Database -AppName 'SPProfiler_Kill' -NoPooling -ConnectTimeout 10
        if ($null -ne $ri) {
            # Use the run's server/database even if the selection somehow changed.
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder($killConnStr)
            $b['Data Source'] = "tcp:$($ri['Server']),1433"
            $b['Initial Catalog'] = [string]$ri['Database']
            $killConnStr = $b.ConnectionString
        }
        $rs = [RunspaceFactory]::CreateRunspace()
        $rs.Open()
        $kps = [PowerShell]::Create()
        $kps.Runspace = $rs
        [void]$kps.AddScript($script:KillScript)
        [void]$kps.AddParameter('ConnStr', $killConnStr)
        [void]$kps.AddParameter('Token', $token)
        [void]$kps.AddParameter('SessionId', $spid)
        [void]$kps.AddParameter('AppName', [string]$SyncHash['AppName'])
        [void]$kps.AddParameter('LoginTime', $SyncHash['LoginTime'])
        [void]$kps.AddParameter('SyncHash', $SyncHash)
        $kar = $kps.BeginInvoke()
        $script:State.KillJobs.Add(@{ PS = $kps; RS = $rs; AR = $kar })
        Write-Log ("SPID {0} still running {1}s after Stop; sending a verified KILL (only if the session is still this run's)." -f $spid, $script:KillDelaySeconds) 'WARN'
    }
    catch {
        Write-DebugError $_ 'Start-VerifiedKill'
        Write-Log ("Could not start KILL for SPID {0}. Kill it manually in SSMS if it is still running." -f $SyncHash['SPID']) 'WARN'
    }
}

function Show-KillFeedback {
    param([Parameter(Mandatory = $true)][hashtable]$SyncHash)
    $spid = $SyncHash['SPID']
    if ($SyncHash['KillError']) {
        $msg = [string]$SyncHash['KillError']
        $SyncHash['KillError'] = $null
        Write-Log ("KILL for SPID {0} failed: {1}" -f $spid, $msg) 'ERROR'
        if ($msg -match 'AccessToken property') {
            Write-Log 'This is a script/environment issue (stale SqlConnection assembly resolution), not a permissions problem. Restart the profiler before the next run.' 'WARN'
        }
        else {
            Write-Log ("Azure SQL Database requires the KILL DATABASE CONNECTION permission for KILL (implied by CONTROL on the database or ALTER ANY CONNECTION at server level; the server admin login has it). If SPID {0} is still running, kill it manually: KILL {0}" -f $spid) 'WARN'
        }
        $script:lblStatus.Text = ("Status: KILL failed for SPID {0}, see log." -f $spid)
    }
    if ($SyncHash['KillResult']) {
        $r = [string]$SyncHash['KillResult']
        $SyncHash['KillResult'] = $null
        switch ($r) {
            'Sent'       { Write-Log ("Verified KILL sent for SPID {0}." -f $spid) 'SUCCESS' }
            'NotRunning' { Write-Log ("KILL not needed: SPID {0} is no longer running this run's request." -f $spid) 'INFO' }
            'Unverified' { Write-Log ("KILL skipped: could not confirm SPID {0} belongs to this run (needs VIEW DATABASE STATE to see other sessions). If it is still running, kill it manually: KILL {0}" -f $spid) 'WARN' }
        }
    }
}

function Complete-ProfileRun {
    param([Parameter(Mandatory = $true)][hashtable]$TimerData)
    $sh = $TimerData['SyncHash']

    # Final drain of info messages (loop: Receive-RunMessages takes at most 5000 per call).
    while ((Receive-RunMessages -SyncHash $sh) -gt 0) { }

    $script:State.ProfileEndTime = Get-Date
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.MarqueeAnimationSpeed = 0

    $status = 'Completed'
    if ($sh['Cancelled']) { $status = 'Stopped' }
    elseif ($sh['Error']) { $status = 'Failed' }
    $script:State.RunStatus = $status

    # ---- collect results ----
    $results = $sh['Results']
    $hasRows = ($null -ne $results -and $results.Rows.Count -gt 0)
    if ($hasRows) {
        $script:State.ProfileResults = $results
        Invoke-DisplayProfileResults
        Invoke-CreateAndDisplayCharts
    }

    $script:State.RunTotals      = $sh['RunTotals']
    $script:State.RunTotalsError = $sh['RunTotalsError']
    if ($null -eq $script:State.RunTotals -and $null -ne $script:State.LastMonitorSample) {
        $m = $script:State.LastMonitorSample
        $script:State.RunTotals = @{ CpuMs = [long]$m['CpuMs']; ElapsedMs = [long]$m['ElapsedMs']; LogicalReads = [long]$m['LogicalReads']; PhysicalReads = [long]$m['Reads']; Writes = [long]$m['Writes']; Source = 'monitor' }
    }
    $script:State.WaitStats      = @($sh['WaitStats'])
    $script:State.WaitStatsError = $sh['WaitStatsError']
    $script:State.OutputValues   = $sh['OutputValues']
    $script:State.ProcResultSets = @($sh['ProcResultSets'])
    Invoke-DisplayWaitsAndIo

    if ($null -ne $script:State.OutputValues) {
        foreach ($k in ($script:State.OutputValues.Keys | Sort-Object)) { Write-Log ("Output {0} = {1}" -f $k, $script:State.OutputValues[$k]) 'INFO' }
    }
    if ($script:State.ProcResultSets.Count -gt 0) {
        Write-Log ("Procedure returned {0} result set(s) (row counts: {1})." -f $script:State.ProcResultSets.Count, (@($script:State.ProcResultSets | ForEach-Object { $_['Rows'] }) -join ', ')) 'INFO'
    }

    # ---- final actual plan ----
    $plans = @($sh['ActualPlans'])
    if ($plans.Count -gt 0) {
        $merged = Merge-ShowPlanXml -Plans ([string[]]$plans)
        $script:State.LastActualPlanXml = $merged
        $kind = 'Actual plan (final): {0} statement execution(s)' -f $plans.Count
        if ([int]$sh['ActualPlanCount'] -gt $plans.Count) {
            $kind += (', first {0} of {1} kept' -f $plans.Count, $sh['ActualPlanCount'])
            Write-Log ("Kept the first {0} of {1} actual plans." -f $plans.Count, $sh['ActualPlanCount']) 'WARN'
        }
        Set-PlanView -Xml $merged -Kind $kind
    }

    # ---- status text ----
    $rbNote = ''
    $rbWarning = $null
    $script:State.RollbackOutcome = $null
    if ($null -ne $script:State.RunInfo -and $script:State.RunInfo['RollbackMode'] -and -not $sh['CancelledBeforeStart']) {
        $script:State.RollbackOutcome = Get-RollbackOutcome -Intact $sh['RollbackIntact'] -ServerErrors ([string]$sh['ServerErrors'])
        switch ($script:State.RollbackOutcome) {
            'Confirmed'  { $rbNote = ' (rolled back)' }
            'Unverified' {
                $rbNote = ' (rollback not verified)'
                Write-Log 'Rollback not verified: the run ended before the check. An open transaction is rolled back when the connection closes, but anything the procedure committed itself stays committed.' 'WARN'
            }
            'Incomplete' {
                $rbNote = ' (NOT fully rolled back)'
                $rbWarning = 'Rollback mode did NOT fully protect this run: the procedure ended the transaction itself (COMMIT or ROLLBACK inside it). Some changes may be permanent. Check the data.'
                Write-Log $rbWarning 'ERROR'
            }
        }
    }
    $script:progressBar.Value = 0
    $dialogText = $null
    switch ($status) {
        'Stopped' {
            if ($sh['CancelledBeforeStart']) { $script:lblStatus.Text = 'Status: Stopped before the procedure started.' }
            elseif ($hasRows) { $script:lblStatus.Text = ("Status: Stopped by user - partial results ({0} rows){1}" -f $results.Rows.Count, $rbNote) }
            else { $script:lblStatus.Text = 'Status: Stopped by user' + $rbNote }
            Write-Log $script:lblStatus.Text 'WARN'
        }
        'Failed' {
            # Capture and clear so a re-entrant tick can never show the dialog twice.
            $capturedError        = [string]$sh['Error']
            $capturedServerErrors = $sh['ServerErrors']
            $sh['Error'] = $null
            $sh['ServerErrors'] = $null
            Write-Log ("Profile execution error: {0}" -f $capturedError) 'ERROR'
            if ($capturedServerErrors) { Write-Log ("SQL Server error detail:`n{0}" -f $capturedServerErrors) 'ERROR' }
            if ($null -ne $script:State.RunInfo -and $script:State.RunInfo['ActualPlan'] -and ($capturedError + [string]$capturedServerErrors) -match 'STATISTICS') {
                Write-Log 'The error mentions STATISTICS. Try again with "Capture final actual plan" unticked.' 'WARN'
            }
            $dialogText = "Stored procedure execution failed:`n`n{0}" -f $capturedError
            if ($capturedServerErrors) { $dialogText += "`n`nSQL Server error detail:`n{0}" -f $capturedServerErrors }
            if ($hasRows) {
                $dialogText += ("`n`nPartial results ({0} plan rows from {1} statement execution(s)) are shown in the Merged Results and Cost Analysis tabs." -f $results.Rows.Count, $sh['ProfileSetCount'])
                $script:lblStatus.Text = ("Status: FAILED - partial results: {0} rows from {1} stmt(s){2}" -f $results.Rows.Count, $sh['ProfileSetCount'], $rbNote)
            }
            else { $script:lblStatus.Text = 'Status: FAILED - no results collected' + $rbNote }
        }
        default {
            $script:progressBar.Value = 100
            if ($hasRows) { $script:lblStatus.Text = ("Complete: {0} plan rows from {1} statement execution(s){2}" -f $results.Rows.Count, $sh['ProfileSetCount'], $rbNote) }
            else { $script:lblStatus.Text = 'Status: Complete - no profile rows' + $rbNote }
            Write-Log $script:lblStatus.Text 'SUCCESS'
        }
    }

    if ($rbWarning) { $dialogText = if ($dialogText) { "$rbWarning`n`n$dialogText" } else { $rbWarning } }

    # ---- history ----
    try {
        $rec = New-RunHistoryRecord -Status $status
        $path = Save-RunHistory -Record $rec
        Write-Log ("Run saved to history: {0}" -f $path) 'DEBUG'
        Update-HistoryGrid
    }
    catch { Write-DebugError $_ 'Complete-ProfileRun/history' }

    # ---- cleanup ----
    try { $TimerData['PS'].Dispose() } catch {}
    try { $TimerData['Runspace'].Close() } catch {}
    try { $TimerData['Runspace'].Dispose() } catch {}

    # The monitor exits within a few seconds of StopMonitor (it may be mid-sleep or mid-query).
    # Poll once a second and only dispose runspaces whose pipelines have finished, so the UI thread
    # never waits on them and nothing is disposed while still running. Gives up after 60 tries.
    $sh['StopMonitor'] = $true
    $cleanupTimer = New-Object System.Windows.Forms.Timer
    $cleanupTimer.Interval = 1000
    $cleanupTimer.Tag = @{ PS = $TimerData['MonitorPS']; RS = $TimerData['MonitorRunspace']; AR = $TimerData['MonitorAsyncResult']; Timer = $cleanupTimer; Tries = 0; MonitorDone = $false }
    $cleanupTimer.Add_Tick({
        $td = $this.Tag
        $td['Tries'] = [int]$td['Tries'] + 1
        $giveUp = ([int]$td['Tries'] -ge 60)
        if (-not $td['MonitorDone']) {
            $ar = $td['AR']
            if ($null -eq $ar -or $ar.IsCompleted) {
                try { if ($null -ne $ar) { $td['PS'].EndInvoke($ar) | Out-Null } } catch {}
                try { $td['PS'].Dispose() } catch {}
                try { $td['RS'].Close(); $td['RS'].Dispose() } catch {}
                $td['MonitorDone'] = $true
            }
            elseif ($giveUp) { $td['MonitorDone'] = $true }   # leave it; it ends on its own when the query returns
        }
        foreach ($job in @($script:State.KillJobs)) {
            if ($job['AR'].IsCompleted) {
                try { $job['PS'].EndInvoke($job['AR']) | Out-Null } catch {}
                try { $job['PS'].Dispose() } catch {}
                try { $job['RS'].Close(); $job['RS'].Dispose() } catch {}
                [void]$script:State.KillJobs.Remove($job)
            }
        }
        if (($td['MonitorDone'] -and $script:State.KillJobs.Count -eq 0) -or $giveUp) {
            $td['Timer'].Stop()
            $td['Timer'].Dispose()
        }
    })
    $cleanupTimer.Start()

    $script:State.MonitorPower       = $null
    $script:State.MonitorRunspace    = $null
    $script:State.BackgroundPower    = $null
    $script:State.BackgroundRunspace = $null
    $script:State.ProfileInProgress  = $false
    Set-SelectionLocked $false
    $script:btnStopProfile.Enabled = $false
    Enable-RunButtonIfReady
    Update-StatusStrip

    if ($dialogText) { Show-ErrorDialog $dialogText }
}

function btnRunProfile_Click { Invoke-RunProfileWithProgress }

function btnStopProfile_Click {
    if (-not $script:State.ProfileInProgress) { return }
    Write-Log 'Stop requested by user' 'WARN'
    try {
        $script:btnStopProfile.Enabled = $false
        $script:lblStatus.Text = 'Status: Stopping...'
        $script:lblStatus.Refresh()
        $sh = $script:State.ProgressToken
        if ($null -eq $sh) { return }

        # Order matters: set Cancelled BEFORE reading ActiveCommand (see the background script).
        $sh['StopRequestedAt'] = Get-Date
        $sh['Cancelled'] = $true

        # PRIMARY: SqlCommand.Cancel() sends a TDS attention on the existing connection. No special
        # permission needed and it interrupts lock waits too.
        $cmd = $sh['ActiveCommand']
        if ($null -ne $cmd) {
            try {
                $cmd.Cancel()
                Write-Log ("SqlCommand.Cancel() sent for SPID {0}." -f $sh['SPID']) 'WARN'
            }
            catch { Write-Log ("SqlCommand.Cancel() threw: {0}" -f $_.Exception.Message) 'WARN' }
        }
        else {
            Write-Log 'Stop requested before the procedure started; it will not be started.' 'WARN'
        }
        Write-Log ("If the query is still running after {0}s, a verified KILL is sent (only if the session is still this run's)." -f $script:KillDelaySeconds) 'INFO'
    }
    catch {
        Write-DebugError $_ 'btnStopProfile_Click'
    }
}

# Called from FormClosing after the user confirmed. Best effort; never blocks on SQL.
function Stop-ActiveRunForClose {
    try {
        $sh = $script:State.ProgressToken
        if ($null -ne $sh) {
            $sh['StopRequestedAt'] = Get-Date
            $sh['Cancelled'] = $true
            $sh['StopMonitor'] = $true
            $cmd = $sh['ActiveCommand']
            if ($null -ne $cmd) { try { $cmd.Cancel() } catch {} }
        }
        if ($null -ne $script:ProgressTimer) { try { $script:ProgressTimer.Stop() } catch {} }
        foreach ($p in @($script:State.BackgroundPower, $script:State.MonitorPower)) {
            if ($null -ne $p) { try { [void]$p.BeginStop($null, $null) } catch {} }
        }
        Write-Log 'Closing: cancel sent to the running query.' 'WARN'
    }
    catch { Write-DebugError $_ 'Stop-ActiveRunForClose' }
}

# ===== Selection handlers =====
function btnLogin_Click { Invoke-AzureLogin }

function cbSubscription_SelectedIndexChanged {
    if ($script:State.SuppressEvents) { return }
    $selected = $script:cbSubscription.SelectedItem
    if ([string]::IsNullOrWhiteSpace($selected)) { return }
    # By position, not by name: two subscriptions can have the same display name.
    $script:State.Subscription = $script:State.Subscriptions[$script:cbSubscription.SelectedIndex]
    Clear-Downstream -From Subscription
    Invoke-LoadServers | Out-Null
    Update-StatusStrip
}

function cbServer_SelectedIndexChanged {
    if ($script:State.SuppressEvents) { return }
    $selected = $script:cbServer.SelectedItem
    if ([string]::IsNullOrWhiteSpace($selected)) { return }
    $script:State.Server = $script:State.Servers | Where-Object { $_.ServerName -eq $selected } | Select-Object -First 1
    Clear-Downstream -From Server
    Invoke-LoadDatabases | Out-Null
    Update-StatusStrip
}

function cbDatabase_SelectedIndexChanged {
    if ($script:State.SuppressEvents) { return }
    $selected = $script:cbDatabase.SelectedItem
    if ([string]::IsNullOrWhiteSpace($selected)) { return }
    $script:State.Database = $script:State.Databases | Where-Object { $_.DatabaseName -eq $selected } | Select-Object -First 1
    Clear-Downstream -From Database
    Invoke-LoadProcedures | Out-Null
    Update-StatusStrip
    Update-HistoryGrid
}

function cbProcedure_SelectedIndexChanged {
    if ($script:State.SuppressEvents) { return }
    $selected = $script:cbProcedure.SelectedItem
    if ([string]::IsNullOrWhiteSpace($selected)) {
        $script:State.SelectedProcedure = $null
        $script:dgvParameters.Rows.Clear()
        Update-ParamSetList
        Enable-RunButtonIfReady
        return
    }
    $script:State.SelectedProcedure = [string]$selected
    Invoke-LoadParameters | Out-Null
    Update-HistoryGrid
}

function txtProcFilter_TextChanged {
    try {
        if ($null -eq $script:State.Procedures -or @($script:State.Procedures).Count -eq 0) { return }
        $prev = $script:State.SelectedProcedure
        $still = Update-ProcedureList -PreferName $prev
        if (-not $still -and $null -ne $prev) {
            # The selected proc was filtered out: nothing is selected until the user picks one.
            $script:dgvParameters.Rows.Clear()
            Update-ParamSetList
        }
        Enable-RunButtonIfReady
    }
    catch { Write-DebugError $_ 'txtProcFilter_TextChanged' }
}

# ===== Refresh buttons (keep the current selection when it still exists) =====
function Invoke-RefreshSubscriptions {
    try {
        if ($null -eq $script:State.Context) { Show-InfoDialog 'Sign in to Azure first.'; return }
        $prev = [string]$script:cbSubscription.SelectedItem
        Invoke-LoadSubscriptions -PreferName $prev | Out-Null
        if ([string]$script:cbSubscription.SelectedItem -ne $prev) { Clear-Downstream -From Subscription }
        Update-StatusStrip
    }
    catch { Write-DebugError $_ 'Invoke-RefreshSubscriptions'; Show-ErrorDialog $_.Exception.Message }
}

function Invoke-RefreshServers {
    try {
        if ($null -eq $script:State.Subscription) { Show-InfoDialog 'Choose a subscription first.'; return }
        $prev = [string]$script:cbServer.SelectedItem
        Invoke-LoadServers -PreferName $prev | Out-Null
        if ([string]$script:cbServer.SelectedItem -ne $prev) { Clear-Downstream -From Server }
        Update-StatusStrip
    }
    catch { Write-DebugError $_ 'Invoke-RefreshServers'; Show-ErrorDialog $_.Exception.Message }
}

function Invoke-RefreshDatabases {
    try {
        if ($null -eq $script:State.Server) { Show-InfoDialog 'Choose a server first.'; return }
        $prev = [string]$script:cbDatabase.SelectedItem
        Invoke-LoadDatabases -PreferName $prev | Out-Null
        if ([string]$script:cbDatabase.SelectedItem -ne $prev) { Clear-Downstream -From Database }
        Update-StatusStrip
    }
    catch { Write-DebugError $_ 'Invoke-RefreshDatabases'; Show-ErrorDialog $_.Exception.Message }
}

function Invoke-RefreshProcedures {
    try {
        if ($null -eq $script:State.Database) { Show-InfoDialog 'Choose a database first.'; return }
        $prev = $script:State.SelectedProcedure
        $typed = Get-ParamValuesFromGrid
        Invoke-LoadProcedures -PreferName $prev | Out-Null
        # Keep values typed but not yet run when the same proc is still selected.
        if ($null -ne $prev -and $script:State.SelectedProcedure -eq $prev) { Set-ParamGridValues $typed }
    }
    catch { Write-DebugError $_ 'Invoke-RefreshProcedures'; Show-ErrorDialog $_.Exception.Message }
}

####################################################################################################
# Part B - History and saved parameter sets
# Owns: ConvertTo-HashtableDeep, Read-JsonFile, Write-JsonFile, Get-ParamSetKey, Update-ParamSetList,
#       Save-LastRunParamSet, Invoke-ApplyParamSet, cbParamSets_SelectedIndexChanged,
#       btnSaveParamSet_Click, btnDeleteParamSet_Click, New-RunHistoryRecord, Save-RunHistory,
#       Get-RunHistory, Update-HistoryGrid, Invoke-HistoryCompare, Show-RunComparison,
#       Invoke-HistoryOpenFolder, Invoke-HistoryDelete
####################################################################################################

# ----- JSON helpers -----

function ConvertTo-HashtableDeep {
    param([Parameter(Mandatory = $false)][object]$InputObject)

    if ($null -eq $InputObject) { return $null }

    if ($InputObject -is [System.Collections.IDictionary]) {
        $result = @{}
        foreach ($key in $InputObject.Keys) {
            $result[$key] = ConvertTo-HashtableDeep $InputObject[$key]
        }
        return $result
    }

    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        $result = @{}
        foreach ($prop in $InputObject.PSObject.Properties) {
            $result[$prop.Name] = ConvertTo-HashtableDeep $prop.Value
        }
        return $result
    }

    if (($InputObject -is [System.Collections.IEnumerable]) -and -not ($InputObject -is [string])) {
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($item in $InputObject) {
            $items.Add((ConvertTo-HashtableDeep $item))
        }
        return , ($items.ToArray())
    }

    return $InputObject
}

function Read-JsonFile {
    param([Parameter(Mandatory = $true)][string]$Path)

    try {
        if (-not (Test-Path -LiteralPath $Path)) { return $null }
        $text = [System.IO.File]::ReadAllText($Path)
        if ([string]::IsNullOrWhiteSpace($text)) { return $null }
        $parsed = ConvertFrom-Json -InputObject $text -ErrorAction Stop
        return (ConvertTo-HashtableDeep $parsed)
    }
    catch {
        Write-DebugError $_ 'Read-JsonFile'
        return $null
    }
}

function Write-JsonFile {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][object]$Object
    )

    $folder = Split-Path -Path $Path -Parent
    if ($folder -and -not (Test-Path -LiteralPath $folder)) {
        [void](New-Item -ItemType Directory -Path $folder -Force)
    }

    $json = ConvertTo-Json -InputObject $Object -Depth 10
    [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($true)))
}

# ----- Saved parameter sets -----

function Get-ParamSetKey {
    if ($null -eq $script:State.Server) { return $null }
    if ($null -eq $script:State.Database) { return $null }
    if ([string]::IsNullOrWhiteSpace($script:State.SelectedProcedure)) { return $null }

    $serverFqdn = $script:State.Server.FullyQualifiedDomainName
    $dbName = $script:State.Database.DatabaseName
    if ([string]::IsNullOrWhiteSpace($serverFqdn)) { return $null }
    if ([string]::IsNullOrWhiteSpace($dbName)) { return $null }

    return "$serverFqdn|$dbName|$($script:State.SelectedProcedure)"
}

function Update-ParamSetList {
    $script:State.SuppressEvents = $true
    try {
        $script:cbParamSets.Items.Clear()

        $key = Get-ParamSetKey
        if ([string]::IsNullOrWhiteSpace($key)) { return }

        $all = Read-JsonFile -Path $script:ParamSetsFile
        if ($null -eq $all) { return }
        if (-not $all.ContainsKey($key)) { return }

        $sets = $all[$key]
        if ($null -eq $sets) { return }

        $names = New-Object System.Collections.Generic.List[string]
        foreach ($name in $sets.Keys) {
            if ($name -eq $script:LastRunSetName) { continue }
            $names.Add($name)
        }
        $sortedNames = $names | Sort-Object

        if ($sets.ContainsKey($script:LastRunSetName)) {
            [void]$script:cbParamSets.Items.Add($script:LastRunSetName)
        }
        foreach ($name in $sortedNames) {
            [void]$script:cbParamSets.Items.Add($name)
        }

        $script:cbParamSets.SelectedIndex = -1
    }
    catch {
        Write-DebugError $_ 'Update-ParamSetList'
    }
    finally {
        $script:State.SuppressEvents = $false
    }
}

# Reads the saved sets before writing. If the file exists but cannot be read, it is renamed
# instead of being overwritten, so earlier saved sets are not lost.
function Read-ParamSetStore {
    $all = Read-JsonFile -Path $script:ParamSetsFile
    if ($null -ne $all) { return $all }
    if ((Test-Path -LiteralPath $script:ParamSetsFile) -and (Get-Item -LiteralPath $script:ParamSetsFile).Length -gt 0) {
        $keep = '{0}.unreadable-{1}' -f $script:ParamSetsFile, (Get-Date -Format 'yyyyMMddHHmmss')
        Move-Item -LiteralPath $script:ParamSetsFile -Destination $keep -ErrorAction Stop
        Write-Log ("The saved parameter sets could not be read. The old file was kept as {0}" -f $keep) 'WARN'
    }
    return @{}
}

function Save-LastRunParamSet {
    try {
        $key = Get-ParamSetKey
        if ([string]::IsNullOrWhiteSpace($key)) { return }

        $values = Get-ParamValuesFromGrid

        $all = Read-ParamSetStore
        if (-not $all.ContainsKey($key)) { $all[$key] = @{} }

        $all[$key][$script:LastRunSetName] = $values

        Write-JsonFile -Path $script:ParamSetsFile -Object $all
    }
    catch {
        Write-Log ("Failed to save last-run parameter set: {0}" -f $_.Exception.Message) 'WARN'
    }
}

function Invoke-ApplyParamSet {
    param([Parameter(Mandatory = $true)][string]$Name)

    try {
        $key = Get-ParamSetKey
        if ([string]::IsNullOrWhiteSpace($key)) { return $false }

        $all = Read-JsonFile -Path $script:ParamSetsFile
        if ($null -eq $all) { return $false }
        if (-not $all.ContainsKey($key)) { return $false }

        $sets = $all[$key]
        if ($null -eq $sets) { return $false }
        if (-not $sets.ContainsKey($Name)) { return $false }

        Set-ParamGridValues $sets[$Name]
        return $true
    }
    catch {
        Write-DebugError $_ 'Invoke-ApplyParamSet'
        return $false
    }
}

function cbParamSets_SelectedIndexChanged {
    try {
        if ($script:State.SuppressEvents) { return }
        if ($script:cbParamSets.SelectedIndex -lt 0) { return }

        $name = [string]$script:cbParamSets.SelectedItem
        if ([string]::IsNullOrWhiteSpace($name)) { return }

        if (Invoke-ApplyParamSet -Name $name) {
            Write-Log ("Applied parameter set '{0}'." -f $name) 'INFO'
        }
    }
    catch {
        Write-DebugError $_ 'cbParamSets_SelectedIndexChanged'
    }
}

function btnSaveParamSet_Click {
    try {
        $key = Get-ParamSetKey
        if ([string]::IsNullOrWhiteSpace($key)) {
            Show-ErrorDialog 'Select a subscription, server, database and stored procedure first.'
            return
        }

        $name = [Microsoft.VisualBasic.Interaction]::InputBox('Name for this parameter set:', 'Save parameter set', '')
        if ([string]::IsNullOrWhiteSpace($name)) { return }

        $values = Get-ParamValuesFromGrid

        $all = Read-ParamSetStore
        if (-not $all.ContainsKey($key)) { $all[$key] = @{} }

        $all[$key][$name] = $values

        Write-JsonFile -Path $script:ParamSetsFile -Object $all

        Update-ParamSetList

        $script:State.SuppressEvents = $true
        try {
            $idx = $script:cbParamSets.Items.IndexOf($name)
            if ($idx -ge 0) { $script:cbParamSets.SelectedIndex = $idx }
        }
        finally { $script:State.SuppressEvents = $false }

        Write-Log ("Saved parameter set '{0}'." -f $name) 'SUCCESS'
    }
    catch {
        Write-DebugError $_ 'btnSaveParamSet_Click'
        Show-ErrorDialog ("Failed to save parameter set:`n{0}" -f $_.Exception.Message)
    }
}

function btnDeleteParamSet_Click {
    try {
        if ($script:cbParamSets.SelectedIndex -lt 0) {
            Show-ErrorDialog 'Select a saved parameter set to delete.'
            return
        }
        $name = [string]$script:cbParamSets.SelectedItem

        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "Delete parameter set '$name'?",
            'SP Execution Profiler',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        $key = Get-ParamSetKey
        if ([string]::IsNullOrWhiteSpace($key)) { return }

        $all = Read-JsonFile -Path $script:ParamSetsFile
        if ($null -eq $all) { return }
        if (-not $all.ContainsKey($key)) { return }

        $sets = $all[$key]
        if ($null -ne $sets -and $sets.ContainsKey($name)) {
            $sets.Remove($name)
            Write-JsonFile -Path $script:ParamSetsFile -Object $all
        }

        Update-ParamSetList
        Write-Log ("Deleted parameter set '{0}'." -f $name) 'INFO'
    }
    catch {
        Write-DebugError $_ 'btnDeleteParamSet_Click'
        Show-ErrorDialog ("Failed to delete parameter set:`n{0}" -f $_.Exception.Message)
    }
}

# ----- Run history -----

function New-RunHistoryRecord {
    param(
        [Parameter(Mandatory = $true)][string]$Status
    )

    $runInfo = $script:State.RunInfo

    $runId = $null
    $timestamp = $null
    $server = $null
    $database = $null
    $procedure = $null
    $parameters = $null
    $rollbackMode = $false
    $actualPlan = $false
    if ($null -ne $runInfo) {
        $runId = $runInfo.RunId
        if ($null -ne $runInfo.StartTime) { $timestamp = $runInfo.StartTime.ToString('yyyy-MM-dd HH:mm:ss') }
        $server = $runInfo.Server   # FQDN: Update-HistoryGrid filters against Server.FullyQualifiedDomainName
        $database = $runInfo.Database
        $procedure = $runInfo.Procedure
        $parameters = $runInfo.Parameters
        $rollbackMode = [bool]$runInfo.RollbackMode
        $actualPlan = [bool]$runInfo.ActualPlan
    }

    $durationMs = $null
    if (($null -ne $script:State.ProfileStartTime) -and ($null -ne $script:State.ProfileEndTime)) {
        $durationMs = [long](($script:State.ProfileEndTime - $script:State.ProfileStartTime).TotalMilliseconds)
    }

    $compileCpuMs = $null
    if ($null -ne $script:State.CompileTotals) { $compileCpuMs = $script:State.CompileTotals.CpuMs }

    $ioRows = @(Get-IoRows)
    $waitRows = @($script:State.WaitStats)

    $statements = @()
    if ($null -ne $script:State.ProfileResults) {
        $rawStatements = @(Get-StatementSummary $script:State.ProfileResults)
        foreach ($stmt in $rawStatements) {
            $text = [string]$stmt.Text
            if ($null -eq $text) { $text = '' }
            $text = ($text -replace '\s+', ' ').Trim()
            if ($text.Length -gt 200) { $text = $text.Substring(0, 200) }
            $statements += @{
                StmtId     = $stmt.StmtId
                Executions = $stmt.Executions
                TotalCost  = $stmt.TotalCost
                ActualRows = $stmt.ActualRows
                EstRows    = $stmt.EstRows
                Text       = $text
            }
        }
    }

    $flagCounts = $null
    if ($null -ne $script:State.ProfileResults) {
        $flagCounts = Get-FlagCounts $script:State.ProfileResults
    }

    $profileRows = 0
    if ($null -ne $script:State.ProfileResults) { $profileRows = $script:State.ProfileResults.Rows.Count }

    $profileSets = $null
    $actualPlanCount = $null
    if ($null -ne $script:State.ProgressToken) {
        $profileSets = $script:State.ProgressToken.ProfileSetCount
        $actualPlanCount = $script:State.ProgressToken.ActualPlanCount
    }

    $record = @{
        RunId           = $runId
        Timestamp       = $timestamp
        Server          = $server
        Database        = $database
        Procedure       = $procedure
        Parameters      = $parameters
        Status          = $Status
        RollbackMode    = $rollbackMode
        RollbackOutcome = $script:State.RollbackOutcome
        ActualPlan      = $actualPlan
        DurationMs      = $durationMs
        Totals          = $script:State.RunTotals
        CompileCpuMs    = $compileCpuMs
        Io              = $ioRows
        Waits           = $waitRows
        Statements      = $statements
        FlagCounts      = $flagCounts
        ProfileRows     = $profileRows
        ProfileSets     = $profileSets
        ActualPlanCount = $actualPlanCount
        Outputs         = $script:State.OutputValues
    }

    return $record
}

function Save-RunHistory {
    param([Parameter(Mandatory = $true)][hashtable]$Record)

    try { [void](New-Item -ItemType Directory -Path $script:HistoryFolder -Force) } catch {}

    $runId = [string]$Record.RunId
    if ([string]::IsNullOrWhiteSpace($runId)) { $runId = Get-Date -Format 'yyyyMMdd_HHmmss_fff' }

    $procName = [string]$Record.Procedure
    if ([string]::IsNullOrWhiteSpace($procName)) { $procName = 'unknown' }
    $safeProc = Get-SafeFileName $procName

    $fileName = "${runId}_${safeProc}.json"
    $path = Join-Path $script:HistoryFolder $fileName

    Write-JsonFile -Path $path -Object $Record

    $script:State.LastHistoryRecord = $Record

    return $path
}

function Get-RunHistory {
    $results = New-Object System.Collections.Generic.List[hashtable]

    try {
        if (-not (Test-Path -LiteralPath $script:HistoryFolder)) { return @() }

        $files = Get-ChildItem -LiteralPath $script:HistoryFolder -Filter '*.json' -File -ErrorAction Stop
        foreach ($file in $files) {
            try {
                $record = Read-JsonFile -Path $file.FullName
                if ($null -eq $record) { continue }
                $record['__File'] = $file.FullName
                $results.Add($record)
            }
            catch {
                continue
            }
        }
    }
    catch {
        Write-DebugError $_ 'Get-RunHistory'
    }

    $sorted = $results | Sort-Object -Property @{ Expression = { [string]$_.RunId } } -Descending
    return $sorted
}

function Update-HistoryGrid {
    try {
        $swHist = [Diagnostics.Stopwatch]::StartNew()
        Write-Log 'History: reading run history files...' 'DEBUG'
        $table = New-Object System.Data.DataTable
        [void]$table.Columns.Add('When', [string])
        [void]$table.Columns.Add('Procedure', [string])
        [void]$table.Columns.Add('Database', [string])
        [void]$table.Columns.Add('Status', [string])
        [void]$table.Columns.Add('Duration', [string])
        [void]$table.Columns.Add('CPU ms', [long])
        [void]$table.Columns.Add('Logical Reads', [long])
        [void]$table.Columns.Add('Physical Reads', [long])
        [void]$table.Columns.Add('Writes', [long])
        [void]$table.Columns.Add('Rollback', [string])
        [void]$table.Columns.Add('Parameters', [string])
        [void]$table.Columns.Add('File', [string])

        $records = @(Get-RunHistory)

        $filterOn = ($null -ne $script:chkHistoryThisProc) -and $script:chkHistoryThisProc.Checked
        $curServer = $null
        $curDb = $null
        $curProc = $script:State.SelectedProcedure
        if ($null -ne $script:State.Server) { $curServer = $script:State.Server.FullyQualifiedDomainName }
        if ($null -ne $script:State.Database) { $curDb = $script:State.Database.DatabaseName }

        foreach ($record in $records) {
            if ($filterOn) {
                if (([string]$record.Server) -ne [string]$curServer) { continue }
                if (([string]$record.Database) -ne [string]$curDb) { continue }
                if (([string]$record.Procedure) -ne [string]$curProc) { continue }
            }

            $row = $table.NewRow()
            $row['When'] = [string]$record.Timestamp
            $row['Procedure'] = [string]$record.Procedure
            $row['Database'] = [string]$record.Database
            $row['Status'] = [string]$record.Status

            if ($null -ne $record.DurationMs) {
                $row['Duration'] = Format-Duration ([long]$record.DurationMs)
            }
            else {
                $row['Duration'] = ''
            }

            $totals = $record.Totals
            if ($null -ne $totals) {
                if ($null -ne $totals.CpuMs) { $row['CPU ms'] = [long]$totals.CpuMs } else { $row['CPU ms'] = [System.DBNull]::Value }
                if ($null -ne $totals.LogicalReads) { $row['Logical Reads'] = [long]$totals.LogicalReads } else { $row['Logical Reads'] = [System.DBNull]::Value }
                if ($null -ne $totals.PhysicalReads) { $row['Physical Reads'] = [long]$totals.PhysicalReads } else { $row['Physical Reads'] = [System.DBNull]::Value }
                if ($null -ne $totals.Writes) { $row['Writes'] = [long]$totals.Writes } else { $row['Writes'] = [System.DBNull]::Value }
            }
            else {
                $row['CPU ms'] = [System.DBNull]::Value
                $row['Logical Reads'] = [System.DBNull]::Value
                $row['Physical Reads'] = [System.DBNull]::Value
                $row['Writes'] = [System.DBNull]::Value
            }

            $outcome = [string]$record['RollbackOutcome']
            if (-not $record.RollbackMode) { $row['Rollback'] = 'No' }
            elseif ($outcome -eq 'Incomplete') { $row['Rollback'] = 'NOT complete' }
            elseif ($outcome -eq 'Unverified') { $row['Rollback'] = 'Not verified' }
            else { $row['Rollback'] = 'Yes' }
            $row['Parameters'] = [string]$record.Parameters
            $row['File'] = [string]$record.__File

            $table.Rows.Add($row)
        }

        $script:dgvHistory.AutoGenerateColumns = $true
        $script:dgvHistory.DataSource = $table

        if ($script:dgvHistory.Columns.Contains('File')) {
            $script:dgvHistory.Columns['File'].Visible = $false
        }
        Write-Log ("History: {0} record(s) read, {1} shown ({2:N0} ms)." -f $records.Count, $table.Rows.Count, $swHist.ElapsedMilliseconds) 'DEBUG'
        foreach ($colName in @('CPU ms', 'Logical Reads', 'Physical Reads', 'Writes')) {
            if ($script:dgvHistory.Columns.Contains($colName)) {
                $script:dgvHistory.Columns[$colName].DefaultCellStyle.Format = 'N0'
            }
        }
    }
    catch {
        Write-DebugError $_ 'Update-HistoryGrid'
    }
}

function Invoke-HistoryCompare {
    try {
        $selectedRows = $script:dgvHistory.SelectedRows
        if ($null -eq $selectedRows -or $selectedRows.Count -ne 2) {
            Show-InfoDialog 'Select exactly 2 runs to compare.'
            return
        }

        $fileA = [string]$selectedRows[0].Cells['File'].Value
        $fileB = [string]$selectedRows[1].Cells['File'].Value

        $recA = Read-JsonFile -Path $fileA
        $recB = Read-JsonFile -Path $fileB
        if ($null -eq $recA -or $null -eq $recB) {
            Show-ErrorDialog 'Could not load one or both history records.'
            return
        }

        $timeA = [string]$recA.Timestamp
        $timeB = [string]$recB.Timestamp

        $dtA = $null
        $dtB = $null
        $parsedA = [datetime]::MinValue
        $parsedB = [datetime]::MinValue
        if ([datetime]::TryParse($timeA, [ref]$parsedA)) { $dtA = $parsedA }
        if ([datetime]::TryParse($timeB, [ref]$parsedB)) { $dtB = $parsedB }

        $older = $recA
        $newer = $recB
        if (($null -ne $dtA) -and ($null -ne $dtB) -and ($dtB -lt $dtA)) {
            $older = $recB
            $newer = $recA
        }

        Show-RunComparison -A $older -B $newer
    }
    catch {
        Write-DebugError $_ 'Invoke-HistoryCompare'
        Show-ErrorDialog ("Failed to compare runs:`n{0}" -f $_.Exception.Message)
    }
}

function Show-RunComparison {
    param(
        [Parameter(Mandatory = $true)][hashtable]$A,
        [Parameter(Mandatory = $true)][hashtable]$B
    )

    # Local helpers, private to this function so Part B exposes only the contract's function names.
    function Get-HashValueOrNull {
        param(
            [Parameter(Mandatory = $false)][hashtable]$Table,
            [Parameter(Mandatory = $true)][string]$Key
        )
        if ($null -eq $Table) { return $null }
        if (-not $Table.ContainsKey($Key)) { return $null }
        return $Table[$Key]
    }

    function Add-ComparisonRow {
        param(
            [Parameter(Mandatory = $true)][System.Data.DataTable]$Table,
            [Parameter(Mandatory = $true)][string]$Metric,
            [Parameter(Mandatory = $false)][Nullable[double]]$ValueA,
            [Parameter(Mandatory = $false)][Nullable[double]]$ValueB
        )

        $row = $Table.NewRow()
        $row['Metric'] = $Metric

        if ($null -ne $ValueA) { $row['Run A'] = [double]$ValueA } else { $row['Run A'] = [System.DBNull]::Value }
        if ($null -ne $ValueB) { $row['Run B'] = [double]$ValueB } else { $row['Run B'] = [System.DBNull]::Value }

        if (($null -ne $ValueA) -and ($null -ne $ValueB)) {
            $delta = [double]$ValueB - [double]$ValueA
            $row['Delta'] = $delta
            if ($ValueA -ne 0) {
                $pct = ($delta / [double]$ValueA) * 100.0
                $row['Change %'] = ('{0:N1}%' -f $pct)
            }
            else {
                $row['Change %'] = ''
            }
        }
        else {
            $row['Delta'] = [System.DBNull]::Value
            $row['Change %'] = ''
        }

        $Table.Rows.Add($row)
    }

    $compareForm = New-Object System.Windows.Forms.Form
    $compareForm.Text = 'Run Comparison'
    $compareForm.Width = 1000
    $compareForm.Height = 650
    $compareForm.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent

    $lblHeader = New-Object System.Windows.Forms.Label
    $lblHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblHeader.Height = 60
    $lblHeader.Padding = New-Object System.Windows.Forms.Padding(6)
    $lblHeader.Text = "Run A: $($A.Timestamp)  |  $($A.Procedure)  |  Params: $($A.Parameters)  |  Status: $($A.Status)`r`nRun B: $($B.Timestamp)  |  $($B.Procedure)  |  Params: $($B.Parameters)  |  Status: $($B.Status)"

    $btnCopy = New-Object System.Windows.Forms.Button
    $btnCopy.Text = 'Copy'
    $btnCopy.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $btnCopy.Height = 30

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = [System.Windows.Forms.DockStyle]::Fill
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
    $grid.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText

    $table = New-Object System.Data.DataTable
    [void]$table.Columns.Add('Metric', [string])
    [void]$table.Columns.Add('Run A', [double])
    [void]$table.Columns.Add('Run B', [double])
    [void]$table.Columns.Add('Delta', [double])
    [void]$table.Columns.Add('Change %', [string])

    $totalsA = $A.Totals
    $totalsB = $B.Totals

    Add-ComparisonRow -Table $table -Metric 'Duration ms' -ValueA (Get-HashValueOrNull $A 'DurationMs') -ValueB (Get-HashValueOrNull $B 'DurationMs')
    Add-ComparisonRow -Table $table -Metric 'CPU ms' -ValueA (Get-HashValueOrNull $totalsA 'CpuMs') -ValueB (Get-HashValueOrNull $totalsB 'CpuMs')
    Add-ComparisonRow -Table $table -Metric 'Elapsed ms' -ValueA (Get-HashValueOrNull $totalsA 'ElapsedMs') -ValueB (Get-HashValueOrNull $totalsB 'ElapsedMs')
    Add-ComparisonRow -Table $table -Metric 'Logical reads' -ValueA (Get-HashValueOrNull $totalsA 'LogicalReads') -ValueB (Get-HashValueOrNull $totalsB 'LogicalReads')
    Add-ComparisonRow -Table $table -Metric 'Physical reads' -ValueA (Get-HashValueOrNull $totalsA 'PhysicalReads') -ValueB (Get-HashValueOrNull $totalsB 'PhysicalReads')
    Add-ComparisonRow -Table $table -Metric 'Writes' -ValueA (Get-HashValueOrNull $totalsA 'Writes') -ValueB (Get-HashValueOrNull $totalsB 'Writes')
    Add-ComparisonRow -Table $table -Metric 'Compile CPU ms' -ValueA (Get-HashValueOrNull $A 'CompileCpuMs') -ValueB (Get-HashValueOrNull $B 'CompileCpuMs')

    # IO by table (union)
    $ioMapA = @{}
    $ioA = $A.Io
    if ($null -ne $ioA) {
        foreach ($row in @($ioA)) {
            if ($null -ne $row -and $row.ContainsKey('Table')) { $ioMapA[[string]$row.Table] = $row }
        }
    }
    $ioMapB = @{}
    $ioB = $B.Io
    if ($null -ne $ioB) {
        foreach ($row in @($ioB)) {
            if ($null -ne $row -and $row.ContainsKey('Table')) { $ioMapB[[string]$row.Table] = $row }
        }
    }
    $ioTables = New-Object System.Collections.Generic.List[string]
    foreach ($k in $ioMapA.Keys) { if (-not $ioTables.Contains($k)) { $ioTables.Add($k) } }
    foreach ($k in $ioMapB.Keys) { if (-not $ioTables.Contains($k)) { $ioTables.Add($k) } }
    foreach ($tbl in ($ioTables | Sort-Object)) {
        $valA = $null
        $valB = $null
        if ($ioMapA.ContainsKey($tbl) -and $null -ne $ioMapA[$tbl].LogicalReads) { $valA = [double]$ioMapA[$tbl].LogicalReads }
        if ($ioMapB.ContainsKey($tbl) -and $null -ne $ioMapB[$tbl].LogicalReads) { $valB = [double]$ioMapB[$tbl].LogicalReads }
        Add-ComparisonRow -Table $table -Metric "IO logical reads: $tbl" -ValueA $valA -ValueB $valB
    }

    # Waits (union)
    $waitMapA = @{}
    $waitsA = $A.Waits
    if ($null -ne $waitsA) {
        foreach ($row in @($waitsA)) {
            if ($null -ne $row -and $row.ContainsKey('WaitType')) { $waitMapA[[string]$row.WaitType] = $row }
        }
    }
    $waitMapB = @{}
    $waitsB = $B.Waits
    if ($null -ne $waitsB) {
        foreach ($row in @($waitsB)) {
            if ($null -ne $row -and $row.ContainsKey('WaitType')) { $waitMapB[[string]$row.WaitType] = $row }
        }
    }
    $waitTypes = New-Object System.Collections.Generic.List[string]
    foreach ($k in $waitMapA.Keys) { if (-not $waitTypes.Contains($k)) { $waitTypes.Add($k) } }
    foreach ($k in $waitMapB.Keys) { if (-not $waitTypes.Contains($k)) { $waitTypes.Add($k) } }
    foreach ($wt in ($waitTypes | Sort-Object)) {
        $valA = $null
        $valB = $null
        if ($waitMapA.ContainsKey($wt) -and $null -ne $waitMapA[$wt].WaitTimeMs) { $valA = [double]$waitMapA[$wt].WaitTimeMs }
        if ($waitMapB.ContainsKey($wt) -and $null -ne $waitMapB[$wt].WaitTimeMs) { $valB = [double]$waitMapB[$wt].WaitTimeMs }
        Add-ComparisonRow -Table $table -Metric "Wait ms: $wt" -ValueA $valA -ValueB $valB
    }

    # Statements (union by StmtId)
    $stmtMapA = @{}
    $stmtsA = $A.Statements
    if ($null -ne $stmtsA) {
        foreach ($row in @($stmtsA)) {
            if ($null -ne $row -and $row.ContainsKey('StmtId')) { $stmtMapA[[string]$row.StmtId] = $row }
        }
    }
    $stmtMapB = @{}
    $stmtsB = $B.Statements
    if ($null -ne $stmtsB) {
        foreach ($row in @($stmtsB)) {
            if ($null -ne $row -and $row.ContainsKey('StmtId')) { $stmtMapB[[string]$row.StmtId] = $row }
        }
    }
    $stmtIds = New-Object System.Collections.Generic.List[string]
    foreach ($k in $stmtMapA.Keys) { if (-not $stmtIds.Contains($k)) { $stmtIds.Add($k) } }
    foreach ($k in $stmtMapB.Keys) { if (-not $stmtIds.Contains($k)) { $stmtIds.Add($k) } }
    foreach ($sid in ($stmtIds | Sort-Object)) {
        $costA = $null
        $costB = $null
        if ($stmtMapA.ContainsKey($sid) -and $null -ne $stmtMapA[$sid].TotalCost) { $costA = [double]$stmtMapA[$sid].TotalCost }
        if ($stmtMapB.ContainsKey($sid) -and $null -ne $stmtMapB[$sid].TotalCost) { $costB = [double]$stmtMapB[$sid].TotalCost }
        Add-ComparisonRow -Table $table -Metric "Stmt $sid cost" -ValueA $costA -ValueB $costB

        $rowsA = $null
        $rowsB = $null
        if ($stmtMapA.ContainsKey($sid) -and $null -ne $stmtMapA[$sid].ActualRows) { $rowsA = [double]$stmtMapA[$sid].ActualRows }
        if ($stmtMapB.ContainsKey($sid) -and $null -ne $stmtMapB[$sid].ActualRows) { $rowsB = [double]$stmtMapB[$sid].ActualRows }
        Add-ComparisonRow -Table $table -Metric "Stmt $sid actual rows" -ValueA $rowsA -ValueB $rowsB
    }

    $grid.DataSource = $table

    $grid.Add_CellFormatting({
        param($s, $e)
        try {
            if ($null -eq $e.RowIndex -or $e.RowIndex -lt 0) { return }
            $colName = $grid.Columns[$e.ColumnIndex].Name
            if ($colName -ne 'Run A' -and $colName -ne 'Run B' -and $colName -ne 'Delta') { return }

            $rowView = $grid.Rows[$e.RowIndex]
            $metricName = [string]$rowView.Cells['Metric'].Value
            # Plan costs are small decimals; everything else is a count or milliseconds.
            $isCost = ($metricName -like '* cost')

            if ($null -ne $e.Value -and -not ($e.Value -is [System.DBNull])) {
                if ($isCost) { $e.Value = ('{0:N2}' -f [double]$e.Value) }
                else { $e.Value = ('{0:N0}' -f [double]$e.Value) }
                $e.FormattingApplied = $true
            }

            if ($colName -ne 'Run B' -and $colName -ne 'Delta') { return }

            $valAObj = $rowView.Cells['Run A'].Value
            $valBObj = $rowView.Cells['Run B'].Value
            if ($valAObj -is [System.DBNull] -or $valBObj -is [System.DBNull]) { return }
            if ($null -eq $valAObj -or $null -eq $valBObj) { return }

            $dA = [double]$valAObj
            $dB = [double]$valBObj
            if ($dB -lt $dA) {
                $e.CellStyle.ForeColor = Get-ThemedFore ([System.Drawing.Color]::DarkGreen)
            }
            elseif ($dB -gt $dA) {
                $e.CellStyle.ForeColor = Get-ThemedFore ([System.Drawing.Color]::Firebrick)
            }
        }
        catch {
            Write-DebugError $_ 'Show-RunComparison CellFormatting'
        }
    })

    $btnCopy.Add_Click({
        try {
            $sb = New-Object System.Text.StringBuilder
            $headers = New-Object System.Collections.Generic.List[string]
            foreach ($col in $grid.Columns) { $headers.Add($col.HeaderText) }
            [void]$sb.AppendLine(($headers -join "`t"))

            foreach ($row in $grid.Rows) {
                if ($row.IsNewRow) { continue }
                $cells = New-Object System.Collections.Generic.List[string]
                foreach ($col in $grid.Columns) {
                    $v = $row.Cells[$col.Index].Value
                    if ($null -eq $v -or $v -is [System.DBNull]) { $cells.Add('') }
                    else { $cells.Add([string]$v) }
                }
                [void]$sb.AppendLine(($cells -join "`t"))
            }
            [System.Windows.Forms.Clipboard]::SetText($sb.ToString())
        }
        catch {
            Write-DebugError $_ 'Show-RunComparison btnCopy'
        }
    })

    # Fill control first, then the docked edges (WinForms docks the highest index first).
    $compareForm.Controls.Add($grid)
    $compareForm.Controls.Add($btnCopy)
    $compareForm.Controls.Add($lblHeader)
    if ($script:DarkMode) { Set-ThemeOnTree $compareForm $true }

    [void]$compareForm.ShowDialog()
    $compareForm.Dispose()
}

function Invoke-HistoryOpenFolder {
    try {
        if (-not (Test-Path -LiteralPath $script:HistoryFolder)) {
            [void](New-Item -ItemType Directory -Path $script:HistoryFolder -Force)
        }
        Start-Process -FilePath 'explorer.exe' -ArgumentList $script:HistoryFolder
    }
    catch {
        Write-DebugError $_ 'Invoke-HistoryOpenFolder'
        Show-ErrorDialog ("Failed to open history folder:`n{0}" -f $_.Exception.Message)
    }
}

function Invoke-HistoryDelete {
    try {
        $selectedRows = $script:dgvHistory.SelectedRows
        if ($null -eq $selectedRows -or $selectedRows.Count -lt 1) {
            Show-InfoDialog 'Select one or more runs to delete.'
            return
        }

        $confirm = [System.Windows.Forms.MessageBox]::Show(
            "Delete $($selectedRows.Count) selected history record(s)? This cannot be undone.",
            'SP Execution Profiler',
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        foreach ($row in $selectedRows) {
            $path = [string]$row.Cells['File'].Value
            if (-not [string]::IsNullOrWhiteSpace($path) -and (Test-Path -LiteralPath $path)) {
                try { Remove-Item -LiteralPath $path -Force } catch { Write-DebugError $_ 'Invoke-HistoryDelete' }
            }
        }

        Update-HistoryGrid
        Write-Log 'Deleted selected history record(s).' 'INFO'
    }
    catch {
        Write-DebugError $_ 'Invoke-HistoryDelete'
        Show-ErrorDialog ("Failed to delete history record(s):`n{0}" -f $_.Exception.Message)
    }
}

# ===== Part C: Exports (Format-DelimitedCell, ConvertTo-DelimitedText, export/plan-view/diagnostic-bundle handlers) =====

function Format-DelimitedCell {
    param(
        [Parameter(Mandatory = $true)]
        [AllowNull()]
        $Value,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Tab', 'Comma')]
        [string]$Delimiter
    )

    if ($null -eq $Value -or $Value -is [System.DBNull]) { return '' }

    $text = [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture)
    if ($null -eq $text) { $text = '' }

    # Collapse any run of CR/LF characters into a single space so embedded newlines
    # never break a delimited row.
    $text = $text -replace '[\r\n]+', ' '

    if ($Delimiter -eq 'Tab') {
        $text = $text -replace "`t", ' '
        return $text
    }

    # Comma (CSV) rules: quote when the value contains a comma, a double quote,
    # or leading/trailing whitespace; double up any embedded quotes.
    $needsQuote = $false
    if ($text -match '[,"]') { $needsQuote = $true }
    elseif ($text -match '^\s') { $needsQuote = $true }
    elseif ($text -match '\s$') { $needsQuote = $true }

    if ($needsQuote) {
        $text = '"' + ($text -replace '"', '""') + '"'
    }

    return $text
}

function ConvertTo-DelimitedText {
    param(
        [Parameter(Mandatory = $true)]
        [System.Data.DataTable]$Table,
        [Parameter(Mandatory = $true)]
        [ValidateSet('Tab', 'Comma')]
        [string]$Delimiter
    )

    if ($script:FastTextAvailable) {
        return [SPProfilerFastText]::TableToDelimited($Table, ($Delimiter -eq 'Tab'))
    }

    $sep = if ($Delimiter -eq 'Tab') { "`t" } else { ',' }
    $sb = New-Object System.Text.StringBuilder

    $headerValues = foreach ($col in $Table.Columns) { Format-DelimitedCell -Value $col.ColumnName -Delimiter $Delimiter }
    [void]$sb.Append(($headerValues -join $sep))
    [void]$sb.Append("`r`n")

    foreach ($row in $Table.Rows) {
        $values = foreach ($col in $Table.Columns) { Format-DelimitedCell -Value $row[$col.ColumnName] -Delimiter $Delimiter }
        [void]$sb.Append(($values -join $sep))
        [void]$sb.Append("`r`n")
    }

    return $sb.ToString()
}

# Rows = list of hashtables; Columns = key names in output order. Missing keys become empty cells.
function ConvertTo-DelimitedTextFromRows {
    param(
        [AllowNull()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string[]]$Columns,
        [Parameter(Mandatory = $true)][ValidateSet('Tab', 'Comma')][string]$Delimiter
    )
    if ($null -eq $Rows) { $Rows = @() }
    if ($script:FastTextAvailable) {
        return [SPProfilerFastText]::RowsToDelimited($Rows, $Columns, ($Delimiter -eq 'Tab'))
    }
    $dt = New-Object System.Data.DataTable
    foreach ($cn in $Columns) { [void]$dt.Columns.Add($cn, [object]) }
    foreach ($r in $Rows) {
        $row = $dt.NewRow()
        foreach ($cn in $Columns) {
            $v = $null
            if ($r -is [System.Collections.IDictionary] -and $r.Contains($cn)) { $v = $r[$cn] }
            if ($null -eq $v) { $row[$cn] = [System.DBNull]::Value } else { $row[$cn] = $v }
        }
        [void]$dt.Rows.Add($row)
    }
    return (ConvertTo-DelimitedText -Table $dt -Delimiter $Delimiter)
}

function Invoke-ExportTsv {
    try {
        if ($null -eq $script:State.ProfileResults -or $script:State.ProfileResults.Rows.Count -eq 0) {
            Show-ErrorDialog 'No results'
            return
        }

        $procText = if ($null -ne $script:State.RunInfo -and -not [string]::IsNullOrWhiteSpace([string]$script:State.RunInfo['Procedure'])) { [string]$script:State.RunInfo['Procedure'] } elseif ($script:cbProcedure -and -not [string]::IsNullOrWhiteSpace($script:cbProcedure.Text)) { $script:cbProcedure.Text } else { 'StoredProcedure' }
        $safeProc = Get-SafeFileName $procText
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = 'TSV files (*.tsv)|*.tsv'
        $saveDialog.DefaultExt = 'tsv'
        $saveDialog.FileName = "SP_Profile_${safeProc}_${stamp}.tsv"
        if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $text = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Tab
            [System.IO.File]::WriteAllText($saveDialog.FileName, $text, (New-Object System.Text.UTF8Encoding($true)))
            Write-Log ("Exported TSV to {0}" -f $saveDialog.FileName) 'SUCCESS'
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-ExportTsv'
        Show-ErrorDialog ("Export failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-ExportCsv {
    try {
        if ($null -eq $script:State.ProfileResults -or $script:State.ProfileResults.Rows.Count -eq 0) {
            Show-ErrorDialog 'No results'
            return
        }

        $procText = if ($null -ne $script:State.RunInfo -and -not [string]::IsNullOrWhiteSpace([string]$script:State.RunInfo['Procedure'])) { [string]$script:State.RunInfo['Procedure'] } elseif ($script:cbProcedure -and -not [string]::IsNullOrWhiteSpace($script:cbProcedure.Text)) { $script:cbProcedure.Text } else { 'StoredProcedure' }
        $safeProc = Get-SafeFileName $procText
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = 'CSV files (*.csv)|*.csv'
        $saveDialog.DefaultExt = 'csv'
        $saveDialog.FileName = "SP_Profile_${safeProc}_${stamp}.csv"
        if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $text = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Comma
            [System.IO.File]::WriteAllText($saveDialog.FileName, $text, (New-Object System.Text.UTF8Encoding($true)))
            Write-Log ("Exported CSV to {0}" -f $saveDialog.FileName) 'SUCCESS'
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-ExportCsv'
        Show-ErrorDialog ("Export failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-CopyToClipboard {
    try {
        if ($null -eq $script:State.ProfileResults -or $script:State.ProfileResults.Rows.Count -eq 0) {
            Show-ErrorDialog 'No results'
            return
        }

        $text = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Tab
        [System.Windows.Forms.Clipboard]::SetText($text)
        Write-Log ("Copied {0} rows to clipboard" -f $script:State.ProfileResults.Rows.Count) 'SUCCESS'
    }
    catch {
        Write-DebugError $_ 'Invoke-CopyToClipboard'
        Show-ErrorDialog ("Copy failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-ExportCharts {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Png', 'Jpeg')]
        [string]$Format
    )

    try {
        if (-not $script:ChartingAvailable) {
            Show-ErrorDialog 'Charting is not available in this session.'
            return
        }
        if ($null -eq $script:State.ChartControls -or $script:State.ChartControls.Count -eq 0) {
            Show-ErrorDialog 'No charts to export'
            return
        }

        $ext = if ($Format -eq 'Png') { 'png' } else { 'jpg' }
        $filter = if ($Format -eq 'Png') { 'PNG files (*.png)|*.png' } else { 'JPEG files (*.jpg)|*.jpg' }

        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = $filter
        $saveDialog.DefaultExt = $ext
        $saveDialog.FileName = "SP_Charts_$(Get-Date -Format 'yyyyMMdd_HHmmss').$ext"
        if ($saveDialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

        $dir = [System.IO.Path]::GetDirectoryName($saveDialog.FileName)
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($saveDialog.FileName)

        $imgFormat = if ($Format -eq 'Png') {
            [System.Windows.Forms.DataVisualization.Charting.ChartImageFormat]::Png
        }
        else {
            [System.Windows.Forms.DataVisualization.Charting.ChartImageFormat]::Jpeg
        }

        $index = 0
        foreach ($chart in $script:State.ChartControls) {
            $index++
            $title = if ($chart.Titles.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($chart.Titles[0].Text)) { $chart.Titles[0].Text } else { "Chart$index" }
            $safeTitle = Get-SafeFileName $title
            $path = Join-Path $dir ("{0}_{1}_{2}.{3}" -f $baseName, $index, $safeTitle, $ext)
            $chart.SaveImage($path, $imgFormat)
            Write-Log ("Exported chart to {0}" -f $path) 'SUCCESS'
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-ExportCharts'
        Show-ErrorDialog ("Chart export failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-ExportSqlPlan {
    try {
        if ([string]::IsNullOrWhiteSpace($script:State.LastPlanXml)) {
            Show-ErrorDialog 'No SQL plan XML is available yet. Run a profile first and wait for a plan snapshot.'
            return
        }

        $procText = if ($null -ne $script:State.RunInfo -and -not [string]::IsNullOrWhiteSpace([string]$script:State.RunInfo['Procedure'])) { [string]$script:State.RunInfo['Procedure'] } elseif ($script:cbProcedure -and -not [string]::IsNullOrWhiteSpace($script:cbProcedure.Text)) { $script:cbProcedure.Text } else { 'StoredProcedure' }
        $safeProc = Get-SafeFileName $procText

        $kind = if (-not [string]::IsNullOrWhiteSpace($script:State.LastActualPlanXml) -and $script:State.LastPlanXml -eq $script:State.LastActualPlanXml) { 'actual' } else { 'live' }

        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = 'SQL plan files (*.sqlplan)|*.sqlplan|XML files (*.xml)|*.xml'
        $saveDialog.DefaultExt = 'sqlplan'
        $saveDialog.FileName = "${safeProc}_${kind}_$(Get-Date -Format 'yyyyMMdd_HHmmss').sqlplan"
        if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            [System.IO.File]::WriteAllText($saveDialog.FileName, $script:State.LastPlanXml, (New-Object System.Text.UTF8Encoding($true)))
            $script:State.LastPlanFilePath = $saveDialog.FileName
            Write-Log ("Exported SQL plan to: {0}" -f $saveDialog.FileName) 'SUCCESS'
            if ($script:lblLivePlan) { $script:lblLivePlan.Text = ("Plan snapshot saved: {0}" -f $saveDialog.FileName) }
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-ExportSqlPlan'
        Show-ErrorDialog ("SQL plan export failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-OpenLastSqlPlan {
    try {
        if ([string]::IsNullOrWhiteSpace($script:State.LastPlanFilePath) -or -not (Test-Path -LiteralPath $script:State.LastPlanFilePath)) {
            if ([string]::IsNullOrWhiteSpace($script:State.LastPlanXml)) {
                Show-ErrorDialog 'No saved SQL plan file is available yet. Export a plan first or capture a live plan snapshot.'
                return
            }
            $autoPath = Join-Path $script:DiagFolder ("LivePlan-{0}.sqlplan" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
            [System.IO.File]::WriteAllText($autoPath, $script:State.LastPlanXml, (New-Object System.Text.UTF8Encoding($true)))
            $script:State.LastPlanFilePath = $autoPath
            Write-Log ("Exported SQL plan to: {0}" -f $autoPath) 'SUCCESS'
        }
        Write-Log ("Opening SQL plan file: {0}" -f $script:State.LastPlanFilePath) 'INFO'
        Start-Process -FilePath $script:State.LastPlanFilePath | Out-Null
    }
    catch {
        Write-DebugError $_ 'Invoke-OpenLastSqlPlan'
        Write-Log ("Failed to open SQL plan file: {0} | {1}" -f $script:State.LastPlanFilePath, $_.Exception.Message) 'ERROR'
        Show-ErrorDialog ("Open SQL plan failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-ViewGraphicalPlan {
    try {
        if ([string]::IsNullOrWhiteSpace($script:State.LastPlanXml)) {
            Show-ErrorDialog 'No SQL plan XML is available yet. Run a profile first and wait for a plan snapshot.'
            return
        }

        $procText = if ($null -ne $script:State.RunInfo -and -not [string]::IsNullOrWhiteSpace([string]$script:State.RunInfo['Procedure'])) { [string]$script:State.RunInfo['Procedure'] } elseif ($script:cbProcedure -and -not [string]::IsNullOrWhiteSpace($script:cbProcedure.Text)) { $script:cbProcedure.Text } else { 'StoredProcedure' }

        $kind = if (-not [string]::IsNullOrWhiteSpace($script:State.LastPlanKind)) {
            $script:State.LastPlanKind
        }
        elseif (-not [string]::IsNullOrWhiteSpace($script:State.LastActualPlanXml) -and $script:State.LastPlanXml -eq $script:State.LastActualPlanXml) {
            'actual'
        }
        else {
            'live'
        }

        $capturedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

        $xmlBytes = [System.Text.Encoding]::UTF8.GetBytes($script:State.LastPlanXml)
        $planB64 = [System.Convert]::ToBase64String($xmlBytes)

        $kindEnc = [System.Net.WebUtility]::HtmlEncode($kind)
        $procEnc = [System.Net.WebUtility]::HtmlEncode($procText)
        $timeEnc = [System.Net.WebUtility]::HtmlEncode($capturedAt)

        $html = @"
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>Query Plan</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/html-query-plan@$($script:QpVersion)/css/qp.css" />
<style>
body { font-family: 'Segoe UI', Arial, sans-serif; margin: 12px; }
#qp-header { margin-bottom: 12px; }
#qp-note { color: #666666; font-size: 12px; margin-bottom: 12px; }
#qp-container { border: 1px solid #cccccc; min-height: 200px; }
#qp-error { color: #b00020; white-space: pre-wrap; font-family: Consolas, monospace; }
</style>
</head>
<body>
<div id="qp-header">
<h2>SQL Execution Plan ($kindEnc)</h2>
<div>Procedure: $procEnc</div>
<div>Captured: $timeEnc</div>
</div>
<div id="qp-note">This page needs access to cdn.jsdelivr.net to render the graphical plan. If that is blocked, open the exported .sqlplan file in SQL Server Management Studio instead.</div>
<div id="qp-container"></div>
<div id="qp-error"></div>
<script src="https://cdn.jsdelivr.net/npm/html-query-plan@$($script:QpVersion)/dist/qp.min.js"></script>
<script>
var PLAN_B64 = "$planB64";
function b64ToUtf8(b64) {
    var binary = atob(b64);
    var bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i++) { bytes[i] = binary.charCodeAt(i); }
    return new TextDecoder('utf-8').decode(bytes);
}
try {
    var xml = b64ToUtf8(PLAN_B64);
    QP.showPlan(document.getElementById('qp-container'), xml);
} catch (e) {
    document.getElementById('qp-error').textContent = 'Error rendering plan: ' + (e && e.message ? e.message : e);
}
</script>
</body>
</html>
"@

        $stamp = Get-Date -Format 'yyyyMMddHHmmss'
        $htmlPath = Join-Path $script:DiagFolder "plan_$stamp.html"
        [System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding($true)))
        Write-Log ("Opening graphical plan viewer: {0}" -f $htmlPath) 'INFO'
        Start-Process -FilePath $htmlPath | Out-Null
    }
    catch {
        Write-DebugError $_ 'Invoke-ViewGraphicalPlan'
        Show-ErrorDialog ("Graphical plan view failed: {0}" -f $_.Exception.Message)
    }
}

function Invoke-ExportDiagnosticBundle {
    try {
        if ($null -eq $script:State.RunInfo) {
            Show-InfoDialog 'Run a profile first.'
            return
        }

        $runInfo = $script:State.RunInfo
        $procText = if ($runInfo['Procedure']) { [string]$runInfo['Procedure'] } else { 'StoredProcedure' }
        $safeProc = Get-SafeFileName $procText
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

        # Ask where to save FIRST, so the wait happens after the choice and behind the progress window.
        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = 'ZIP archive (*.zip)|*.zip'
        $saveDialog.DefaultExt = 'zip'
        $saveDialog.FileName = "SPProfiler_Diagnostics_${safeProc}_${stamp}.zip"
        if ($saveDialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $zipPath = $saveDialog.FileName

        $bundleDir = Join-Path $env:TEMP "SPProfiler_Bundle_$stamp"
        $writtenFiles = New-Object System.Collections.Generic.List[string]
        $utf8Bom = New-Object System.Text.UTF8Encoding($true)
        $totalSteps = 11
        $success = $false
        Show-BusyIndicator -Title 'Exporting diagnostic bundle' -TotalSteps $totalSteps

        try {
            [void](New-Item -ItemType Directory -Path $bundleDir -Force)

            # ---- 1. Execution summary JSON ----
            Update-BusyIndicator -Step 1 -Text 'execution_summary.json'
            $endTime = if ($null -ne $script:State.ProfileEndTime) { $script:State.ProfileEndTime } else { Get-Date }
            $startTime = if ($null -ne $script:State.ProfileStartTime) { $script:State.ProfileStartTime } elseif ($runInfo['StartTime']) { $runInfo['StartTime'] } else { $endTime }
            $elapsedMs = [long]([Math]::Max(0, ($endTime - $startTime).TotalMilliseconds))
            $pt = $script:State.ProgressToken
            $resultRows      = if ($null -ne $script:State.ProfileResults) { $script:State.ProfileResults.Rows.Count } else { 0 }
            $spid            = if ($null -ne $pt -and $pt['SPID']) { $pt['SPID'] } else { 0 }
            $profileSets     = if ($null -ne $pt -and $pt['ProfileSetCount']) { $pt['ProfileSetCount'] } else { 0 }
            $actualPlanCount = if ($null -ne $pt -and $pt['ActualPlanCount']) { $pt['ActualPlanCount'] } else { 0 }
            $flagCounts = Get-FlagCounts $script:State.ProfileResults

            $summaryObj = [ordered]@{
                RunId           = $runInfo['RunId']
                Subscription    = $runInfo['Subscription']
                Server          = $runInfo['Server']
                ServerName      = $runInfo['ServerName']
                Database        = $runInfo['Database']
                Procedure       = $runInfo['Procedure']
                ProcQuoted      = $runInfo['ProcQuoted']
                ProcObjectId    = $runInfo['ProcObjectId']
                Parameters      = $runInfo['Parameters']
                ParamValues     = $runInfo['ParamValues']
                RollbackMode    = $runInfo['RollbackMode']
                RollbackOutcome = $script:State.RollbackOutcome
                ActualPlan      = $runInfo['ActualPlan']
                AppName         = $runInfo['AppName']
                StartTime       = $startTime.ToString('yyyy-MM-dd HH:mm:ss.fff')
                EndTime         = $endTime.ToString('yyyy-MM-dd HH:mm:ss.fff')
                ElapsedMs       = $elapsedMs
                Status          = $script:State.RunStatus
                SPID            = $spid
                ProfileRows     = $resultRows
                ProfileSets     = $profileSets
                ActualPlanCount = $actualPlanCount
                LivePollSamples = $script:State.LiveSamplesRaw.Count
                RunTotals       = $script:State.RunTotals
                CompileTotals   = $script:State.CompileTotals
                OutputValues    = $script:State.OutputValues
                ProcResultSets  = $script:State.ProcResultSets
                FlagCounts      = $flagCounts
            }
            [System.IO.File]::WriteAllText((Join-Path $bundleDir 'execution_summary.json'), (ConvertTo-Json -InputObject $summaryObj -Depth 6), $utf8Bom)
            $writtenFiles.Add('execution_summary.json')

            # ---- 2. Live samples CSV (every DMV poll) ----
            Update-BusyIndicator -Step 2 -Text ('live_samples.csv ({0:N0} samples)' -f $script:State.LiveSamplesRaw.Count)
            if ($script:State.LiveSamplesRaw.Count -gt 0) {
                $liveCols = @('Time', 'SPID', 'Status', 'WaitType', 'BlockingSpid', 'CpuMs', 'ElapsedMs', 'Reads', 'LogicalReads', 'Writes', 'RowCount', 'MemoryMB', 'Dop', 'PctComplete', 'CurrentLine', 'TotalLines', 'ScriptPct', 'Module', 'ObjectId', 'StmtOffset', 'TextBytes', 'CurrentStmt')
                $liveText = ConvertTo-DelimitedTextFromRows -Rows $script:State.LiveSamplesRaw.ToArray() -Columns $liveCols -Delimiter Comma
                [System.IO.File]::WriteAllText((Join-Path $bundleDir 'live_samples.csv'), $liveText, $utf8Bom)
                $writtenFiles.Add('live_samples.csv')
            }

            # ---- 3. Merged results TSV ----
            $mergedCount = if ($null -ne $script:State.ProfileResults) { $script:State.ProfileResults.Rows.Count } else { 0 }
            Update-BusyIndicator -Step 3 -Text ('merged_results.tsv ({0:N0} plan rows)' -f $mergedCount)
            if ($mergedCount -gt 0) {
                $mergedText = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Tab
                [System.IO.File]::WriteAllText((Join-Path $bundleDir 'merged_results.tsv'), $mergedText, $utf8Bom)
                $writtenFiles.Add('merged_results.tsv')
            }

            # ---- 4. Cost analysis summary text ----
            Update-BusyIndicator -Step 4 -Text 'cost_summary.txt'
            $stmtSummary = @(Get-StatementSummary $script:State.ProfileResults)
            $costLines = New-Object System.Collections.Generic.List[string]
            $costLines.Add("Cost Analysis Summary - $safeProc - $stamp")
            $costLines.Add(('=' * 60))
            if ($stmtSummary.Count -eq 0) { $costLines.Add('(No statement summary available)') }
            else {
                foreach ($stmt in $stmtSummary) {
                    $txt = ([string]$stmt['Text'] -replace '\s+', ' ').Trim()
                    if ($txt.Length -gt 120) { $txt = $txt.Substring(0, 120) }
                    $costLines.Add(("Stmt {0,-4} | Executions: {1,-6} | Cost: {2:N4} | Actual Rows: {3:N0} | Est Rows: {4:N0} | {5}" -f $stmt['StmtId'], $stmt['Executions'], $stmt['TotalCost'], $stmt['ActualRows'], $stmt['EstRows'], $txt))
                }
            }
            $costLines.Add('')
            $costLines.Add('Flag counts:')
            foreach ($k in @('Misestimate', 'Warning', 'Lookup', 'Sort', 'Scan')) { $costLines.Add(("  {0}: {1}" -f $k, $flagCounts[$k])) }
            [System.IO.File]::WriteAllText((Join-Path $bundleDir 'cost_summary.txt'), (($costLines -join "`r`n") + "`r`n"), $utf8Bom)
            $writtenFiles.Add('cost_summary.txt')

            # ---- 5. IO by table CSV ----
            Update-BusyIndicator -Step 5 -Text 'io_by_table.csv'
            $ioRows = @(Get-IoRows)
            if ($ioRows.Count -gt 0) {
                $ioText = ConvertTo-DelimitedTextFromRows -Rows $ioRows -Columns @('Table', 'ScanCount', 'LogicalReads', 'PhysicalReads', 'ReadAheadReads', 'LobLogicalReads') -Delimiter Comma
                [System.IO.File]::WriteAllText((Join-Path $bundleDir 'io_by_table.csv'), $ioText, $utf8Bom)
                $writtenFiles.Add('io_by_table.csv')
            }

            # ---- 6. Wait stats CSV ----
            Update-BusyIndicator -Step 6 -Text 'wait_stats.csv'
            $waitRows = @($script:State.WaitStats | Where-Object { $null -ne $_ })
            if ($waitRows.Count -gt 0) {
                $waitText = ConvertTo-DelimitedTextFromRows -Rows $waitRows -Columns @('WaitType', 'WaitingTasks', 'WaitTimeMs', 'SignalWaitMs') -Delimiter Comma
                [System.IO.File]::WriteAllText((Join-Path $bundleDir 'wait_stats.csv'), $waitText, $utf8Bom)
                $writtenFiles.Add('wait_stats.csv')
            }

            # ---- 7. Messages copy ----
            Update-BusyIndicator -Step 7 -Text 'messages.txt'
            $msgFile = [string]$runInfo['MessagesFile']
            if (-not [string]::IsNullOrWhiteSpace($msgFile) -and (Test-Path -LiteralPath $msgFile)) {
                Copy-Item -LiteralPath $msgFile -Destination (Join-Path $bundleDir 'messages.txt') -Force
                $writtenFiles.Add('messages.txt')
            }

            # ---- 8. Run history JSON ----
            Update-BusyIndicator -Step 8 -Text 'run_history.json'
            if ($null -ne $script:State.LastHistoryRecord) {
                [System.IO.File]::WriteAllText((Join-Path $bundleDir 'run_history.json'), (ConvertTo-Json -InputObject $script:State.LastHistoryRecord -Depth 6), $utf8Bom)
                $writtenFiles.Add('run_history.json')
            }

            # ---- 9. Plan XML files ----
            Update-BusyIndicator -Step 9 -Text 'plan files (.sqlplan)'
            if (-not [string]::IsNullOrWhiteSpace($script:State.LastActualPlanXml)) {
                $actualName = "${safeProc}_actual.sqlplan"
                [System.IO.File]::WriteAllText((Join-Path $bundleDir $actualName), $script:State.LastActualPlanXml, $utf8Bom)
                $writtenFiles.Add($actualName)
            }
            if (-not [string]::IsNullOrWhiteSpace($script:State.LastLivePlanXml)) {
                $liveName = "${safeProc}_live.sqlplan"
                [System.IO.File]::WriteAllText((Join-Path $bundleDir $liveName), $script:State.LastLivePlanXml, $utf8Bom)
                $writtenFiles.Add($liveName)
            }

            # ---- 10. Zip ----
            Update-BusyIndicator -Step 10 -Text 'creating ZIP'
            if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
            [System.IO.Compression.ZipFile]::CreateFromDirectory($bundleDir, $zipPath)
            Update-BusyIndicator -Step 11 -Text 'done'
            $success = $true
            Write-Log ("Exported diagnostic bundle to: {0}" -f $zipPath) 'SUCCESS'
        }
        finally {
            Close-BusyIndicator
            if (Test-Path -LiteralPath $bundleDir) { Remove-Item -Recurse -Force -LiteralPath $bundleDir -ErrorAction SilentlyContinue }
        }

        if ($success) {
            Show-InfoDialog ("Diagnostic bundle saved:`n{0}`n`nFiles included:`n  {1}" -f $zipPath, ($writtenFiles -join "`n  "))
        }
    }
    catch {
        Close-BusyIndicator
        Write-DebugError $_ 'Invoke-ExportDiagnosticBundle'
        Show-ErrorDialog ("Diagnostic bundle export failed:`n{0}" -f $_.Exception.Message)
    }
}

# ===== Theme (light / dark) =====
# Light mode is whatever Build-Form sets up. The first time a control is themed, its original
# colors are snapshotted (and whether they were explicitly set), so switching back to light
# restores the exact original look. The choice is remembered in %APPDATA%\SPProfiler\theme.txt.
$script:ThemeFile = Join-Path $script:AppDataRoot 'theme.txt'
$script:DarkMode = $false
try {
    if (Test-Path -LiteralPath $script:ThemeFile) {
        $script:DarkMode = ([string](Get-Content -LiteralPath $script:ThemeFile -Raw -ErrorAction Stop)).Trim() -eq 'dark'
    }
}
catch {}
$script:ThemeOriginals = [System.Collections.Generic.Dictionary[object, object]]::new()
$script:LoginStatusBaseColor = [System.Drawing.Color]::DimGray
$script:DarkPalette = @{
    Back      = [System.Drawing.Color]::FromArgb(30, 30, 30)
    Surface   = [System.Drawing.Color]::FromArgb(37, 37, 37)
    Input     = [System.Drawing.Color]::FromArgb(45, 45, 45)
    Fore      = [System.Drawing.Color]::FromArgb(220, 220, 220)
    Border    = [System.Drawing.Color]::FromArgb(70, 70, 70)
    Selection = [System.Drawing.Color]::FromArgb(85, 85, 85)
    GridLine  = [System.Drawing.Color]::FromArgb(60, 60, 60)
}
# Log level colors. The light set is the original Write-Log palette.
$script:LogColorsLight = @{
    SUCCESS = [System.Drawing.Color]::ForestGreen
    WARN    = [System.Drawing.Color]::Goldenrod
    ERROR   = [System.Drawing.Color]::Firebrick
    DEBUG   = [System.Drawing.Color]::SteelBlue
    DEFAULT = [System.Drawing.Color]::FromArgb(50, 50, 50)
}
$script:LogColorsDark = @{
    SUCCESS = [System.Drawing.Color]::FromArgb(74, 222, 128)
    WARN    = [System.Drawing.Color]::FromArgb(250, 204, 21)
    ERROR   = [System.Drawing.Color]::FromArgb(248, 113, 113)
    DEBUG   = [System.Drawing.Color]::FromArgb(96, 165, 250)
    DEFAULT = [System.Drawing.Color]::FromArgb(220, 220, 220)
}
$script:ThemeReflectFlags = [System.Reflection.BindingFlags]'Instance, Public, NonPublic'
$script:MiShouldSerBack = [System.Windows.Forms.Control].GetMethod('ShouldSerializeBackColor', $script:ThemeReflectFlags)
$script:MiShouldSerFore = [System.Windows.Forms.Control].GetMethod('ShouldSerializeForeColor', $script:ThemeReflectFlags)

# Semantic text colors (green / red / gray) are tuned for a white background. In dark mode they
# are blended halfway to white so they stay readable.
function Get-ThemedFore {
    param([System.Drawing.Color]$Color)
    if (-not $script:DarkMode) { return $Color }
    return [System.Drawing.Color]::FromArgb(255, [int](($Color.R + 255) / 2), [int](($Color.G + 255) / 2), [int](($Color.B + 255) / 2))
}

function Test-IsPlainDarkText {
    param([System.Drawing.Color]$Color)
    return ($Color.R -lt 80 -and $Color.G -lt 80 -and $Color.B -lt 80)
}

function Test-ThemeExplicit {
    # True when the property was explicitly set on the control (not inherited / default).
    param($Control, $Method)
    if ($null -eq $Method) { return $true }
    try { return [bool]$Method.Invoke($Control, $null) } catch { return $true }
}

function Save-ThemeTree {
    # Pass 1: snapshot every control BEFORE anything is changed, so inherited colors are read
    # from their original parents and not from an already-darkened parent.
    param($Control)
    if ($null -eq $Control) { return }
    if ([string]$Control.Tag -eq 'NoTheme') { return }
    if ($Control -is [System.Windows.Forms.DataGridView]) { return }
    if ($Control.GetType().FullName -eq 'System.Windows.Forms.DataVisualization.Charting.Chart') { return }
    if (-not $script:ThemeOriginals.ContainsKey($Control)) {
        $snap = @{
            Back          = $Control.BackColor
            Fore          = $Control.ForeColor
            BackExplicit  = (Test-ThemeExplicit $Control $script:MiShouldSerBack)
            ForeExplicit  = (Test-ThemeExplicit $Control $script:MiShouldSerFore)
            Flat          = $null
            FlatBorder    = $null
            UseVS         = $null
        }
        # Setting BackColor on a button or tab page turns UseVisualStyleBackColor off; keep the original.
        if ($null -ne $Control.PSObject.Properties['UseVisualStyleBackColor']) { $snap.UseVS = [bool]$Control.UseVisualStyleBackColor }
        if ($Control -is [System.Windows.Forms.Button] -or $Control -is [System.Windows.Forms.ComboBox]) { $snap.Flat = $Control.FlatStyle }
        if ($Control -is [System.Windows.Forms.Button]) { $snap.FlatBorder = $Control.FlatAppearance.BorderColor }
        $script:ThemeOriginals[$Control] = $snap
    }
    foreach ($child in @($Control.Controls)) { Save-ThemeTree $child }
}

function Set-GridTheme {
    param([System.Windows.Forms.DataGridView]$Grid, [bool]$Dark)
    $styleNames = @('DefaultCellStyle', 'AlternatingRowsDefaultCellStyle', 'ColumnHeadersDefaultCellStyle', 'RowHeadersDefaultCellStyle')
    if (-not $script:ThemeOriginals.ContainsKey($Grid)) {
        $styles = @{}
        foreach ($n in $styleNames) {
            $st = $Grid.$n
            $styles[$n] = @{ Back = $st.BackColor; Fore = $st.ForeColor; SelBack = $st.SelectionBackColor; SelFore = $st.SelectionForeColor }
        }
        $script:ThemeOriginals[$Grid] = @{ Background = $Grid.BackgroundColor; GridColor = $Grid.GridColor; HeadersVS = $Grid.EnableHeadersVisualStyles; Styles = $styles }
    }
    $o = $script:ThemeOriginals[$Grid]
    $p = $script:DarkPalette
    if ($Dark) {
        $Grid.EnableHeadersVisualStyles = $false
        $Grid.BackgroundColor = $p.Back
        $Grid.GridColor = $p.GridLine
        $colors = @{
            DefaultCellStyle                = @($p.Back, $p.Fore)
            AlternatingRowsDefaultCellStyle = @($p.Surface, $p.Fore)
            ColumnHeadersDefaultCellStyle   = @($p.Input, $p.Fore)
            RowHeadersDefaultCellStyle      = @($p.Input, $p.Fore)
        }
        foreach ($n in $styleNames) {
            $st = $Grid.$n
            $st.BackColor = $colors[$n][0]
            $st.ForeColor = $colors[$n][1]
            $st.SelectionBackColor = $p.Selection
            $st.SelectionForeColor = [System.Drawing.Color]::White
        }
    }
    else {
        foreach ($n in $styleNames) {
            $st = $Grid.$n
            $os = $o.Styles[$n]
            $st.BackColor = $os.Back
            $st.ForeColor = $os.Fore
            $st.SelectionBackColor = $os.SelBack
            $st.SelectionForeColor = $os.SelFore
        }
        $Grid.BackgroundColor = $o.Background
        $Grid.GridColor = $o.GridColor
        $Grid.EnableHeadersVisualStyles = $o.HeadersVS
    }
}

function Set-ChartTheme {
    param($Chart, [bool]$Dark)
    $p = $script:DarkPalette
    $back = if ($Dark) { $p.Back } else { [System.Drawing.Color]::White }
    $fore = if ($Dark) { $p.Fore } else { [System.Drawing.Color]::Black }
    $grid = if ($Dark) { $p.GridLine } else { [System.Drawing.Color]::Black }
    $Chart.BackColor = $back
    foreach ($a in $Chart.ChartAreas) {
        $a.BackColor = $back
        foreach ($ax in @($a.AxisX, $a.AxisY)) {
            $ax.LabelStyle.ForeColor = $fore
            $ax.LineColor = $fore
            $ax.MajorGrid.LineColor = $grid
            $ax.MajorTickMark.LineColor = $fore
            $ax.TitleForeColor = $fore
        }
    }
    foreach ($t in $Chart.Titles) { $t.ForeColor = $fore }
    foreach ($l in $Chart.Legends) { $l.BackColor = $back; $l.ForeColor = $fore }
}

function Invoke-TabDrawItem {
    # Only called while the TabControl is owner-drawn (dark mode).
    param($Sender, $EventArgs)
    try {
        $p = $script:DarkPalette
        $page = $Sender.TabPages[$EventArgs.Index]
        $bg = if ($EventArgs.Index -eq $Sender.SelectedIndex) { $p.Selection } else { $p.Input }
        $brush = New-Object System.Drawing.SolidBrush($bg)
        try { $EventArgs.Graphics.FillRectangle($brush, $EventArgs.Bounds) } finally { $brush.Dispose() }
        $flags = [System.Windows.Forms.TextFormatFlags]::HorizontalCenter -bor [System.Windows.Forms.TextFormatFlags]::VerticalCenter -bor [System.Windows.Forms.TextFormatFlags]::SingleLine
        [System.Windows.Forms.TextRenderer]::DrawText($EventArgs.Graphics, $page.Text, $Sender.Font, $EventArgs.Bounds, $p.Fore, $flags)
    }
    catch { }
}

function Set-ControlThemeColors {
    # Pass 2: apply colors. Assumes Save-ThemeTree already ran on this tree.
    param($Control, [bool]$Dark)
    if ($null -eq $Control) { return }
    if ([string]$Control.Tag -eq 'NoTheme') { return }
    if ($Control.GetType().FullName -eq 'System.Windows.Forms.DataVisualization.Charting.Chart') { Set-ChartTheme $Control $Dark; return }
    if ($Control -is [System.Windows.Forms.DataGridView]) { Set-GridTheme $Control $Dark; return }

    $o = $script:ThemeOriginals[$Control]
    $p = $script:DarkPalette
    # Accent buttons (white text on a colored fill) keep their colors in both modes.
    $isAccent = ($Control -is [System.Windows.Forms.ButtonBase] -and $o.Fore.ToArgb() -eq [System.Drawing.Color]::White.ToArgb())
    # The login status label is colored by Set-LoginState; Set-AppTheme handles it.
    $isLoginStatus = [object]::ReferenceEquals($Control, $script:lblLoginStatus)

    if (-not $isAccent -and -not $isLoginStatus) {
        if ($Dark) {
            if ($Control -is [System.Windows.Forms.TextBoxBase] -or $Control -is [System.Windows.Forms.ComboBox] -or $Control -is [System.Windows.Forms.ListBox] -or $Control -is [System.Windows.Forms.Button]) { $back = $p.Input }
            elseif ($Control -is [System.Windows.Forms.Label] -and $o.Back.A -eq 0) { $back = $o.Back }
            elseif ($o.Back.A -eq 0 -or $o.Back.ToArgb() -eq [System.Drawing.Color]::White.ToArgb() -or $o.Back.ToArgb() -eq [System.Drawing.SystemColors]::Control.ToArgb()) { $back = $p.Back }
            else { $back = $p.Surface }
            $fore = if (Test-IsPlainDarkText $o.Fore) { $p.Fore } else { Get-ThemedFore $o.Fore }
            try { $Control.BackColor = $back } catch { }
            try { $Control.ForeColor = $fore } catch { }
            if ($Control -is [System.Windows.Forms.Button] -or $Control -is [System.Windows.Forms.ComboBox]) {
                try { $Control.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat } catch { }
            }
            if ($Control -is [System.Windows.Forms.Button]) {
                try { $Control.FlatAppearance.BorderColor = $p.Border } catch { }
            }
        }
        else {
            try { if ($o.BackExplicit) { $Control.BackColor = $o.Back } else { $Control.ResetBackColor() } } catch { }
            try { if ($o.ForeExplicit) { $Control.ForeColor = $o.Fore } else { $Control.ResetForeColor() } } catch { }
            if ($null -ne $o.Flat) { try { $Control.FlatStyle = $o.Flat } catch { } }
            if ($null -ne $o.FlatBorder) { try { $Control.FlatAppearance.BorderColor = $o.FlatBorder } catch { } }
            if ($null -ne $o.UseVS) { try { $Control.UseVisualStyleBackColor = $o.UseVS } catch { } }
        }
    }

    if ($Control -is [System.Windows.Forms.TabControl]) {
        $mode = if ($Dark) { [System.Windows.Forms.TabDrawMode]::OwnerDrawFixed } else { [System.Windows.Forms.TabDrawMode]::Normal }
        if ($Control.DrawMode -ne $mode) { $Control.DrawMode = $mode }
        $Control.Invalidate()
    }
    if ($Control -is [System.Windows.Forms.StatusStrip]) {
        foreach ($item in $Control.Items) {
            # Color.Empty makes the item inherit the strip's color again (the original state).
            try { if ($Dark) { $item.ForeColor = $p.Fore } else { $item.ForeColor = [System.Drawing.Color]::Empty } } catch { }
        }
    }

    foreach ($child in @($Control.Controls)) { Set-ControlThemeColors $child $Dark }
}

function Set-ThemeOnTree {
    # Theme a control tree. For controls created at runtime, call this BEFORE adding the new
    # control to an already-themed parent, so its original (light) colors are snapshotted.
    param($Root, [bool]$Dark)
    Save-ThemeTree $Root
    Set-ControlThemeColors $Root $Dark
}

function Convert-LogRtfColors {
    # Swap the log level colors inside the RTF color table (single pass, so no chained swaps).
    param([string]$Rtf, [bool]$ToDark)
    $from = if ($ToDark) { $script:LogColorsLight } else { $script:LogColorsDark }
    $to = if ($ToDark) { $script:LogColorsDark } else { $script:LogColorsLight }
    $map = @{}
    foreach ($k in @($from.Keys)) {
        $c = $from[$k]; $t = $to[$k]
        $map[('{0},{1},{2}' -f $c.R, $c.G, $c.B)] = ('\red{0}\green{1}\blue{2}' -f $t.R, $t.G, $t.B)
    }
    $start = $Rtf.IndexOf('{\colortbl')
    if ($start -lt 0) { return $Rtf }
    $end = $Rtf.IndexOf('}', $start)
    if ($end -lt 0) { return $Rtf }
    $table = $Rtf.Substring($start, $end - $start + 1)
    $newTable = [regex]::Replace($table, '\\red(\d+)\\green(\d+)\\blue(\d+)', {
            param($m)
            $key = '{0},{1},{2}' -f $m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value
            if ($map.ContainsKey($key)) { $map[$key] } else { $m.Value }
        })
    return $Rtf.Substring(0, $start) + $newTable + $Rtf.Substring($end + 1)
}

function Set-AppTheme {
    param([bool]$Dark)
    try {
        if ($null -eq $script:Form) { return }
        $script:DarkMode = $Dark
        foreach ($k in @($script:ThemeOriginals.Keys)) {
            if ($k.IsDisposed) { [void]$script:ThemeOriginals.Remove($k) }
        }
        # Setting a RichTextBox ForeColor recolors ALL text, so keep the RTF and put it back after.
        $rtf = $null
        if ($null -ne $script:rtbLog -and $script:rtbLog.TextLength -gt 0) { $rtf = $script:rtbLog.Rtf }

        $script:Form.SuspendLayout()
        try {
            Set-ThemeOnTree $script:Form $Dark
            if ($null -ne $script:lblLoginStatus -and $null -ne $script:LoginStatusBaseColor) {
                $script:lblLoginStatus.ForeColor = Get-ThemedFore $script:LoginStatusBaseColor
            }
            if ($null -ne $rtf) {
                $script:rtbLog.Rtf = Convert-LogRtfColors -Rtf $rtf -ToDark $Dark
                $script:rtbLog.SelectionStart = $script:rtbLog.TextLength
                $script:rtbLog.SelectionLength = 0
                $script:rtbLog.SelectionColor = $script:rtbLog.ForeColor
                $script:rtbLog.ScrollToCaret()
            }
            if ($null -ne $script:btnTheme) { $script:btnTheme.Text = if ($Dark) { 'Light mode' } else { 'Dark mode' } }
        }
        finally {
            $script:Form.ResumeLayout()
        }
        $script:Form.Refresh()
        try { [System.IO.File]::WriteAllText($script:ThemeFile, $(if ($Dark) { 'dark' } else { 'light' })) } catch { Write-DebugError $_ 'Set-AppTheme/save' }
    }
    catch {
        Write-DebugError $_ 'Set-AppTheme'
    }
}

function Add-DisabledLook {
    # A flat button keeps its fill when disabled, which leaves dark text on a dark fill.
    param([System.Windows.Forms.Button]$Button)
    $state = @{ Back = $Button.BackColor }
    $apply = {
        if ($Button.Enabled) { $Button.BackColor = $state.Back }
        else { $state.Back = $Button.BackColor; $Button.BackColor = [System.Drawing.Color]::FromArgb(214, 214, 214) }
    }.GetNewClosure()
    $Button.Add_EnabledChanged($apply)
    if (-not $Button.Enabled) { & $apply }
}

function Build-Form {
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'SQL Server SP Execution Profiler'
    # Keep the window inside the screen, above the taskbar.
    $area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $form.Size = New-Object System.Drawing.Size([Math]::Min(1650, $area.Width), [Math]::Min(1100, $area.Height))
    $form.MinimumSize = New-Object System.Drawing.Size(1400, 900)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.BackColor = [System.Drawing.Color]::White
    $form.KeyPreview = $true
    $script:Form = $form

    # ----- Header panel -----
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 70
    $pnlHeader.BackColor = [System.Drawing.Color]::FromArgb(48, 48, 48)
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'SQL Server SP Execution Profiler'
    $lblTitle.ForeColor = [System.Drawing.Color]::White
    $lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblTitle.Location = New-Object System.Drawing.Point(10, 5)
    $lblTitle.Size = New-Object System.Drawing.Size(500, 30)
    [void]$pnlHeader.Controls.Add($lblTitle)
    $lblSubtitle = New-Object System.Windows.Forms.Label
    $lblSubtitle.Text = 'Run STATISTICS PROFILE, monitor execution, capture live plan XML, and export artifacts'
    $lblSubtitle.ForeColor = [System.Drawing.Color]::FromArgb(200, 200, 200)
    $lblSubtitle.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $lblSubtitle.Location = New-Object System.Drawing.Point(10, 35)
    $lblSubtitle.Size = New-Object System.Drawing.Size(900, 20)
    [void]$pnlHeader.Controls.Add($lblSubtitle)
    # The header is already dark, so the theme switch leaves it (and the toggle button) alone.
    $pnlHeader.Tag = 'NoTheme'
    $script:btnTheme = New-Object System.Windows.Forms.Button
    $script:btnTheme.Text = 'Dark mode'
    $script:btnTheme.Size = New-Object System.Drawing.Size(110, 30)
    $script:btnTheme.Location = New-Object System.Drawing.Point(1500, 20)
    $script:btnTheme.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnTheme.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(110, 110, 110)
    $script:btnTheme.BackColor = [System.Drawing.Color]::FromArgb(72, 72, 72)
    $script:btnTheme.ForeColor = [System.Drawing.Color]::White
    $script:btnTheme.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $script:btnTheme.Cursor = [System.Windows.Forms.Cursors]::Hand
    $script:btnTheme.Add_Click({ Set-AppTheme -Dark (-not $script:DarkMode) })
    [void]$pnlHeader.Controls.Add($script:btnTheme)
    # Keep the button pinned to the top right corner as the window resizes.
    $pnlHeader.Add_Resize({
        param($s, $e)
        try { $script:btnTheme.Location = New-Object System.Drawing.Point(($s.ClientSize.Width - $script:btnTheme.Width - 12), 20) } catch { }
    })

    # ----- Status strip -----
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $statusStrip.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $script:ssUser = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:ssUser.Text = 'User: (not signed in)'
    $script:ssUser.BorderSides = [System.Windows.Forms.ToolStripStatusLabelBorderSides]::Right
    $script:ssSub = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:ssSub.Text = 'Subscription: -'
    $script:ssSub.BorderSides = [System.Windows.Forms.ToolStripStatusLabelBorderSides]::Right
    $script:ssServer = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:ssServer.Text = 'Server: -'
    $script:ssServer.BorderSides = [System.Windows.Forms.ToolStripStatusLabelBorderSides]::Right
    $script:ssDb = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:ssDb.Text = 'Database: -'
    $script:ssDb.BorderSides = [System.Windows.Forms.ToolStripStatusLabelBorderSides]::Right
    $script:ssRun = New-Object System.Windows.Forms.ToolStripStatusLabel
    $script:ssRun.Text = 'Idle'
    $script:ssRun.Spring = $true
    $script:ssRun.TextAlign = [System.Drawing.ContentAlignment]::MiddleRight
    [void]$statusStrip.Items.Add($script:ssUser)
    [void]$statusStrip.Items.Add($script:ssSub)
    [void]$statusStrip.Items.Add($script:ssServer)
    [void]$statusStrip.Items.Add($script:ssDb)
    [void]$statusStrip.Items.Add($script:ssRun)

    # Shared tooltip component for the left steps panel
    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.InitialDelay = 400
    $tip.ReshowDelay = 200
    $tip.AutoPopDelay = 12000

    # ----- Left steps panel (inside splitMain.Panel1) -----
    $pnlLeftHost = New-Object System.Windows.Forms.Panel
    $pnlLeftHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlLeftHost.Padding = New-Object System.Windows.Forms.Padding(8, 8, 8, 8)
    $pnlLeft = New-Object System.Windows.Forms.Panel
    $pnlLeft.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlLeft.AutoScroll = $true
    $pnlLeft.AutoScrollMinSize = New-Object System.Drawing.Size(0, 910)
    $pnlLeftContent = New-Object System.Windows.Forms.Panel
    $pnlLeftContent.Location = New-Object System.Drawing.Point(0, 0)
    $pnlLeftContent.Size = New-Object System.Drawing.Size(395, 900)
    $grpWidth = 390

    # Step 1 - Login
    $grp1 = New-Object System.Windows.Forms.GroupBox
    $grp1.Text = 'Step 1 - Login'
    $grp1.Location = New-Object System.Drawing.Point(0, 0)
    $grp1.Size = New-Object System.Drawing.Size($grpWidth, 88)
    $script:btnLogin = New-Object System.Windows.Forms.Button
    $script:btnLogin.Text = 'Sign in to Azure'
    $script:btnLogin.Location = New-Object System.Drawing.Point(10, 24)
    $script:btnLogin.Size = New-Object System.Drawing.Size(180, 30)
    $script:btnLogin.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnLogin.BackColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
    $script:btnLogin.ForeColor = [System.Drawing.Color]::White
    $script:btnLogin.Add_Click({ btnLogin_Click })
    [void]$grp1.Controls.Add($script:btnLogin)
    $script:lblLoginStatus = New-Object System.Windows.Forms.Label
    $script:lblLoginStatus.Location = New-Object System.Drawing.Point(10, 60)
    $script:lblLoginStatus.Size = New-Object System.Drawing.Size(370, 20)
    $script:lblLoginStatus.Text = 'Not connected'
    $script:lblLoginStatus.ForeColor = [System.Drawing.Color]::DimGray
    [void]$grp1.Controls.Add($script:lblLoginStatus)
    [void]$pnlLeftContent.Controls.Add($grp1)

    # Step 2 - Subscription
    $grp2 = New-Object System.Windows.Forms.GroupBox
    $grp2.Text = 'Step 2 - Subscription'
    $grp2.Location = New-Object System.Drawing.Point(0, 98)
    $grp2.Size = New-Object System.Drawing.Size($grpWidth, 68)
    $script:cbSubscription = New-Object System.Windows.Forms.ComboBox
    $script:cbSubscription.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:cbSubscription.Location = New-Object System.Drawing.Point(10, 26)
    $script:cbSubscription.Size = New-Object System.Drawing.Size(336, 25)
    $script:cbSubscription.Add_SelectedIndexChanged({ cbSubscription_SelectedIndexChanged })
    [void]$grp2.Controls.Add($script:cbSubscription)
    $script:btnRefreshSub = New-Object System.Windows.Forms.Button
    $script:btnRefreshSub.Text = [string][char]0x21BB
    $script:btnRefreshSub.Font = New-Object System.Drawing.Font('Segoe UI Symbol', 9)
    $script:btnRefreshSub.Location = New-Object System.Drawing.Point(350, 26)
    $script:btnRefreshSub.Size = New-Object System.Drawing.Size(30, 25)
    $script:btnRefreshSub.Add_Click({ Invoke-RefreshSubscriptions })
    $tip.SetToolTip($script:btnRefreshSub, 'Reload list')
    [void]$grp2.Controls.Add($script:btnRefreshSub)
    [void]$pnlLeftContent.Controls.Add($grp2)

    # Step 3 - Azure SQL Server
    $grp3 = New-Object System.Windows.Forms.GroupBox
    $grp3.Text = 'Step 3 - Azure SQL Server'
    $grp3.Location = New-Object System.Drawing.Point(0, 176)
    $grp3.Size = New-Object System.Drawing.Size($grpWidth, 68)
    $script:cbServer = New-Object System.Windows.Forms.ComboBox
    $script:cbServer.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:cbServer.Location = New-Object System.Drawing.Point(10, 26)
    $script:cbServer.Size = New-Object System.Drawing.Size(336, 25)
    $script:cbServer.Add_SelectedIndexChanged({ cbServer_SelectedIndexChanged })
    [void]$grp3.Controls.Add($script:cbServer)
    $script:btnRefreshServer = New-Object System.Windows.Forms.Button
    $script:btnRefreshServer.Text = [string][char]0x21BB
    $script:btnRefreshServer.Font = New-Object System.Drawing.Font('Segoe UI Symbol', 9)
    $script:btnRefreshServer.Location = New-Object System.Drawing.Point(350, 26)
    $script:btnRefreshServer.Size = New-Object System.Drawing.Size(30, 25)
    $script:btnRefreshServer.Add_Click({ Invoke-RefreshServers })
    $tip.SetToolTip($script:btnRefreshServer, 'Reload list')
    [void]$grp3.Controls.Add($script:btnRefreshServer)
    [void]$pnlLeftContent.Controls.Add($grp3)

    # Step 4 - Database
    $grp4 = New-Object System.Windows.Forms.GroupBox
    $grp4.Text = 'Step 4 - Database'
    $grp4.Location = New-Object System.Drawing.Point(0, 254)
    $grp4.Size = New-Object System.Drawing.Size($grpWidth, 68)
    $script:cbDatabase = New-Object System.Windows.Forms.ComboBox
    $script:cbDatabase.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:cbDatabase.Location = New-Object System.Drawing.Point(10, 26)
    $script:cbDatabase.Size = New-Object System.Drawing.Size(336, 25)
    $script:cbDatabase.Add_SelectedIndexChanged({ cbDatabase_SelectedIndexChanged })
    [void]$grp4.Controls.Add($script:cbDatabase)
    $script:btnRefreshDb = New-Object System.Windows.Forms.Button
    $script:btnRefreshDb.Text = [string][char]0x21BB
    $script:btnRefreshDb.Font = New-Object System.Drawing.Font('Segoe UI Symbol', 9)
    $script:btnRefreshDb.Location = New-Object System.Drawing.Point(350, 26)
    $script:btnRefreshDb.Size = New-Object System.Drawing.Size(30, 25)
    $script:btnRefreshDb.Add_Click({ Invoke-RefreshDatabases })
    $tip.SetToolTip($script:btnRefreshDb, 'Reload list')
    [void]$grp4.Controls.Add($script:btnRefreshDb)
    [void]$pnlLeftContent.Controls.Add($grp4)

    # Step 5 - Stored Procedure
    $grp5 = New-Object System.Windows.Forms.GroupBox
    $grp5.Text = 'Step 5 - Stored Procedure'
    $grp5.Location = New-Object System.Drawing.Point(0, 332)
    $grp5.Size = New-Object System.Drawing.Size($grpWidth, 100)
    $lblFilter = New-Object System.Windows.Forms.Label
    $lblFilter.Text = 'Filter'
    $lblFilter.Location = New-Object System.Drawing.Point(10, 24)
    $lblFilter.Size = New-Object System.Drawing.Size(40, 18)
    [void]$grp5.Controls.Add($lblFilter)
    $script:txtProcFilter = New-Object System.Windows.Forms.TextBox
    $script:txtProcFilter.Location = New-Object System.Drawing.Point(52, 21)
    $script:txtProcFilter.Size = New-Object System.Drawing.Size(236, 23)
    $script:txtProcFilter.Add_TextChanged({ txtProcFilter_TextChanged })
    [void]$grp5.Controls.Add($script:txtProcFilter)
    $script:lblProcCount = New-Object System.Windows.Forms.Label
    $script:lblProcCount.Text = ''
    $script:lblProcCount.ForeColor = [System.Drawing.Color]::DimGray
    $script:lblProcCount.Location = New-Object System.Drawing.Point(292, 24)
    $script:lblProcCount.Size = New-Object System.Drawing.Size(90, 18)
    [void]$grp5.Controls.Add($script:lblProcCount)
    $script:cbProcedure = New-Object System.Windows.Forms.ComboBox
    $script:cbProcedure.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:cbProcedure.Location = New-Object System.Drawing.Point(10, 56)
    $script:cbProcedure.Size = New-Object System.Drawing.Size(336, 25)
    $script:cbProcedure.MaxDropDownItems = 25
    $script:cbProcedure.Add_SelectedIndexChanged({ cbProcedure_SelectedIndexChanged })
    [void]$grp5.Controls.Add($script:cbProcedure)
    $script:btnRefreshProc = New-Object System.Windows.Forms.Button
    $script:btnRefreshProc.Text = [string][char]0x21BB
    $script:btnRefreshProc.Font = New-Object System.Drawing.Font('Segoe UI Symbol', 9)
    $script:btnRefreshProc.Location = New-Object System.Drawing.Point(350, 55)
    $script:btnRefreshProc.Size = New-Object System.Drawing.Size(30, 25)
    $script:btnRefreshProc.Add_Click({ Invoke-RefreshProcedures })
    $tip.SetToolTip($script:btnRefreshProc, 'Reload list')
    [void]$grp5.Controls.Add($script:btnRefreshProc)
    [void]$pnlLeftContent.Controls.Add($grp5)

    # Step 6 - Run Profile
    $grp6 = New-Object System.Windows.Forms.GroupBox
    $grp6.Text = 'Step 6 - Run Profile'
    $grp6.Location = New-Object System.Drawing.Point(0, 442)
    $grp6.Size = New-Object System.Drawing.Size($grpWidth, 450)
    $lblParams = New-Object System.Windows.Forms.Label
    $lblParams.Text = 'Procedure parameters'
    $lblParams.Location = New-Object System.Drawing.Point(10, 20)
    $lblParams.Size = New-Object System.Drawing.Size(370, 18)
    [void]$grp6.Controls.Add($lblParams)
    $lblParamHint = New-Object System.Windows.Forms.Label
    $lblParamHint.Text = "Blank = omit (proc default). NULL = pass NULL. Wrap in single quotes for literal text, e.g. 'NULL' or '' for empty string. Binary: 0x..."
    $lblParamHint.Location = New-Object System.Drawing.Point(10, 38)
    $lblParamHint.Size = New-Object System.Drawing.Size(370, 44)
    $lblParamHint.ForeColor = [System.Drawing.Color]::DimGray
    [void]$grp6.Controls.Add($lblParamHint)
    $script:dgvParameters = New-Object System.Windows.Forms.DataGridView
    $script:dgvParameters.Location = New-Object System.Drawing.Point(10, 84)
    $script:dgvParameters.Size = New-Object System.Drawing.Size(370, 150)
    $script:dgvParameters.AllowUserToAddRows = $false
    $script:dgvParameters.AllowUserToDeleteRows = $false
    $script:dgvParameters.RowHeadersVisible = $false
    $script:dgvParameters.MultiSelect = $false
    $script:dgvParameters.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::Fill
    $script:dgvParameters.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::CellSelect
    $script:dgvParameters.EditMode = [System.Windows.Forms.DataGridViewEditMode]::EditOnEnter
    [void]$script:dgvParameters.Columns.Add('ParamName', 'Param Name')
    [void]$script:dgvParameters.Columns.Add('ParamType', 'Type')
    [void]$script:dgvParameters.Columns.Add('ParamValue', 'Value')
    $script:dgvParameters.Columns['ParamName'].ReadOnly = $true
    $script:dgvParameters.Columns['ParamName'].FillWeight = 35
    $script:dgvParameters.Columns['ParamType'].ReadOnly = $true
    $script:dgvParameters.Columns['ParamType'].FillWeight = 30
    $script:dgvParameters.Columns['ParamValue'].FillWeight = 35
    [void]$grp6.Controls.Add($script:dgvParameters)
    $lblSavedSets = New-Object System.Windows.Forms.Label
    $lblSavedSets.Text = 'Saved sets'
    $lblSavedSets.Location = New-Object System.Drawing.Point(10, 243)
    $lblSavedSets.Size = New-Object System.Drawing.Size(68, 18)
    [void]$grp6.Controls.Add($lblSavedSets)
    $script:cbParamSets = New-Object System.Windows.Forms.ComboBox
    $script:cbParamSets.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $script:cbParamSets.Location = New-Object System.Drawing.Point(80, 240)
    $script:cbParamSets.Size = New-Object System.Drawing.Size(190, 25)
    $script:cbParamSets.Add_SelectedIndexChanged({ cbParamSets_SelectedIndexChanged })
    [void]$grp6.Controls.Add($script:cbParamSets)
    $script:btnSaveParamSet = New-Object System.Windows.Forms.Button
    $script:btnSaveParamSet.Text = 'Save...'
    $script:btnSaveParamSet.Location = New-Object System.Drawing.Point(274, 240)
    $script:btnSaveParamSet.Size = New-Object System.Drawing.Size(52, 25)
    $script:btnSaveParamSet.Add_Click({ btnSaveParamSet_Click })
    [void]$grp6.Controls.Add($script:btnSaveParamSet)
    $script:btnDeleteParamSet = New-Object System.Windows.Forms.Button
    $script:btnDeleteParamSet.Text = 'Delete'
    $script:btnDeleteParamSet.Location = New-Object System.Drawing.Point(330, 240)
    $script:btnDeleteParamSet.Size = New-Object System.Drawing.Size(50, 25)
    $script:btnDeleteParamSet.Add_Click({ btnDeleteParamSet_Click })
    [void]$grp6.Controls.Add($script:btnDeleteParamSet)
    $script:chkRollback = New-Object System.Windows.Forms.CheckBox
    $script:chkRollback.Text = 'Rollback mode (BEGIN TRAN ... ROLLBACK)'
    $script:chkRollback.Location = New-Object System.Drawing.Point(10, 272)
    $script:chkRollback.Size = New-Object System.Drawing.Size(370, 20)
    $script:chkRollback.Checked = $false
    $tip.SetToolTip($script:chkRollback, 'Wraps the run in a transaction and rolls it back. NOT a sandbox: a procedure that runs its own COMMIT or ROLLBACK can make changes permanent. Does not undo sequence/identity values or anything outside the database. Locks are held until the run ends.')
    [void]$grp6.Controls.Add($script:chkRollback)
    $script:chkActualPlan = New-Object System.Windows.Forms.CheckBox
    $script:chkActualPlan.Text = 'Capture final actual plan (SET STATISTICS XML)'
    $script:chkActualPlan.Location = New-Object System.Drawing.Point(10, 294)
    $script:chkActualPlan.Size = New-Object System.Drawing.Size(370, 20)
    $script:chkActualPlan.Checked = $true
    $tip.SetToolTip($script:chkActualPlan, 'Returns an actual plan per executed statement (first 250 kept). Adds overhead for procs with loops; untick to skip.')
    [void]$grp6.Controls.Add($script:chkActualPlan)
    $script:btnRunProfile = New-Object System.Windows.Forms.Button
    $script:btnRunProfile.Text = 'Run Profile'
    $script:btnRunProfile.Location = New-Object System.Drawing.Point(10, 322)
    $script:btnRunProfile.Size = New-Object System.Drawing.Size(178, 30)
    $script:btnRunProfile.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnRunProfile.BackColor = [System.Drawing.Color]::FromArgb(22, 128, 61)
    $script:btnRunProfile.ForeColor = [System.Drawing.Color]::White
    $script:btnRunProfile.Enabled = $false
    Add-DisabledLook $script:btnRunProfile
    $script:btnRunProfile.Add_Click({ btnRunProfile_Click })
    [void]$grp6.Controls.Add($script:btnRunProfile)
    $script:btnStopProfile = New-Object System.Windows.Forms.Button
    $script:btnStopProfile.Text = 'Stop'
    $script:btnStopProfile.Location = New-Object System.Drawing.Point(202, 322)
    $script:btnStopProfile.Size = New-Object System.Drawing.Size(178, 30)
    $script:btnStopProfile.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnStopProfile.BackColor = [System.Drawing.Color]::FromArgb(239, 68, 68)
    $script:btnStopProfile.ForeColor = [System.Drawing.Color]::White
    $script:btnStopProfile.Enabled = $false
    Add-DisabledLook $script:btnStopProfile
    $script:btnStopProfile.Add_Click({ btnStopProfile_Click })
    [void]$grp6.Controls.Add($script:btnStopProfile)
    $script:progressBar = New-Object System.Windows.Forms.ProgressBar
    $script:progressBar.Location = New-Object System.Drawing.Point(10, 360)
    $script:progressBar.Size = New-Object System.Drawing.Size(370, 18)
    $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Continuous
    $script:progressBar.Minimum = 0
    $script:progressBar.Maximum = 100
    $tip.SetToolTip($script:progressBar, 'Script position: how far the currently running statement is through the procedure text (furthest point reached). Loops and IF branches mean position is not the same as time remaining. Nested procedure calls hold the bar at the last outer position. Animated = position not known yet.')
    [void]$grp6.Controls.Add($script:progressBar)
    $script:lblStatus = New-Object System.Windows.Forms.Label
    $script:lblStatus.Text = 'Status: idle'
    $script:lblStatus.Location = New-Object System.Drawing.Point(10, 384)
    $script:lblStatus.Size = New-Object System.Drawing.Size(370, 58)
    $script:lblStatus.Font = New-Object System.Drawing.Font('Courier New', 8)
    $tip.SetToolTip($script:lblStatus, @"
Metric guide (hover here any time during a run):
Elapsed   = Total wall-clock time since the query started.
             This is how long you have been waiting.
CPU used  = Time SQL Server worker threads were actively
             executing.  On a parallel query this can be
             MUCH higher than Elapsed because multiple
             cores contribute simultaneously.
Logical Reads = Pages read from SQL Server's buffer
             cache (in-memory pages).  This is the KEY
             tuning metric - high values often indicate
             missing indexes or inefficient plans.
             Each page = 8 KB.
Disk Reads  = Pages that had to be fetched from physical
             storage because they were not in cache.
             Ideally near 0 on a warm server.
Writes      = Pages written to disk during execution
             (temp tables, sort spills, intermediate results).
             High values can indicate missing temp indexes
             or insufficient memory grants.
"@)
    [void]$grp6.Controls.Add($script:lblStatus)
    [void]$pnlLeftContent.Controls.Add($grp6)

    [void]$pnlLeft.Controls.Add($pnlLeftContent)
    [void]$pnlLeftHost.Controls.Add($pnlLeft)

    # ----- Right side (splitMain.Panel2): log -----
    $pnlRight = New-Object System.Windows.Forms.Panel
    $pnlRight.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:rtbLog = New-Object System.Windows.Forms.RichTextBox
    $script:rtbLog.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:rtbLog.ReadOnly = $true
    $script:rtbLog.HideSelection = $false
    $script:rtbLog.BackColor = [System.Drawing.Color]::White
    $script:rtbLog.ForeColor = [System.Drawing.Color]::FromArgb(50, 50, 50)
    [void]$pnlRight.Controls.Add($script:rtbLog)

    $pnlLogToolbar = New-Object System.Windows.Forms.Panel
    $pnlLogToolbar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlLogToolbar.Height = 30
    $script:txtLogFind = New-Object System.Windows.Forms.TextBox
    $script:txtLogFind.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:txtLogFind.Add_KeyDown({
        param($s, $e)
        try {
            if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
                $e.SuppressKeyPress = $true
                Invoke-LogFind
            }
        }
        catch {
            Write-DebugError $_ 'txtLogFind.KeyDown'
        }
    })
    [void]$pnlLogToolbar.Controls.Add($script:txtLogFind)
    $btnLogFindNext = New-Object System.Windows.Forms.Button
    $btnLogFindNext.Text = 'Find Next'
    $btnLogFindNext.Dock = [System.Windows.Forms.DockStyle]::Right
    $btnLogFindNext.Width = 80
    $btnLogFindNext.Add_Click({ Invoke-LogFind })
    [void]$pnlLogToolbar.Controls.Add($btnLogFindNext)
    $btnLogClear = New-Object System.Windows.Forms.Button
    $btnLogClear.Text = 'Clear'
    $btnLogClear.Dock = [System.Windows.Forms.DockStyle]::Right
    $btnLogClear.Width = 60
    $btnLogClear.Add_Click({ Invoke-LogClear })
    [void]$pnlLogToolbar.Controls.Add($btnLogClear)
    $btnLogSave = New-Object System.Windows.Forms.Button
    $btnLogSave.Text = 'Save...'
    $btnLogSave.Dock = [System.Windows.Forms.DockStyle]::Right
    $btnLogSave.Width = 65
    $btnLogSave.Add_Click({ Invoke-LogSave })
    [void]$pnlLogToolbar.Controls.Add($btnLogSave)
    [void]$pnlRight.Controls.Add($pnlLogToolbar)

    $lblLog = New-Object System.Windows.Forms.Label
    $lblLog.Text = 'Execution Log'
    $lblLog.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblLog.Height = 25
    $lblLog.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
    $lblLog.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    [void]$pnlRight.Controls.Add($lblLog)

    # ----- splitMain (left steps / right log) -----
    $script:splitMain = New-Object System.Windows.Forms.SplitContainer
    $script:splitMain.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:splitMain.Orientation = [System.Windows.Forms.Orientation]::Vertical
    $script:splitMain.FixedPanel = [System.Windows.Forms.FixedPanel]::Panel1
    [void]$script:splitMain.Panel1.Controls.Add($pnlLeftHost)
    [void]$script:splitMain.Panel2.Controls.Add($pnlRight)

    # ================= Results tabs (splitOuter.Panel2) =================
    $script:tabResults = New-Object System.Windows.Forms.TabControl
    $script:tabResults.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:tabResults.Add_SelectedIndexChanged({ tabResults_SelectedIndexChanged })
    $script:tabResults.Add_DrawItem({ param($s, $e) Invoke-TabDrawItem -Sender $s -EventArgs $e })

    # Tab 1 - Merged Results
    $tabMerged = New-Object System.Windows.Forms.TabPage
    $tabMerged.Text = 'Merged Results'
    $script:dgvResults = New-Object System.Windows.Forms.DataGridView
    $script:dgvResults.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:dgvResults.ReadOnly = $true
    $script:dgvResults.AllowUserToAddRows = $false
    $script:dgvResults.AllowUserToDeleteRows = $false
    $script:dgvResults.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::None
    $script:dgvResults.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
    $script:dgvResults.Add_CellFormatting({ param($s, $e) dgvResults_CellFormatting -Sender $s -EventArgs $e })
    [void]$tabMerged.Controls.Add($script:dgvResults)
    [void]$script:tabResults.TabPages.Add($tabMerged)

    # Tab 2 - Live Execution
    $tabLiveExec = New-Object System.Windows.Forms.TabPage
    $tabLiveExec.Text = 'Live Execution'
    $pnlLiveHost = New-Object System.Windows.Forms.Panel
    $pnlLiveHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlStmt = New-Object System.Windows.Forms.Panel
    $pnlStmt.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlStmt.Height = 88
    $pnlStmt.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $script:lblStmtCaption = New-Object System.Windows.Forms.Label
    $script:lblStmtCaption.Text = 'Currently Executing Statement'
    $script:lblStmtCaption.Dock = [System.Windows.Forms.DockStyle]::Top
    $script:lblStmtCaption.Height = 18
    $script:lblStmtCaption.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)
    $script:lblStmtCaption.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
    $script:lblCurrentStmtStatus = New-Object System.Windows.Forms.Label
    $script:lblCurrentStmtStatus.Text = 'Waiting for query to start...'
    $script:lblCurrentStmtStatus.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $script:lblCurrentStmtStatus.Height = 22
    $script:lblCurrentStmtStatus.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Italic)
    $script:lblCurrentStmtStatus.ForeColor = [System.Drawing.Color]::DimGray
    $script:txtCurrentStmt = New-Object System.Windows.Forms.RichTextBox
    $script:txtCurrentStmt.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:txtCurrentStmt.ReadOnly = $true
    $script:txtCurrentStmt.Font = New-Object System.Drawing.Font('Consolas', 9)
    $script:txtCurrentStmt.BackColor = [System.Drawing.Color]::FromArgb(252, 252, 252)
    $script:txtCurrentStmt.BorderStyle = [System.Windows.Forms.BorderStyle]::None
    $script:txtCurrentStmt.ScrollBars = [System.Windows.Forms.RichTextBoxScrollBars]::Horizontal
    [void]$pnlStmt.Controls.Add($script:txtCurrentStmt)
    [void]$pnlStmt.Controls.Add($script:lblCurrentStmtStatus)
    [void]$pnlStmt.Controls.Add($script:lblStmtCaption)
    $script:dgvLiveExecution = New-Object System.Windows.Forms.DataGridView
    $script:dgvLiveExecution.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:dgvLiveExecution.ReadOnly = $true
    $script:dgvLiveExecution.AllowUserToAddRows = $false
    $script:dgvLiveExecution.AllowUserToDeleteRows = $false
    $script:dgvLiveExecution.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
    $script:dgvLiveExecution.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)
    $script:dgvLiveExecution.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
    [void]$pnlLiveHost.Controls.Add($script:dgvLiveExecution)
    [void]$pnlLiveHost.Controls.Add($pnlStmt)
    [void]$tabLiveExec.Controls.Add($pnlLiveHost)
    [void]$script:tabResults.TabPages.Add($tabLiveExec)

    # Tab 3 - Plan XML
    $script:tabPlan = New-Object System.Windows.Forms.TabPage
    $script:tabPlan.Text = 'Plan XML'
    $pnlLivePlan = New-Object System.Windows.Forms.Panel
    $pnlLivePlan.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlPlanTop = New-Object System.Windows.Forms.Panel
    $pnlPlanTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlPlanTop.Height = 34
    $pnlPlanTop.BackColor = [System.Drawing.Color]::FromArgb(240, 240, 240)
    $script:lblLivePlan = New-Object System.Windows.Forms.Label
    $script:lblLivePlan.Text = 'No plan yet. A live plan appears automatically while the query runs.'
    $script:lblLivePlan.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:lblLivePlan.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $script:lblLivePlan.Padding = New-Object System.Windows.Forms.Padding(4, 0, 4, 0)
    $script:lblLivePlan.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $script:btnCapturePlan = New-Object System.Windows.Forms.Button
    $script:btnCapturePlan.Text = 'Refresh Live Plan'
    $script:btnCapturePlan.Width = 130
    $script:btnCapturePlan.Dock = [System.Windows.Forms.DockStyle]::Right
    $script:btnCapturePlan.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnCapturePlan.BackColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
    $script:btnCapturePlan.ForeColor = [System.Drawing.Color]::White
    $script:btnCapturePlan.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $script:btnCapturePlan.Add_Click({ btnCapturePlan_Click })
    $script:btnViewGraphicalPlan = New-Object System.Windows.Forms.Button
    $script:btnViewGraphicalPlan.Text = 'View Graphical Plan'
    $script:btnViewGraphicalPlan.Width = 140
    $script:btnViewGraphicalPlan.Dock = [System.Windows.Forms.DockStyle]::Right
    $script:btnViewGraphicalPlan.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $script:btnViewGraphicalPlan.BackColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
    $script:btnViewGraphicalPlan.ForeColor = [System.Drawing.Color]::White
    $script:btnViewGraphicalPlan.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $script:btnViewGraphicalPlan.Add_Click({ Invoke-ViewGraphicalPlan })
    [void]$pnlPlanTop.Controls.Add($script:lblLivePlan)
    [void]$pnlPlanTop.Controls.Add($script:btnCapturePlan)
    [void]$pnlPlanTop.Controls.Add($script:btnViewGraphicalPlan)
    $script:txtLivePlan = New-Object System.Windows.Forms.RichTextBox
    $script:txtLivePlan.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:txtLivePlan.ReadOnly = $true
    $script:txtLivePlan.Font = New-Object System.Drawing.Font('Consolas', 9)
    $script:txtLivePlan.WordWrap = $false
    [void]$pnlLivePlan.Controls.Add($script:txtLivePlan)
    [void]$pnlLivePlan.Controls.Add($pnlPlanTop)
    [void]$script:tabPlan.Controls.Add($pnlLivePlan)
    [void]$script:tabResults.TabPages.Add($script:tabPlan)

    # Tab 4 - Cost Analysis
    $tabCharts = New-Object System.Windows.Forms.TabPage
    $tabCharts.Text = 'Cost Analysis'
    $script:panelCharts = New-Object System.Windows.Forms.Panel
    $script:panelCharts.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:panelCharts.AutoScroll = $true
    [void]$tabCharts.Controls.Add($script:panelCharts)
    [void]$script:tabResults.TabPages.Add($tabCharts)

    # Tab 5 - Waits & IO
    $tabWaits = New-Object System.Windows.Forms.TabPage
    $tabWaits.Text = 'Waits & IO'
    $pnlWaitsHost = New-Object System.Windows.Forms.Panel
    $pnlWaitsHost.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitWaits = New-Object System.Windows.Forms.SplitContainer
    $splitWaits.Dock = [System.Windows.Forms.DockStyle]::Fill
    $splitWaits.Orientation = [System.Windows.Forms.Orientation]::Vertical
    $script:dgvWaits = New-Object System.Windows.Forms.DataGridView
    $script:dgvWaits.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:dgvWaits.ReadOnly = $true
    $script:dgvWaits.AllowUserToAddRows = $false
    $script:dgvWaits.AllowUserToDeleteRows = $false
    $script:dgvWaits.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
    $script:dgvWaits.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
    $lblWaitsCaption = New-Object System.Windows.Forms.Label
    $lblWaitsCaption.Text = 'Session wait stats (this run)'
    $lblWaitsCaption.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblWaitsCaption.Height = 20
    $lblWaitsCaption.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)
    [void]$splitWaits.Panel1.Controls.Add($script:dgvWaits)
    [void]$splitWaits.Panel1.Controls.Add($lblWaitsCaption)
    $script:dgvIo = New-Object System.Windows.Forms.DataGridView
    $script:dgvIo.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:dgvIo.ReadOnly = $true
    $script:dgvIo.AllowUserToAddRows = $false
    $script:dgvIo.AllowUserToDeleteRows = $false
    $script:dgvIo.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
    $script:dgvIo.ClipboardCopyMode = [System.Windows.Forms.DataGridViewClipboardCopyMode]::EnableAlwaysIncludeHeaderText
    $lblIoCaption = New-Object System.Windows.Forms.Label
    $lblIoCaption.Text = 'STATISTICS IO by table'
    $lblIoCaption.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblIoCaption.Height = 20
    $lblIoCaption.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)
    [void]$splitWaits.Panel2.Controls.Add($script:dgvIo)
    [void]$splitWaits.Panel2.Controls.Add($lblIoCaption)
    $script:lblRunTotals = New-Object System.Windows.Forms.Label
    $script:lblRunTotals.Text = 'No run yet.'
    $script:lblRunTotals.Dock = [System.Windows.Forms.DockStyle]::Top
    $script:lblRunTotals.Height = 48
    $script:lblRunTotals.Font = New-Object System.Drawing.Font('Consolas', 9)
    $script:lblRunTotals.BackColor = [System.Drawing.Color]::FromArgb(248, 248, 248)
    $script:lblRunTotals.Padding = New-Object System.Windows.Forms.Padding(4)
    [void]$pnlWaitsHost.Controls.Add($splitWaits)
    [void]$pnlWaitsHost.Controls.Add($script:lblRunTotals)
    [void]$tabWaits.Controls.Add($pnlWaitsHost)
    [void]$script:tabResults.TabPages.Add($tabWaits)

    # Tab 6 - Messages
    $tabMessages = New-Object System.Windows.Forms.TabPage
    $tabMessages.Text = 'Messages'
    $script:rtbMessages = New-Object System.Windows.Forms.RichTextBox
    $script:rtbMessages.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:rtbMessages.ReadOnly = $true
    $script:rtbMessages.Font = New-Object System.Drawing.Font('Consolas', 9)
    $script:rtbMessages.WordWrap = $false
    $script:rtbMessages.HideSelection = $false
    [void]$tabMessages.Controls.Add($script:rtbMessages)
    [void]$script:tabResults.TabPages.Add($tabMessages)

    # Tab 7 - History
    $tabHistory = New-Object System.Windows.Forms.TabPage
    $tabHistory.Text = 'History'
    $script:dgvHistory = New-Object System.Windows.Forms.DataGridView
    $script:dgvHistory.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:dgvHistory.ReadOnly = $true
    $script:dgvHistory.AllowUserToAddRows = $false
    $script:dgvHistory.AllowUserToDeleteRows = $false
    $script:dgvHistory.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $script:dgvHistory.MultiSelect = $true
    $script:dgvHistory.AutoSizeColumnsMode = [System.Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells
    [void]$tabHistory.Controls.Add($script:dgvHistory)
    $pnlHistoryToolbar = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlHistoryToolbar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHistoryToolbar.Height = 38
    $script:chkHistoryThisProc = New-Object System.Windows.Forms.CheckBox
    $script:chkHistoryThisProc.Text = 'This procedure only'
    $script:chkHistoryThisProc.Checked = $true
    $script:chkHistoryThisProc.AutoSize = $true
    $script:chkHistoryThisProc.Add_CheckedChanged({ Update-HistoryGrid })
    [void]$pnlHistoryToolbar.Controls.Add($script:chkHistoryThisProc)
    $btnHistoryRefresh = New-Object System.Windows.Forms.Button
    $btnHistoryRefresh.Text = 'Refresh'
    $btnHistoryRefresh.Size = New-Object System.Drawing.Size(80, 26)
    $btnHistoryRefresh.Add_Click({ Update-HistoryGrid })
    [void]$pnlHistoryToolbar.Controls.Add($btnHistoryRefresh)
    $btnHistoryCompare = New-Object System.Windows.Forms.Button
    $btnHistoryCompare.Text = 'Compare Selected (2)'
    $btnHistoryCompare.Size = New-Object System.Drawing.Size(150, 26)
    $btnHistoryCompare.Add_Click({ Invoke-HistoryCompare })
    [void]$pnlHistoryToolbar.Controls.Add($btnHistoryCompare)
    $btnHistoryOpenFolder = New-Object System.Windows.Forms.Button
    $btnHistoryOpenFolder.Text = 'Open Folder'
    $btnHistoryOpenFolder.Size = New-Object System.Drawing.Size(100, 26)
    $btnHistoryOpenFolder.Add_Click({ Invoke-HistoryOpenFolder })
    [void]$pnlHistoryToolbar.Controls.Add($btnHistoryOpenFolder)
    $btnHistoryDelete = New-Object System.Windows.Forms.Button
    $btnHistoryDelete.Text = 'Delete Selected'
    $btnHistoryDelete.Size = New-Object System.Drawing.Size(120, 26)
    $btnHistoryDelete.Add_Click({ Invoke-HistoryDelete })
    [void]$pnlHistoryToolbar.Controls.Add($btnHistoryDelete)
    [void]$tabHistory.Controls.Add($pnlHistoryToolbar)
    [void]$script:tabResults.TabPages.Add($tabHistory)

    # Tab 8 - Export
    $tabExport = New-Object System.Windows.Forms.TabPage
    $tabExport.Text = 'Export'
    $lblExportHelp = New-Object System.Windows.Forms.Label
    $lblExportHelp.Text = 'Export Diagnostic Bundle creates a ZIP with: execution_summary.json | live_samples.csv | merged_results.tsv | cost_summary.txt | io_by_table.csv | wait_stats.csv | messages.txt | run_history.json | actual/live .sqlplan files (when captured). The files contain server and database names, parameter values, statement text and plans. Review them before sharing or pasting into an online tool.'
    $lblExportHelp.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblExportHelp.Height = 80
    $lblExportHelp.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    $lblExportHelp.ForeColor = [System.Drawing.Color]::DimGray
    $lblExportHelp.Padding = New-Object System.Windows.Forms.Padding(4, 2, 4, 2)
    [void]$tabExport.Controls.Add($lblExportHelp)
    $pnlExportButtons = New-Object System.Windows.Forms.FlowLayoutPanel
    $pnlExportButtons.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlExportButtons.Height = 100
    foreach ($spec in @(
        @{ Text = 'Export TSV'; Width = 120; Handler = { Invoke-ExportTsv } },
        @{ Text = 'Export CSV'; Width = 120; Handler = { Invoke-ExportCsv } },
        @{ Text = 'Copy to Clipboard'; Width = 150; Handler = { Invoke-CopyToClipboard } },
        @{ Text = 'Export SQL Plan'; Width = 150; Handler = { Invoke-ExportSqlPlan } },
        @{ Text = 'Open Last SQL Plan'; Width = 170; Handler = { Invoke-OpenLastSqlPlan } },
        @{ Text = 'View Graphical Plan'; Width = 160; Handler = { Invoke-ViewGraphicalPlan } },
        @{ Text = 'Export Charts PNG'; Width = 150; Handler = { Invoke-ExportCharts -Format Png } },
        @{ Text = 'Export Charts JPEG'; Width = 150; Handler = { Invoke-ExportCharts -Format Jpeg } }
    )) {
        $btn = New-Object System.Windows.Forms.Button
        $btn.Text = $spec.Text
        $btn.Size = New-Object System.Drawing.Size($spec.Width, 35)
        $btn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btn.Add_Click($spec.Handler)
        [void]$pnlExportButtons.Controls.Add($btn)
    }
    $btnExportBundle = New-Object System.Windows.Forms.Button
    $btnExportBundle.Text = 'Export Diagnostic Bundle'
    $btnExportBundle.Size = New-Object System.Drawing.Size(200, 35)
    $btnExportBundle.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $btnExportBundle.BackColor = [System.Drawing.Color]::FromArgb(82, 82, 82)
    $btnExportBundle.ForeColor = [System.Drawing.Color]::White
    $btnExportBundle.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $btnExportBundle.Add_Click({ Invoke-ExportDiagnosticBundle })
    [void]$pnlExportButtons.Controls.Add($btnExportBundle)
    [void]$tabExport.Controls.Add($pnlExportButtons)
    [void]$script:tabResults.TabPages.Add($tabExport)

    # ----- splitOuter (top: splitMain, bottom: tabResults) -----
    $script:splitOuter = New-Object System.Windows.Forms.SplitContainer
    $script:splitOuter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $script:splitOuter.Orientation = [System.Windows.Forms.Orientation]::Horizontal
    # Panel1MinSize/Panel2MinSize are set in Form.Shown: setting them here, while the control still
    # has its tiny default size, throws "SplitterDistance must be between Panel1MinSize and ...".
    [void]$script:splitOuter.Panel1.Controls.Add($script:splitMain)
    [void]$script:splitOuter.Panel2.Controls.Add($script:tabResults)

    # ----- Assemble form -----
    [void]$form.Controls.Add($script:splitOuter)
    [void]$form.Controls.Add($statusStrip)
    [void]$form.Controls.Add($pnlHeader)

    $form.Add_Shown({
        try {
            # Distance first (now that the form has its real size), then the minimums.
            # Each in its own try so one failure (e.g. a very small screen) can't skip the rest.
            try { $script:splitOuter.SplitterDistance = [int]($script:splitOuter.Height * 0.55) } catch { Write-DebugError $_ 'Form.Shown/splitOuter.SplitterDistance' }
            try { $script:splitOuter.Panel1MinSize = 250 } catch { Write-DebugError $_ 'Form.Shown/splitOuter.Panel1MinSize' }
            try { $script:splitOuter.Panel2MinSize = 200 } catch { Write-DebugError $_ 'Form.Shown/splitOuter.Panel2MinSize' }
            try { $script:splitMain.SplitterDistance = 430 } catch { Write-DebugError $_ 'Form.Shown/splitMain.SplitterDistance' }
        }
        catch {
            Write-DebugError $_ 'Form.Shown'
        }
    })

    $form.Add_KeyDown({
        param($s, $e)
        try {
            if ($e.KeyCode -eq [System.Windows.Forms.Keys]::F5) {
                if ($script:btnRunProfile.Enabled) {
                    $e.SuppressKeyPress = $true
                    btnRunProfile_Click
                }
            }
            elseif ($e.KeyCode -eq [System.Windows.Forms.Keys]::Escape) {
                if ($script:btnStopProfile.Enabled) {
                    $result = [System.Windows.Forms.MessageBox]::Show('Stop the running profile?', 'Confirm', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
                    if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
                        btnStopProfile_Click
                    }
                }
            }
        }
        catch {
            Write-DebugError $_ 'Form.KeyDown'
            Show-ErrorDialog $_.Exception.Message
        }
    })

    $form.Add_FormClosing({
        param($s, $e)
        try {
            if ($script:State.ProfileInProgress) {
                $result = [System.Windows.Forms.MessageBox]::Show('A profile is still running. Stop it and close?', 'Confirm', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
                if ($result -eq [System.Windows.Forms.DialogResult]::No) {
                    $e.Cancel = $true
                }
                elseif ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
                    Stop-ActiveRunForClose
                }
            }
        }
        catch {
            Write-DebugError $_ 'Form.FormClosing'
            Show-ErrorDialog $_.Exception.Message
        }
    })

    return $form
}

function Invoke-LogFind {
    try {
        $searchText = $script:txtLogFind.Text
        if ([string]::IsNullOrEmpty($searchText)) { return }
        $startIndex = $script:rtbLog.SelectionStart + $script:rtbLog.SelectionLength
        $foundIndex = $script:rtbLog.Find($searchText, $startIndex, [System.Windows.Forms.RichTextBoxFinds]::None)
        if ($foundIndex -lt 0) {
            $foundIndex = $script:rtbLog.Find($searchText, 0, [System.Windows.Forms.RichTextBoxFinds]::None)
        }
        if ($foundIndex -ge 0) {
            $script:rtbLog.Select($foundIndex, $searchText.Length)
            $script:rtbLog.ScrollToCaret()
            $script:rtbLog.Focus()
        }
        else {
            Show-InfoDialog "Text not found: $searchText"
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-LogFind'
        Show-ErrorDialog $_.Exception.Message
    }
}

function Invoke-LogClear {
    try {
        $script:rtbLog.Clear()
    }
    catch {
        Write-DebugError $_ 'Invoke-LogClear'
        Show-ErrorDialog $_.Exception.Message
    }
}

function Invoke-LogSave {
    try {
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = 'Log files (*.log)|*.log|Text files (*.txt)|*.txt|All files (*.*)|*.*'
        $dlg.FileName = "ExecutionLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            [System.IO.File]::WriteAllText($dlg.FileName, $script:rtbLog.Text, (New-Object System.Text.UTF8Encoding($true)))
            Write-Log ("Log saved to {0}" -f $dlg.FileName) 'SUCCESS'
        }
    }
    catch {
        Write-DebugError $_ 'Invoke-LogSave'
        Show-ErrorDialog $_.Exception.Message
    }
}


# ===== Main =====
try {
    $form = Build-Form
    if ($script:DarkMode) { Set-AppTheme -Dark $true }
    Ensure-LiveStatsTable
    $script:dgvLiveExecution.DataSource = $script:State.LiveStatsTable
    Write-Log 'GUI initialized successfully.' 'INFO'
    Write-Log ("Diagnostics folder: {0}" -f $script:DiagFolder) 'DEBUG'
    Write-Log ("History folder: {0}" -f $script:HistoryFolder) 'DEBUG'
    if (-not $script:ChartingAvailable) { Write-Log 'Charting assembly not available: Cost Analysis shows the text summary only.' 'WARN' }
    Update-StatusStrip
    try { Update-HistoryGrid } catch { Write-DebugError $_ 'Main/Update-HistoryGrid' }
    [void]$form.ShowDialog()
}
catch {
    Write-DebugError $_ 'Main'
    Show-ErrorDialog ("Fatal error:`n{0}" -f $_.Exception.Message)
}
finally {
    try { if ($null -ne $script:ProgressTimer) { $script:ProgressTimer.Stop(); $script:ProgressTimer.Dispose() } } catch {}
    try { if ($null -ne $script:LoginTimer) { $script:LoginTimer.Stop(); $script:LoginTimer.Dispose() } } catch {}
    try { Stop-Transcript | Out-Null } catch {}
}

