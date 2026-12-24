<#
.SYNOPSIS
  Smoke test for ..\SP-ExecutionProfiler.ps1. Run from the repository folder in Windows PowerShell 5.1:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\SP-ExecutionProfiler.SmokeTest.ps1

  - Loads the script WITHOUT opening the app (everything except the Main block).
  - Checks every type / enum / static member name against the real .NET assemblies.
  - Builds the form, shows it for a moment, and exercises the UI code with fake data.
  - Runs the background engine scripts against a server name that does not exist (no real SQL).
  - Never touches your real history / saved parameter sets (uses a temp folder).
  - Loading the script creates its usual folders under %APPDATA% and %TEMP%.
  - Types into a Save dialog with SendKeys, so do not touch the keyboard or mouse while it runs.
  Results are written next to this file: SP-ExecutionProfiler.SmokeTest.Results.txt
#>

$here       = Split-Path -Parent $MyInvocation.MyCommand.Path
$targetPath = Join-Path (Split-Path -Parent $here) 'SP-ExecutionProfiler.ps1'
$resultPath = Join-Path $here 'SP-ExecutionProfiler.SmokeTest.Results.txt'
$script:SmokeResults = New-Object System.Collections.Generic.List[string]
$script:SmokeFailCount = 0
$script:SmokeDebugErrors = New-Object System.Collections.Generic.List[string]

function Add-SmokeLine { param([string]$Text) $script:SmokeResults.Add($Text); Write-Host $Text }

Add-SmokeLine ("Smoke test started {0} | PowerShell {1} | CLR {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $PSVersionTable.PSVersion, $PSVersionTable.CLRVersion)
if ($PSVersionTable.PSVersion.Major -ne 5) { Add-SmokeLine 'WARNING: not Windows PowerShell 5.1. Run with powershell.exe (not pwsh).' }
if (-not (Test-Path -LiteralPath $targetPath)) { Add-SmokeLine "FATAL: $targetPath not found"; $script:SmokeResults | Set-Content -Path $resultPath -Encoding UTF8; exit 1 }

# ---------- 1. Parse with the real 5.1 parser ----------
$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($targetPath, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    foreach ($pe in $parseErrors) { Add-SmokeLine ("FAIL parse L{0}: {1}" -f $pe.Extent.StartLineNumber, $pe.Message) }
    $script:SmokeResults | Set-Content -Path $resultPath -Encoding UTF8
    exit 1
}
Add-SmokeLine 'PASS 01 parse (Windows PowerShell parser): 0 errors'

# ---------- 2. Load everything except Main ----------
$fullText = [System.IO.File]::ReadAllText($targetPath)
$marker = '# ===== Main ====='
$idx = $fullText.IndexOf($marker)
if ($idx -lt 0) { Add-SmokeLine 'FATAL: Main marker not found'; $script:SmokeResults | Set-Content -Path $resultPath -Encoding UTF8; exit 1 }
$body = $fullText.Substring(0, $idx)
try {
    . ([scriptblock]::Create($body))
    Add-SmokeLine 'PASS 02 load script body (modules, assemblies, functions, state)'
}
catch {
    Add-SmokeLine ("FAIL 02 load script body: {0} (line {1})" -f $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber)
    $script:SmokeResults | Set-Content -Path $resultPath -Encoding UTF8
    exit 1
}
# From here on the script header is in effect: StrictMode 2 and ErrorActionPreference Stop.

# ---------- Test overrides (no dialogs, no real files, no Azure) ----------
$smokeTemp = Join-Path $env:TEMP ("SPProfilerSmoke_{0}" -f (Get-Date -Format 'yyyyMMddHHmmss'))
$null = New-Item -ItemType Directory -Path $smokeTemp -Force
$script:HistoryFolder = Join-Path $smokeTemp 'history'
$null = New-Item -ItemType Directory -Path $script:HistoryFolder -Force
$script:ParamSetsFile = Join-Path $smokeTemp 'paramsets.json'
$script:DiagFolder    = $smokeTemp

function Show-ErrorDialog { param([string]$Message) $script:SmokeDebugErrors.Add("ErrorDialog: $Message") }
function Show-InfoDialog  { param([string]$Message) }
function Write-DebugError {
    param([Parameter(Mandatory = $true)][System.Management.Automation.ErrorRecord]$ErrorRecord, [string]$Context = 'Unhandled')
    $line = ''
    try { $line = ('line {0}: {1}' -f $ErrorRecord.InvocationInfo.ScriptLineNumber, $ErrorRecord.InvocationInfo.Line.Trim()) } catch {}
    $script:SmokeDebugErrors.Add(("{0}: {1} | {2}" -f $Context, $ErrorRecord.Exception.Message, $line))
}
function Get-SqlAccessToken { return 'smoke-test-token' }

$script:SmokeStepNo = 2
function Invoke-SmokeStep {
    param([string]$Name, [scriptblock]$Body)
    $script:SmokeStepNo++
    $before = $script:SmokeDebugErrors.Count
    $label = '{0:00} {1}' -f $script:SmokeStepNo, $Name
    try {
        & $Body
        $new = $script:SmokeDebugErrors.Count - $before
        if ($new -gt 0) {
            $script:SmokeFailCount++
            Add-SmokeLine "FAIL $label (errors swallowed inside the code):"
            for ($i = $before; $i -lt $script:SmokeDebugErrors.Count; $i++) { Add-SmokeLine ('     ' + $script:SmokeDebugErrors[$i]) }
        }
        else { Add-SmokeLine "PASS $label" }
    }
    catch {
        $script:SmokeFailCount++
        $ln = ''
        try { $ln = ('line {0}: {1}' -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.Line.Trim()) } catch {}
        Add-SmokeLine ("FAIL $label : {0} | {1}" -f $_.Exception.Message, $ln)
        for ($i = $before; $i -lt $script:SmokeDebugErrors.Count; $i++) { Add-SmokeLine ('     ' + $script:SmokeDebugErrors[$i]) }
    }
}
function Assert-Smoke { param([bool]$Condition, [string]$Message) if (-not $Condition) { throw "Assertion failed: $Message" } }
function Wait-Smoke { param([int]$Milliseconds) $sw = [Diagnostics.Stopwatch]::StartNew(); while ($sw.ElapsedMilliseconds -lt $Milliseconds) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 } }

# ---------- 3. Type / enum / static member names against real assemblies ----------
Invoke-SmokeStep 'type and static member names resolve (whole script)' {
    $problems = New-Object System.Collections.Generic.List[string]
    $typeAsts = $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.TypeExpressionAst] -or $args[0] -is [System.Management.Automation.Language.TypeConstraintAst] }, $true)
    foreach ($t in $typeAsts) {
        $name = $t.TypeName.FullName
        if ($name -eq 'ordered') { continue }   # PowerShell [ordered] hashtable syntax, not a .NET type
        if ($null -eq ($name -as [type])) { $problems.Add(('L{0}: type [{1}] not found' -f $t.Extent.StartLineNumber, $name)) }
    }
    $members = $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.MemberExpressionAst] -and $args[0] -isnot [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $args[0].Static -and $args[0].Expression -is [System.Management.Automation.Language.TypeExpressionAst] }, $true)
    foreach ($m in $members) {
        $type = $m.Expression.TypeName.FullName -as [type]
        if ($null -eq $type) { continue }
        if ($m.Member -isnot [System.Management.Automation.Language.StringConstantExpressionAst]) { continue }
        $mn = $m.Member.Value
        $found = $type.GetMember($mn, [System.Reflection.BindingFlags]'Public,Static,FlattenHierarchy,IgnoreCase')
        if ($found.Count -eq 0) { $problems.Add(('L{0}: [{1}]::{2} not found' -f $m.Extent.StartLineNumber, $type.FullName, $mn)) }
    }
    $invokes = $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $args[0].Static -and $args[0].Expression -is [System.Management.Automation.Language.TypeExpressionAst] }, $true)
    foreach ($m in $invokes) {
        $type = $m.Expression.TypeName.FullName -as [type]
        if ($null -eq $type -or $m.Member -isnot [System.Management.Automation.Language.StringConstantExpressionAst]) { continue }
        $found = $type.GetMember($m.Member.Value, [System.Reflection.BindingFlags]'Public,Static,FlattenHierarchy,IgnoreCase')
        if ($found.Count -eq 0 -and $m.Member.Value -ne 'new') { $problems.Add(('L{0}: [{1}]::{2}() not found' -f $m.Extent.StartLineNumber, $type.FullName, $m.Member.Value)) }
    }
    $newObjs = $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -eq 'New-Object' }, $true)
    foreach ($c in $newObjs) {
        $el = $c.CommandElements
        $typeName = $null
        for ($i = 1; $i -lt $el.Count; $i++) {
            if ($el[$i] -is [System.Management.Automation.Language.CommandParameterAst]) { if ($el[$i].ParameterName -eq 'TypeName' -and $i + 1 -lt $el.Count) { $typeName = $el[$i + 1].Extent.Text }; break }
            $typeName = $el[$i].Extent.Text; break
        }
        if ($null -eq $typeName) { continue }
        $typeName = $typeName.Trim("'", '"')
        if ($typeName -match '^\$') { continue }
        if ($typeName -match '^(.+?)\(') { $typeName = $Matches[1] }
        if ($null -eq ($typeName -as [type])) { $problems.Add(('L{0}: New-Object type {1} not found' -f $c.Extent.StartLineNumber, $typeName)) }
    }
    if ($problems.Count -gt 0) { throw ("{0} name problem(s):`n     {1}" -f $problems.Count, ($problems -join "`n     ")) }
}

# ---------- Fake selection state ----------
$fakeServer = [pscustomobject]@{ ServerName = 'smoke-srv'; FullyQualifiedDomainName = 'smoke-srv.invalid'; ResourceGroupName = 'rg' }
$fakeDb     = [pscustomobject]@{ DatabaseName = 'smokedb' }
$fakeSub    = [pscustomobject]@{ Name = 'Smoke Subscription'; Id = '00000000-0000-0000-0000-000000000000' }

$form = $null
Invoke-SmokeStep 'Build-Form, show window, splitter setup (Form.Shown)' {
    $script:smokeForm = Build-Form
    Assert-Smoke ($null -ne $script:smokeForm) 'Build-Form returned null'
    Ensure-LiveStatsTable
    $script:dgvLiveExecution.DataSource = $script:State.LiveStatsTable
    $script:smokeForm.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $script:smokeForm.Location = New-Object System.Drawing.Point(40, 40)
    $script:smokeForm.Show()
    Wait-Smoke 800
    Assert-Smoke ($script:splitOuter.SplitterDistance -gt 200) ("splitOuter distance {0}" -f $script:splitOuter.SplitterDistance)
    Assert-Smoke ($script:splitOuter.Panel2MinSize -eq 200) 'Panel2MinSize not applied'
    foreach ($n in @('rtbLog','lblLoginStatus','cbSubscription','cbServer','cbDatabase','cbProcedure','txtProcFilter','dgvParameters','cbParamSets','chkRollback','chkActualPlan','btnRunProfile','btnStopProfile','progressBar','lblStatus','dgvResults','tabResults','tabPlan','panelCharts','dgvLiveExecution','lblStmtCaption','txtLivePlan','lblRunTotals','dgvWaits','dgvIo','rtbMessages','dgvHistory','chkHistoryThisProc','ssUser','ssRun','splitOuter','splitMain')) {
        Assert-Smoke ($null -ne (Get-Variable -Name $n -Scope Script -ValueOnly)) "control `$script:$n not assigned"
    }
}

Invoke-SmokeStep 'durations' {
    foreach ($case in @(@(-5, '00:00'), @(59999, '00:59'), @(3600000, '01:00:00'), @(5400000, '01:30:00'), @(5999000, '01:39:59'), @(93600000, '26:00:00'))) {
        $text = Format-Duration $case[0]
        Assert-Smoke ($text -eq $case[1]) "$($case[0]) ms is shown as $text, not $($case[1])"
    }
}

Invoke-SmokeStep 'status strip and selection lock' {
    $script:State.Subscription = $fakeSub; $script:State.Server = $fakeServer; $script:State.Database = $fakeDb
    Update-StatusStrip
    Assert-Smoke ($script:ssServer.Text -eq 'Server: smoke-srv') ("ssServer=" + $script:ssServer.Text)
    Set-SelectionLocked $true;  Assert-Smoke (-not $script:cbProcedure.Enabled) 'lock failed'
    Set-SelectionLocked $false; Assert-Smoke ($script:cbProcedure.Enabled) 'unlock failed'
}

Invoke-SmokeStep 'login state: green button and connected text' {
    Assert-Smoke ($script:lblLoginStatus.Text -eq 'Not connected') ('initial: ' + $script:lblLoginStatus.Text)
    Set-LoginState -Connected $true -Account 'smoke@contoso.com'
    Assert-Smoke ($script:lblLoginStatus.Text -eq 'Connected to Azure as smoke@contoso.com') ('connected: ' + $script:lblLoginStatus.Text)
    Assert-Smoke ($script:btnLogin.BackColor.ToArgb() -eq [System.Drawing.Color]::FromArgb(22, 128, 61).ToArgb()) 'button not green'
    Set-LoginState -Connected $false -Account '' -Failed
    Assert-Smoke ($script:lblLoginStatus.Text -eq 'Sign-in failed. See the log.') ('failed: ' + $script:lblLoginStatus.Text)
    Set-LoginState -Connected $false -Account ''
    Assert-Smoke ($script:lblLoginStatus.Text -eq 'Not connected') 'reset'
}

Invoke-SmokeStep 'procedure list, filter, run button' {
    $script:State.Procedures = @('dbo.usp_Load', 'sales.usp_Report', 'dbo.usp_Other')
    $map = New-Object System.Collections.Hashtable ([StringComparer]::Ordinal)
    $map['dbo.usp_Load']     = @{ ObjectId = 101; Quoted = '[dbo].[usp_Load]' }
    $map['sales.usp_Report'] = @{ ObjectId = 102; Quoted = '[sales].[usp_Report]' }
    $map['dbo.usp_Other']    = @{ ObjectId = 103; Quoted = '[dbo].[usp_Other]' }
    $script:State.ProcMap = $map
    [void](Update-ProcedureList -PreferName 'dbo.usp_Load' -SelectFirstIfNoMatch)
    Assert-Smoke ($script:State.SelectedProcedure -eq 'dbo.usp_Load') 'select preferred failed'
    $script:txtProcFilter.Text = 'report'
    Assert-Smoke ($script:cbProcedure.Items.Count -eq 1) ("filter count " + $script:cbProcedure.Items.Count)
    Assert-Smoke ($null -eq $script:State.SelectedProcedure) 'filtered-out proc should be deselected'
    $script:txtProcFilter.Text = ''
    [void](Update-ProcedureList -PreferName 'dbo.usp_Load')
    Enable-RunButtonIfReady
    Assert-Smoke ($script:btnRunProfile.Enabled) 'run button should be enabled'
}

Invoke-SmokeStep 'parameter grid: specs, display, values, param sets' {
    $g = $script:dgvParameters
    $g.Rows.Clear()
    $defs = @(
        @('@Id', 'int', 'int', 4, 10, 0, $false, $false, '00123'),
        @('@Code', 'varchar(10)', 'varchar', 10, 0, 0, $false, $false, '00123'),
        @('@Name', 'nvarchar(50)', 'nvarchar', 100, 0, 0, $false, $false, "'NULL'"),
        @('@Bin', 'varbinary(MAX)', 'varbinary', -1, 0, 0, $false, $false, '0x0A0B'),
        @('@Out', 'decimal(10,2) OUTPUT', 'decimal', 9, 10, 2, $true, $false, ''),
        @('@Nul', 'datetime2', 'datetime2', 8, 27, 7, $false, $false, 'NULL'),
        @('@Tvp', 'IdList (table-valued)', 'table type', -1, 0, 0, $false, $true, '(not supported)')
    )
    foreach ($d in $defs) {
        $ri = $g.Rows.Add($d[0], $d[1], $d[8])
        $g.Rows[$ri].Tag = @{ TypeName = $d[2]; SystemTypeName = $d[2]; MaxLength = $d[3]; Precision = $d[4]; Scale = $d[5]; IsOutput = $d[6]; IsTvp = $d[7] }
        if ($d[7]) { $g.Rows[$ri].Cells['ParamValue'].ReadOnly = $true }
    }
    $specs = Get-ParameterSpecsFromGrid
    Assert-Smoke ($specs.Count -eq 6) ("spec count " + $specs.Count)
    $disp = Format-ParamSpecsForDisplay $specs
    $expected = "@Id = N'00123', @Code = N'00123', @Name = N'NULL', @Bin = 0x0A0B, @Out = NULL OUTPUT, @Nul = NULL"
    Assert-Smoke ($disp -eq $expected) ("display was: " + $disp)
    Assert-Smoke ($specs[3]['Bytes'].Length -eq 2) 'binary bytes'
    $vals = Get-ParamValuesFromGrid
    Assert-Smoke (-not $vals.ContainsKey('@Tvp')) 'TVP should be skipped'
    $script:State.SelectedProcedure = 'dbo.usp_Load'
    Save-LastRunParamSet
    Update-ParamSetList
    Assert-Smoke ($script:cbParamSets.Items.Count -eq 1) 'last-run set not listed'
    $g.Rows[0].Cells['ParamValue'].Value = '999'
    Assert-Smoke (Invoke-ApplyParamSet -Name $script:LastRunSetName) 'apply failed'
    Assert-Smoke ([string]$g.Rows[0].Cells['ParamValue'].Value -eq '00123') 'apply did not restore value'
    $threw = $false
    $g.Rows[3].Cells['ParamValue'].Value = '0xABC'
    try { [void](Get-ParameterSpecsFromGrid) } catch { $threw = $true }
    Assert-Smoke $threw 'bad hex should throw'
    $g.Rows[3].Cells['ParamValue'].Value = '0x0A0B'
}

Invoke-SmokeStep 'live execution rows and script-position progress' {
    Reset-LiveViews
    $now = [datetime]::UtcNow
    $s1 = @{ SessionId = 77; Found = $true; Status = 'running'; WaitType = ''; BlockingSpid = 0; CpuMs = 1200; ElapsedMs = 3400; Reads = 5; Writes = 1; LogicalReads = 9000; RowCount = 10; MemoryMB = 12; Dop = 4; PercentComplete = 0; CurrentStatement = 'UPDATE g SET x = 1'; InTargetProc = $true; ModuleName = ''; CurrentLine = 246; TotalLines = 610; ScriptPct = 40.3; AsOf = $now }
    Add-LiveExecutionRow -Sample $s1
    Update-PositionProgress -Sample $s1
    Assert-Smoke ($script:progressBar.Value -eq 40) ("progress " + $script:progressBar.Value)
    $s2 = @{ SessionId = 77; Found = $true; Status = 'suspended'; WaitType = 'PAGEIOLATCH_SH'; BlockingSpid = 55; CpuMs = 1300; ElapsedMs = 5400; Reads = 50; Writes = 1; LogicalReads = 9500; RowCount = 10; MemoryMB = 0; Dop = 1; PercentComplete = 0; CurrentStatement = 'EXEC dbo.child'; InTargetProc = $false; ModuleName = 'dbo.child'; CurrentLine = 12; TotalLines = 80; ScriptPct = 0.0; AsOf = $now.AddSeconds(2) }
    Add-LiveExecutionRow -Sample $s2
    Update-PositionProgress -Sample $s2
    Assert-Smoke ($script:progressBar.Value -eq 40) 'nested module should hold progress'
    $lineCell = [string]$script:State.LiveStatsTable.Rows[1]['Line']
    Assert-Smoke ($lineCell -eq '246/610 held: in nested module dbo.child') ("held line text was: " + $lineCell)
    Assert-Smoke ($script:State.LiveStatsTable.Rows.Count -eq 2) 'live rows'
    Assert-Smoke ($script:State.LiveSamplesRaw.Count -eq 2) 'raw samples'
    Wait-Smoke 200
}

Invoke-SmokeStep 'messages: STATISTICS IO / TIME parsing and messages file' {
    $script:State.IoTotals = @{}
    $script:State.CompileTotals = @{ CpuMs = 0; ElapsedMs = 0; Count = 0; LastHeader = '' }
    $script:State.RunInfo = @{ RunId = '20260101_000000_000'; Subscription = 'Smoke Subscription'; Server = 'smoke-srv.invalid'; ServerName = 'smoke-srv'; Database = 'smokedb'; Procedure = 'dbo.usp_Load'; ProcQuoted = '[dbo].[usp_Load]'; ProcObjectId = 101; Parameters = "@Id = N'1'"; ParamValues = @{ '@Id' = '1' }; RollbackMode = $false; ActualPlan = $true; AppName = 'SPProfiler_Run_smoke'; StartTime = (Get-Date).AddSeconds(-5); MessagesFile = (Join-Path $smokeTemp 'messages_smoke.txt') }
    $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'a'
    $sh['MessageQueue'].Enqueue("Table 'Orders'. Scan count 1, logical reads 123, physical reads 2, page server reads 0, read-ahead reads 7, page server read-ahead reads 0, lob logical reads 0, lob physical reads 0, lob page server reads 0, lob read-ahead reads 0, lob page server read-ahead reads 0.")
    $sh['MessageQueue'].Enqueue("SQL Server parse and compile time: `n   CPU time = 15 ms, elapsed time = 20 ms.")
    $sh['MessageQueue'].Enqueue('Hello from PRINT')
    $n = Receive-RunMessages -SyncHash $sh
    Assert-Smoke ($n -eq 3) ("drained " + $n)
    Assert-Smoke ([long]$script:State.IoTotals['Orders']['logical reads'] -eq 123) 'io parse'
    Assert-Smoke ([long]$script:State.CompileTotals['CpuMs'] -eq 15) 'compile parse'
    Assert-Smoke (Test-Path -LiteralPath $script:State.RunInfo['MessagesFile']) 'messages file not written'
    Assert-Smoke ($script:rtbMessages.Text -like '*Hello from PRINT*') 'messages tab'
}

# Sample profile table shaped exactly like the engine builds it
function New-SmokeProfileTable {
    $dt = New-Object System.Data.DataTable
    [void]$dt.Columns.Add('Exec#', [int]); [void]$dt.Columns.Add('Flags', [string])
    foreach ($c in @('Rows','Executes')) { [void]$dt.Columns.Add($c, [long]) }
    [void]$dt.Columns.Add('StmtText', [string])
    foreach ($c in @('StmtId','NodeId','Parent')) { [void]$dt.Columns.Add($c, [long]) }
    foreach ($c in @('PhysicalOp','LogicalOp','Argument','DefinedValues')) { [void]$dt.Columns.Add($c, [string]) }
    foreach ($c in @('EstimateRows','EstimateIO','EstimateCPU','AvgRowSize','TotalSubtreeCost')) { [void]$dt.Columns.Add($c, [double]) }
    foreach ($c in @('OutputList','Warnings','Type','Parallel')) { [void]$dt.Columns.Add($c, [string]) }
    [void]$dt.Columns.Add('EstimateExecutions', [double])
    $rows = @(
        @(1, '', 5, 1, 'SELECT TOP (5) name FROM t', 1, 1, 0, $null, $null, 5.0, 0.0, 0.0, 0.0, 0.0271, $null, 'SELECT', 1.0),
        @(1, 'Misestimate x455', 5000, 1, '  |--Clustered Index Scan(OBJECT:(t))', 1, 2, 1, 'Clustered Index Scan', 'Clustered Index Scan', 10.0, 0.01, 0.001, 20.0, 0.02, $null, 'PLAN_ROW', 1.0),
        @(2, 'Warning, Sort', 3, 1, 'UPDATE g SET x = 1', 2, 1, 0, $null, $null, 3.0, 0.0, 0.0, 0.0, 1.25, 'NoJoinPredicate', 'UPDATE', 1.0),
        @(2, 'Sort', 3, 1, '  |--Sort', 2, 2, 1, 'Sort', 'Sort', 3.0, 0.011, 0.0001, 9.0, 1.2, $null, 'PLAN_ROW', 1.0)
    )
    foreach ($r in $rows) {
        $nr = $dt.NewRow()
        $nr['Exec#'] = $r[0]; $nr['Flags'] = $r[1]; $nr['Rows'] = $r[2]; $nr['Executes'] = $r[3]; $nr['StmtText'] = $r[4]
        $nr['StmtId'] = $r[5]; $nr['NodeId'] = $r[6]; $nr['Parent'] = $r[7]
        if ($r[8]) { $nr['PhysicalOp'] = $r[8]; $nr['LogicalOp'] = $r[9] }
        $nr['EstimateRows'] = $r[10]; $nr['EstimateIO'] = $r[11]; $nr['EstimateCPU'] = $r[12]; $nr['AvgRowSize'] = $r[13]; $nr['TotalSubtreeCost'] = $r[14]
        if ($r[15]) { $nr['Warnings'] = $r[15] }
        $nr['Type'] = $r[16]; $nr['EstimateExecutions'] = $r[17]
        $dt.Rows.Add($nr)
    }
    return ,$dt
}
$nsSp = 'http://schemas.microsoft.com/sqlserver/2004/07/showplan'
$planA = "<ShowPlanXML xmlns=`"$nsSp`" Version=`"1.564`" Build=`"16.0`"><BatchSequence><Batch><Statements><StmtSimple StatementText=`"SELECT 1`" StatementId=`"1`" StatementType=`"SELECT`" /></Statements></Batch></BatchSequence></ShowPlanXML>"
$planB = "<ShowPlanXML xmlns=`"$nsSp`" Version=`"1.564`" Build=`"16.0`"><BatchSequence><Batch><Statements><StmtSimple StatementText=`"UPDATE g`" StatementId=`"2`" StatementType=`"UPDATE`" /></Statements></Batch></BatchSequence></ShowPlanXML>"

Invoke-SmokeStep 'merged results grid, flag colors, charts, chart image export' {
    $script:State.ProfileResults = New-SmokeProfileTable
    Invoke-DisplayProfileResults
    $script:tabResults.SelectedIndex = 0
    Wait-Smoke 400
    Assert-Smoke ($script:dgvResults.Rows.Count -eq 4) ("grid rows " + $script:dgvResults.Rows.Count)
    Assert-Smoke ($script:dgvResults.Columns['Rows'].DefaultCellStyle.Format -eq 'N0') 'numeric format'
    $summary = @(Get-StatementSummary $script:State.ProfileResults)
    Assert-Smoke ($summary.Count -eq 2) ("summary " + $summary.Count)
    Invoke-CreateAndDisplayCharts
    $script:tabResults.SelectedIndex = 3
    Wait-Smoke 400
    if ($script:ChartingAvailable) {
        Assert-Smoke ($script:State.ChartControls.Count -eq 2) ("charts " + $script:State.ChartControls.Count)
        $script:State.ChartControls[0].SaveImage((Join-Path $smokeTemp 'c1.png'), [System.Windows.Forms.DataVisualization.Charting.ChartImageFormat]::Png)
        $script:State.ChartControls[1].SaveImage((Join-Path $smokeTemp 'c2.jpg'), [System.Windows.Forms.DataVisualization.Charting.ChartImageFormat]::Jpeg)
        Assert-Smoke (Test-Path (Join-Path $smokeTemp 'c2.jpg')) 'chart jpeg not written'
    }
    else { Add-SmokeLine '     (charting assembly not available: chart checks skipped)' }
}

Invoke-SmokeStep 'waits and IO tab' {
    $script:State.WaitStats = @(@{ WaitType = 'PAGEIOLATCH_SH'; WaitingTasks = 10; WaitTimeMs = 900; SignalWaitMs = 5 }, @{ WaitType = 'SOS_SCHEDULER_YIELD'; WaitingTasks = 3; WaitTimeMs = 100; SignalWaitMs = 100 })
    $script:State.RunTotals = @{ CpuMs = 1200; ElapsedMs = 3400; LogicalReads = 9000; PhysicalReads = 5; Writes = 1; Source = 'server' }
    $script:State.OutputValues = @{ '@RETURN_VALUE' = '0'; '@Out' = '12.50' }
    $script:State.ProcResultSets = @(@{ Index = 1; Columns = 'a, b'; Rows = 10 })
    Invoke-DisplayWaitsAndIo
    $script:tabResults.SelectedIndex = 4
    Wait-Smoke 300
    Assert-Smoke ($script:dgvWaits.Rows.Count -eq 2) 'wait rows'
    Assert-Smoke ($script:dgvIo.Rows.Count -eq 1) 'io rows'
    Assert-Smoke ($script:lblRunTotals.Text -like '*Logical reads 9,000*') ("totals: " + $script:lblRunTotals.Text)
}

Invoke-SmokeStep 'plan tab: merge, pretty print, lazy render' {
    $merged = Merge-ShowPlanXml -Plans @($planA, $planB)
    Assert-Smoke (([xml]$merged).ShowPlanXML.BatchSequence.Batch.Statements.ChildNodes.Count -eq 2) 'merge'
    $script:tabResults.SelectedIndex = 0
    Set-PlanView -Xml $merged -Kind 'Actual plan (final): 2 statement execution(s)'
    Assert-Smoke ($script:State.LivePlanDirty) 'should be dirty while tab hidden'
    $script:tabResults.SelectedTab = $script:tabPlan
    Wait-Smoke 300
    Assert-Smoke ($script:txtLivePlan.Text.Length -gt 0) 'plan text not rendered on tab select'
    Assert-Smoke (-not $script:State.LivePlanDirty) 'dirty flag not cleared'
}

Invoke-SmokeStep 'history: record, save, reload, grid' {
    $script:State.ProfileStartTime = (Get-Date).AddSeconds(-5)
    $script:State.ProfileEndTime = Get-Date
    $script:State.ProgressToken = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'a'
    $script:State.ProgressToken['ProfileSetCount'] = 2
    $rec = New-RunHistoryRecord -Status 'Completed'
    $p1 = Save-RunHistory -Record $rec
    $script:State.RunInfo['RunId'] = '20260101_000001_000'
    $rec2 = New-RunHistoryRecord -Status 'Failed'
    $p2 = Save-RunHistory -Record $rec2
    Assert-Smoke ((Test-Path -LiteralPath $p1) -and (Test-Path -LiteralPath $p2)) 'history files'
    $all = @(Get-RunHistory)
    Assert-Smoke ($all.Count -eq 2) ("history count " + $all.Count)
    $script:chkHistoryThisProc.Checked = $true
    Update-HistoryGrid
    $script:tabResults.SelectedIndex = 6
    Wait-Smoke 300
    Assert-Smoke ($script:dgvHistory.Rows.Count -eq 2) ("history grid rows " + $script:dgvHistory.Rows.Count + " (filter by current server/db/proc)")
}

Invoke-SmokeStep 'history compare window (auto-closed)' {
    $script:dgvHistory.ClearSelection()
    $script:dgvHistory.Rows[0].Selected = $true
    $script:dgvHistory.Rows[1].Selected = $true
    $closer = New-Object System.Windows.Forms.Timer
    $closer.Interval = 1200
    $closer.Add_Tick({
        foreach ($f in @([System.Windows.Forms.Application]::OpenForms)) { if ($f.Text -eq 'Run Comparison') { $f.Close() } }
    })
    $closer.Start()
    Invoke-HistoryCompare
    $closer.Stop(); $closer.Dispose()
}

Invoke-SmokeStep 'fast export helper compiled and matches PowerShell output' {
    Assert-Smoke $script:FastTextAvailable 'SPProfilerFastText did not compile (exports fall back to the slow path)'
    $t = New-SmokeProfileTable
    foreach ($d in @('Tab', 'Comma')) {
        $script:FastTextAvailable = $false; $slow = ConvertTo-DelimitedText -Table $t -Delimiter $d
        $script:FastTextAvailable = $true;  $fast = ConvertTo-DelimitedText -Table $t -Delimiter $d
        Assert-Smoke ($slow -eq $fast) "fast/slow $d table output differ"
        $rows = @(@{ A = 1; B = 'x,y' }, @{ A = $null; C = "p`nq" }, @{ B = ' s ' })
        $script:FastTextAvailable = $false; $slow = ConvertTo-DelimitedTextFromRows -Rows $rows -Columns @('A','B','C') -Delimiter $d
        $script:FastTextAvailable = $true;  $fast = ConvertTo-DelimitedTextFromRows -Rows $rows -Columns @('A','B','C') -Delimiter $d
        Assert-Smoke ($slow -eq $fast) "fast/slow $d rows output differ"
    }
}

Invoke-SmokeStep 'busy indicator window (show / update / close)' {
    Show-BusyIndicator -Title 'Smoke busy' -TotalSteps 3
    Assert-Smoke ($null -ne $script:BusyForm) 'busy form not created'
    Assert-Smoke (-not $script:smokeForm.Enabled) 'main form should be disabled while busy'
    Update-BusyIndicator -Step 2 -Text 'working'
    Assert-Smoke ($script:BusyBar.Value -eq 2) 'busy bar value'
    Assert-Smoke ($script:BusyLabel.Text -eq 'Step 2 of 3: working') ('busy label: ' + $script:BusyLabel.Text)
    Close-BusyIndicator
    Assert-Smoke ($null -eq $script:BusyForm) 'busy form not cleared'
    Assert-Smoke ($script:smokeForm.Enabled) 'main form not re-enabled'
}

Invoke-SmokeStep 'delimited export text (TSV / CSV)' {
    $tsv = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Tab
    $csv = ConvertTo-DelimitedText -Table $script:State.ProfileResults -Delimiter Comma
    Assert-Smoke (($tsv -split "`r`n").Count -ge 5) 'tsv lines'
    Assert-Smoke ($csv -like 'Exec#,Flags,Rows*') 'csv header'
}

Invoke-SmokeStep 'diagnostic bundle: Save dialog auto-filled with a temp path, files generated, ZIP contents' {
    $script:State.LastActualPlanXml = Merge-ShowPlanXml -Plans @($planA, $planB)
    $script:State.LastLivePlanXml = $planA
    $script:smokeZip = Join-Path $smokeTemp 'bundle_smoke.zip'
    $script:smokeKeys = ($script:smokeZip -replace '([+^%~(){}\[\]])', '{$1}') + '{ENTER}'
    $typer = New-Object System.Windows.Forms.Timer
    $typer.Interval = 1500
    $typer.Add_Tick({ $this.Stop(); try { [System.Windows.Forms.SendKeys]::SendWait($script:smokeKeys) } catch {} })
    $typer.Start()
    Invoke-ExportDiagnosticBundle
    $typer.Stop(); $typer.Dispose()
    Assert-Smoke (Test-Path -LiteralPath $script:smokeZip) 'ZIP not created (if the Save dialog stayed open, the auto-typing missed it)'
    $zip = [System.IO.Compression.ZipFile]::OpenRead($script:smokeZip)
    try {
        $names = @($zip.Entries | ForEach-Object { $_.FullName })
        foreach ($n in @('execution_summary.json', 'live_samples.csv', 'merged_results.tsv', 'cost_summary.txt', 'io_by_table.csv', 'wait_stats.csv', 'messages.txt', 'run_history.json')) {
            Assert-Smoke ($names -contains $n) ("ZIP missing " + $n)
        }
        $entry = $zip.GetEntry('live_samples.csv')
        $sr = New-Object System.IO.StreamReader($entry.Open())
        try { $header = $sr.ReadLine() } finally { $sr.Dispose() }
        Assert-Smoke ($header -like '*ObjectId,StmtOffset,TextBytes,CurrentStmt*') ('live_samples header: ' + $header)
    }
    finally { $zip.Dispose() }
    Assert-Smoke ($null -eq $script:BusyForm -and $script:smokeForm.Enabled) 'busy window not closed after bundle'
}

Invoke-SmokeStep 'progress tick + completion path (Completed, with actual plans)' {
    Reset-LiveViews   # a real run resets the position high-water mark at start
    Set-SelectionLocked $true
    $script:State.ProfileInProgress = $true
    $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'a'
    $sh['SPID'] = 77
    $sh['MonitorProgress'] = @{ SessionId = 77; Found = $true; Status = 'running'; WaitType = ''; BlockingSpid = 0; CpuMs = 10; ElapsedMs = 20; Reads = 0; Writes = 0; LogicalReads = 5; RowCount = 0; MemoryMB = 0; Dop = 1; PercentComplete = 0; CurrentStatement = 'SELECT 1'; InTargetProc = $true; ModuleName = ''; CurrentLine = 10; TotalLines = 100; ScriptPct = 12.0; AsOf = [datetime]::UtcNow }
    $sh['MonitorPlanXml'] = $planA; $sh['MonitorPlanKind'] = 'Live actual plan (in-flight, current statement)'; $sh['MonitorPlanAsOf'] = [datetime]::UtcNow
    $script:State.ProgressToken = $sh
    $rs = [RunspaceFactory]::CreateRunspace(); $rs.Open()
    $ps = [PowerShell]::Create(); $ps.Runspace = $rs; [void]$ps.AddScript({ Start-Sleep -Milliseconds 300 })
    $ar = $ps.BeginInvoke()
    $mrs = [RunspaceFactory]::CreateRunspace(); $mrs.Open()
    $mps = [PowerShell]::Create(); $mps.Runspace = $mrs; [void]$mps.AddScript({ 1 })
    $mar = $mps.BeginInvoke()
    $script:ProgressTimer = New-Object System.Windows.Forms.Timer
    $script:ProgressTimer.Tag = @{ SyncHash = $sh; AsyncResult = $ar; PS = $ps; Runspace = $rs; MonitorAsyncResult = $mar; MonitorPS = $mps; MonitorRunspace = $mrs; TickCount = 0; LastDisplayedAsOf = $null; LastPlanAsOf = $null }
    Invoke-ProgressTick
    Assert-Smoke ($script:progressBar.Value -eq 12) ("tick progress " + $script:progressBar.Value)
    Assert-Smoke ($script:State.LastLivePlanXml -eq $planA) 'live plan pickup'
    # finish the run
    $sh['Results'] = New-SmokeProfileTable
    $sh['ProfileSetCount'] = 2
    $sh['ActualPlans'] = @($planA, $planB); $sh['ActualPlanCount'] = 2
    $sh['RunTotals'] = @{ CpuMs = 50; ElapsedMs = 90; LogicalReads = 100; PhysicalReads = 0; Writes = 0; Source = 'server' }
    $sh['WaitStats'] = @(@{ WaitType = 'WRITELOG'; WaitingTasks = 1; WaitTimeMs = 4; SignalWaitMs = 0 })
    $sh['OutputValues'] = @{ '@RETURN_VALUE' = '0' }
    $sh['Done'] = $true
    Wait-Smoke 500
    Invoke-ProgressTick
    Assert-Smoke ($script:State.RunStatus -eq 'Completed') ("status " + $script:State.RunStatus)
    Assert-Smoke (-not $script:State.ProfileInProgress) 'still in progress'
    Assert-Smoke ($null -ne $script:State.LastActualPlanXml) 'final actual plan not set'
    Assert-Smoke ($script:cbProcedure.Enabled) 'selection not unlocked'
    Wait-Smoke 2500   # let the cleanup timer run
}

Invoke-SmokeStep 'completion path (Failed and Stopped)' {
    foreach ($mode in @('Failed', 'Stopped')) {
        $script:State.ProfileInProgress = $true
        $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'a'
        $sh['SPID'] = 78; $sh['Done'] = $true
        if ($mode -eq 'Failed') { $sh['Error'] = 'Smoke failure'; $sh['ServerErrors'] = '  Msg 547, Level 16, State 0, Line 246: smoke' }
        else { $sh['Cancelled'] = $true; $sh['StopRequestedAt'] = Get-Date }
        $script:State.ProgressToken = $sh
        $rs = [RunspaceFactory]::CreateRunspace(); $rs.Open()
        $ps = [PowerShell]::Create(); $ps.Runspace = $rs; [void]$ps.AddScript({ 1 }); $ar = $ps.BeginInvoke()
        Wait-Smoke 200
        $before = $script:SmokeDebugErrors.Count
        Complete-ProfileRun -TimerData @{ SyncHash = $sh; AsyncResult = $ar; PS = $ps; Runspace = $rs; MonitorAsyncResult = $null; MonitorPS = $null; MonitorRunspace = $null; TickCount = 0; LastDisplayedAsOf = $null; LastPlanAsOf = $null }
        # The Failed path is SUPPOSED to show an error dialog; remove that expected entry.
        if ($mode -eq 'Failed' -and $script:SmokeDebugErrors.Count -gt $before -and $script:SmokeDebugErrors[$script:SmokeDebugErrors.Count - 1] -like 'ErrorDialog: Stored procedure execution failed*') { $script:SmokeDebugErrors.RemoveAt($script:SmokeDebugErrors.Count - 1) }
        Assert-Smoke ($script:State.RunStatus -eq $mode) ("expected $mode got " + $script:State.RunStatus)
    }
    Wait-Smoke 1500
}

Invoke-SmokeStep 'Stop button and stop escalation (verified KILL against a non-existent server)' {
    $script:State.ProfileInProgress = $true
    $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'SPProfiler_Run_smoke'
    $sh['SPID'] = 79
    $script:State.ProgressToken = $sh
    $script:btnStopProfile.Enabled = $true
    btnStopProfile_Click
    Assert-Smoke ($sh['Cancelled']) 'Cancelled not set'
    $sh['StopRequestedAt'] = (Get-Date).AddSeconds(-30)
    Invoke-StopEscalation -SyncHash $sh
    Assert-Smoke ($sh['CancelRetried'] -and $sh['KillIssued']) 'escalation flags'
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $sh['KillError'] -and -not $sh['KillResult'] -and $sw.ElapsedMilliseconds -lt 30000) { Wait-Smoke 250 }
    Assert-Smoke ([bool]$sh['KillError']) 'kill script should report a connection error for the fake server'
    Show-KillFeedback -SyncHash $sh
    $script:State.ProfileInProgress = $false
}

Invoke-SmokeStep 'background engine script runs in a runspace (fake server, expect connection error)' {
    $specs = Get-ParameterSpecsFromGrid
    $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'SPProfiler_Run_smoke'
    $cs = Get-ConnStr -Server $fakeServer -Database $fakeDb -AppName 'SPProfiler_Run_smoke' -NoPooling -ConnectTimeout 5
    $rs = [RunspaceFactory]::CreateRunspace(); $rs.Open()
    $ps = [PowerShell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($script:BackgroundProfileScript)
    [void]$ps.AddParameter('ConnStr', $cs); [void]$ps.AddParameter('ProcQuoted', '[dbo].[usp_Load]'); [void]$ps.AddParameter('ParamSpecs', [object[]]$specs)
    [void]$ps.AddParameter('RollbackMode', $true); [void]$ps.AddParameter('CaptureActualPlan', $true); [void]$ps.AddParameter('CommandTimeout', 30)
    [void]$ps.AddParameter('MaxActualPlans', 250); [void]$ps.AddParameter('SyncHash', $sh)
    $ar = $ps.BeginInvoke()
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $sh['Done'] -and $sw.ElapsedMilliseconds -lt 60000) { Wait-Smoke 250 }
    Assert-Smoke ([bool]$sh['Done']) 'engine did not finish'
    Assert-Smoke ([bool]$sh['Error']) 'engine should report the connection error'
    $errs = @($ps.Streams.Error)
    Assert-Smoke ($errs.Count -eq 0) ("engine runspace error stream: " + (($errs | ForEach-Object { $_.ToString() }) -join ' | '))
    Assert-Smoke ($sh['Error'] -notmatch 'parameter|cannot be found|not recognized|method invocation') ("engine error looks like a script bug: " + $sh['Error'])
    $bt = [string]$sh['BatchText']
    Assert-Smoke ($bt.Length -gt 0) 'engine did not build the batch text'
    foreach ($needle in @('BEGIN TRANSACTION;', 'SET STATISTICS XML ON;', 'SET STATISTICS PROFILE ON;',
                          'EXEC @__rc = [dbo].[usp_Load] @Id = @__p0, @Code = @__p1, @Name = @__p2, @Bin = @__p3, @Out = @__p4 OUTPUT, @Nul = @__p5;',
                          'IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;', 'CURRENT_TRANSACTION_ID()', '__spprofiler_rollback_intact', '__spprofiler_run_cpu_ms', '__spprofiler_wait_type')) {
        Assert-Smoke ($bt.Contains($needle)) ("batch text missing: " + $needle)
    }
    Add-SmokeLine ('     engine reported (expected): ' + (([string]$sh['Error']) -split "`n")[0])
    try { $ps.EndInvoke($ar) | Out-Null } catch {}
    $ps.Dispose(); $rs.Close(); $rs.Dispose()
}

Invoke-SmokeStep 'monitor script runs in a runspace (fake server, expect poll error, then stops)' {
    $sh = New-RunSyncHash -Token 't' -ConnStr 'x' -AppName 'a'
    $sh['SPID'] = 77
    $rs = [RunspaceFactory]::CreateRunspace(); $rs.Open()
    $ps = [PowerShell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($script:MonitorScript)
    [void]$ps.AddParameter('ConnStr', (Get-MonitorConnStr -Server $fakeServer -Database $fakeDb)); [void]$ps.AddParameter('Token', 't')
    [void]$ps.AddParameter('ProcObjectId', 101); [void]$ps.AddParameter('LivePlanRefreshSeconds', 5); [void]$ps.AddParameter('SyncHash', $sh)
    $ar = $ps.BeginInvoke()
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while (-not $sh['MonitorError'] -and $sw.ElapsedMilliseconds -lt 30000) { Wait-Smoke 250 }
    Assert-Smoke ([bool]$sh['MonitorError']) 'monitor should report a connection error'
    Assert-Smoke ($sh['MonitorError'] -notmatch 'parameter|cannot be found|not recognized|method invocation') ("monitor error looks like a script bug: " + $sh['MonitorError'])
    $sh['StopMonitor'] = $true
    $sw.Restart()
    while (-not $ar.IsCompleted -and $sw.ElapsedMilliseconds -lt 30000) { Wait-Smoke 250 }
    Assert-Smoke $ar.IsCompleted 'monitor did not stop'
    $errs = @($ps.Streams.Error)
    Assert-Smoke ($errs.Count -eq 0) ("monitor runspace error stream: " + (($errs | ForEach-Object { $_.ToString() }) -join ' | '))
    $ps.Dispose(); $rs.Close(); $rs.Dispose()
}

Invoke-SmokeStep 'rollback outcome and unreadable parameter-set file' {
    Assert-Smoke ((Get-RollbackOutcome -Intact $true -ServerErrors '') -eq 'Confirmed') 'confirmed'
    Assert-Smoke ((Get-RollbackOutcome -Intact $false -ServerErrors '') -eq 'Incomplete') 'transaction ended by procedure'
    Assert-Smoke ((Get-RollbackOutcome -Intact $null -ServerErrors '  Msg 266, Level 16, State 2, Line 1: x') -eq 'Incomplete') 'error 266'
    Assert-Smoke ((Get-RollbackOutcome -Intact $null -ServerErrors '') -eq 'Unverified') 'unverified'
    Set-Content -LiteralPath $script:ParamSetsFile -Value '{ broken' -Encoding UTF8
    $before = $script:SmokeDebugErrors.Count
    $store = Read-ParamSetStore
    Assert-Smoke ($store.Count -eq 0) 'store should start empty'
    Assert-Smoke (@(Get-ChildItem -LiteralPath $smokeTemp -Filter 'paramsets.json.unreadable-*').Count -eq 1) 'unreadable file was not kept'
    # Reading the broken file logs one expected error.
    while ($script:SmokeDebugErrors.Count -gt $before) { $script:SmokeDebugErrors.RemoveAt($script:SmokeDebugErrors.Count - 1) }
}

Invoke-SmokeStep 'log toolbar (find / clear)' {
    Write-Log 'smoke needle line' 'INFO'
    $script:txtLogFind.Text = 'smoke needle'
    Invoke-LogFind
    Assert-Smoke ($script:rtbLog.SelectionLength -gt 0) 'find did not select'
    Invoke-LogClear
    Assert-Smoke ($script:rtbLog.TextLength -eq 0) 'clear failed'
}

Invoke-SmokeStep 'close form (FormClosing handler)' {
    $script:State.ProfileInProgress = $false
    $script:smokeForm.Close()
    Wait-Smoke 300
}

# ---------- Summary ----------
Add-SmokeLine ''
Add-SmokeLine ("Smoke test finished {0}: {1} failure(s). Temp folder: {2}" -f (Get-Date -Format 'HH:mm:ss'), $script:SmokeFailCount, $smokeTemp)
try { Stop-Transcript | Out-Null } catch {}
$script:SmokeResults | Set-Content -Path $resultPath -Encoding UTF8
Write-Host "Results written to $resultPath"
exit [int]($script:SmokeFailCount -gt 0)
