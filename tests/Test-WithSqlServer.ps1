# Profiles real stored procedures and checks rollback mode, live progress, Stop and Kill.
# It creates and drops the database ProfilerTest, so use a throwaway SQL Server 2019 or later.
# Needs PowerShell 7. Put the password in the environment variable MSSQL_SA_PASSWORD.
# Run:  pwsh -NoProfile -File ./tests/Test-WithSqlServer.ps1 -Server localhost -User sa
param([string]$Server = 'localhost', [string]$User = 'sa')
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot -Parent) 'SP-ExecutionProfiler.ps1'
$ast  = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
foreach ($s in $ast.EndBlock.Statements) {
    # The tool signs in with an Azure token. Here the connection string holds a password, and the two cannot be combined.
    $text = $s.Extent.Text -replace '\$\w+\.AccessToken\s*=\s*[^;\r\n}]+', ''
    if ($text -match '^function (New-RunSyncHash|Get-RollbackOutcome)\b' -or $text -match '^\$script:(BackgroundProfile|Monitor|Kill)Script\s*=') { . ([scriptblock]::Create($text)) }
}
$script:fail = 0; $script:count = 0
function Assert($Condition, $What) { $script:count++; if ($Condition) { "PASS $What" } else { $script:fail++; "FAIL $What" } }

function ConnStr($Database, $App = 'test') { "Server=$Server;User ID=$User;Password=$($env:MSSQL_SA_PASSWORD);TrustServerCertificate=True;Pooling=False;Initial Catalog=$Database;Application Name=$App" }
function Sql($q, $Database = 'ProfilerTest') {
    $c = [System.Data.SqlClient.SqlConnection]::new((ConnStr $Database)); $c.Open()
    try { foreach ($b in $q -split '(?m)^GO\s*$') { $k = $c.CreateCommand(); $k.CommandText = $b; $v = $k.ExecuteScalar() }; $v } finally { $c.Dispose() }
}
function Start-Script($Block, $Arguments) { $p = [PowerShell]::Create(); [void]$p.AddScript($Block.ToString()); [void]$p.AddParameters($Arguments); @{ PS = $p; Handle = $p.BeginInvoke() } }
function Start-Run($Proc, $Specs = @(), [bool]$Rollback = $true, [bool]$Plan = $true) {
    $app = 'SPProfiler_Run_' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $h = New-RunSyncHash -Token '' -ConnStr (ConnStr ProfilerTest $app) -AppName $app
    $h.Work = Start-Script $script:BackgroundProfileScript @{ ConnStr = $h.ConnStr; ProcQuoted = $Proc; ParamSpecs = [object[]]$Specs; RollbackMode = $Rollback; CaptureActualPlan = $Plan; CommandTimeout = 120; MaxActualPlans = 50; SyncHash = $h }
    $h
}
function Wait-Run($h) { [void]$h.Work.PS.EndInvoke($h.Work.Handle); $h.Work.PS.Dispose(); $h }
function Wait-Until($Test) { for ($i = 0; $i -lt 100 -and -not (& $Test); $i++) { Start-Sleep -Milliseconds 200 } }
function Spec($Name, $Type, $Value, [switch]$Output, $MaxLength = 4, $Precision = 0, $Scale = 0) {
    @{ Name = $Name; SqlTypeName = $Type; Mode = $(if ($null -eq $Value) { 'Omit' } else { 'Value' }); Value = $Value; IsOutput = [bool]$Output; IsBinary = $false; Bytes = $null; MaxLength = $MaxLength; Precision = $Precision; Scale = $Scale }
}
$drop = "IF DB_ID('ProfilerTest') IS NOT NULL BEGIN ALTER DATABASE ProfilerTest SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE ProfilerTest; END"
try {
    Sql $drop master; Sql 'CREATE DATABASE ProfilerTest' master
    Sql @'
CREATE TABLE dbo.Item (Id int NOT NULL PRIMARY KEY, Label nvarchar(50) NOT NULL);
INSERT dbo.Item VALUES (1, N'one'), (2, N'two');
GO
CREATE PROCEDURE dbo.[Load ]]Items] @Rows int, @Label nvarchar(50), @Total decimal(9,2) OUTPUT, @Note varchar(20) = 'default' AS
BEGIN
    PRINT CONCAT('note is ', @Note);
    INSERT dbo.Item SELECT TOP (@Rows) 100 + ROW_NUMBER() OVER (ORDER BY (SELECT 1)), @Label FROM sys.all_columns;
    DELETE dbo.Item WHERE Id = 1;
    WAITFOR DELAY '00:00:05';
    SELECT Id, Label FROM dbo.Item;
    SELECT @Total = COUNT(*) + 0.25 FROM dbo.Item;
    RETURN 7;
END
GO
CREATE PROCEDURE dbo.CommitsItself AS BEGIN INSERT dbo.Item VALUES (900, N'kept'); COMMIT; BEGIN TRANSACTION; END
GO
CREATE PROCEDURE dbo.Fails AS BEGIN INSERT dbo.Item VALUES (901, N'gone'); THROW 50001, 'stopped on purpose', 1; END
GO
CREATE PROCEDURE dbo.Slow AS BEGIN INSERT dbo.Item VALUES (902, N'gone'); WAITFOR DELAY '00:01:00'; END
GO
CREATE PROCEDURE dbo.Simple AS INSERT dbo.Item VALUES (903, N'saved');
'@
    $items = "SELECT CONCAT(COUNT(*), '/', MIN(Id), '/', MAX(Id)) FROM dbo.Item"
    $label = "a'b; DROP TABLE dbo.Item --"
    $specs = (Spec '@Rows' int '500'), (Spec '@Label' nvarchar $label), (Spec '@Total' decimal $null -Output -MaxLength 5 -Precision 9 -Scale 2), (Spec '@Note' varchar $null)

    'A run in rollback mode'
    $h = Start-Run '[dbo].[Load ]]Items]' $specs
    $m = Start-Script $script:MonitorScript @{ ConnStr = (ConnStr ProfilerTest 'monitor'); Token = ''; ProcObjectId = (Sql "SELECT OBJECT_ID('dbo.[Load ]]Items]')"); LivePlanRefreshSeconds = 1; SyncHash = $h }
    $live = @()
    while (-not $h.Work.Handle.IsCompleted) { if ($h.MonitorProgress) { $live += $h.MonitorProgress }; Start-Sleep -Milliseconds 200 }
    [void](Wait-Run $h); [void]$m.PS.EndInvoke($m.Handle)
    Assert (-not $h.Error) "it finishes without an error $($h.Error)"
    Assert ((Sql $items) -eq '2/1/2') 'the table is as it was before'
    Assert ((Get-RollbackOutcome $h.RollbackIntact $h.ServerErrors) -eq 'Confirmed') 'the rollback is reported as confirmed'
    Assert ($h.OutputValues['@RETURN_VALUE'] -eq '7' -and $h.OutputValues['@Total'] -eq '501.25') "return value and OUTPUT value ($($h.OutputValues['@RETURN_VALUE']), $($h.OutputValues['@Total']))"
    $text = @($h.MessageQueue.ToArray()) -join "`n"
    Assert ($text -match 'note is default') 'PRINT text is collected and an omitted parameter uses its default'
    Assert ($text -match "Table 'Item'.*logical reads") 'STATISTICS IO text is collected'
    Assert (@($h.ProcResultSets).Count -eq 1 -and $h.ProcResultSets[0].Rows -eq 501) 'the procedure''s own result set is counted'
    $rows = @($h.Results.Rows | Where-Object { [string]$_['StmtText'] -match 'INSERT' -and $_['Rows'] -isnot [DBNull] -and $_['Rows'] -eq 500 })
    Assert ($rows.Count -gt 0) "the operator list shows the 500 inserted rows ($($h.Results.Rows.Count) operators)"
    $bad = @($h.ActualPlans | Where-Object { try { ([xml]$_).DocumentElement.LocalName -ne 'ShowPlanXML' } catch { $true } })
    Assert (@($h.ActualPlans).Count -ge 4 -and $bad.Count -eq 0) "$(@($h.ActualPlans).Count) actual plans are valid XML"
    Assert ($h.RunTotals -and $h.RunTotals.ElapsedMs -ge 5000 -and $h.RunTotals.LogicalReads -gt 0) 'run totals come from the server'
    Assert (@($h.WaitStats | Where-Object { $_.WaitType -eq 'WAITFOR' -and $_.WaitTimeMs -ge 4500 }).Count -eq 1) 'the wait list shows the WAITFOR'
    # Line 7, because the batch that creates the procedure starts with an empty line.
    $in = @($live | Where-Object { $_.Found -and $_.InTargetProc })
    Assert ($in.Count -gt 0 -and $in[-1].CurrentStatement -match 'WAITFOR' -and $in[-1].CurrentLine -eq 7) "live progress shows the running statement and line $($h.MonitorError)"
    if ($script:fail) { $live | Group-Object { "in=$($_.InTargetProc) obj=$($_.ObjectId) line=$($_.CurrentLine)/$($_.TotalLines) $($_.CurrentStatement)" } | ForEach-Object { "  $($_.Count)x $($_.Name)" } }
    Assert ([string]$h.MonitorPlanXml -match '<ShowPlanXML') "a live plan is shown ($($h.MonitorPlanKind))"

    'A procedure that commits by itself'
    $h = Wait-Run (Start-Run '[dbo].[CommitsItself]')
    Assert ((Sql 'SELECT COUNT(*) FROM dbo.Item WHERE Id = 900') -eq 1 -and (Get-RollbackOutcome $h.RollbackIntact $h.ServerErrors) -eq 'Incomplete') 'the rollback is reported as incomplete, because the row stayed'

    'A procedure that fails'
    $h = Wait-Run (Start-Run '[dbo].[Fails]')
    Assert ($h.Error -and $h.ServerErrors -match 'Msg 50001.*stopped on purpose') 'the server error is reported'
    Assert ((Sql 'SELECT COUNT(*) FROM dbo.Item WHERE Id = 901') -eq 0) 'its changes are rolled back'

    'Stop and Kill'
    $h = Start-Run '[dbo].[Slow]'; Wait-Until { $h.ActiveCommand -and (Sql "SELECT COUNT(*) FROM sys.dm_exec_requests WHERE session_id = $([int]$h.SPID) AND wait_type = 'WAITFOR'") }
    $h.Cancelled = $true; $h.ActiveCommand.Cancel(); $sw = [Diagnostics.Stopwatch]::StartNew(); [void](Wait-Run $h)
    Assert ($sw.Elapsed.TotalSeconds -lt 15 -and $h.Error -match 'cancel') 'Stop ends the run'
    Assert ((Sql 'SELECT COUNT(*) FROM dbo.Item WHERE Id = 902') -eq 0) 'its changes are rolled back'
    $h = Start-Run '[dbo].[Slow]'; Wait-Until { $h.ActiveCommand -and (Sql "SELECT COUNT(*) FROM sys.dm_exec_requests WHERE session_id = $([int]$h.SPID) AND wait_type = 'WAITFOR'") }
    $kill = { param($App) $k = Start-Script $script:KillScript @{ ConnStr = (ConnStr ProfilerTest 'kill'); Token = ''; SessionId = [int]$h.SPID; AppName = $App; LoginTime = $h.LoginTime; SyncHash = $h }; [void]$k.PS.EndInvoke($k.Handle) }
    & $kill 'SPProfiler_Run_other'; Start-Sleep 1
    Assert (-not $h.Work.Handle.IsCompleted) "Kill leaves a session of another run alone ($($h.KillResult))"
    & $kill $h.AppName; $sw.Restart(); [void](Wait-Run $h)
    Assert ($sw.Elapsed.TotalSeconds -lt 15 -and $h.Error) "Kill ends its own run ($($h.KillResult) $($h.KillError))"
    Assert ((Sql 'SELECT COUNT(*) FROM dbo.Item WHERE Id = 902') -eq 0) 'its changes are rolled back'

    'A run without rollback mode'
    $h = Wait-Run (Start-Run '[dbo].[Simple]' @() $false $false)
    Assert (-not $h.Error -and (Sql 'SELECT COUNT(*) FROM dbo.Item WHERE Id = 903') -eq 1) 'the change is saved'
}
finally { Sql $drop master }
"$($script:count - $script:fail) passed, $script:fail failed"
exit [int]($script:fail -gt 0)
