# One-time native receiving capture, run on the same PC as already logged-in Smile BO.
# Does not change business data. Requires an authorized DBA for temporary server XE.
$ErrorActionPreference = 'Stop'
if ([IntPtr]::Size -ne 4) { throw 'Run the accompanying BAT to use 32-bit ODBC.' }
Add-Type -AssemblyName System.Data
$native = @(Get-Process -Name SMILEACC -ErrorAction SilentlyContinue)
if ($native.Count -ne 1) { throw 'Open and sign in to exactly one original Smile BO (SMILEACC.exe) on this PC.' }
$nativePid = [int]$native[0].Id
$machine = $env:COMPUTERNAME
$cn = $null
$builder = New-Object System.Data.Odbc.OdbcConnectionStringBuilder
$builder.Dsn = 'AMACC'
$builder['DATABASE'] = 'SMILE_BO'
$builder['APP'] = 'SmileAutoNativeCapture'
$session = 'SmileAutoCapture_' + [Guid]::NewGuid().ToString('N')
$created = $false
$cleaned = $false
$failure = $null
function Read-Table([string]$sql) {
    $cmd = $cn.CreateCommand()
    try {
        $cmd.CommandText = $sql
        $cmd.CommandTimeout = 20
        $r = $cmd.ExecuteReader()
        try {
            $t = New-Object System.Data.DataTable
            $t.Load($r)
            return ,$t
        } finally { $r.Dispose() }
    } finally { $cmd.Dispose() }
}
function Invoke-Sql([string]$sql) {
    $cmd = $cn.CreateCommand()
    try {
        $cmd.CommandText = $sql
        $cmd.CommandTimeout = 20
        [void]$cmd.ExecuteNonQuery()
    } finally { $cmd.Dispose() }
}
try {
    Write-Host 'SMILE AUTO - one-time receiving capture'
    Write-Host 'Do not sign in or change passwords in Smile during capture.'
    Write-Host 'This tool uses AMACC / SMILE_BO. No database or business table is created.'
    # Separate diagnostic connection; do not read saved application credentials.
    $auth = Read-Host 'DBA authentication: enter W for Windows, or S for SQL'
    if ($auth -eq 'W') {
        $builder['Trusted_Connection'] = 'Yes'
    } elseif ($auth -eq 'S') {
        $user = Read-Host 'Authorized SQL DBA user'
        if ([string]::IsNullOrWhiteSpace($user)) { throw 'SQL user required.' }
        $secret = Read-Host 'SQL password (not saved)' -AsSecureString
        $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secret)
        try {
            $builder['Trusted_Connection'] = 'No'
            $builder['UID'] = $user
            $builder['PWD'] = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
        } finally {
            [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
            $secret.Dispose()
        }
    } else { throw 'Cancelled: enter W or S.' }
    $cn = New-Object System.Data.Odbc.OdbcConnection
    $cn.ConnectionString = $builder.ConnectionString
    try { $cn.Open() } finally { $builder.Clear() }
    $db = Read-Table "SELECT DB_NAME() AS DbName, DB_ID() AS DbId, @@SPID AS OwnSpid"
    if ([string]$db.Rows[0].DbName -ne 'SMILE_BO') { throw 'Wrong database. Nothing captured.' }
    $dbid = [int]$db.Rows[0].DbId
    $own = [int]$db.Rows[0].OwnSpid
    $hostLiteral = $machine.Replace("'","''")
    $rows = Read-Table ("SELECT session_id,host_name,host_process_id,program_name FROM sys.dm_exec_sessions WHERE is_user_process=1 AND database_id={0} AND session_id<>{1} AND host_process_id={2} AND UPPER(host_name)=UPPER(N'{3}')" -f $dbid,$own,$nativePid,$hostLiteral)
    $ids = @($rows.Rows | ForEach-Object { [int]$_.session_id } | Sort-Object -Unique)
    if ($ids.Count -lt 1 -or $ids.Count -gt 16) { throw 'Cannot identify the exact Smile sessions. Open List Of Receiving in native Smile first. No trace started.' }
    if (@($ids | Where-Object { $_ -lt 51 -or $_ -eq $own }).Count -gt 0) { throw 'Invalid session selection.' }
    Write-Host ('Native Smile PID: {0}; SQL sessions: {1}' -f $nativePid,($ids -join ', '))
    $consent = Read-Host 'Start capture for these existing native sessions? Type YES'
    if ($consent -cne 'YES') { throw 'Cancelled.' }
    $pred = '(' + (($ids | ForEach-Object { "[sqlserver].[session_id]=($_)" }) -join ' OR ') + ') AND [sqlserver].[database_id]=(' + $dbid + ')'
    $events = @('sql_statement_completed','sp_statement_completed','rpc_completed','sql_batch_completed')
    $eventSql = ($events | ForEach-Object { "ADD EVENT sqlserver.$_(ACTION(sqlserver.session_id,sqlserver.database_id) WHERE ($pred))" }) -join ','
    $ddl = "CREATE EVENT SESSION [$session] ON SERVER $eventSql ADD TARGET package0.ring_buffer(SET max_memory=1024) WITH(MAX_MEMORY=2048 KB,EVENT_RETENTION_MODE=ALLOW_SINGLE_EVENT_LOSS,MAX_DISPATCH_LATENCY=1 SECONDS,STARTUP_STATE=OFF)"
    Invoke-Sql $ddl
    $created = $true
    Invoke-Sql "ALTER EVENT SESSION [$session] ON SERVER STATE=START"
    Write-Host ''
    Write-Host 'CAPTURE STARTED. In ORIGINAL Smile BO, receive ONE new legitimate PO normally.'
    Write-Host 'Save header, select PO, double-click, then exit Receiving Items. Do NOT post.'
    Write-Host 'Return here and press ENTER when finished. ESC cancels. Auto-stop after 180 seconds.'
    $deadline = [DateTime]::UtcNow.AddSeconds(180)
    $cancelled = $false
    while ([DateTime]::UtcNow -lt $deadline) {
        if ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true).Key
            if ($key -eq [ConsoleKey]::Enter) { break }
            if ($key -eq [ConsoleKey]::Escape) { $cancelled = $true; break }
        }
        Start-Sleep -Milliseconds 200
    }
    if ($cancelled) { throw 'Capture cancelled.' }
    $timedOut = [DateTime]::UtcNow -ge $deadline
    Start-Sleep -Seconds 2
    $t = Read-Table "SELECT CONVERT(nvarchar(max),t.target_data) AS CaptureXml,s.dropped_event_count AS Dropped FROM sys.dm_xe_sessions s JOIN sys.dm_xe_session_targets t ON t.event_session_address=s.address WHERE s.name=N'$session' AND t.target_name='ring_buffer'"
    if ($t.Rows.Count -ne 1 -or $t.Rows[0].IsNull('CaptureXml')) { throw 'No capture received.' }
    $raw = [string]$t.Rows[0].CaptureXml
    [xml]$xml = $raw
    $root = $xml.DocumentElement
    if ($null -eq $root -or $root.Name -ne 'RingBufferTarget') { throw 'Unexpected capture format.' }
    $count = $root.SelectNodes('event').Count
    $truncated = $root.GetAttribute('truncated') -eq '1'
    $dropped = [long]$t.Rows[0].Dropped
    $ringDropped = $root.GetAttribute('droppedCount')
    $processed = $root.GetAttribute('totalEventsProcessed')
    $dir = Join-Path $env:LOCALAPPDATA 'SmileAuto\Diagnostics'
    [void][IO.Directory]::CreateDirectory($dir)
    $path = Join-Path $dir ($session + '.xml')
    $raw = $raw # raw statements may be confidential; never upload automatically
    [IO.File]::WriteAllText($path,$raw,(New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Saved privately: $path"
    Write-Host "Events=$count; SQL dropped=$dropped; ring dropped=$ringDropped; processed=$processed; truncated=$truncated; timeout=$timedOut"
    if ($count -eq 0 -or $dropped -ne 0 -or $truncated -or ($ringDropped -ne '' -and [long]$ringDropped -ne 0) -or ($processed -ne '' -and [long]$processed -gt $count) -or $timedOut) {
        Write-Warning 'Capture may be incomplete. Do not use it as proof of complete receipt behavior.'
    }
    Write-Host 'Review confidential values before sharing. Do not commit the XML to GitHub.'
} catch {
    $failure = $_.Exception.Message
} finally {
    if ($created -and $null -ne $cn) {
        try {
            Invoke-Sql "IF EXISTS (SELECT 1 FROM sys.dm_xe_sessions WHERE name=N'$session') ALTER EVENT SESSION [$session] ON SERVER STATE=STOP"
        } catch { Write-Warning 'Could not confirm capture stopped.' }
        try {
            Invoke-Sql "IF EXISTS (SELECT 1 FROM sys.server_event_sessions WHERE name=N'$session') DROP EVENT SESSION [$session] ON SERVER"
            $cleaned = $true
        } catch {
            Write-Warning "Cleanup not confirmed. DBA: DROP EVENT SESSION [$session] ON SERVER;"
        }
    }
    if ($null -ne $cn) { $cn.Dispose() }
    $builder.Clear()
}
if ($created -and $cleaned) { Write-Host 'Temporary SQL capture removed.' }
if ($failure) { Write-Error $failure; exit 1 }
if ($created -and -not $cleaned) { exit 2 }
