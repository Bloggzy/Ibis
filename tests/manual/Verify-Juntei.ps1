# Offline smoke check. Uses a previously installed executable and a fresh synthetic tree only.
param([Parameter(Mandatory = $true)][string]$ToolsRoot)

$ErrorActionPreference = 'Stop'
$project = Split-Path (Split-Path $PSScriptRoot)
Import-Module "$project\modules\Ibis.Core.psm1" -Force
Import-Module "$project\modules\Ibis.Gui.psm1" -Force
$config = Get-IbisConfig -ProjectRoot $project
$tool = Get-Content "$project\tools\juntei.json" -Raw | ConvertFrom-Json
$root = Join-Path $project ('TestResults\jt-' + [guid]::NewGuid().ToString('N').Substring(0,10))
$source = Join-Path $root 'WEB01'
$site = Join-Path $source 'inetpub\logs\LogFiles\W3SVC1'
$history = Join-Path $source 'Users\Example\AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
foreach ($path in $site, $history, "$source\Windows\System32") { [void][IO.Directory]::CreateDirectory($path) }
Set-Content -LiteralPath "$history\ConsoleHost_history.txt" -Value 'Get-Date' -Encoding ASCII
$configDir = Join-Path $source 'Windows\System32\inetsrv\config'
[void][IO.Directory]::CreateDirectory($configDir)
[void][IO.Directory]::CreateDirectory("$source\inetpub\wwwroot")
Set-Content -LiteralPath "$configDir\applicationHost.config" -Encoding ASCII -Value @'
<configuration><system.applicationHost><sites>
<site name="Example" id="1">
<application path="/"><virtualDirectory path="/" physicalPath="C:\inetpub\wwwroot" /></application>
<bindings><binding protocol="http" bindingInformation="*:80:" /></bindings>
<logFile directory="C:\inetpub\logs\LogFiles" logFormat="W3C" />
</site></sites></system.applicationHost></configuration>
'@
foreach ($day in '11','12') {
    @(
        '#Software: Microsoft Internet Information Services 10.0'
        '#Fields: date time s-sitename s-ip cs-method cs-uri-stem cs-uri-query s-port cs-username c-ip cs(User-Agent) sc-status sc-substatus sc-win32-status time-taken'
        "2026-12-$day 08:00:01 W3SVC1 192.0.2.1 GET /index.html - 443 - 192.0.2.2 Example 200 0 0 11"
    ) | Set-Content -LiteralPath "$site\u_ex2612$day.log" -Encoding ASCII
}
function Get-IbisFixtureInventory {
    Get-ChildItem -LiteralPath $source -Force -Recurse -File | Sort-Object FullName | ForEach-Object {
        $_.FullName + ' ' + (Get-FileHash -LiteralPath $_.FullName).Hash
    }
}
$before = @(Get-IbisFixtureInventory)
$params = @{ SourceRoot = $source; OutputRoot = "$root\output"; Hostname = 'WEB01'; ToolsRoot = $ToolsRoot; ToolDefinitions = @($tool) }
foreach ($scan in $true,$false) {
    $direct = Invoke-IbisJunteiIis @params -Sigma $scan
    if ($direct.Status -ne 'Completed') { throw $direct.Message }
    $summary = Get-Content $direct.JsonPath -Raw | ConvertFrom-Json
    $service = $summary.Services[0]
    if (-not $summary.Version -or $service.RequestCount -ne 2) { throw 'Incorrect direct version or rotation count.' }
    if (($service.Files -contains 'IIS-SigmaAlerts.csv') -ne $scan) { throw 'Unexpected alerts output.' }
    if ($scan -and $service.RuleMatches -ne 0) { throw 'Unexpected Sigma count.' }
    $selected = @($config.modules | Where-Object { $_.id -in 'juntei','juntei-timeline','juntei-persistence','iis-config','iis-juntei' })
    $job = Start-IbisProcessingRunspace @params -ProjectRoot $project -Modules $selected -JunteiSigma $scan -ProgressPath "$root\progress.log"
    try {
        if (-not $job.Handle.AsyncWaitHandle.WaitOne(90000)) { throw 'Runspace timed out.' }
        $rows = @($job.PowerShell.EndInvoke($job.Handle))
        if ($rows.Count -ne 5) { throw 'Expected Juntei modules and IIS config.' }
        foreach ($row in $rows) {
            if ($row.ModuleId -eq 'juntei-persistence') {
                if ($row.Result.Status -ne 'Completed With Warnings' -or $row.Result.Message -notmatch 'not_collected') {
                    throw "Expected incomplete coverage for the sparse fixture. $($row.Result.Message)"
                }
            }
            elseif ($row.Result.Status -ne 'Completed') { throw "$($row.ErrorMessage) $($row.Result.Message)" }
            if ($row.ModuleId -eq 'iis-config') { continue }
            if ($row.ModuleId -eq 'juntei-timeline') {
                $timeline = Get-Content -LiteralPath $row.Result.JsonPath -Raw | ConvertFrom-Json
                if ($timeline.Events -ne 0 -or $timeline.Untimed -ne 1) { throw 'Unexpected routine requests or untimed history in timeline.' }
                continue
            }
            $page = $row.Result.OutputPath
            foreach ($link in [regex]::Matches((Get-Content -LiteralPath $page -Raw), 'href="([^"]+)"')) {
                $target = [Uri]::new([Uri]$page, $link.Groups[1].Value).LocalPath
                if (-not (Test-Path -LiteralPath $target -PathType Leaf)) { throw "Missing result link $target" }
            }
        }
        $iis = $rows | Where-Object ModuleId -eq 'iis-juntei'
        if ((Get-Content $iis.Result.OutputPath -Raw) -notmatch 'Collection tables') { throw 'IIS results were not reused.' }
        $index = "$root\output\WEB01\WEB01-Ibis-Results.html"
        $page = Get-Content -LiteralPath $index -Raw
        if ($page -notmatch 'SuperTimeline.csv.gz' -or $page -notmatch 'PowerShellHistory.csv') { throw 'Incomplete host index.' }
        foreach ($link in [regex]::Matches($page, 'href="([^"]+)"')) {
            $target = [Uri]::new([Uri]$index, $link.Groups[1].Value).LocalPath
            if (-not (Test-Path -LiteralPath $target)) { throw "Missing host index link $target" }
        }
        $entries = @(Import-Csv -LiteralPath "$root\output\WEB01\WEB01-Ibis-Results.csv")
        $web = @($entries | Where-Object Topic -eq 'IIS web activity')
        if ($web.Result -notcontains 'IIS\Config\WEB01-IIS-Sites.csv' -or $web.Artifact -notcontains 'IIS-Requests.csv') { throw 'Missing cross-tool IIS navigation.' }
        if (($entries.Artifact -contains 'IIS-SigmaAlerts.csv') -ne $scan) { throw 'Stale host CSV.' }
        $requests = @(Import-Csv -LiteralPath $rows[0].Result.Requests)
        if ($requests.Count -ne 2 -or @($requests | Where-Object SourceLine -ne 3).Count) { throw 'Unexpected request source lines.' }
        if ((Get-Content $rows[0].Result.OutputPath -Raw) -notmatch 'PowerShellHistory.csv') { throw 'Missing shell history.' }
        "Passed with Sigma=$scan. $($rows[0].Result.Message)"
    }
    finally { Stop-IbisToolInstallRunspace -Operation $job }
}
# A static User-Agent string exercises a bundled rule without sending a request.
$sample = Join-Path $root 'indicator\W3SVC2'
[void][IO.Directory]::CreateDirectory($sample)
(Get-Content -LiteralPath "$site\u_ex261212.log") -replace 'Example 200','sqlmap/1.0 403' |
    Set-Content -LiteralPath "$sample\u_ex261212.log" -Encoding ASCII
$positive = Invoke-IbisJunteiIis -SourceRoot $sample -OutputRoot "$root\indicator-out" -ToolsRoot $ToolsRoot -ToolDefinitions @($tool)
$alerts = @(Import-Csv -LiteralPath "$($positive.OutputDirectory)\Sites\W3SVC2\IIS-SigmaAlerts.csv")
if (-not $alerts.Count -or $alerts[0].SourceLine -ne 3 -or $alerts[0].Status -ne 403) { throw 'Expected a match on source line 3.' }
$timedSource = Join-Path $root 'timed'
$timedSite = Join-Path $timedSource 'inetpub\logs\LogFiles\W3SVC1'
[void][IO.Directory]::CreateDirectory($timedSite)
[void][IO.Directory]::CreateDirectory("$timedSource\Windows\System32")
$lines = Get-Content -LiteralPath "$sample\u_ex261212.log"
# Reverse two distinct alert times and include a routine request between them.
@($lines[0],$lines[1],$lines[2],(Get-Content "$site\u_ex261211.log")[2],($lines[2] -replace '08:00:01','07:00:01')) |
    Set-Content -LiteralPath "$timedSite\u_ex261212.log" -Encoding ASCII
$timed = @{ SourceRoot = $timedSource; OutputRoot = "$root\sorted"; ToolsRoot = $ToolsRoot; ToolDefinitions = @($tool) }
$collection = Invoke-IbisJunteiCollection @timed
$sorted = Invoke-IbisJunteiTimeline @timed -CollectionResult $collection
if ($sorted.Status -ne 'Completed') { throw $sorted.Message }
$reader = [IO.StreamReader]::new([IO.Compression.GZipStream]::new([IO.File]::OpenRead($sorted.OutputPath), [IO.Compression.CompressionMode]::Decompress))
try { $events = @($reader.ReadToEnd() | ConvertFrom-Csv) } finally { $reader.Dispose() }
if ($events.Count -ne 2 -or $events[0].Timestamp -notmatch '07:00:01' -or $events[1].Timestamp -notmatch '08:00:01') {
    throw "Expected two ordered IIS alerts. Inspect $($sorted.OutputPath)"
}
# A successful parser can still drop malformed rows. Verify both modules,
# including the host-wide view, when the field layout changes mid-file.
$mixed = Join-Path $root 'mixed'
$mixedSite = Join-Path $mixed 'inetpub\logs\LogFiles\W3SVC1'
[void][IO.Directory]::CreateDirectory($mixedSite)
[void][IO.Directory]::CreateDirectory("$mixed\Windows\System32")
@(
    '#Software: Microsoft Internet Information Services 10.0'
    '#Fields: date time c-ip cs-method cs-uri-stem sc-status'
    '2026-12-12 08:00:01 192.0.2.1 GET /one 200'
    '2026-12-12 08:00:02 192.0.2.1 GET /short'
    '#Fields: date time c-ip cs-method cs-uri-stem sc-status cs(User-Agent)'
    '2026-12-12 08:00:03 192.0.2.1 GET /two 403 Example'
    '2026-12-12 08:00:04 192.0.2.1 GET /extra 200 Example extra'
) | Set-Content -LiteralPath "$mixedSite\u_ex261212.log" -Encoding ASCII
$pair = @($config.modules | Where-Object { $_.id -in 'juntei','iis-juntei' })
$job = Start-IbisProcessingRunspace -ProjectRoot $project -SourceRoot $mixed -OutputRoot "$root\mixed-out" -Hostname '' -ToolsRoot $ToolsRoot -ToolDefinitions @($tool) -Modules $pair
try {
    if (-not $job.Handle.AsyncWaitHandle.WaitOne(90000)) { throw 'Mixed log run timed out.' }
    $rows = @($job.PowerShell.EndInvoke($job.Handle))
    if ($rows.Count -ne 2) { throw 'Expected both web parsers.' }
    foreach ($row in $rows) {
        if ($row.Result.Status -ne 'Completed With Warnings' -or $row.Result.Message -notmatch 'Malformed rows skipped: 2') {
            throw "Missing partial coverage warning. $($row.Result.Message)"
        }
    }
    foreach ($view in 'Ibis-Results.html','Ibis-Results.csv') {
        if ((Get-Content -LiteralPath "$root\mixed-out\$view" -Raw) -notmatch 'Malformed rows skipped: 2') { throw "Missing warning in $view." }
    }
    $retained = @(Import-Csv -LiteralPath "$root\mixed-out\Juntei\Parsed\mixed\NetworkActivity\IIS-Requests.csv")
    if (($retained.SourceLine -join ',') -ne '3,6') { throw 'Unexpected retained source lines.' }
}
finally { Stop-IbisToolInstallRunspace -Operation $job }
if (Compare-Object $before @(Get-IbisFixtureInventory)) { throw 'Synthetic source changed.' }
"Source hashes unchanged. Results retained in $root"
