$projectRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Import-Module (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Force
Import-Module (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Force

Describe 'Juntei Persistence Hunter' {
    BeforeEach {
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0,8))
        $source = "$root\src"
        $out = "$root\out"
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        [void][IO.Directory]::CreateDirectory("$root\tools\Juntei")
        $exe = "$root\tools\Juntei\juntei.exe"
        Set-Content $exe 'fixture'
        $params = @{
            ToolsRoot="$root\tools"; ToolDefinitions=@((Get-Content "$projectRoot\tools\juntei.json" -Raw | ConvertFrom-Json))
            SourceRoot=$source; OutputRoot=$out
        }
    }

    It 'skips an empty source without creating output' {
        $params.SourceRoot = "$root\tools"
        (Invoke-IbisJunteiPersistence @params).Status | Should Be 'Skipped'
        Test-Path $out | Should Be $false
    }

    It 'records a missing tool under working storage' {
        $params.ToolsRoot = "$root\missing"
        $r = Invoke-IbisJunteiPersistence @params
        $r.Status | Should Be 'Failed'
        Test-Path $r.JsonPath | Should Be $true
        Test-Path $r.OutputDirectory | Should Be $false
    }

    It 'publishes an escaped report with a coverage warning and one host prefix' {
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            Set-Content $ArgumentList[4] @('Comp,CheckID,Severity,Path,SignerStatus,ResolutionStatus','PC,test,HIGH,<script>bad(),unsigned,not_collected')
            Set-Content $ArgumentList[-1] @('Comp,CheckID,Status,Detail','PC,test,partial,sparse')
            [pscustomobject]@{ExitCode=0}
        }
        $params.OutputRoot = "$out\PC"
        $r = Invoke-IbisJunteiPersistence @params -Hostname PC
        $r.Status | Should Be 'Completed With Warnings'
        $r.OutputPath | Should Be "$out\PC\Persistence\Juntei\PC-PersistenceHunter.html"
        $html = Get-Content $r.OutputPath -Raw
        $html | Should Match '&lt;script&gt;bad'
        $html | Should Match 'unsigned missing'
        $html | Should Match 'partial 1'
        $html | Should Match 'PC-PersistenceHunter-Coverage.csv'
        $r.Message | Should Match 'Candidates: 1'
    }

    It 'keeps a zero finding report with custom profile and correlation disabled' {
        $profile = "$root\test profile.yaml"
        Set-Content $profile 'fixture'
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            Set-Content $ArgumentList[4] 'Comp,CheckID,Severity,Path'
            [pscustomobject]@{ExitCode=0}
        }
        $r = Invoke-IbisJunteiPersistence @params -ProfilePath $profile -Severity high -Correlation $false -Coverage $false
        $r.Status | Should Be 'Completed'
        $s = Get-Content $r.JsonPath -Raw | ConvertFrom-Json
        $s.CommandLine | Should Match '--no-timeline'
        $s.CommandLine | Should Match '--profile'
        $s.CommandLine | Should Not Match '--coverage'
        $s.CandidateCount | Should Be 0
        $s.ProfileSHA256 | Should Be (Get-FileHash $profile).Hash
    }

    It 'filters a matching all-severity table without running another hunt' {
        $parsed = "$out\Juntei\Parsed"
        [void][IO.Directory]::CreateDirectory("$parsed\PC")
        $id = [guid]::NewGuid().ToString('N')
        Set-Content "$parsed\.ibis-juntei" $id
        Set-Content "$parsed\PC\PersistenceHunter.csv" @('Comp,CheckID,Severity,Path','PC,test,INFO,first','PC,test,HIGH,second')
        Set-Content "$parsed\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"persistence-hunter","Command":["juntei","persistence-hunter","--min-severity","info","-K"],"Status":"succeeded","ExitCode":0,"Output":"./PC/PersistenceHunter.csv"}]}'
        Set-Content "$parsed\manifest.csv" @('Comp,Artifact,Status','PC,persistence-hunter,succeeded')
        $current = [pscustomobject]@{
            ModuleId='juntei'; Status='Completed'; CollectionId=$id; OutputDirectory="$out\Juntei"
            SourceDirectory=$source; SHA256=(Get-FileHash $exe).Hash; Sigma=$true
        }
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture { throw 'Should reuse' }
        $r = Invoke-IbisJunteiPersistence @params -CollectionResult $current -Coverage $false
        $r.Message | Should Match 'Reused current collection'
        (Import-Csv "$out\Persistence\Juntei\PersistenceHunter.csv").Severity | Should Be 'HIGH'
        Assert-MockCalled -ModuleName Ibis.Core Invoke-IbisProcessCapture -Times 0 -Scope It
    }

    It 'quarantines partial tables on crash and records both streams' {
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            Set-Content $ArgumentList[4] 'partial'
            [pscustomobject]@{ExitCode=-1073740791; StandardOutput='out'; StandardError='err'}
        }
        $r = Invoke-IbisJunteiPersistence @params
        $r.Message | Should Match '0xC0000409'
        (Get-Content $r.JsonPath -Raw | ConvertFrom-Json).Diagnostics.Count | Should Be 2
        Test-Path $r.OutputDirectory | Should Be $false
    }
}

Describe 'Juntei IIS integration' {
    $config = Get-IbisConfig -ProjectRoot $projectRoot
    $definition = Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config | Where-Object { $_.id -eq 'juntei' }

    BeforeEach {
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $source = Join-Path $root 'Evidence copy'
        $tools = Join-Path $root 'Tools'
        $output = Join-Path $root 'Output'
        $service = Join-Path $source 'inetpub\logs\LogFiles\W3SVC2'
        $exe = Join-Path $tools 'Juntei\juntei.exe'
        [void][IO.Directory]::CreateDirectory($service)
        [void][IO.Directory]::CreateDirectory((Split-Path $exe))
        $invoke = @{ ToolsRoot = $tools; ToolDefinitions = @($definition); SourceRoot = $source; OutputRoot = $output; Hostname = '' }
    }

    It 'registers an opt-in module and normalises the Windows release binary' {
        ($config.modules | Where-Object { $_.id -eq 'iis-juntei' }).enabledByDefault | Should Be $false
        'juntei-1.3.0-win-x64.zip' -like $definition.assetPattern | Should Be $true
        $candidate = Join-Path $tools 'Juntei\juntei-1.3.0-win-x64.exe'
        Set-Content -LiteralPath $candidate -Value 'synthetic'
        (Test-IbisToolStatus -ToolsRoot $tools -ToolDefinitions @($definition)).Status | Should Be 'Needs Normalization'
        Invoke-IbisToolPostInstall -ToolsRoot $tools -ToolDefinition $definition
        (Test-IbisToolStatus -ToolsRoot $tools -ToolDefinitions @($definition)).Present | Should Be $true
        Test-Path -LiteralPath $exe | Should Be $true
    }

    It 'preserves the installed binary if a staged update lacks Juntei' {
        Set-Content -LiteralPath $exe -Value 'previous'
        Mock -ModuleName Ibis.Core Resolve-IbisToolDownloadUrl { 'https://example.test/juntei-1.3.0-win-x64.zip' }
        Mock -ModuleName Ibis.Core Invoke-IbisDownloadFile { Set-Content -LiteralPath $DestinationPath -Value 'fixture' }
        Mock -ModuleName Ibis.Core Expand-IbisArchive { Set-Content -LiteralPath (Join-Path $DestinationPath 'notes.txt') -Value 'fixture' }
        $reason = ''
        try { Invoke-IbisInstallTool -ToolsRoot $tools -ToolDefinition $definition -ForceReinstall | Out-Null }
        catch { $reason = $_.Exception.Message }
        $reason | Should Match 'Expected one Juntei executable'
        (Get-Content -LiteralPath $exe) | Should Be 'previous'
    }

    It 'does not process empty files or FTP and creates no output on a skip' {
        [IO.File]::WriteAllText((Join-Path $service 'empty.log'), '')
        $ftp = Join-Path $source 'inetpub\logs\LogFiles\FTPSVC1'
        [void][IO.Directory]::CreateDirectory($ftp)
        Set-Content -LiteralPath (Join-Path $ftp 'test.log') -Value 'ftp'
        (Invoke-IbisJunteiIis @invoke).Status | Should Be 'Skipped'
        Test-Path -LiteralPath $output | Should Be $false
    }

    It 'records missing tools for a hidden log and an already selected host folder' {
        $log = Join-Path $service 'hidden.log'
        [IO.File]::WriteAllText($log, 'test')
        [IO.File]::SetAttributes($log, [IO.FileAttributes]::Hidden)
        $invoke.Hostname = 'WEB01'
        $invoke.OutputRoot = Join-Path $output 'WEB01'
        $result = Invoke-IbisJunteiIis @invoke
        $result.OutputDirectory | Should Be (Join-Path $output 'WEB01\IIS\Juntei')
        $result.Status | Should Be 'Failed'
        $result.Message | Should Match 'Download Missing Tools'
        (Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json).Status | Should Be 'Failed'
    }

    It 'leaves earlier Sites results in place when the tool is missing' {
        [IO.File]::WriteAllText((Join-Path $service 'u_ex261212.log'), 'test')
        $sites = Join-Path $output 'IIS\Juntei\Sites'
        [void][IO.Directory]::CreateDirectory($sites)
        Set-Content -LiteralPath (Join-Path $sites '.ibis-juntei') -Value 'earlier'
        Set-Content -LiteralPath (Join-Path $sites 'earlier.csv') -Value 'earlier'
        $result = Invoke-IbisJunteiIis @invoke
        $result.Status | Should Be 'Failed'
        $result.Message | Should Match 'Download Missing Tools'
        Test-Path -LiteralPath (Join-Path $sites 'earlier.csv') | Should Be $true
    }

    It 'discovers a custom configured web log path without requiring IIS config copy-out' {
        $custom = Join-Path $source 'Logs\W3SVC7'
        $configPath = Join-Path $source 'Windows\System32\inetsrv\config'
        [void][IO.Directory]::CreateDirectory($configPath)
        [void][IO.Directory]::CreateDirectory($custom)
        Set-Content -LiteralPath (Join-Path $custom 'custom.log') -Value 'fixture'
        Set-Content -LiteralPath (Join-Path $configPath 'applicationHost.config') -Value '<configuration><system.applicationHost><sites><site name="Example" id="7"><logFile directory="C:\Logs" /></site></sites></system.applicationHost></configuration>'
        $result = Invoke-IbisJunteiIis @invoke
        $result.Message | Should Match 'Download Missing Tools'
    }

    It 'refuses overlapping output before writing to evidence' {
        Set-Content -LiteralPath (Join-Path $service 'a.log') -Value 'fixture'
        $invoke.OutputRoot = Join-Path $source 'output'
        $reason = ''
        try { Invoke-IbisJunteiIis @invoke | Out-Null } catch { $reason = $_.Exception.Message }
        $reason | Should Match 'overlap'
        Test-Path -LiteralPath $invoke.OutputRoot | Should Be $false
    }

    It 'passes the Sigma setting through the GUI runspace and continues after a missing tool' {
        Set-Content -LiteralPath (Join-Path $service 'test.log') -Value 'fixture'
        $selected = @($config.modules | Where-Object { $_.id -in @('iis-juntei', 'boobook') })
        $operation = Start-IbisProcessingRunspace @invoke -ProjectRoot $projectRoot -Modules $selected -JunteiSigma $false
        try {
            $operation.Handle.AsyncWaitHandle.WaitOne(30000) | Should Be $true
            $rows = @($operation.PowerShell.EndInvoke($operation.Handle))
            $rows.Count | Should Be 2
            $rows[0].Result.Status | Should Be 'Failed'
            $summary = Get-Content -LiteralPath $rows[0].Result.JsonPath -Raw | ConvertFrom-Json
            $summary.Sigma | Should Be $false
            $summary.EligibleLocations[0].OutputName | Should Be 'W3SVC2'
            $rows[1].ModuleId | Should Be 'boobook'
        }
        finally { Stop-IbisToolInstallRunspace -Operation $operation }
    }

    It 'keeps paths intact and omits Sigma when disabled' {
        $arguments = @(Get-IbisJunteiIisArgumentList -Directory $source -Destination $output -Sigma $false)
        $arguments -join '|' | Should Be "parse-file|iis|-d|$source|-o|$output|-K"
    }

    It 'fails visibly when only custom rules are advertised and bundled scanning was requested' {
        Set-Content -LiteralPath $exe -Value 'fixture'
        Set-Content -LiteralPath (Join-Path $service 'a.log') -Value 'fixture'
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            [pscustomobject]@{ ExitCode = 0; StandardOutput = '--directory --sigma-rules'; StandardError = '' }
        }
        $result = Invoke-IbisJunteiIis @invoke
        $result.Status | Should Be 'Failed'
        $result.Message | Should Match 'Update Juntei'
    }

    It 'retains crashed output under working, publishes later sites and archives old results on rerun' {
        Set-Content -LiteralPath $exe -Value 'fixture'
        $first = Join-Path $source 'inetpub\logs\LogFiles\W3SVC1'
        [void][IO.Directory]::CreateDirectory($first)
        Set-Content -LiteralPath (Join-Path $first '1.log') -Value 'fixture'
        Set-Content -LiteralPath (Join-Path $service '2.log') -Value 'fixture'
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            if ($ArgumentList -contains '--help') {
                return [pscustomobject]@{ ExitCode = 0; StandardOutput = 'Version 1.3.0 --directory --sigma' }
            }
            $dest = $ArgumentList[5]
            [void][IO.Directory]::CreateDirectory($dest)
            Set-Content -LiteralPath (Join-Path $dest 'IIS-Requests.csv') -Value 'SourceFile,SourceLine','sample.log,2'
            if ($ArgumentList[3] -like '*W3SVC1') {
                return [pscustomobject]@{ ExitCode = -1073740791; StandardOutput = 'detail'; StandardError = 'problem' }
            }
            if ($ArgumentList -contains '--sigma') {
                Set-Content -LiteralPath (Join-Path $dest 'IIS-SigmaAlerts.csv') -Value 'SourceFile,SourceLine'
            }
            [pscustomobject]@{ ExitCode = 0; StandardOutput = ''; StandardError = '' }
        }
        $result = Invoke-IbisJunteiIis @invoke
        $result.Message | Should Match '0xC0000409'
        $result.Status | Should Be 'Completed With Warnings'
        $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
        $summary.Version | Should Be '1.3.0'
        $summary.Services[0].Diagnostics.Count | Should Be 2
        Test-Path -LiteralPath $summary.Services[0].StagingPath | Should Be $true
        $summary.Services[1].CommandLine | Should Match 'sigma'
        $index = Get-Content -LiteralPath $result.OutputPath -Raw
        $index | Should Match 'W3SVC2/IIS-SigmaAlerts.csv'
        $index | Should Not Match 'W3SVC1/IIS-Requests.csv'
        $invoke.SourceRoot = $service
        $second = Invoke-IbisJunteiIis @invoke -Sigma $false
        $second.Status | Should Be 'Completed'
        $saved = Get-Content -LiteralPath $second.JsonPath -Raw | ConvertFrom-Json
        Test-Path -LiteralPath (Join-Path $saved.PreviousSites 'W3SVC2\IIS-SigmaAlerts.csv') | Should Be $true
        Test-Path -LiteralPath (Join-Path $second.OutputDirectory 'Sites\W3SVC2\IIS-SigmaAlerts.csv') | Should Be $false
    }
}

Describe 'Juntei full collection' {
    BeforeEach {
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0,8))
        $source = Join-Path $root 'source'
        $site = Join-Path $source 'inetpub\logs\LogFiles\W3SVC1'
        $tools = Join-Path $root 'tools'
        $out = Join-Path $root 'out'
        [void][IO.Directory]::CreateDirectory($site)
        [void][IO.Directory]::CreateDirectory("$tools\Juntei")
        Set-Content -LiteralPath "$tools\Juntei\juntei.exe" -Value 'fake'
        $tool = Get-Content (Join-Path $projectRoot 'tools\juntei.json') -Raw | ConvertFrom-Json
        $params = @{ SourceRoot = $source; OutputRoot = $out; ToolsRoot = $tools; ToolDefinitions = @($tool); Hostname = '' }
        $log = @('#Software: Microsoft Internet Information Services 10.0','#Fields: date time c-ip cs-method cs-uri-stem sc-status','2026-12-12 08:00:01 192.0.2.1 GET /test 200')
        Set-Content "$site\a.log" $log -Encoding ASCII
    }

    It 'skips an IIS-only tree without creating host output' {
        (Invoke-IbisJunteiCollection @params).Status | Should Be 'Skipped'
        Test-Path $out | Should Be $false
    }

    It 'recognises nested Velociraptor and KAPE sources and records a missing tool' {
        $params.ToolsRoot = "$root\missing"
        foreach ($layout in 'uploads\auto\C%3A','uploads\ntfs\%5C%5C.%5CC%3A','KAPE\C') {
            $params.SourceRoot = Join-Path $source ([guid]::NewGuid().ToString('N'))
            [void][IO.Directory]::CreateDirectory("$($params.SourceRoot)\$layout\Windows\Prefetch")
            $r = Invoke-IbisJunteiCollection @params
            $r.Status | Should Be 'Failed'
            $r.Message | Should Match 'Download Missing Tools'
            Test-Path -LiteralPath $r.JsonPath | Should Be $true
        }
    }

    It 'preserves another program''s Parsed folder' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        [void][IO.Directory]::CreateDirectory("$out\Juntei\Parsed")
        $r = Invoke-IbisJunteiCollection @params
        $r.Message | Should Match 'Unmanaged'
        Test-Path "$out\Juntei\Parsed" | Should Be $true
    }

    It 'leaves the earlier Parsed folder in place when the tool is missing' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        [void][IO.Directory]::CreateDirectory("$out\Juntei\Parsed")
        Set-Content -LiteralPath "$out\Juntei\Parsed\.ibis-juntei" -Value 'earlier'
        Set-Content -LiteralPath "$out\Juntei\Parsed\earlier.csv" -Value 'earlier'
        $params.ToolsRoot = "$root\missing"
        $r = Invoke-IbisJunteiCollection @params
        $r.Status | Should Be 'Failed'
        $r.Message | Should Match 'Download Missing Tools'
        Test-Path "$out\Juntei\Parsed\earlier.csv" | Should Be $true
    }

    It 'keeps a partial manifest and both process streams out of the published tree' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            $stage = $ArgumentList[4]
            [void][IO.Directory]::CreateDirectory($stage)
            Set-Content "$stage\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"mft","Status":"failed","Error":"bad data"}]}'
            Set-Content "$stage\manifest.csv" @('Comp,Artifact,Status','PC,mft,failed')
            [pscustomobject]@{ ExitCode = 1; StandardOutput = 'summary'; StandardError = 'error' }
        }
        $r = Invoke-IbisJunteiCollection @params
        $r.Status | Should Be 'Failed'
        $r.Message | Should Match 'PC/mft'
        $saved = Get-Content -LiteralPath $r.JsonPath -Raw | ConvertFrom-Json
        $saved.Diagnostics.Count | Should Be 2
        Test-Path $saved.StagingPath | Should Be $true
        Test-Path "$out\Juntei\Parsed" | Should Be $false
    }

    It 'reports what Juntei has written while it runs' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            $stage = $ArgumentList[4]
            [void][IO.Directory]::CreateDirectory("$stage\PC")
            Set-Content "$stage\PC\MFT.csv" 'sample'
            [void](& $Heartbeat 750)
            [pscustomobject]@{ ExitCode = 3; StandardOutput = ''; StandardError = '' }
        }
        $progressPath = Join-Path $root 'progress.jsonl'
        $null = Invoke-IbisJunteiCollection @params -ProgressPath $progressPath
        $events = @(Get-Content -LiteralPath $progressPath | ForEach-Object { $_ | ConvertFrom-Json })
        $beat = @($events | Where-Object { $_.Message -like 'Still running after*' })
        $beat.Count | Should Be 1
        $beat[0].Message | Should Be 'Still running after 12m 30s. 1 file(s), 0.0 MiB written so far. Newest: PC\MFT.csv.'
        $beat[0].ToolId | Should Be 'juntei'
    }

    It 'indexes only validated successful tables after a partial run, keeping the failed task log' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            $stage = $ArgumentList[4]
            [void][IO.Directory]::CreateDirectory("$stage\PC")
            Set-Content "$stage\PC\MFT.csv" 'sample'
            Set-Content "$stage\PC\incomplete.csv" 'partial'
            Set-Content "$stage\PC\WindowsSearch-logs.txt" @('private raw log text','Unsupported newer format (SQLite, Windows 11 22H2+): 3')
            Set-Content "$stage\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"mft","Status":"succeeded","ExitCode":0,"Output":"PC/MFT.csv"},{"Comp":"PC","Artifact":"windows-search","Status":"failed","ExitCode":1,"Output":"PC/incomplete.csv","Log":"PC/WindowsSearch-logs.txt"}]}'
            Set-Content "$stage\manifest.csv" @('Comp,Artifact,Status','PC,mft,succeeded','PC,windows-search,failed')
            [pscustomobject]@{ ExitCode = 1; StandardOutput = 'failed'; StandardError = 'error' }
        }
        $r = Invoke-IbisJunteiCollection @params
        $r.Status | Should Be 'Failed'
        $r.Partial | Should Be $true
        $r.CollectionId | Should BeNullOrEmpty
        $r.Requests | Should BeNullOrEmpty
        $r.Message | Should Match '3 Windows Search'
        $r.OutputPath | Should Match '_Working'
        Test-Path "$out\Juntei\Parsed" | Should Be $false
        $page = Get-Content -LiteralPath $r.OutputPath -Raw
        $page | Should Match 'Partial Juntei collection'
        $page | Should Match 'PC/MFT.csv'
        $page | Should Match 'WindowsSearch-logs.txt'
        $page | Should Not Match 'incomplete.csv|private raw log text'
        $entry = [pscustomobject]@{ModuleId='juntei'; ModuleName='Juntei'; Result=$r}
        $index = Write-IbisResultsIndex -ModuleResults @($entry) -HostOutputRoot $out -SourceRoot $source
        $rows = @(Import-Csv $index.CsvPath)
        ($rows | Where-Object Artifact -eq 'MFT.csv').Status | Should Be 'Partial collection'
        ($rows | Where-Object Artifact -eq 'windows-search').Result | Should BeNullOrEmpty
        ($rows | Where-Object Artifact -eq 'windows-search').Note | Should Match 'SQLite'
        (Get-Content $index.HtmlPath -Raw) | Should Not Match 'incomplete.csv|private raw log text'
        (Invoke-IbisJunteiTimeline @params -CollectionResult $r).Status | Should Be 'Skipped'
    }

    It 'does not link an unexplained exit even if successful outputs exist' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            $stage = $ArgumentList[4]
            [void][IO.Directory]::CreateDirectory("$stage\PC")
            Set-Content "$stage\PC\MFT.csv" 'sample'
            Set-Content "$stage\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"mft","Status":"succeeded","ExitCode":0,"Output":"PC/MFT.csv"}]}'
            Set-Content "$stage\manifest.csv" @('Comp,Artifact,Status','PC,mft,succeeded')
            [pscustomobject]@{ ExitCode = 1; StandardOutput = 'unexpected'; StandardError = '' }
        }
        $r = Invoke-IbisJunteiCollection @params
        $r.Status | Should Be 'Failed'
        $r.Partial | Should Be $false
        $r.OutputPath | Should BeNullOrEmpty
    }

    It 'rejects escaping outputs and mismatched manifests' {
        Set-Content "$source\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"x","Status":"succeeded","ExitCode":0,"Output":"../other.csv"}]}'
        Set-Content "$source\manifest.csv" @('Comp,Artifact,Status','PC,x,succeeded')
        { Read-IbisJunteiManifest -Directory $source } | Should Throw 'Invalid Juntei result path'
        Set-Content "$source\manifest.csv" @('Comp,Artifact,Status','PC,x,failed')
        { Read-IbisJunteiManifest -Directory $source } | Should Throw 'inconsistent task'
    }

    It 'reuses verified rotations only and preserves the native folder when Comp differs' {
        [void][IO.Directory]::CreateDirectory("$source\Windows\System32")
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            if ($ArgumentList -contains '--help') { return [pscustomobject]@{ ExitCode = 0; StandardOutput = '--directory --sigma' } }
            if ($ArgumentList[0] -eq 'auto-parse') {
                $stage = $ArgumentList[4]
                [void][IO.Directory]::CreateDirectory("$stage\_3A\NetworkActivity")
                Set-Content "$stage\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"%3A","Hostname":"%3A","OutputDirectory":"_3A"}],"Tasks":[{"Comp":"%3A","Artifact":"iis","Category":"NetworkActivity","Status":"succeeded","ExitCode":0,"Command":["--sigma"],"OutputFiles":["./_3A/NetworkActivity/IIS-Requests.csv","./_3A/NetworkActivity/IIS-SigmaAlerts.csv"]}]}'
                Set-Content "$stage\manifest.csv" @('Comp,Artifact,Status','%3A,iis,succeeded')
                Set-Content "$stage\_3A\NetworkActivity\IIS-Requests.csv" @('Comp,Timestamp,SourceFile,SourceLine,Site','%3A,,./inetpub/logs/LogFiles/W3SVC1/a.log,3,W3SVC1')
                Set-Content "$stage\_3A\NetworkActivity\IIS-SigmaAlerts.csv" 'SourceFile,SourceLine'
            }
            else {
                $stage = $ArgumentList[5]
                [void][IO.Directory]::CreateDirectory($stage)
                Set-Content "$stage\IIS-Requests.csv" @('SourceFile,SourceLine','a.log,3','b.log,3')
                Set-Content "$stage\IIS-SigmaAlerts.csv" 'SourceFile,SourceLine'
            }
            [pscustomobject]@{ ExitCode = 0; StandardOutput = 'Version: 1.3.0'; StandardError = '' }
        }
        $collection = Invoke-IbisJunteiCollection @params
        $collection.Status | Should Be 'Completed'
        (Get-Content $collection.OutputPath -Raw) | Should Match '_3A/NetworkActivity/IIS-Requests.csv'
        $reused = Invoke-IbisJunteiIis @params -CollectionResult $collection
        (Get-Content $reused.OutputPath -Raw) | Should Match 'Collection tables'
        Test-Path "$out\IIS\Juntei\Sites\W3SVC1" | Should Be $false
        Set-Content "$site\b.log" $log -Encoding ASCII
        $fallback = Invoke-IbisJunteiIis @params -CollectionResult $collection
        $fallback.Status | Should Be 'Completed With Warnings'
        Test-Path "$out\IIS\Juntei\Sites\W3SVC1\IIS-Requests.csv" | Should Be $true
        $params.Hostname = 'Different'
        $different = Invoke-IbisJunteiCollection @params
        $different.Status | Should Be 'Completed With Warnings'
        $different.Requests | Should BeNullOrEmpty
    }
}

Describe 'Juntei per-line coverage' {
    BeforeEach {
        $site = Join-Path $TestDrive 'W3SVC1'
        [void][IO.Directory]::CreateDirectory($site)
        $requests = Join-Path $TestDrive 'IIS-Requests.csv'
        $header = 'Comp,Timestamp,SourceFile,SourceLine,Site,Fields'
        $row = '"Example, PC",2026-12-12T08:00:01Z,"./W3SVC1/web,01.log",'
        $data = @(
            '#Software: Microsoft Internet Information Services 10.0'
            '#Fields: date time c-ip cs-method cs-uri-stem sc-status'
            '2026-12-12 08:00:01 192.0.2.1 GET /one 200'
            '#Fields: date time c-ip cs-method cs-uri-stem sc-status cs(User-Agent)'
            '2026-12-12 08:00:02 192.0.2.1 GET /two 200 Example'
        )
        Set-Content -LiteralPath "$site\web,01.log" -Value $data -Encoding ASCII
    }

    It 'handles quoted commas, changing headers and original source line gaps' {
        Set-Content $requests @($header, ($row + '3,W3SVC1,"{""a"":1}"'), ($row + '5,W3SVC1,'))
        & (Get-Module Ibis.Core) {
            param($csv, $root, $folder)
            $coverage = Get-IbisJunteiRequestCoverage $csv $root
            Test-IbisJunteiSiteCoverage $coverage $folder
        } $requests $TestDrive $site | Should Be $true
    }

    It 'rejects duplicates, reordered lines and header lines even with an equal row count' {
        foreach ($pair in @(@(3,3),@(5,3),@(3,4),@(4,5))) {
            Set-Content $requests @($header, ($row + $pair[0] + ',W3SVC1,'), ($row + $pair[1] + ',W3SVC1,'))
            & (Get-Module Ibis.Core) {
                param($csv, $root, $folder)
                $coverage = Get-IbisJunteiRequestCoverage $csv $root
                Test-IbisJunteiSiteCoverage $coverage $folder
            } $requests $TestDrive $site | Should Be $false
        }
    }

    It 'rejects malformed source references and unknown schemas' {
        foreach ($line in 'host,,../outside.log,1,x,','host,,C:\outside.log,1,x,','host,,a.log,0,x,','host,,"broken,3,x,','host,,a.log,3') {
            Set-Content $requests @($header,$line)
            $reason = ''
            try { & (Get-Module Ibis.Core) { param($csv,$root) Get-IbisJunteiRequestCoverage $csv $root } $requests $TestDrive }
            catch { $reason = $_.Exception.Message }
            $reason | Should Match 'IIS'
        }
        Set-Content $requests 'Other,SourceFile,SourceLine'
        { & (Get-Module Ibis.Core) { param($csv,$root) Get-IbisJunteiRequestCoverage $csv $root } $requests $TestDrive } | Should Throw 'header'
    }

    It 'preserves parser success but reports dropped rows from a native IIS task log' {
        [void][IO.Directory]::CreateDirectory("$site\PC")
        Set-Content "$site\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"iis","Status":"succeeded","ExitCode":0,"Output":"./PC/IIS-Requests.csv","Log":"./PC/IIS-logs.txt"}]}'
        Set-Content "$site\manifest.csv" @('Comp,Artifact,Status','PC,iis,succeeded')
        Set-Content "$site\PC\IIS-Requests.csv" $header
        Set-Content "$site\PC\IIS-logs.txt" @('Requests: 10','Malformed rows skipped: 2','Rule matches: 0')
        $report = Read-IbisJunteiManifest -Directory $site -Sigma $false
        $report.Succeeded | Should Be 1
        $report.Tasks[0].IisWarning | Should Match 'Malformed rows skipped: 2'
        Set-Content "$site\PC\IIS-logs.txt" 'Malformed rows skipped: 0'
        (Read-IbisJunteiManifest -Directory $site -Sigma $false).Tasks[0].IisWarning | Should BeNullOrEmpty
    }
}

Describe 'Host results index' {
    BeforeEach {
        $hostRoot = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory("$hostRoot\_Working")
        $path = Join-Path $hostRoot 'prefetch #1 & 2.csv'
        Set-Content -LiteralPath $path -Value 'sensitive row content'
        $entry = [pscustomobject]@{
            ModuleName = 'PECmd <example>'; ModuleId = 'prefetch'
            Result = [pscustomobject]@{ Status = 'Completed'; OutputDirectory = $hostRoot }
            ChangedFiles = @($path)
        }
        $indexArgs = @{
            SourceRoot = "$TestDrive\evidence"; HostOutputRoot = $hostRoot; Hostname = ''
            ModuleResults = @($entry); Modules = @(); SelectedIds = @('prefetch')
        }
    }

    It 'encodes portable links and regenerates only from this run' {
        $index = Write-IbisResultsIndex @indexArgs
        $index.HtmlPath | Should Be "$hostRoot\Ibis-Results.html"
        $html = Get-Content -LiteralPath $index.HtmlPath -Raw
        $html | Should Match 'prefetch%20%231%20%26%202.csv'
        $html | Should Match 'PECmd &lt;example&gt;'
        $html | Should Not Match 'sensitive row content'
        $entry.ChangedFiles = @()
        $index2 = Write-IbisResultsIndex @indexArgs
        $index2.CsvPath | Should Be $index.CsvPath
        (Get-Content -LiteralPath $index.CsvPath -Raw) | Should Not Match 'prefetch #1'
    }

    It 'publishes a fresh matching pair and restores the earlier CSV when HTML is locked' {
        $first = Write-IbisResultsIndex @indexArgs
        $oldHash = (Get-FileHash $first.CsvPath).Hash
        $locked = [IO.File]::Open($first.HtmlPath, 'Open', 'Read', 'Read')
        try {
            $entry.ChangedFiles = @()
            $second = Write-IbisResultsIndex @indexArgs
        }
        finally { $locked.Dispose() }
        $second.Warning | Should Match 'blocked'
        $second.HtmlPath | Should Not Be $first.HtmlPath
        (Get-FileHash $first.CsvPath).Hash | Should Be $oldHash
        (Get-Content $second.HtmlPath -Raw) | Should Match ([regex]::Escape([IO.Path]::GetFileName($second.CsvPath)))
        (Get-Content $second.CsvPath -Raw) | Should Not Match 'prefetch #1'
        (Get-Content $second.HtmlPath -Raw) | Should Not Match 'prefetch #1'
    }

    It 'avoids unrelated documents and neutralises spreadsheet formulas' {
        Set-Content -LiteralPath "$hostRoot\Ibis-Results.csv" -Value 'analyst data'
        $entry.ModuleName = '=test'
        $index = Write-IbisResultsIndex @indexArgs
        (Get-Content -LiteralPath "$hostRoot\Ibis-Results.csv") | Should Be 'analyst data'
        @(Import-Csv -LiteralPath $index.CsvPath)[0].Tool | Should Be "'=test"
    }

    It 'links failed modules to diagnostics only and distinguishes modules not run' {
        $entry.Result.Status = 'Failed'
        $entry | Add-Member NoteProperty FailureSummary "$hostRoot\_Working\failure.json"
        Set-Content -LiteralPath $entry.FailureSummary -Value '{}'
        $indexArgs.Modules = @([pscustomobject]@{id='usb'; name='USB'; status='implemented'},[pscustomobject]@{id='srum'; name='SRUM'; status='implemented'})
        $indexArgs.SelectedIds += 'srum'
        $index = Write-IbisResultsIndex @indexArgs
        $rows = @(Import-Csv -LiteralPath $index.CsvPath)
        $rows[0].Status | Should Be 'Failed'
        $rows[0].Log | Should Be '_Working\failure.json'
        $rows[0].Result | Should BeNullOrEmpty
        $rows.Status -contains 'Not run' | Should Be $true
        $rows.Status -contains 'Not selected' | Should Be $true
    }

    It 'does not create an index for skipped work or link outside the output' {
        $entry.Result.Status = 'Skipped'
        Write-IbisResultsIndex @indexArgs | Should BeNullOrEmpty
        Test-Path "$hostRoot\Ibis-Results.html" | Should Be $false
        $entry.Result.Status = 'Completed'
        $entry.ChangedFiles = @("$TestDrive\outside.csv")
        Set-Content -LiteralPath "$TestDrive\outside.csv" -Value 'unrelated'
        $index = Write-IbisResultsIndex @indexArgs
        (Get-Content $index.HtmlPath -Raw) | Should Not Match 'outside.csv'
    }
}

Describe 'Juntei timeline publication' {
    BeforeEach {
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0,8))
        $parsed = "$root\out\Juntei\Parsed"
        [void][IO.Directory]::CreateDirectory("$parsed\PC")
        [void][IO.Directory]::CreateDirectory("$root\tools\Juntei")
        $exe = "$root\tools\Juntei\juntei.exe"
        Set-Content -LiteralPath $exe -Value 'fixture'
        $id = [guid]::NewGuid().ToString('N')
        Set-Content "$parsed\.ibis-juntei" $id
        Set-Content "$parsed\PC\MFT.csv" 'example'
        Set-Content "$parsed\manifest.json" '{"ManifestVersion":2,"OutputType":"csv","Hosts":[{"Comp":"PC","OutputDirectory":"PC"}],"Tasks":[{"Comp":"PC","Artifact":"mft","Status":"succeeded","ExitCode":0,"Output":"./PC/MFT.csv"}]}'
        Set-Content "$parsed\manifest.csv" @('Comp,Artifact,Status','PC,mft,succeeded')
        $current = [pscustomobject]@{
            ModuleId = 'juntei'; Status = 'Completed'; CollectionId = $id; OutputDirectory = "$root\out\Juntei"
            SourceDirectory = "$root\source"; SHA256 = (Get-FileHash $exe).Hash; Sigma = $true
        }
        $params = @{
            ToolsRoot = "$root\tools"; ToolDefinitions = @((Get-Content "$projectRoot\tools\juntei.json" -Raw | ConvertFrom-Json))
            SourceRoot = "$root\source"; OutputRoot = "$root\out"; CollectionResult = $current
        }
    }

    It 'uses unique eligible tables and checks the actual working volume' {
        $task = [pscustomobject]@{Status='succeeded'; Files=@('PC\MFT.csv','PC\MFT.csv','PC\IIS-Requests.csv','PC\log.txt')}
        $report = [pscustomobject]@{Tasks=@($task)}
        Mock -ModuleName Ibis.Core Get-IbisJunteiFreeBytes { 20GB }
        $check = Get-IbisJunteiTimelineSpace -Directory $parsed -Report $report -ScratchPath 'Z:\scratch'
        $check.TableCount | Should Be 1
        $check.EstimateBytes | Should Be (1GB + 10 * (Get-Item "$parsed\PC\MFT.csv").Length)
        $check.State | Should Be 'Ready'
        Assert-MockCalled -ModuleName Ibis.Core Get-IbisJunteiFreeBytes -Times 1 -ParameterFilter { $Path -eq 'Z:\scratch' }
    }

    It 'skips just the sort when low space is declined or unattended' {
        Mock -ModuleName Ibis.Core Get-IbisJunteiFreeBytes { 0 }
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture { throw 'Should not start' }
        $r = Invoke-IbisJunteiTimeline @params
        $r.Status | Should Be 'Skipped'
        $r = Invoke-IbisJunteiTimeline @params -ConfirmSpace { param($check) $false }
        $r.Status | Should Be 'Skipped'
        $summary = Get-Content $r.JsonPath -Raw | ConvertFrom-Json
        $summary.SpaceCheck.State | Should Be 'Low'
        $summary.SpaceCheck.Decision | Should Be 'Skip'
        Test-Path "$parsed\PC\MFT.csv" | Should Be $true
        Assert-MockCalled -ModuleName Ibis.Core Invoke-IbisProcessCapture -Times 0 -Exactly
    }

    It 'records explicit consent before sorting with unknown free space' {
        Mock -ModuleName Ibis.Core Get-IbisJunteiFreeBytes { return $null }
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            $gzip = [IO.Compression.GZipStream]::new([IO.File]::Create($ArgumentList[4]),[IO.Compression.CompressionMode]::Compress)
            $data = [Text.Encoding]::ASCII.GetBytes('Timestamp,Comp,Artifact,Message')
            try { $gzip.Write($data,0,$data.Length) } finally { $gzip.Dispose() }
            [pscustomobject]@{ ExitCode = 0; StandardOutput = 'Timeline events: 0' }
        }
        $r = Invoke-IbisJunteiTimeline @params -ConfirmSpace { param($check) $check.State -eq 'Unknown' }
        $r.Status | Should Be 'Completed With Warnings'
        $summary = Get-Content $r.JsonPath -Raw | ConvertFrom-Json
        $summary.SpaceCheck.Decision | Should Be 'Override'
        $summary.SpaceCheck.AvailableBytes | Should BeNullOrEmpty
    }

    It 'skips incomplete runs and blocks a replacement collection' {
        $current.Status = 'Failed'
        (Invoke-IbisJunteiTimeline @params).Status | Should Be 'Skipped'
        $current.Status = 'Completed'
        Set-Content "$parsed\.ibis-juntei" 'other'
        (Invoke-IbisJunteiTimeline @params).Message | Should Match 'replaced'
    }

    It 'rejects an executable changed since collection parsing' {
        Set-Content -LiteralPath $exe -Value 'changed'
        (Invoke-IbisJunteiTimeline @params).Message | Should Match 'changed'
    }

    It 'quarantines a crash and records the working directory and full command' {
        Mock -ModuleName Ibis.Core Get-IbisJunteiFreeBytes { 20GB }
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            Set-Content -LiteralPath $ArgumentList[4] -Value 'partial'
            [pscustomobject]@{ ExitCode = -1073740791; StandardOutput = 'stdout'; StandardError = 'stderr' }
        }
        $r = Invoke-IbisJunteiTimeline @params
        $r.Message | Should Match '0xC0000409'
        $summary = Get-Content $r.JsonPath -Raw | ConvertFrom-Json
        $summary.CommandLine | Should Match '--sort'
        $summary.CommandLine | Should Not Match '--include-iis-requests'
        $summary.WorkingDirectory | Should Be $parsed
        $summary.Diagnostics.Count | Should Be 2
        Test-Path $summary.StagingPath | Should Be $true
        Test-Path "$parsed\Juntei-SuperTimeline.csv.gz" | Should Be $false
    }

    It 'does not publish invalid data even with exit code zero' {
        Mock -ModuleName Ibis.Core Get-IbisJunteiFreeBytes { 20GB }
        Mock -ModuleName Ibis.Core Invoke-IbisProcessCapture {
            Set-Content -LiteralPath $ArgumentList[4] -Value 'partial' -Encoding ASCII
            [pscustomobject]@{ ExitCode = 0 }
        }
        $r = Invoke-IbisJunteiTimeline @params
        $r.Status | Should Be 'Failed'
        $r.Message | Should Match 'gzip'
        Test-Path "$parsed\Juntei-SuperTimeline.csv.gz" | Should Be $false
    }
}
