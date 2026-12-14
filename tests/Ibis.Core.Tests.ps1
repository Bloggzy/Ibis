$projectRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Import-Module (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Force
Import-Module (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Force

Describe 'Ibis core configuration' {
    It 'loads the main configuration' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $config.name | Should Be 'Ibis'
        $config.version | Should Be '0.8.7'
    }

    It 'records release history in the changelog' {
        $changelogPath = Join-Path $projectRoot 'CHANGELOG.md'
        Test-Path -LiteralPath $changelogPath -PathType Leaf | Should Be $true

        $changelog = Get-Content -LiteralPath $changelogPath -Raw
        $changelog | Should Match 'v0\.5\.4'
        $changelog | Should Match 'v0\.5\.3'
        $changelog | Should Match 'v0\.5\.2'
        $changelog | Should Match 'v0\.5\.1'
        $changelog | Should Match 'v0\.5\.0'
    }

    It 'saves path settings locally without changing the shared config' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $projectRoot 'config.json') -Destination (Join-Path $tempRoot 'config.json') -Force

        try {
            [void](Save-IbisConfigPathSetting `
                -ProjectRoot $tempRoot `
                -ToolsRoot 'C:\Tools\Saved' `
                -SourceRoot 'E:\Evidence' `
                -OutputRoot 'D:\Output' `
                -CompletionBeepEnabled $false)

            $saved = Get-IbisConfig -ProjectRoot $tempRoot
            $saved.defaultToolsRoot | Should Be 'C:\Tools\Saved'
            $saved.defaultSourceRoot | Should Be 'E:\Evidence'
            $saved.defaultOutputRoot | Should Be 'D:\Output'
            $saved.completionBeepEnabled | Should Be $false
            Test-Path -LiteralPath (Join-Path $tempRoot 'config.local.json') | Should Be $true
            $sharedConfig = Get-Content -LiteralPath (Join-Path $tempRoot 'config.json') -Raw | ConvertFrom-Json
            $sharedConfig.defaultSourceRoot | Should Be 'C:\Source\Evidence'
            $sharedConfig.defaultOutputRoot | Should Be 'C:\Export\Output'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'loads tool definitions' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        ($tools.Count -gt 0) | Should Be $true
    }

    It 'keeps established modules enabled and the new Juntei pass opt-in' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $disabledByDefault = @($config.modules | Where-Object { $_.enabledByDefault -ne $true })

        ($disabledByDefault.id -join ',') | Should Be 'juntei,juntei-timeline,juntei-persistence,iis-juntei'
    }

    It 'provides GUI hover hints for processing modules' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $modulesWithoutHints = @($config.modules | Where-Object { [string]::IsNullOrWhiteSpace([string]$_.hint) })

        $modulesWithoutHints.Count | Should Be 0
    }

    It 'normalizes GUI display text line endings and ANSI escapes' {
        $escape = [string][char]27
        $text = "one`ntwo`rthree${escape}[38;2;255;175;0mfour${escape}[0m"

        $normalized = ConvertTo-IbisGuiDisplayText -Text $text -StripAnsi

        $normalized | Should Be "one`r`ntwo`r`nthreefour"
    }

    It 'checks for the Visual C++ Redistributable prerequisite' {
        $status = Get-IbisVisualCppRedistributableStatus -Architecture 'x64'

        $status.Architecture | Should Be 'x64'
        $status.MicrosoftUrl | Should Match 'latest-supported-vc-redist'
        [string]::IsNullOrWhiteSpace([string]$status.Message) | Should Be $false
        $status.PSObject.Properties.Name -contains 'Present' | Should Be $true
    }

    It 'checks that a fresh background PowerShell runspace can import Ibis core' {
        $readiness = Get-IbisPowerShellReadiness -ProjectRoot $projectRoot

        # The launcher, the entry script, and the two modules.
        $readiness.Files.Count | Should Be 4
        @($readiness.Files | Where-Object { -not $_.Exists }).Count | Should Be 0
        $readiness.BackgroundImport.Passed | Should Be $true
        $readiness.CanStartBackgroundWork | Should Be $true
        $readiness.Status | Should Not Be 'Blocked'
    }

    It 'blocks background work when the Ibis core module is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        try {
            $readiness = Get-IbisPowerShellReadiness -ProjectRoot $tempRoot

            $readiness.Status | Should Be 'Blocked'
            $readiness.CanStartBackgroundWork | Should Be $false
            $readiness.BackgroundImport.ErrorMessage | Should Match 'Ibis core module was not found'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'names modules that completed with warnings instead of counting them as clean' {
        $moduleResults = @(
            [pscustomobject]@{ ModuleId = 'amcache'; ModuleName = 'Amcache'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Completed'; Message = 'ok' } },
            [pscustomobject]@{ ModuleId = 'ntfs-metadata'; ModuleName = 'NTFS Metadata'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Completed With Warnings'; Message = 'Expected CSV was not found.' } },
            [pscustomobject]@{ ModuleId = 'odd'; ModuleName = 'Odd'; ErrorMessage = $null; Result = [pscustomobject]@{ Message = 'no status' } }
        )

        $summary = @(Format-IbisProcessingRunSummary -ModuleResults $moduleResults)
        $text = $summary -join "`n"

        $summary[0] | Should Be 'Processing summary: 1 worked, 2 worked with warnings, 0 failed, 0 skipped.'
        $text | Should Match 'Items with warnings:'
        $text | Should Match 'NTFS Metadata \(Completed With Warnings\): Expected CSV was not found\.'
        $text | Should Match 'Odd \(No status reported\)'
    }

    It 'shows a plain completion popup only when every module worked' {
        $clean = Get-IbisProcessingCompletionNotice -ModuleResults @(
            [pscustomobject]@{ ModuleId = 'a'; ModuleName = 'A'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Completed' } },
            [pscustomobject]@{ ModuleId = 'b'; ModuleName = 'B'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Skipped' } }
        )
        $clean.Icon | Should Be 'Information'
        $clean.Title | Should Be 'Ibis Processing Complete'

        $warned = Get-IbisProcessingCompletionNotice -ModuleResults @(
            [pscustomobject]@{ ModuleId = 'a'; ModuleName = 'A'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Completed With Warnings' } }
        )
        $warned.Icon | Should Be 'Warning'
        $warned.Message | Should Match 'With warnings: A'

        $failed = Get-IbisProcessingCompletionNotice -ModuleResults @(
            [pscustomobject]@{ ModuleId = 'a'; ModuleName = 'A'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Completed' } },
            [pscustomobject]@{ ModuleId = 'srum'; ModuleName = 'SRUM'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Failed' } },
            [pscustomobject]@{ ModuleId = 'x'; ModuleName = 'Chainsaw'; ErrorMessage = 'threw'; Result = $null }
        )
        $failed.Icon | Should Be 'Error'
        $failed.Title | Should Be 'Ibis Processing Finished With Failures'
        $failed.Message | Should Match 'Failed: SRUM, Chainsaw'
        $failed.Message | Should Match '1 worked, 0 with warnings, 2 failed, 0 skipped'
    }

    It 'warns in the completion popup when every module was skipped or nothing reported' {
        $allSkipped = Get-IbisProcessingCompletionNotice -ModuleResults @(
            [pscustomobject]@{ ModuleId = 'a'; ModuleName = 'A'; ErrorMessage = $null; Result = [pscustomobject]@{ Status = 'Skipped' } }
        )
        $allSkipped.Icon | Should Be 'Warning'
        $allSkipped.Message | Should Match 'Every selected module was skipped'

        (Get-IbisProcessingCompletionNotice -ModuleResults @()).Icon | Should Be 'Warning'
    }

    It 'formats processing run summaries with failed module details' {
        $moduleResults = @(
            [pscustomobject]@{
                ModuleId = 'amcache'
                ModuleName = 'Amcache'
                ErrorMessage = $null
                Result = [pscustomobject]@{
                    Status = 'Completed'
                    Message = 'Amcache completed.'
                }
            },
            [pscustomobject]@{
                ModuleId = 'srum'
                ModuleName = 'SRUM'
                ErrorMessage = $null
                Result = [pscustomobject]@{
                    Status = 'Failed'
                    Message = 'SrumECmd failed.'
                    ToolResults = @(
                        [pscustomobject]@{
                            ToolId = 'zimmerman-srumecmd'
                            Status = 'Failed'
                            Message = 'SrumECmd is missing.'
                        },
                        [pscustomobject]@{
                            ToolId = 'srum-dependent-step'
                            Status = 'Skipped'
                            Message = 'Skipped because the required SRUM input was unavailable.'
                        }
                    )
                }
            },
            [pscustomobject]@{
                ModuleId = 'prefetch'
                ModuleName = 'Prefetch'
                ErrorMessage = $null
                Result = [pscustomobject]@{
                    Status = 'Skipped'
                    Message = 'Prefetch folder was not found.'
                }
            }
        )

        $summary = @(Format-IbisProcessingRunSummary -ModuleResults $moduleResults)

        $summary[0] | Should Be 'Processing summary: 1 worked, 0 worked with warnings, 1 failed, 1 skipped.'
        ($summary -join "`n") | Should Match 'SRUM: SrumECmd failed'
        ($summary -join "`n") | Should Match 'Tool zimmerman-srumecmd: SrumECmd is missing'
        ($summary -join "`n") | Should Match 'Skipped items:'
        ($summary -join "`n") | Should Match 'Tool srum-dependent-step: Skipped because the required SRUM input was unavailable'
        ($summary -join "`n") | Should Match 'Prefetch: Prefetch folder was not found'
    }
}

Describe 'Ibis path comparison' {
    It 'exposes exactly one path comparison implementation' {
        $moduleText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw
        ([regex]::Matches($moduleText, 'function Resolve-IbisComparablePath')).Count | Should Be 1
    }

    It 'returns nothing for a blank path' {
        Resolve-IbisComparablePath -Path '' | Should BeNullOrEmpty
        Resolve-IbisComparablePath -Path '   ' | Should BeNullOrEmpty
    }

    It 'compares paths that differ only by case or trailing separator' {
        (Resolve-IbisComparablePath -Path 'C:\DFIR\Tools\') -eq (Resolve-IbisComparablePath -Path 'c:\dfir\tools') | Should Be $true
    }
}

Describe 'Ibis evidence checks' {
    It 'classifies an empty temporary folder as not Windows evidence' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot | Out-Null
        try {
            $result = Test-IbisEvidenceRoot -SourceRoot $tempRoot
            $result.LooksLikeWindowsEvidence | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'detects writable folders inside the evidence source root' {
        $sourceRoot = 'C:\Evidence\Case01'
        $writablePaths = @(
            [pscustomobject]@{ Name = 'Output folder'; Path = 'C:\Evidence\Case01\Ibis-Output' },
            [pscustomobject]@{ Name = 'Tools folder'; Path = 'C:\DFIR\Tools' }
        )

        $result = Test-IbisSourceWriteBoundary -SourceRoot $sourceRoot -WritablePaths $writablePaths

        $result.Passed | Should Be $false
        $result.Violations.Count | Should Be 1
        $result.Violations[0].Name | Should Be 'Output folder'
    }

    It 'does not confuse sibling paths with folders inside the evidence source root' {
        Test-IbisPathInsideRoot -RootPath 'C:\Evidence\Case01' -Path 'C:\Evidence\Case010\Output' | Should Be $false
        Test-IbisPathInsideRoot -RootPath 'C:\Evidence\Case01' -Path 'C:\Evidence\Case01\Output' | Should Be $true
    }
}

Describe 'Ibis tool acquisition guidance' {
    It 'creates guidance for missing tools' {
        $statuses = @(
            [pscustomobject]@{
                Id = 'missing-tool'
                Name = 'Missing Tool'
                Present = $false
                ExpectedPath = 'C:\Tools\Missing\missing.exe'
                DownloadUrl = 'https://example.test/tool.zip'
                ManualUrl = 'https://example.test/manual'
                Notes = 'Test only'
            },
            [pscustomobject]@{
                Id = 'present-tool'
                Name = 'Present Tool'
                Present = $true
                ExpectedPath = 'C:\Tools\Present\present.exe'
                DownloadUrl = 'https://example.test/present.zip'
                ManualUrl = 'https://example.test/present'
                Notes = 'Test only'
            }
        )

        $plan = @(Get-IbisToolAcquisitionPlan -ToolStatuses $statuses)
        $plan.Count | Should Be 1
        $plan[0].Name | Should Be 'Missing Tool'
    }

    It 'formats an empty missing tool guidance plan' {
        Format-IbisToolAcquisitionPlan -AcquisitionPlan @() | Should Be 'All configured tools are present.'
    }
}

Describe 'Ibis progress logging' {
    It 'writes progress events as JSON lines' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $progressPath = Join-Path $tempRoot 'progress.jsonl'

        try {
            Write-IbisProgressEvent `
                -ProgressPath $progressPath `
                -ToolId 'example' `
                -ToolName 'Example Tool' `
                -Stage 'Download' `
                -Message 'Downloading example.zip.' `
                -Index 2 `
                -Total 5 `
                -Status 'Info'

            $line = Get-Content -LiteralPath $progressPath | Select-Object -First 1
            $progressEvent = $line | ConvertFrom-Json

            $progressEvent.ToolId | Should Be 'example'
            $progressEvent.ToolName | Should Be 'Example Tool'
            $progressEvent.Stage | Should Be 'Download'
            $progressEvent.Index | Should Be 2
            $progressEvent.Total | Should Be 5
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }
}

Describe 'Ibis GUI processing runspace' {
    It 'allows processing to start with a blank hostname prefix' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $module = [pscustomobject]@{
            id = 'usb'
            name = 'USB artefacts'
            status = 'implemented'
        }
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        $operation = $null
        try {
            $operation = Start-IbisProcessingRunspace `
                -ProjectRoot $projectRoot `
                -ToolsRoot $tempRoot `
                -ToolDefinitions $tools `
                -Modules @($module) `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname ''

            $operation.Handle.AsyncWaitHandle.WaitOne(30000) | Should Be $true
            $result = @($operation.PowerShell.EndInvoke($operation.Handle))

            $result.Count | Should Be 1
            $result[0].ModuleId | Should Be 'usb'
            $result[0].Result.HostOutputRoot | Should Be $outputRoot
        }
        finally {
            if ($operation) {
                Stop-IbisToolInstallRunspace -Operation $operation
            }
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'does not adopt an extracted hostname during a run when the prefix starts blank' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $modules = @(
            [pscustomobject]@{ id = 'system-summary'; name = 'System summary'; status = 'implemented' },
            [pscustomobject]@{ id = 'usb'; name = 'USB artefacts'; status = 'implemented' }
        )
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Encoding ASCII

        $operation = $null
        try {
            $operation = Start-IbisProcessingRunspace `
                -ProjectRoot $projectRoot `
                -ToolsRoot $tempRoot `
                -ToolDefinitions $tools `
                -Modules $modules `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname ''

            $operation.Handle.AsyncWaitHandle.WaitOne(30000) | Should Be $true
            $result = @($operation.PowerShell.EndInvoke($operation.Handle))

            $result.Count | Should Be 2
            $result[0].Hostname | Should Be ''
            $result[0].OutputRoot | Should Be $outputRoot
            $result[1].Hostname | Should Be ''
            $result[1].OutputRoot | Should Be $outputRoot
        }
        finally {
            if ($operation) {
                Stop-IbisToolInstallRunspace -Operation $operation
            }
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis tool download metadata' {
    It 'has install metadata for each configured tool' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)

        foreach ($tool in $tools) {
            [string]::IsNullOrWhiteSpace($tool.executablePath) | Should Be $false
            [string]::IsNullOrWhiteSpace($tool.downloadUrl) | Should Be $false
            # A tool with a fixed download URL must declare its package type. A
            # latest-release tool may leave it out and let the resolved asset
            # name decide, which is how an upstream archive format change is
            # absorbed without an edit here.
            if ($tool.downloadUrl -ne 'latest-release') {
                [string]::IsNullOrWhiteSpace($tool.packageType) | Should Be $false
            }
            elseif ([string]::IsNullOrWhiteSpace($tool.packageType)) {
                # Every asset name it may match must carry an extension Ibis can
                # unpack, or the install would copy an archive into place.
                $assetPatterns = @(Get-IbisToolAssetPattern -ToolDefinition $tool)
                ($assetPatterns.Count -gt 0) | Should Be $true
                foreach ($assetPattern in $assetPatterns) {
                    Resolve-IbisToolPackageType -ToolDefinition $tool -DownloadUrl ('https://example.test/' + $assetPattern) | Should Not Be 'file'
                }
            }
        }
    }

    It 'has GitHub metadata for latest-release tools' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $latestReleaseTools = @($tools | Where-Object { $_.downloadUrl -eq 'latest-release' })

        $latestReleaseTools.Count | Should Be 7
        foreach ($tool in $latestReleaseTools) {
            [string]::IsNullOrWhiteSpace($tool.githubRepo) | Should Be $false
            [string]::IsNullOrWhiteSpace($tool.assetPattern) | Should Be $false
        }
    }

    It 'resolves direct download URLs without network access' {
        $tool = [pscustomobject]@{
            name = 'Direct Tool'
            downloadUrl = 'https://example.test/direct.zip'
        }

        Resolve-IbisToolDownloadUrl -ToolDefinition $tool | Should Be 'https://example.test/direct.zip'
    }

    It 'calculates expected paths and install directories' {
        $tool = [pscustomobject]@{
            executablePath = 'Example\tool.exe'
            installDirectory = 'Example'
        }

        Get-IbisToolExpectedPath -ToolsRoot 'C:\DFIR\Tools' -ToolDefinition $tool | Should Be 'C:\DFIR\Tools\Example\tool.exe'
        Get-IbisToolInstallDirectory -ToolsRoot 'C:\DFIR\Tools' -ToolDefinition $tool | Should Be 'C:\DFIR\Tools\Example'
    }

    It 'keeps EvtxECmd in its own EZTools subfolder' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $evtx = Get-IbisToolDefinitionById -ToolDefinitions $tools -Id 'zimmerman-evtxecmd'

        $evtx.executablePath | Should Be 'EZTools\net\EvtxECmd\EvtxECmd.exe'
        $evtx.installDirectory | Should Be 'EZTools\net\EvtxECmd'
        Get-IbisToolInstallDirectory -ToolsRoot 'C:\DFIR\Tools' -ToolDefinition $evtx | Should Be 'C:\DFIR\Tools\EZTools\net\EvtxECmd'
    }
}

Describe 'Ibis Defender exclusion metadata' {
    It 'returns an administrator status as a boolean' {
        (Test-IbisIsAdministrator) -is [bool] | Should Be $true
    }

    It 'recommends exclusions for rule-heavy tools' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $recommendations = @(Get-IbisDefenderExclusionRecommendation -ToolsRoot 'C:\DFIR\Tools' -ToolDefinitions $tools)

        $recommendations.Count | Should Be 3
        @($recommendations | Where-Object { $_.Id -eq 'chainsaw' }).Count | Should Be 1
        @($recommendations | Where-Object { $_.Id -eq 'hayabusa' }).Count | Should Be 1
        @($recommendations | Where-Object { $_.Id -eq 'takajo' }).Count | Should Be 1
    }

    It 'calculates recommended exclusion paths from install directories' {
        $tool = [pscustomobject]@{
            id = 'example'
            name = 'Example'
            installDirectory = 'ExampleTool'
            executablePath = 'ExampleTool\example.exe'
            defenderExclusionRecommended = $true
            defenderExclusionReason = 'Test'
        }

        $recommendation = Get-IbisDefenderExclusionRecommendation -ToolsRoot 'C:\DFIR\Tools' -ToolDefinitions @($tool)
        $recommendation.Path | Should Be 'C:\DFIR\Tools\ExampleTool'
    }
}

Describe 'Ibis staged tool installs' {
    It 'detects a partial install when files exist but the executable is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $tool = [pscustomobject]@{
            id = 'example'
            name = 'Example'
            executablePath = 'Example\example.exe'
            installDirectory = 'Example'
        }

        New-Item -ItemType Directory -Path (Join-Path $tempRoot 'Example') | Out-Null
        'partial' | Out-File -LiteralPath (Join-Path $tempRoot 'Example\leftover.txt') -Encoding ASCII

        try {
            $state = Test-IbisToolInstallState -ToolsRoot $tempRoot -ToolDefinition $tool
            $state.Status | Should Be 'Partial'
            $state.Present | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'assesses a single versioned executable as needing normalization' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Hayabusa'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        'versioned' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa-3.10.0-win-x64.exe') -Encoding ASCII
        $tool = [pscustomobject]@{
            id = 'hayabusa'
            name = 'Hayabusa'
            executablePath = 'Hayabusa\hayabusa.exe'
            installDirectory = 'Hayabusa'
            renameExecutablePattern = 'hayabusa*x64.exe'
            renameExecutableTo = 'hayabusa.exe'
        }

        try {
            $assessment = Get-IbisToolInstallAssessment -ToolsRoot $tempRoot -ToolDefinition $tool
            $assessment.Status | Should Be 'Needs Normalization'
            $assessment.VersionedExecutables.Count | Should Be 1
            $assessment.VersionedExecutables[0].Name | Should Be 'hayabusa-3.10.0-win-x64.exe'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'reports multiple versioned executables as ambiguous' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Hayabusa'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        'old' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa-3.9.0-win-x64.exe') -Encoding ASCII
        'new' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa-3.10.0-win-x64.exe') -Encoding ASCII
        $tool = [pscustomobject]@{
            id = 'hayabusa'
            name = 'Hayabusa'
            executablePath = 'Hayabusa\hayabusa.exe'
            installDirectory = 'Hayabusa'
            renameExecutablePattern = 'hayabusa*x64.exe'
            renameExecutableTo = 'hayabusa.exe'
        }

        try {
            (Get-IbisToolInstallAssessment -ToolsRoot $tempRoot -ToolDefinition $tool).Status | Should Be 'Ambiguous Existing Versions'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'creates Defender-sensitive staging under the install directory' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $tool = [pscustomobject]@{
            id = 'chainsaw'
            name = 'Chainsaw'
            executablePath = 'Chainsaw\chainsaw.exe'
            installDirectory = 'Chainsaw'
            defenderExclusionRecommended = $true
        }

        try {
            $workspace = New-IbisToolInstallWorkspace -ToolsRoot $tempRoot -ToolDefinition $tool
            $expectedPrefix = Join-Path $tempRoot 'Chainsaw\_s'
            $workspace.Root.StartsWith($expectedPrefix, [System.StringComparison]::OrdinalIgnoreCase) | Should Be $true
            Test-Path -LiteralPath $workspace.DownloadDirectory | Should Be $true
            Test-Path -LiteralPath $workspace.ExtractDirectory | Should Be $true
            (Split-Path -Path $workspace.DownloadDirectory -Leaf) | Should Be 'd'
            (Split-Path -Path $workspace.ExtractDirectory -Leaf) | Should Be 'x'
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }

    It 'removes only empty legacy and Defender-aware workspace folders' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Hayabusa'
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_s') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_ibis-staging') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_ibis-backup\keep') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot 'rules') -Force | Out-Null
        'rule' | Out-File -LiteralPath (Join-Path $installRoot 'rules\rule.yml') -Encoding ASCII

        try {
            Remove-IbisEmptyToolWorkspaceDirectory -InstallDirectory $installRoot
            Test-Path -LiteralPath (Join-Path $installRoot '_s') | Should Be $false
            Test-Path -LiteralPath (Join-Path $installRoot '_ibis-staging') | Should Be $false
            Test-Path -LiteralPath (Join-Path $installRoot '_ibis-backup') | Should Be $true
            Test-Path -LiteralPath (Join-Path $installRoot 'rules\rule.yml') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'flattens a single archive root folder unless a tool needs directory rename handling' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $extractRoot = Join-Path $tempRoot 'extract'
        $singleRoot = Join-Path $extractRoot 'tool-root'
        New-Item -ItemType Directory -Path $singleRoot -Force | Out-Null

        try {
            $normalTool = [pscustomobject]@{ id = 'normal'; name = 'Normal' }
            Get-IbisToolPublishSource -ExtractDirectory $extractRoot -ToolDefinition $normalTool | Should Be $singleRoot

            $renameTool = [pscustomobject]@{ id = 'rename'; name = 'Rename'; renameExtractedDirectoryFrom = 'tool-root' }
            Get-IbisToolPublishSource -ExtractDirectory $extractRoot -ToolDefinition $renameTool | Should Be $extractRoot
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'backs up only the named tool directory when install directory is the tools root' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path (Join-Path $tempRoot 'RegRipper') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $tempRoot 'OtherTool') -Force | Out-Null
        $tool = [pscustomobject]@{
            id = 'regripper'
            name = 'RegRipper'
            renameExtractedDirectoryTo = 'RegRipper'
        }

        try {
            $backup = Backup-IbisToolInstallDirectory -InstallDirectory $tempRoot -ToolsRoot $tempRoot -ToolDefinition $tool
            Test-Path -LiteralPath (Join-Path $backup 'RegRipper') | Should Be $true
            Test-Path -LiteralPath (Join-Path $tempRoot 'OtherTool') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'publishes staged files into a shared install directory without backing up unrelated tools' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'EZTools\net'
        $stageRoot = Join-Path $tempRoot 'stage'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $stageRoot -Force | Out-Null
        'amcache' | Out-File -LiteralPath (Join-Path $installRoot 'AmcacheParser.exe') -Encoding ASCII
        'appcompat' | Out-File -LiteralPath (Join-Path $stageRoot 'AppCompatCacheParser.exe') -Encoding ASCII

        try {
            $backup = Publish-IbisStagedToolInstall -StagedSourcePath $stageRoot -InstallDirectory $installRoot -ToolsRoot $tempRoot -ToolDefinition ([pscustomobject]@{ id = 'appcompat' })
            $backup | Should Be $null
            Test-Path -LiteralPath (Join-Path $installRoot 'AmcacheParser.exe') | Should Be $true
            Test-Path -LiteralPath (Join-Path $installRoot 'AppCompatCacheParser.exe') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'backs up only conflicting staged items when publishing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'EZTools\net'
        $stageRoot = Join-Path $tempRoot 'stage'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $stageRoot -Force | Out-Null
        'old' | Out-File -LiteralPath (Join-Path $installRoot 'AmcacheParser.exe') -Encoding ASCII
        'new' | Out-File -LiteralPath (Join-Path $stageRoot 'AmcacheParser.exe') -Encoding ASCII

        try {
            $backup = Publish-IbisStagedToolInstall -StagedSourcePath $stageRoot -InstallDirectory $installRoot -ToolsRoot $tempRoot -ToolDefinition ([pscustomobject]@{ id = 'amcache' })
            Test-Path -LiteralPath (Join-Path $backup 'AmcacheParser.exe') | Should Be $true
            (Get-Content -LiteralPath (Join-Path $installRoot 'AmcacheParser.exe')) | Should Be 'new'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'selects rename candidates outside Ibis backup and staging folders' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Chainsaw'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_ibis-backup\old') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_ibis-staging\current') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_s\current') -Force | Out-Null
        'live' | Out-File -LiteralPath (Join-Path $installRoot 'chainsaw_x86_64-pc-windows-msvc.exe') -Encoding ASCII
        'backup' | Out-File -LiteralPath (Join-Path $installRoot '_ibis-backup\old\chainsaw_x86_64-pc-windows-msvc.exe') -Encoding ASCII
        'staging' | Out-File -LiteralPath (Join-Path $installRoot '_ibis-staging\current\chainsaw_x86_64-pc-windows-msvc.exe') -Encoding ASCII
        'workspace' | Out-File -LiteralPath (Join-Path $installRoot '_s\current\chainsaw_x86_64-pc-windows-msvc.exe') -Encoding ASCII

        try {
            $renameCandidates = @(Get-IbisExecutableRenameCandidate -InstallDirectory $installRoot -Pattern 'chainsaw_x86_64-pc-windows-msvc.exe')
            $renameCandidates.Count | Should Be 1
            $renameCandidates[0].FullName | Should Be (Join-Path $installRoot 'chainsaw_x86_64-pc-windows-msvc.exe')
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'renames a selected executable to the expected root executable name' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Chainsaw'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        'live' | Out-File -LiteralPath (Join-Path $installRoot 'chainsaw_x86_64-pc-windows-msvc.exe') -Encoding ASCII
        $tool = [pscustomobject]@{
            id = 'chainsaw'
            name = 'Chainsaw'
            executablePath = 'Chainsaw\chainsaw.exe'
            installDirectory = 'Chainsaw'
            renameExecutablePattern = 'chainsaw_x86_64-pc-windows-msvc.exe'
            renameExecutableTo = 'chainsaw.exe'
        }

        try {
            Invoke-IbisToolPostInstall -ToolsRoot $tempRoot -ToolDefinition $tool
            Test-Path -LiteralPath (Join-Path $installRoot 'chainsaw.exe') | Should Be $true
            Test-Path -LiteralPath (Join-Path $installRoot 'chainsaw_x86_64-pc-windows-msvc.exe') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'renames the executable from the staged release when older versions remain' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Hayabusa'
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
        'old' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa-3.9.0-win-x64.exe') -Encoding ASCII
        'new' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa-3.10.0-win-x64.exe') -Encoding ASCII
        $tool = [pscustomobject]@{
            id = 'hayabusa'
            name = 'Hayabusa'
            executablePath = 'Hayabusa\hayabusa.exe'
            installDirectory = 'Hayabusa'
            renameExecutablePattern = 'hayabusa*x64.exe'
            renameExecutableTo = 'hayabusa.exe'
        }

        try {
            Invoke-IbisToolPostInstall -ToolsRoot $tempRoot -ToolDefinition $tool -PublishedExecutableRelativePath 'hayabusa-3.10.0-win-x64.exe'
            (Get-Content -LiteralPath (Join-Path $installRoot 'hayabusa.exe')) | Should Be 'new'
            Test-Path -LiteralPath (Join-Path $installRoot 'hayabusa-3.9.0-win-x64.exe') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'archives a dedicated tool folder before reinstalling it' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $installRoot = Join-Path $tempRoot 'Hayabusa'
        New-Item -ItemType Directory -Path (Join-Path $installRoot 'rules') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $installRoot '_s\active') -Force | Out-Null
        'old' | Out-File -LiteralPath (Join-Path $installRoot 'hayabusa.exe') -Encoding ASCII
        'rule' | Out-File -LiteralPath (Join-Path $installRoot 'rules\rule.yml') -Encoding ASCII
        'workspace' | Out-File -LiteralPath (Join-Path $installRoot '_s\active\keep.txt') -Encoding ASCII
        $tool = [pscustomobject]@{
            id = 'hayabusa'
            name = 'Hayabusa'
            executablePath = 'Hayabusa\hayabusa.exe'
            installDirectory = 'Hayabusa'
        }

        try {
            $backup = Clear-IbisToolPreviousInstall -ToolsRoot $tempRoot -ToolDefinition $tool
            Test-Path -LiteralPath (Join-Path $backup 'hayabusa.exe') | Should Be $true
            Test-Path -LiteralPath (Join-Path $backup 'rules\rule.yml') | Should Be $true
            Test-Path -LiteralPath (Join-Path $installRoot '_s\active\keep.txt') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis command specs' {
    It 'renders a command line without executing it' {
        $command = New-IbisCommandSpec `
            -ToolId 'example' `
            -FilePath 'C:\Program Files\Tool\tool.exe' `
            -ArgumentList @('-f', 'C:\Evidence Path\file.evtx') `
            -Description 'Test command'

        $line = ConvertTo-IbisCommandLine -CommandSpec $command
        $line | Should Be '"C:\Program Files\Tool\tool.exe" -f "C:\Evidence Path\file.evtx"'
    }

    It 'reports Hayabusa rule update as failed when Hayabusa is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $tool = [pscustomobject]@{
            id = 'hayabusa'
            name = 'Hayabusa'
            executablePath = 'Hayabusa\hayabusa.exe'
        }

        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        try {
            $result = Invoke-IbisHayabusaRuleUpdate -ToolsRoot $tempRoot -ToolDefinitions @($tool)

            $result.ModuleId | Should Be 'hayabusa-rule-update'
            $result.Status | Should Be 'Failed'
            $result.Message | Should Match 'missing'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'captures large stdout and stderr streams without blocking the child process' {
        $hostExe = (Get-Process -Id $PID).Path
        if ([string]::IsNullOrWhiteSpace($hostExe)) {
            $hostExe = (Get-Command powershell.exe).Source
        }
        $script = '$chunk = "x" * 4096; 1..80 | ForEach-Object { [Console]::Out.WriteLine($chunk); [Console]::Error.WriteLine($chunk) }'
        $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($script))

        $result = Invoke-IbisProcessCapture -FilePath $hostExe -ArgumentList @('-NoProfile', '-EncodedCommand', $encoded)

        $result.ExitCode | Should Be 0
        $result.StandardOutput.Length -gt 100000 | Should Be $true
        $result.StandardError.Length -gt 100000 | Should Be $true
    }
}

Describe 'Ibis tool download readiness' {
    It 'is ready when every recommended exclusion is present' {
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @([pscustomobject]@{ Name = 'Hayabusa'; Path = 'C:\T\H'; Status = 'Present'; Present = $true; IsAdministrator = $true; Message = 'x' })

        $readiness.Status | Should Be 'Ready'
        $readiness.ShouldWarn | Should Be $false
    }

    It 'warns when an exclusion is missing' {
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @(
            [pscustomobject]@{ Name = 'Hayabusa'; Path = 'C:\T\H'; Status = 'Missing'; Present = $false; IsAdministrator = $true; Message = 'x' },
            [pscustomobject]@{ Name = 'Chainsaw'; Path = 'C:\T\C'; Status = 'Present'; Present = $true; IsAdministrator = $true; Message = 'x' }
        )

        $readiness.Status | Should Be 'ExclusionsMissing'
        $readiness.ShouldWarn | Should Be $true
        $readiness.MissingCount | Should Be 1
        $readiness.Headline | Should Match '1 of 2'
        ($readiness.Detail -join ' ') | Should Match 'Hayabusa'
    }

    It 'warns that a standard-user check cannot be trusted' {
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @([pscustomobject]@{ Name = 'Hayabusa'; Path = 'C:\T\H'; Status = 'Missing'; Present = $false; IsAdministrator = $false; Message = 'x' })

        $readiness.Status | Should Be 'NotAuthoritative'
        $readiness.ShouldWarn | Should Be $true
        $readiness.Headline | Should Match 'Administrator'
    }

    It 'does not warn when Defender is not the active scanner' {
        # Nothing to exclude, so nagging on every download would be noise.
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @([pscustomobject]@{ Name = 'Hayabusa'; Path = 'C:\T\H'; Status = 'Unavailable'; Present = $false; IsAdministrator = $false; Message = 'x' })

        $readiness.Status | Should Be 'DefenderUnavailable'
        $readiness.ShouldWarn | Should Be $false
    }

    It 'warns when the exclusion check itself failed' {
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @([pscustomobject]@{ Name = 'Hayabusa'; Path = 'C:\T\H'; Status = 'Failed'; Present = $false; IsAdministrator = $true; Message = 'x' })

        $readiness.Status | Should Be 'CheckFailed'
        $readiness.ShouldWarn | Should Be $true
    }

    It 'does not warn when no exclusions are recommended' {
        $readiness = Get-IbisToolDownloadReadiness -ExclusionStatus @()

        $readiness.Status | Should Be 'NoneRecommended'
        $readiness.ShouldWarn | Should Be $false
    }
}

Describe 'Ibis setup step indicators' {
    It 'marks a finished step with a green tick' {
        $indicator = Get-IbisSetupStepIndicator -State 'Ready'

        [int][char]$indicator.Symbol | Should Be 0x2714
        $indicator.Green | Should BeGreaterThan $indicator.Red
    }

    It 'marks a step that needs action with an amber warning' {
        $indicator = Get-IbisSetupStepIndicator -State 'Attention'

        [int][char]$indicator.Symbol | Should Be 0x26A0
        $indicator.Red | Should BeGreaterThan 128
        $indicator.Blue | Should Be 0
    }

    It 'marks a blocked step in red' {
        $indicator = Get-IbisSetupStepIndicator -State 'Blocked'

        [int][char]$indicator.Symbol | Should Be 0x2716
        $indicator.Red | Should BeGreaterThan $indicator.Green
    }

    It 'uses a neutral marker before anything has been checked' {
        $indicator = Get-IbisSetupStepIndicator -State 'Unknown'

        $indicator.State | Should Be 'Unknown'
        $indicator.Red | Should Be $indicator.Green
    }

    It 'builds symbols from code points so Windows PowerShell cannot mangle them' {
        # A .psm1 without a byte order mark is read as ANSI by Windows PowerShell,
        # which would turn a literal tick into nonsense.
        $moduleText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw
        $start = $moduleText.IndexOf('function Get-IbisSetupStepIndicator {')
        $end = $moduleText.IndexOf('function ', $start + 40)
        $body = $moduleText.Substring($start, $end - $start)

        $body | Should Match '\[char\]0x2714'
        $body | Should Match '\[char\]0x26A0'
    }

    It 'returns one symbol character per state' {
        foreach ($state in @('Ready', 'Attention', 'Blocked', 'Unknown')) {
            (Get-IbisSetupStepIndicator -State $state).Symbol.Length | Should Be 1
        }
    }
}

Describe 'Ibis USB artefact tools' {
    It 'gives each USB tool its own folder beneath one USB parent' {
        $parseUsbs = Get-IbisUsbToolOutputDirectory -OutputRoot 'C:\Export' -Hostname 'HOST01' -ToolFolder 'ParseUSBs'
        $boobook = Get-IbisUsbToolOutputDirectory -OutputRoot 'C:\Export' -Hostname 'HOST01' -ToolFolder 'Boobook'

        $parseUsbs | Should Be 'C:\Export\HOST01\USB\ParseUSBs'
        $boobook | Should Be 'C:\Export\HOST01\USB\Boobook'
    }

    It 'writes both USB tools under the same parent as the event log tools do' {
        $usbParent = Split-Path -Path (Get-IbisUsbToolOutputDirectory -OutputRoot 'C:\Export' -Hostname 'HOST01' -ToolFolder 'Boobook') -Parent
        $eventLogParent = Split-Path -Path (Get-IbisEventLogToolOutputDirectory -OutputRoot 'C:\Export' -Hostname 'HOST01' -ToolFolder 'Hayabusa') -Parent

        Split-Path -Path $usbParent -Leaf | Should Be 'USB'
        Split-Path -Path $usbParent -Parent | Should Be (Split-Path -Path $eventLogParent -Parent)
    }

    It 'asks boobook to write into the folder Ibis chose' {
        $arguments = Get-IbisBoobookArgumentList -SourceRoot 'E:\Triage' -OutputDirectory 'C:\Export\HOST01\USB\Boobook' -Hostname 'HOST01'

        $arguments -contains '-in-place' | Should Be $true
        $arguments[($arguments.IndexOf('-output') + 1)] | Should Be 'C:\Export\HOST01\USB\Boobook'
        $arguments[($arguments.IndexOf('-evidence') + 1)] | Should Be 'E:\Triage'
    }

    It 'never asks boobook for a run directory of its own' {
        # -run-id and -in-place contradict each other, and a run directory
        # Ibis did not name would hide the results from the output layout.
        $arguments = Get-IbisBoobookArgumentList -SourceRoot 'E:\Triage' -OutputDirectory 'C:\Out' -Hostname 'HOST01'

        $arguments -contains '-run-id' | Should Be $false
    }

    It 'silences the progress narration, which Ibis redirects' {
        $arguments = Get-IbisBoobookArgumentList -SourceRoot 'E:\Triage' -OutputDirectory 'C:\Out'

        $arguments -contains '-quiet' | Should Be $true
    }

    It 'passes the hostname only when there is one' {
        $named = Get-IbisBoobookArgumentList -SourceRoot 'E:\Triage' -OutputDirectory 'C:\Out' -Hostname 'HOST01'
        $blank = Get-IbisBoobookArgumentList -SourceRoot 'E:\Triage' -OutputDirectory 'C:\Out' -Hostname ''

        $named[($named.IndexOf('-host') + 1)] | Should Be 'HOST01'
        $blank -contains '-host' | Should Be $false
    }

    It 'skips cleanly when the evidence source is not there' {
        $outputRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('ibis-boobook-' + [guid]::NewGuid().ToString('N'))
        try {
            $result = Invoke-IbisBoobookUsbArtifacts -ToolsRoot 'C:\DFIR\Tools' -ToolDefinitions @() -SourceRoot (Join-Path $outputRoot 'missing') -OutputRoot $outputRoot -Hostname 'HOST01'

            $result.ModuleId | Should Be 'boobook'
            $result.Status | Should Be 'Skipped'
        }
        finally {
            if (Test-Path -LiteralPath $outputRoot) { Remove-Item -LiteralPath $outputRoot -Recurse -Force }
        }
    }

    It 'records a failure when boobook is not configured' {
        $outputRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('ibis-boobook-' + [guid]::NewGuid().ToString('N'))
        $sourceRoot = Join-Path $outputRoot 'source'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        try {
            $result = Invoke-IbisBoobookUsbArtifacts -ToolsRoot 'C:\DFIR\Tools' -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'HOST01'

            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            $payload = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $payload.ToolResults[0].Message | Should Match 'not configured'
        }
        finally {
            if (Test-Path -LiteralPath $outputRoot) { Remove-Item -LiteralPath $outputRoot -Recurse -Force }
        }
    }
}

Describe 'Ibis module grouping' {
    $config = Get-IbisConfig -ProjectRoot $projectRoot

    It 'gives every module a group' {
        foreach ($module in $config.modules) {
            [string]::IsNullOrWhiteSpace($module.group) | Should Be $false
        }
    }

    It 'keeps each group together in the file, so run order matches the display' {
        $seen = @()
        $previous = ''
        foreach ($module in $config.modules) {
            $group = Get-IbisModuleGroupName -Module $module
            if ($group -ne $previous) {
                $seen -contains $group | Should Be $false
                $seen += $group
                $previous = $group
            }
        }
    }

    It 'keeps the host artefacts in one group' {
        # Several of these overlap: user artefacts are largely registry hives
        # and SRUM is a system database, so splitting them drew a line that
        # does not exist in the evidence.
        $hostModules = @($config.modules | Where-Object { (Get-IbisModuleGroupName -Module $_) -eq 'System and registry' } | ForEach-Object { $_.id })

        foreach ($id in @('ntfs-metadata', 'srum', 'user-artifacts', 'ual', 'registry', 'amcache')) {
            $hostModules -contains $id | Should Be $true
        }
    }

    It 'reads left to right as host, then event logs, then the rest' {
        $groups = @(@($config.modules | ForEach-Object { Get-IbisModuleGroupName -Module $_ }) | Select-Object -Unique)

        $groups[0] | Should Be 'System and registry'
        $groups[1] | Should Be 'Windows Event Logs'
    }

    It 'groups both USB tools together' {
        $usbModules = @($config.modules | Where-Object { (Get-IbisModuleGroupName -Module $_) -eq 'USB artefacts' })

        @($usbModules | ForEach-Object { $_.id }) -contains 'usb' | Should Be $true
        @($usbModules | ForEach-Object { $_.id }) -contains 'boobook' | Should Be $true
    }

    It 'keeps the tools that depend on another tool in the same group' {
        # Takajo needs Hayabusa and DuckDB needs EvtxECmd. Showing a module
        # apart from the one it depends on invites selecting it alone.
        $byId = @{}
        foreach ($module in $config.modules) { $byId[$module.id] = Get-IbisModuleGroupName -Module $module }

        $byId['takajo'] | Should Be $byId['hayabusa']
        $byId['duckdb-eventlogs'] | Should Be $byId['eventlogs']
    }

    It 'has a dispatch case for every implemented module' {
        # The run used to filter on a hand-written list of module ids, so a
        # new module was dropped from every run until someone remembered it.
        $guiText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Raw
        foreach ($module in @($config.modules | Where-Object { $_.status -eq 'implemented' })) {
            $guiText | Should Match ("'" + [regex]::Escape($module.id) + "' " + [regex]::Escape('{ $result = Invoke-Ibis'))
        }
    }
}

Describe 'Ibis module column layout' {
    It 'balances the columns rather than filling each in turn' {
        # Filling to a quota put six of the nineteen modules below the fold.
        (Split-IbisModuleBlockColumn -BlockRows @(7, 5, 6, 3, 3) -ColumnCount 3) -join ',' | Should Be '0,1,1,2,2'
    }

    It 'settles a tie on the most even spread' {
        # 11,6,3,3 is eleven rows tall whichever way the last three are split.
        # Leaving the event logs a column of their own reads better than
        # filling the middle column and stranding one group on the right.
        (Split-IbisModuleBlockColumn -BlockRows @(11, 6, 3, 3) -ColumnCount 3) -join ',' | Should Be '0,1,2,2'
    }

    It 'never splits a group across two columns' {
        $assignment = @(Split-IbisModuleBlockColumn -BlockRows @(4, 4, 4, 4) -ColumnCount 2)

        $assignment.Count | Should Be 4
        $assignment -join ',' | Should Be '0,0,1,1'
    }

    It 'uses no more columns than it was given' {
        $assignment = @(Split-IbisModuleBlockColumn -BlockRows @(2, 2, 2, 2, 2, 2, 2) -ColumnCount 3)

        (($assignment | Measure-Object -Maximum).Maximum) | Should BeLessThan 3
    }

    It 'copes with one group and with none' {
        (Split-IbisModuleBlockColumn -BlockRows @(4) -ColumnCount 3) -join ',' | Should Be '0'
        @(Split-IbisModuleBlockColumn -BlockRows @() -ColumnCount 3).Count | Should Be 0
    }

    It 'fits every module without scrolling' {
        $guiText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Raw
        $config = Get-IbisConfig -ProjectRoot $projectRoot

        $panelHeight = [int][regex]::Match($guiText, '\$modulePanel\.Size = New-Object System\.Drawing\.Size\(\d+, (\d+)\)').Groups[1].Value
        $rowHeight = [int][regex]::Match($guiText, '\$moduleRowHeight = (\d+)').Groups[1].Value
        $columnCount = [int][regex]::Match($guiText, '\$moduleColumnCount = (\d+)').Groups[1].Value

        $blockRows = @()
        foreach ($group in (@($config.modules | ForEach-Object { Get-IbisModuleGroupName -Module $_ }) | Select-Object -Unique)) {
            $members = @($config.modules | Where-Object { (Get-IbisModuleGroupName -Module $_) -eq $group })
            $blockRows += $members.Count + 1 + [int]($members.id -contains 'iis-juntei')
        }

        $assignment = @(Split-IbisModuleBlockColumn -BlockRows $blockRows -ColumnCount $columnCount)
        $tallest = 0
        for ($column = 0; $column -lt $columnCount; $column++) {
            $rows = 0
            for ($index = 0; $index -lt $blockRows.Count; $index++) {
                if ($assignment[$index] -ne $column) { continue }
                if ($rows -gt 0) { $rows++ }
                $rows += $blockRows[$index]
            }
            if ($rows -gt $tallest) { $tallest = $rows }
        }

        ($tallest * $rowHeight) | Should BeLessThan ($panelHeight + 1)
    }
}

Describe 'Ibis About tab support link' {
    $guiText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Raw

    It 'holds the support address in one place' {
        ([regex]::Matches($guiText, 'buymeacoffee\.com/bloggz')).Count | Should Be 1
        $guiText | Should Match "\`$supportUrl = 'https://buymeacoffee\.com/bloggz'"
    }

    It 'shows the link on the About tab' {
        $guiText | Should Match '\$aboutTab\.Controls\.Add\(\$supportLinkLabel\)'
    }

    It 'opens the address from the link rather than a hard-coded copy' {
        $guiText | Should Match '\$supportLinkLabel\.Tag = \$supportUrl'
        $guiText | Should Match '\$supportLinkLabel\.Add_LinkClicked'
    }

    It 'keeps the link clear of the changelog label' {
        $linkTop = [int][regex]::Match($guiText, '\$supportLinkLabel\.Location = New-Object System\.Drawing\.Point\(\d+, (\d+)\)').Groups[1].Value
        $linkHeight = [int][regex]::Match($guiText, '\$supportLinkLabel\.Size = New-Object System\.Drawing\.Size\(\d+, (\d+)\)').Groups[1].Value
        $changelogTop = [int][regex]::Match($guiText, '\$changelogLabel\.Location = New-Object System\.Drawing\.Point\(\d+, (\d+)\)').Groups[1].Value

        ($linkTop + $linkHeight) | Should BeLessThan $changelogTop
    }
}

Describe 'Ibis setup tab layout' {
    $guiText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Raw

    function Get-IbisTestControlPoint {
        param([string]$Text, [string]$VariableName, [string]$Property)

        $pattern = '\$' + $VariableName + '\.' + $Property + ' = New-Object System\.Drawing\.(?:Point|Size)\((\d+), (\d+)\)'
        $match = [regex]::Match($Text, $pattern)
        if (-not $match.Success) { throw "Could not find $VariableName.$Property" }
        [pscustomobject]@{ X = [int]$match.Groups[1].Value; Y = [int]$match.Groups[2].Value }
    }

    It 'puts the preparation steps in the left column, in order' {
        # The analyst reads left to right, so everything that must happen before
        # tools are downloaded belongs on the left, top to bottom.
        # Nothing else can be done until Ibis itself is allowed to run, so the
        # PowerShell check is the first thing the analyst should see.
        $groups = @('powerShellReadinessGroup', 'defenderActionsGroup', 'longPathsGroup', 'runtimePrereqGroup')
        $previousBottom = 0
        foreach ($group in $groups) {
            $location = Get-IbisTestControlPoint -Text $guiText -VariableName $group -Property 'Location'
            $size = Get-IbisTestControlPoint -Text $guiText -VariableName $group -Property 'Size'

            $location.X | Should Be 12
            ($location.Y -ge $previousBottom) | Should Be $true
            $previousBottom = $location.Y + $size.Y
        }

        # Nothing may run into the tool list below.
        $toolList = Get-IbisTestControlPoint -Text $guiText -VariableName 'toolList' -Property 'Location'
        ($previousBottom -le $toolList.Y) | Should Be $true
    }

    It 'puts tool management in the right column' {
        $tools = Get-IbisTestControlPoint -Text $guiText -VariableName 'toolActionsGroup' -Property 'Location'
        $firstStep = Get-IbisTestControlPoint -Text $guiText -VariableName 'powerShellReadinessGroup' -Property 'Location'

        ($tools.X -gt $firstStep.X) | Should Be $true
        $tools.Y | Should Be $firstStep.Y
    }

    It 'numbers the setup steps so the order is obvious' {
        $guiText | Should Match "PowerShell = '1\. "
        $guiText | Should Match "Defender = '2\. "
        $guiText | Should Match "LongPaths = '3\. "
        $guiText | Should Match "Runtime = '4\. "
        $guiText | Should Match "Tools = '5\. "
    }

    It 'gives every setup step a status symbol' {
        foreach ($group in @('powerShellReadinessGroup', 'defenderActionsGroup', 'longPathsGroup', 'runtimePrereqGroup', 'toolActionsGroup')) {
            $guiText | Should Match ('setSetupStepState \$' + $group)
        }
    }

    It 'checks Defender exclusions before downloading tools' {
        $start = $guiText.IndexOf('$downloadMissingToolsButton.Add_Click(')
        $handler = $guiText.Substring($start, 4000)

        $handler | Should Match 'updateDownloadReadiness'
        $handler | Should Match 'Defender Exclusions Are Not Confirmed'
    }

    It 'decides the tool management step from the tool list, not from Defender alone' {
        # The step 5 tick once copied the Defender state, so it showed green
        # while every Eric Zimmerman tool was missing below the fold.
        $guiText | Should Not Match 'setSetupStepState \$toolActionsGroup \$setupStepTitles\.Tools \$defenderStepState'
        $guiText | Should Match 'Get-IbisToolSetSummary'
    }

    It 'fills the tool list from one place so every refresh is sorted' {
        ([regex]::Matches($guiText, 'New-Object System\.Windows\.Forms\.ListViewItem\(\$status\.Status\)')).Count | Should Be 1
    }

    It 'keeps the tool summary and Defender labels inside the tool management box' {
        $groupSize = Get-IbisTestControlPoint -Text $guiText -VariableName 'toolActionsGroup' -Property 'Size'
        $summaryLocation = Get-IbisTestControlPoint -Text $guiText -VariableName 'toolSetSummaryLabel' -Property 'Location'
        $summarySize = Get-IbisTestControlPoint -Text $guiText -VariableName 'toolSetSummaryLabel' -Property 'Size'
        $readinessLocation = Get-IbisTestControlPoint -Text $guiText -VariableName 'downloadReadinessLabel' -Property 'Location'
        $readinessSize = Get-IbisTestControlPoint -Text $guiText -VariableName 'downloadReadinessLabel' -Property 'Size'

        ($summaryLocation.Y + $summarySize.Y -le $readinessLocation.Y) | Should Be $true
        ($readinessLocation.Y + $readinessSize.Y -le $groupSize.Y) | Should Be $true
    }
}

Describe 'Ibis tool set summary' {
    function New-IbisTestToolStatus {
        param([string]$Name, [string]$Status)
        [pscustomobject]@{ Name = $Name; Status = $Status; Present = ($Status -eq 'Present') }
    }

    It 'lists missing tools first, then incomplete installs, then present tools, keeping file order within each' {
        $statuses = @(
            (New-IbisTestToolStatus -Name 'A' -Status 'Present'),
            (New-IbisTestToolStatus -Name 'B' -Status 'Missing'),
            (New-IbisTestToolStatus -Name 'C' -Status 'Install Incomplete'),
            (New-IbisTestToolStatus -Name 'D' -Status 'Present'),
            (New-IbisTestToolStatus -Name 'E' -Status 'Definition Error'),
            (New-IbisTestToolStatus -Name 'F' -Status 'Missing')
        )

        $summary = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Ready'

        (@($summary.SortedStatuses | ForEach-Object { $_.Name }) -join ',') | Should Be 'B,E,F,C,A,D'
        $summary.MissingCount | Should Be 3
        $summary.IncompleteCount | Should Be 1
        $summary.PresentCount | Should Be 2
    }

    It 'blocks the step when any tool is missing, even with Defender ready' {
        $statuses = @((New-IbisTestToolStatus -Name 'A' -Status 'Present'), (New-IbisTestToolStatus -Name 'B' -Status 'Missing'))

        $summary = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Ready'

        $summary.State | Should Be 'Blocked'
        $summary.StepState | Should Be 'Blocked'
        $summary.Headline | Should Match '^1 of 2 tools missing\.'
        $summary.Headline | Should Match 'Download Missing Tools'
    }

    It 'blocks the step when a tool has files but cannot run, whatever the status is called' {
        # Get-IbisToolInstallAssessment reports Partial, Needs Normalization, and
        # Ambiguous Existing Versions. None of them leaves a runnable tool.
        foreach ($brokenStatus in @('Partial', 'Needs Normalization', 'Ambiguous Existing Versions', 'Install Incomplete')) {
            $statuses = @((New-IbisTestToolStatus -Name 'A' -Status 'Present'), (New-IbisTestToolStatus -Name 'B' -Status $brokenStatus))

            $summary = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Ready'

            $summary.State | Should Be 'Blocked'
            $summary.MissingCount | Should Be 0
            $summary.IncompleteCount | Should Be 1
            $summary.Headline | Should Match '1 tool has files but cannot run'
        }
    }

    It 'never counts a present tool with leftover versioned files as a problem' {
        $statuses = @([pscustomobject]@{ Name = 'A'; Status = 'Present with legacy files'; Present = $true })

        $summary = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Ready'

        $summary.State | Should Be 'Ready'
    }

    It 'is ready only when every tool is present and Defender is ready' {
        $statuses = @((New-IbisTestToolStatus -Name 'A' -Status 'Present'), (New-IbisTestToolStatus -Name 'B' -Status 'Present'))

        $ready = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Ready'
        $ready.State | Should Be 'Ready'
        $ready.StepState | Should Be 'Ready'
        $ready.Headline | Should Be 'All 2 tools present.'

        $defenderPending = Get-IbisToolSetSummary -ToolStatuses $statuses -DefenderState 'Attention'
        $defenderPending.State | Should Be 'Ready'
        $defenderPending.StepState | Should Be 'Attention'
    }

    It 'blocks the step when no tool definitions were loaded' {
        $summary = Get-IbisToolSetSummary -ToolStatuses @() -DefenderState 'Ready'

        $summary.State | Should Be 'Blocked'
        @($summary.SortedStatuses).Count | Should Be 0
    }
}

Describe 'Ibis Hayabusa version handling' {
    $v4Help = "Hayabusa v4.0.0 - Black Hat USA Arsenal 2026 Release`n`nCommands:`n  computer-metrics         Output the total number of events`n  dfir-timeline            Create a DFIR timeline`n  update-rules             Update to the latest rules"
    $v3Help = "Hayabusa v3.10.0 - Independence Day Release`n`nCommands:`n  csv-timeline             Save the timeline in CSV format`n  json-timeline            Save the timeline in JSON format`n  update-rules             Update to the latest rules"

    It 'detects the Hayabusa 4 command set' {
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $v4Help

        $capability.Version | Should Be '4.0.0'
        $capability.TimelineCommand | Should Be 'dfir-timeline'
        $capability.UsesOutputType | Should Be $true
    }

    It 'detects the Hayabusa 3 command set' {
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $v3Help

        $capability.Version | Should Be '3.10.0'
        $capability.TimelineCommand | Should Be 'csv-timeline'
        $capability.UsesOutputType | Should Be $false
    }

    It 'assumes the current command set when the help text is unusable' {
        # Ibis installs the latest release, so the newer layout is the safer guess.
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText 'nonsense'

        $capability.TimelineCommand | Should Be 'dfir-timeline'
        $capability.DetectionMethod | Should Match 'Assumed'
    }

    It 'builds Hayabusa 4 timeline arguments' {
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $v4Help

        $csv = (Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'csv' -SourceDirectory 'D:\evtx' -OutputPath 'D:\out.csv') -join ' '
        $csv | Should Be 'dfir-timeline -d D:\evtx -t csv --iso-8601 -o D:\out.csv -w -C'

        $jsonl = (Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'jsonl' -SourceDirectory 'D:\evtx' -OutputPath 'D:\out.jsonl') -join ' '
        $jsonl | Should Be 'dfir-timeline -d D:\evtx -t jsonl -U -w -p super-verbose -o D:\out.jsonl -C'
    }

    It 'builds Hayabusa 3 timeline arguments' {
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $v3Help

        $csv = (Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'csv' -SourceDirectory 'D:\evtx' -OutputPath 'D:\out.csv') -join ' '
        $csv | Should Be 'csv-timeline -d D:\evtx --ISO-8601 -o D:\out.csv -w -C'

        $jsonl = (Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'jsonl' -SourceDirectory 'D:\evtx' -OutputPath 'D:\out.jsonl') -join ' '
        $jsonl | Should Be 'json-timeline -d D:\evtx -U -w -p super-verbose -L -o D:\out.jsonl -C'
    }

    It 'keeps the channel filter on for both timelines' {
        # -a and -A both turn the channel filter off, so Hayabusa opens every log
        # in the folder. On a real triage collection that made Hayabusa 4.2.0
        # open Kernel-PnP%4Configuration.evtx, request a single 10 GiB
        # allocation and abort, losing the whole JSONL timeline. Tested by hand:
        # with -A alone it still crashed; with neither it finished.
        foreach ($helpText in @($v4Help, $v3Help)) {
            $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $helpText
            foreach ($format in @('csv', 'jsonl')) {
                $arguments = @(Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format $format -SourceDirectory 'D:\evtx' -OutputPath 'D:\out')
                foreach ($flag in @('-a', '--scan-all-evtx-files', '-A', '--enable-all-rules')) {
                    ($arguments -ccontains $flag) | Should Be $false
                }
            }
        }
    }

    It 'does not carve records from slack space' {
        # Hayabusa leaves -x off by default and the CSV pass never used it.
        # Carving is a by-hand step for cleared logs.
        foreach ($helpText in @($v4Help, $v3Help)) {
            $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $helpText
            foreach ($format in @('csv', 'jsonl')) {
                $arguments = @(Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format $format -SourceDirectory 'D:\evtx' -OutputPath 'D:\out')
                ($arguments -ccontains '-x') | Should Be $false
                ($arguments -contains '--recover-records') | Should Be $false
            }
        }
    }

    It 'always overwrites an existing timeline' {
        # Without -C Hayabusa refuses to write, still exits 0, and leaves the old
        # timeline in place, which Ibis would report as a successful run.
        foreach ($helpText in @($v4Help, $v3Help)) {
            $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $helpText
            foreach ($format in @('csv', 'jsonl')) {
                $arguments = Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format $format -SourceDirectory 'D:\evtx' -OutputPath 'D:\out'
                ($arguments -contains '-C') | Should Be $true
            }
        }
    }

    It 'honours a custom output profile' {
        $capability = Get-IbisHayabusaCapability -HayabusaPath 'C:\Tools\hayabusa.exe' -HelpText $v4Help
        $arguments = Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'jsonl' -SourceDirectory 'D:\evtx' -OutputPath 'D:\out.jsonl' -OutputProfile 'verbose'

        ($arguments -join ' ') | Should Match '-p verbose'
    }

    It 'no longer hard-codes a single timeline command' {
        $moduleText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw
        $start = $moduleText.IndexOf('function Invoke-IbisHayabusaEventLogs {')
        $end = $moduleText.IndexOf('function ', $start + 40)
        $moduleBody = $moduleText.Substring($start, $end - $start)

        $moduleBody | Should Match 'Get-IbisHayabusaTimelineArgumentList'
        $moduleBody | Should Not Match "'csv-timeline'"
        $moduleBody | Should Not Match "'json-timeline'"
    }
}

Describe 'Ibis processing module dispatch' {
    $guiPath = Join-Path $projectRoot 'modules\Ibis.Gui.psm1'
    $guiText = Get-Content -LiteralPath $guiPath -Raw

    It 'calls each processing module from exactly one place' {
        # The GUI once carried a second, unreachable dispatch chain behind a bare
        # return. Editing it had no effect, which is a trap worth keeping shut.
        $moduleFunctions = @(
            'Invoke-IbisSystemSummary',
            'Invoke-IbisVelociraptorResultsCopy',
            'Invoke-IbisWindowsRegistryHives',
            'Invoke-IbisAmcache',
            'Invoke-IbisAppCompatCache',
            'Invoke-IbisPrefetch',
            'Invoke-IbisNtfsMetadata',
            'Invoke-IbisSrum',
            'Invoke-IbisUserArtifacts',
            'Invoke-IbisEvtxECmdEventLogs',
            'Invoke-IbisDuckDbEventLogSummary',
            'Invoke-IbisHayabusaEventLogs',
            'Invoke-IbisTakajoEventLogs',
            'Invoke-IbisChainsawEventLogs',
            'Invoke-IbisUserAccessLogsSum',
            'Invoke-IbisBrowsingHistoryView',
            'Invoke-IbisForensicWebHistory',
            'Invoke-IbisParseUsbArtifacts',
            'Invoke-IbisBoobookUsbArtifacts'
        )

        $duplicated = @()
        foreach ($moduleFunction in $moduleFunctions) {
            $count = ([regex]::Matches($guiText, [regex]::Escape($moduleFunction))).Count
            if ($count -ne 1) { $duplicated += ('{0} ({1})' -f $moduleFunction, $count) }
        }

        ($duplicated -join ', ') | Should Be ''
    }

    It 'has no statements stranded after a bare return' {
        $guiText | Should Not Match '(?m)^\s+return\s*\r?\n\s*\r?\n\s+try \{'
    }
}

Describe 'Ibis module failure summaries' {
    It 'writes a failure summary when a module throws' {
        $outputRoot = Join-Path $TestDrive 'failure-output'
        New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null

        $errorRecord = $null
        try { throw 'MFTECmd could not read the volume.' } catch { $errorRecord = $_ }

        $path = Write-IbisModuleFailureSummary -OutputRoot $outputRoot -ModuleId 'ntfs-metadata' -ModuleName 'NTFS metadata' -Hostname 'HOST1' -ErrorRecord $errorRecord -Context @{ SourceRoot = 'C:\Source' }

        $path | Should Not BeNullOrEmpty
        Test-Path -LiteralPath $path | Should Be $true
        (Split-Path -Path $path -Leaf) | Should Be 'HOST1-ntfs-metadata-Failure.json'
        (Split-Path -Path (Split-Path -Path $path -Parent) -Leaf) | Should Be '_Ibis-Failures'

        $payload = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        $payload.ModuleId | Should Be 'ntfs-metadata'
        $payload.ModuleName | Should Be 'NTFS metadata'
        $payload.Status | Should Be 'Failed'
        $payload.Message | Should Match 'could not read the volume'
        $payload.ScriptStackTrace | Should Not BeNullOrEmpty
        $payload.Context.SourceRoot | Should Be 'C:\Source'
    }

    It 'falls back to the module id when no name is supplied' {
        $outputRoot = Join-Path $TestDrive 'failure-noname'
        New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null

        $path = Write-IbisModuleFailureSummary -OutputRoot $outputRoot -ModuleId 'usb' -Message 'Staging failed.'
        $payload = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json

        $payload.ModuleName | Should Be 'usb'
        $payload.Message | Should Be 'Staging failed.'
        (Split-Path -Path $path -Leaf) | Should Be 'usb-Failure.json'
    }

    It 'records a message even when the error carried none' {
        $outputRoot = Join-Path $TestDrive 'failure-blank'
        New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null

        $path = Write-IbisModuleFailureSummary -OutputRoot $outputRoot -ModuleId 'srum'
        $payload = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json

        $payload.Message | Should Be 'The module failed without reporting a message.'
    }

    It 'returns nothing rather than throwing when the output root is blank' {
        # The recorder runs from inside a catch block, so it must never raise a
        # second error and take down the rest of the module run.
        Write-IbisModuleFailureSummary -OutputRoot '' -ModuleId 'srum' | Should BeNullOrEmpty
    }

    It 'places failures in a predictable folder beside the results' {
        (Split-Path -Path (Get-IbisModuleFailureDirectory -OutputRoot 'C:\Export\HOST1') -Leaf) | Should Be '_Ibis-Failures'
    }

    It 'records a failure summary from the processing runspace' {
        $guiText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Gui.psm1') -Raw
        $guiText | Should Match 'Write-IbisModuleFailureSummary'
    }
}

Describe 'Ibis tool error reporting' {
    It 'returns nothing for empty stderr' {
        Get-IbisToolErrorExcerpt -StandardError '' | Should Be ''
        Get-IbisToolErrorExcerpt -StandardError $null | Should Be ''
    }

    It 'keeps the last meaningful lines rather than the banner' {
        $stderr = "Started the command`n`nCounting lines`noserrors.nim(92) raiseOSError`nError: unhandled exception: The handle is invalid.`n [OSError]"
        $excerpt = Get-IbisToolErrorExcerpt -StandardError $stderr

        $excerpt | Should Match 'The handle is invalid'
        $excerpt | Should Not Match 'Started the command'
    }

    It 'truncates a very long excerpt' {
        $excerpt = Get-IbisToolErrorExcerpt -StandardError ('x' * 900) -MaximumLength 50
        $excerpt.Length | Should Be 53
        $excerpt | Should Match '\.\.\.$'
    }

    It 'writes tool stderr into the working directory' {
        $workingDirectory = Join-Path $TestDrive 'takajo-working'
        $result = [pscustomobject]@{ StandardError = 'Error: unhandled exception' }
        $path = Save-IbisTakajoStandardError -WorkingDirectory $workingDirectory -Hostname 'HOST1' -Mode 'stack-users' -ProcessResult $result

        $path | Should Not BeNullOrEmpty
        Test-Path -LiteralPath $path | Should Be $true
        (Split-Path -Path $path -Leaf) | Should Be 'HOST1-Takajo-stack-users.stderr.txt'
        (Get-Content -LiteralPath $path -Raw) | Should Match 'unhandled exception'
    }

    It 'writes no stderr file when the tool was quiet' {
        $workingDirectory = Join-Path $TestDrive 'takajo-quiet'
        $result = [pscustomobject]@{ StandardError = '' }
        $path = Save-IbisTakajoStandardError -WorkingDirectory $workingDirectory -Hostname 'HOST1' -Mode 'automagic' -ProcessResult $result

        $path | Should BeNullOrEmpty
        Test-Path -LiteralPath $workingDirectory | Should Be $false
    }

    It 'asks Takajo to skip the progress bar by long option name' {
        # Takajo maps '-s' to skipProgressBar for most stack commands but to
        # sourceUsers for stack-users, where the progress bar then crashes under a
        # redirected console.
        $moduleText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw
        $takajoStart = $moduleText.IndexOf('function Invoke-IbisTakajoEventLogs {')
        $takajoEnd = $moduleText.IndexOf('function ', $takajoStart + 40)
        $takajoText = $moduleText.Substring($takajoStart, $takajoEnd - $takajoStart)

        $takajoText | Should Match '--skipProgressBar'
        $takajoText | Should Not Match ", '-s'"
    }
}

Describe 'Ibis external process control' {
    $powerShellPath = (Get-Process -Id $PID).Path
    if ([string]::IsNullOrWhiteSpace($powerShellPath)) { $powerShellPath = 'powershell.exe' }

    AfterEach {
        Clear-IbisProcessCancellationCheck
    }

    It 'reports no cancellation when no check is registered' {
        Clear-IbisProcessCancellationCheck
        Test-IbisProcessCancellationRequested | Should Be $false
    }

    It 'uses a registered cancellation check' {
        Set-IbisProcessCancellationCheck -ScriptBlock { $true }
        Test-IbisProcessCancellationRequested | Should Be $true
    }

    It 'treats a broken cancellation check as no cancellation' {
        Set-IbisProcessCancellationCheck -ScriptBlock { throw 'control file unreadable' }
        Test-IbisProcessCancellationRequested | Should Be $false
    }

    It 'resolves a cancellation check that calls back into the caller scope' {
        # The processing runspace registers a scriptblock that calls its own
        # Get-IbisProcessingControlState. Ibis invokes it from inside the module,
        # so the scriptblock must still resolve commands from where it was defined.
        function Get-IbisTestControlStateProbe { 'CancelRequested' }
        Set-IbisProcessCancellationCheck -ScriptBlock { (Get-IbisTestControlStateProbe) -eq 'CancelRequested' }

        Test-IbisProcessCancellationRequested | Should Be $true
    }

    It 'stops a long running tool when the timeout is reached' {
        $started = Get-Date
        $result = Invoke-IbisProcessCapture -FilePath $powerShellPath -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 60') -TimeoutSeconds 2
        $elapsed = ((Get-Date) - $started).TotalSeconds

        $result.TimedOut | Should Be $true
        $result.Cancelled | Should Be $false
        $elapsed | Should BeLessThan 40
        $result.StandardError | Should Match 'exceeded the configured timeout'
    }

    It 'stops a running tool when the analyst cancels the run' {
        Set-IbisProcessCancellationCheck -ScriptBlock { $true }
        $started = Get-Date
        $result = Invoke-IbisProcessCapture -FilePath $powerShellPath -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 60')
        $elapsed = ((Get-Date) - $started).TotalSeconds

        $result.Cancelled | Should Be $true
        $result.TimedOut | Should Be $false
        $elapsed | Should BeLessThan 40
        $result.StandardError | Should Match 'analyst cancelled the run'
    }

    It 'leaves a normally completing tool untouched' {
        $result = Invoke-IbisProcessCapture -FilePath $powerShellPath -ArgumentList @('-NoProfile', '-Command', 'Write-Output ibis-ok') -TimeoutSeconds 120

        $result.ExitCode | Should Be 0
        $result.TimedOut | Should Be $false
        $result.Cancelled | Should Be $false
        $result.StandardOutput.Trim() | Should Be 'ibis-ok'
    }
}

Describe 'Ibis system summary' {
    It 'marks the system summary module as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $module = $config.modules | Where-Object { $_.id -eq 'system-summary' } | Select-Object -First 1

        $module.status | Should Be 'implemented'
    }

    It 'resolves host output roots without duplicating the hostname' {
        Get-IbisHostOutputRoot -OutputRoot 'C:\Export' -Hostname 'TESTHOST' | Should Be 'C:\Export\TESTHOST'
        Get-IbisHostOutputRoot -OutputRoot 'C:\Export\TESTHOST' -Hostname 'TESTHOST' | Should Be 'C:\Export\TESTHOST'
        Get-IbisHostOutputRoot -OutputRoot 'C:\Export\TESTHOST\' -Hostname 'TESTHOST' | Should Be 'C:\Export\TESTHOST'
    }

    It 'does not add a host folder or filename prefix when hostname is blank' {
        Get-IbisHostOutputRoot -OutputRoot 'C:\Export' -Hostname '' | Should Be 'C:\Export'
        New-IbisHostPrefixedFileName -Hostname '' -Suffix 'Tool-Output.csv' | Should Be 'Tool-Output.csv'
    }

    It 'calculates standard offline registry hive paths' {
        Get-IbisSystemHivePath -SourceRoot 'E:\Evidence' -HiveName 'SYSTEM' | Should Be 'E:\Evidence\Windows\System32\config\SYSTEM'
        Get-IbisSystemHivePath -SourceRoot 'E:\Evidence' -HiveName 'SOFTWARE' | Should Be 'E:\Evidence\Windows\System32\config\SOFTWARE'
    }

    It 'parses RegRipper plugin output into a summary' {
        $summary = ConvertFrom-IbisSystemSummaryRegRipperOutput `
            -CompNameOutput @('ComputerName    =    TESTHOST') `
            -WinVerOutput @(
                'ProductName    Windows 10 Pro',
                'BuildLab    22631.ni_release.220506-1250',
                'InstallDate    2024-01-02 03:04:05Z'
            ) `
            -IpsOutput @(
                'Header',
                'IPAddress    Domain',
                '10.0.0.5    example.local',
                '192.168.1.10    lab.local'
            ) `
            -ShutdownOutput @('LastWrite time: 2024-02-03 04:05:06Z') `
            -TimeZoneOutput @('TimeZoneKeyName->AUS Eastern Standard Time')

        $summary.HostName | Should Be 'TESTHOST'
        $summary.OperatingSystem | Should Match 'Windows 10 Pro'
        $summary.OperatingSystem | Should Match '22631'
        $summary.InstallDate | Should Be '2024-01-02 03:04:05Z'
        $summary.LastShutdown | Should Be '2024-02-03 04:05:06Z'
        $summary.TimeZone | Should Be 'AUS Eastern Standard Time'
        $summary.IpAddressSummary.Count | Should Be 2
    }

    It 'formats a concise text summary' {
        $summary = [pscustomobject]@{
            HostName = 'TESTHOST'
            OperatingSystem = 'Windows 10 Pro (Build: 19045)'
            TimeZone = 'W. Australia Standard Time'
            InstallDate = '2024-01-02 03:04:05Z'
            LastShutdown = '2024-02-03 04:05:06Z'
            IpAddressSummary = @('10.0.0.5 example.local')
        }

        $text = Format-IbisSystemSummaryText -Summary $summary

        $text | Should Match 'System Information'
        $text | Should Match 'Host name: TESTHOST'
        $text | Should Match 'Operating system: Windows 10 Pro'
        $text | Should Match 'IP Address\(es\) / Domain\(s\):'
    }

    It 'skips a RegRipper plugin when the hive is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $ripPath = Join-Path $tempRoot 'RegRipper\rip.exe'
        $outputPath = Join-Path $tempRoot 'out\compname.txt'
        $tool = [pscustomobject]@{
            id = 'regripper'
            name = 'RegRipper'
            executablePath = 'RegRipper\rip.exe'
        }

        New-Item -ItemType Directory -Path (Split-Path -Path $ripPath -Parent) -Force | Out-Null
        'fake' | Out-File -LiteralPath $ripPath -Encoding ASCII

        try {
            $result = Invoke-IbisRegRipperPlugin `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @($tool) `
                -HivePath (Join-Path $tempRoot 'missing-SYSTEM') `
                -Plugin 'compname' `
                -OutputPath $outputPath

            $result.Status | Should Be 'Skipped'
            Test-Path -LiteralPath $outputPath | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'extracts hostname status from the RegRipper compname module path' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $ripPath = Join-Path $tempRoot 'RegRipper\rip.exe'
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $tool = [pscustomobject]@{
            id = 'regripper'
            name = 'RegRipper'
            executablePath = 'RegRipper\rip.exe'
        }

        New-Item -ItemType Directory -Path (Split-Path -Path $ripPath -Parent) -Force | Out-Null
        'fake' | Out-File -LiteralPath $ripPath -Encoding ASCII

        try {
            $result = Invoke-IbisExtractHostName `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @($tool) `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'HOST'

            $result.ModuleId | Should Be 'extract-hostname'
            $result.Status | Should Be 'Skipped'
            $result.HostName | Should Be 'Unknown'
            $result.HostOutputRoot | Should Be (Join-Path $outputRoot 'HOST')
            $result.SystemHive | Should Be (Join-Path $sourceRoot 'Windows\System32\config\SYSTEM')
            $result.OutputPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'writes system summary directly under the output root when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisSystemSummary `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname ''

            $result.HostOutputRoot | Should Be $outputRoot
            $result.OutputPath | Should Be (Join-Path $outputRoot 'System-Summary\RR-System-Summary.txt')
            Test-Path -LiteralPath $result.OutputPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis Windows Registry hives' {
    It 'marks the registry module as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $module = $config.modules | Where-Object { $_.id -eq 'registry' } | Select-Object -First 1

        $module.status | Should Be 'implemented'
    }

    It 'uses the standard Windows system hive set' {
        $hives = @(Get-IbisWindowsRegistryHiveName)

        $hives -join ',' | Should Be 'SAM,SECURITY,SOFTWARE,SYSTEM'
    }

    It 'copies a hive and its transaction logs into the processing cache' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $cacheRoot = Join-Path $tempRoot 'Cache'
        $sourceHive = Join-Path $hiveRoot 'SYSTEM'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'hive' | Out-File -LiteralPath $sourceHive -Encoding ASCII
        'log1' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM.LOG1') -Encoding ASCII
        'log2' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM.LOG2') -Encoding ASCII

        try {
            $result = Copy-IbisRegistryHiveToCache -SourceHivePath $sourceHive -CacheDirectory $cacheRoot

            Test-Path -LiteralPath (Join-Path $cacheRoot 'SYSTEM') | Should Be $true
            Test-Path -LiteralPath (Join-Path $cacheRoot 'SYSTEM.LOG1') | Should Be $true
            Test-Path -LiteralPath (Join-Path $cacheRoot 'SYSTEM.LOG2') | Should Be $true
            $result.TransactionLogCount | Should Be 2
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'stages ParseUSBs registry files without changing the evidence copies' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $stagingRoot = Join-Path $tempRoot 'Staging'
        $sourceHive = Join-Path $hiveRoot 'SYSTEM'
        $sourceLog = Join-Path $hiveRoot 'SYSTEM.LOG1'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'original hive' | Out-File -LiteralPath $sourceHive -Encoding ASCII
        'transaction log' | Out-File -LiteralPath $sourceLog -Encoding ASCII

        try {
            $result = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $sourceRoot -StagingDirectory $stagingRoot
            'staged change' | Out-File -LiteralPath (Join-Path $stagingRoot 'Windows\System32\config\SYSTEM') -Encoding ASCII

            $result.Status | Should Be 'Staged'
            $result.FileCount | Should Be 2
            Test-Path -LiteralPath (Join-Path $stagingRoot 'Windows\System32\config\SYSTEM.LOG1') | Should Be $true
            (Get-Content -LiteralPath $sourceHive -Raw).Trim() | Should Be 'original hive'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'stages ParseUSBs user hives, LNK files, and supported event logs without changing source evidence' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $profileRoot = Join-Path $sourceRoot 'Users\Analyst'
        $recentRoot = Join-Path $profileRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $eventLogRoot = Join-Path $sourceRoot 'Windows\System32\winevt\Logs'
        $stagingRoot = Join-Path $tempRoot 'Staging'

        New-Item -ItemType Directory -Path $hiveRoot, $recentRoot, $eventLogRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Encoding ASCII
        'software' | Out-File -LiteralPath (Join-Path $hiveRoot 'SOFTWARE') -Encoding ASCII
        'user hive' | Out-File -LiteralPath (Join-Path $profileRoot 'NTUSER.dat') -Encoding ASCII
        'user log' | Out-File -LiteralPath (Join-Path $profileRoot 'NTUSER.dat.LOG1') -Encoding ASCII
        'lnk evidence' | Out-File -LiteralPath (Join-Path $recentRoot 'usb.lnk') -Encoding ASCII
        'partition log' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Microsoft-Windows-Partition%4Diagnostic.evtx') -Encoding ASCII

        try {
            $result = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $sourceRoot -StagingDirectory $stagingRoot
            'changed stage' | Out-File -LiteralPath (Join-Path $stagingRoot 'Users\Analyst\NTUSER.dat') -Encoding ASCII

            $result.UserHiveCount | Should Be 1
            $result.LnkFileCount | Should Be 1
            $result.EventLogCount | Should Be 1
            Test-Path -LiteralPath (Join-Path $stagingRoot 'Users\Analyst\NTUSER.dat.LOG1') | Should Be $true
            Test-Path -LiteralPath (Join-Path $stagingRoot 'Users\Analyst\AppData\Roaming\Microsoft\Windows\Recent\usb.lnk') | Should Be $true
            Test-Path -LiteralPath (Join-Path $stagingRoot 'Windows\System32\winevt\Logs\Microsoft-Windows-Partition%4Diagnostic.evtx') | Should Be $true
            (Get-Content -LiteralPath (Join-Path $profileRoot 'NTUSER.dat') -Raw).Trim() | Should Be 'user hive'
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }

    It 'clears the read-only attribute on staged copies of read-only evidence' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $profileRoot = Join-Path $sourceRoot 'Users\Analyst'
        $stagingRoot = Join-Path $tempRoot 'Staging'

        New-Item -ItemType Directory -Path $hiveRoot, $profileRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Encoding ASCII
        'system log' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM.LOG1') -Encoding ASCII
        'user hive' | Out-File -LiteralPath (Join-Path $profileRoot 'NTUSER.dat') -Encoding ASCII

        # A read-only mount is the recommended workflow, so staged copies must not
        # inherit the attribute or the tool cannot replay transactions into them.
        Get-ChildItem -LiteralPath $sourceRoot -File -Recurse -Force | ForEach-Object { $_.IsReadOnly = $true }

        try {
            $result = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $sourceRoot -StagingDirectory $stagingRoot

            $result.Status | Should Be 'Staged'
            (Get-Item -LiteralPath (Join-Path $stagingRoot 'Windows\System32\config\SYSTEM') -Force).IsReadOnly | Should Be $false
            (Get-Item -LiteralPath (Join-Path $stagingRoot 'Windows\System32\config\SYSTEM.LOG1') -Force).IsReadOnly | Should Be $false
            (Get-Item -LiteralPath (Join-Path $stagingRoot 'Users\Analyst\NTUSER.dat') -Force).IsReadOnly | Should Be $false
            (Get-Item -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Force).IsReadOnly | Should Be $true
        }
        finally {
            Get-ChildItem -LiteralPath $tempRoot -File -Recurse -Force | ForEach-Object { $_.IsReadOnly = $false }
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
    It 'builds a volume-mode ParseUSBs argument list from staged evidence' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stageRoot = Join-Path $tempRoot 'Staging'
        $configRoot = Join-Path $stageRoot 'Windows\System32\config'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $configRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $configRoot 'SYSTEM') -Encoding ASCII
        'software' | Out-File -LiteralPath (Join-Path $configRoot 'SOFTWARE') -Encoding ASCII
        try {
            $staging = [pscustomobject]@{ StagingDirectory = $stageRoot; SystemHivePath = (Join-Path $configRoot 'SYSTEM'); SoftwareHivePath = (Join-Path $configRoot 'SOFTWARE') }
            $arguments = @(Get-IbisParseUsbArgumentList -Staging $staging -OutputDirectory $outputRoot)

            # Explicit hive mode is not used: ParseUSBs 1.8 crashes in that mode.
            $arguments[0] | Should Be '-v'
            $arguments[1] | Should Be $stageRoot
            ($arguments -join ' ') | Should Not Match '(^| )-s( |$)'
            ($arguments -join ' ') | Should Not Match '(^| )-u( |$)'
            ($arguments -join ' ') | Should Match '(^| )-o csv( |$)'
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }

    It 'fails argument construction when the staged SYSTEM hive is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stageRoot = Join-Path $tempRoot 'Staging'
        New-Item -ItemType Directory -Path $stageRoot -Force | Out-Null
        try {
            $staging = [pscustomobject]@{ StagingDirectory = $stageRoot; SystemHivePath = (Join-Path $stageRoot 'SYSTEM') }

            # Pester 3 'Should Throw' does not work under PowerShell 7, so catch it here.
            $thrownMessage = $null
            try { Get-IbisParseUsbArgumentList -Staging $staging -OutputDirectory (Join-Path $tempRoot 'Output') }
            catch { $thrownMessage = $_.Exception.Message }

            $thrownMessage | Should Be 'The staged SYSTEM hive was not found.'
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }
    It 'publishes ParseUSBs output with a hostname prefix' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stagingRoot = Join-Path $tempRoot 'Staging'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $stagingRoot -Force | Out-Null
        'header,value' | Out-File -LiteralPath (Join-Path $stagingRoot 'usb-info.csv') -Encoding ASCII
        try {
            $moved = @(Move-IbisParseUsbOutput -StagingDirectory $stagingRoot -OutputDirectory $outputRoot -Hostname 'TESTHOST')

            $moved.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST-ParseUSBs-usb-info.csv') | Should Be $true
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }

    It 'stages Velociraptor percent-encoded USB event logs under their canonical name' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $eventLogRoot = Join-Path $sourceRoot 'Windows\System32\winevt\Logs'
        $stagingRoot = Join-Path $tempRoot 'Staging'

        New-Item -ItemType Directory -Path $hiveRoot, $eventLogRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Encoding ASCII

        # Velociraptor escapes the '%' in the channel name, so %4 is collected as %254.
        'partition' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Microsoft-Windows-Partition%254Diagnostic.evtx') -Encoding ASCII
        'storsvc' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Microsoft-Windows-Storsvc%4Diagnostic.evtx') -Encoding ASCII

        try {
            $result = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $sourceRoot -StagingDirectory $stagingRoot
            $stagedLogRoot = Join-Path $stagingRoot 'Windows\System32\winevt\Logs'

            $result.EventLogCount | Should Be 2
            Test-Path -LiteralPath (Join-Path $stagedLogRoot 'Microsoft-Windows-Partition%4Diagnostic.evtx') | Should Be $true
            Test-Path -LiteralPath (Join-Path $stagedLogRoot 'Microsoft-Windows-Storsvc%4Diagnostic.evtx') | Should Be $true

            $partition = @($result.EventLogs | Where-Object { $_.Name -eq 'Microsoft-Windows-Partition%4Diagnostic.evtx' })[0]
            $partition.SourceName | Should Be 'Microsoft-Windows-Partition%254Diagnostic.evtx'
            $partition.DiscoveryMethod | Should Be 'Velociraptor encoded name'

            $storsvc = @($result.EventLogs | Where-Object { $_.Name -eq 'Microsoft-Windows-Storsvc%4Diagnostic.evtx' })[0]
            $storsvc.DiscoveryMethod | Should Be 'Canonical name'
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }

    It 'prefers the canonical USB event log name over the encoded form' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $eventLogRoot = Join-Path $tempRoot 'Logs'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        'canonical' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Microsoft-Windows-Partition%4Diagnostic.evtx') -Encoding ASCII
        'encoded' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Microsoft-Windows-Partition%254Diagnostic.evtx') -Encoding ASCII
        try {
            $candidate = Find-IbisUsbEventLogCandidate -EventLogDirectory $eventLogRoot -CanonicalName 'Microsoft-Windows-Partition%4Diagnostic.evtx'

            $candidate.SourceName | Should Be 'Microsoft-Windows-Partition%4Diagnostic.evtx'
            $candidate.DiscoveryMethod | Should Be 'Canonical name'
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }

    It 'returns nothing when no USB event log candidate exists' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        try {
            Find-IbisUsbEventLogCandidate -EventLogDirectory $tempRoot -CanonicalName 'Microsoft-Windows-Storsvc%4Diagnostic.evtx' | Should BeNullOrEmpty
        }
        finally { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
    }
    It 'caches prepared hive metadata and reuses it on repeated preparation' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $sourceHive = Join-Path $hiveRoot 'SYSTEM'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'hive' | Out-File -LiteralPath $sourceHive -Encoding ASCII

        try {
            $first = Invoke-IbisPrepareRegistryHive `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST' `
                -HiveName 'SYSTEM'
            $second = Invoke-IbisPrepareRegistryHive `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST' `
                -HiveName 'SYSTEM'

            $first.Status | Should Be 'Prepared With Warnings'
            $first.CacheHit | Should Be $false
            $second.CacheHit | Should Be $true
            $second.PreparedHivePath | Should Be $first.PreparedHivePath
            Test-Path -LiteralPath $second.PreparedHivePath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips a missing hive without creating a host output folder' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisPrepareRegistryHive `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST' `
                -HiveName 'SYSTEM'

            $result.Status | Should Be 'Skipped'
            $result.PreparedHivePath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues registry module processing with warnings when hive state cannot be checked' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        foreach ($hive in @(Get-IbisWindowsRegistryHiveName)) {
            $hive | Out-File -LiteralPath (Join-Path $hiveRoot $hive) -Encoding ASCII
        }

        try {
            $result = Invoke-IbisWindowsRegistryHives `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'registry'
            $result.Status | Should Be 'Failed'
            $result.PreparedHiveCount | Should Be 4
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Registry-Hives\_Working\Prepared-Hives\SYSTEM\SYSTEM') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'processes registry hives without adding a host folder when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        foreach ($hive in @(Get-IbisWindowsRegistryHiveName)) {
            $hive | Out-File -LiteralPath (Join-Path $hiveRoot $hive) -Encoding ASCII
        }

        try {
            $result = Invoke-IbisWindowsRegistryHives `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname ''

            $result.HostOutputRoot | Should Be $outputRoot
            $result.PreparedHiveCount | Should Be 4
            Test-Path -LiteralPath (Join-Path $outputRoot 'Registry-Hives\_Working\Registry-Hives.json') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'Registry-Hives\_Working\Prepared-Hives\SYSTEM\SYSTEM') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis Amcache' {
    It 'marks the Amcache module as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $module = $config.modules | Where-Object { $_.id -eq 'amcache' } | Select-Object -First 1

        $module.status | Should Be 'implemented'
    }

    It 'calculates the standard Amcache hive path' {
        Get-IbisAmcacheHivePath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Windows\appcompat\Programs\Amcache.hve'
    }

    It 'prepares arbitrary registry hive files for feature-specific modules' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $amcacheRoot = Join-Path $sourceRoot 'Windows\appcompat\Programs'
        $sourceHive = Join-Path $amcacheRoot 'Amcache.hve'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $amcacheRoot -Force | Out-Null
        'amcache' | Out-File -LiteralPath $sourceHive -Encoding ASCII
        'log1' | Out-File -LiteralPath (Join-Path $amcacheRoot 'Amcache.hve.LOG1') -Encoding ASCII

        try {
            $result = Invoke-IbisPrepareRegistryHiveFile `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceHivePath $sourceHive `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST' `
                -HiveName 'Amcache.hve' `
                -CacheGroup 'Amcache' `
                -CacheKey 'Amcache'

            $result.Status | Should Be 'Prepared With Warnings'
            $result.CacheGroup | Should Be 'Amcache'
            $result.CacheKey | Should Be 'Amcache'
            $result.TransactionLogCount | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Amcache\_Working\Prepared-Hives\Amcache\Amcache.hve') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Amcache\_Working\Prepared-Hives\Amcache\Amcache.hve.LOG1') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips Amcache cleanly when the source hive is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisAmcache `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues Amcache processing with failures noted when tools are missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $amcacheRoot = Join-Path $sourceRoot 'Windows\appcompat\Programs'
        $sourceHive = Join-Path $amcacheRoot 'Amcache.hve'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $amcacheRoot -Force | Out-Null
        'amcache' | Out-File -LiteralPath $sourceHive -Encoding ASCII

        try {
            $result = Invoke-IbisAmcache `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'amcache'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Amcache\_Working\Prepared-Hives\Amcache\Amcache.hve') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis AppCompatCache, Prefetch, and NTFS metadata' {
    It 'marks AppCompatCache, Prefetch, and NTFS metadata modules as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $appCompat = $config.modules | Where-Object { $_.id -eq 'appcompatcache' } | Select-Object -First 1
        $prefetch = $config.modules | Where-Object { $_.id -eq 'prefetch' } | Select-Object -First 1
        $ntfsMetadata = $config.modules | Where-Object { $_.id -eq 'ntfs-metadata' } | Select-Object -First 1

        $appCompat.status | Should Be 'implemented'
        $prefetch.status | Should Be 'implemented'
        $prefetch.name | Should Be 'Prefetch'
        $prefetch.hint | Should Match 'Windows Server'
        $ntfsMetadata.status | Should Be 'implemented'
    }

    It 'skips AppCompatCache cleanly when the SYSTEM hive is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisAppCompatCache `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues AppCompatCache processing with failures noted when the parser is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'system' | Out-File -LiteralPath (Join-Path $hiveRoot 'SYSTEM') -Encoding ASCII

        try {
            $result = Invoke-IbisAppCompatCache `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'appcompatcache'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Registry-Hives\_Working\Prepared-Hives\SYSTEM\SYSTEM') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'calculates the standard Prefetch source path' {
        Get-IbisPrefetchPath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Windows\Prefetch'
    }

    It 'renames PECmd timestamp-prefixed output files to the hostname' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $tempRoot '20260425_PECmd_Output.csv') -Encoding ASCII
        'other' | Out-File -LiteralPath (Join-Path $tempRoot 'unchanged.csv') -Encoding ASCII

        try {
            $renamed = @(Rename-IbisPrefetchOutput -OutputDirectory $tempRoot -Hostname 'TESTHOST')

            $renamed.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $tempRoot 'TESTHOST_PECmd_Output.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $tempRoot 'unchanged.csv') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips Prefetch cleanly when the folder is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisPrefetch `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues Prefetch processing with failures noted when PECmd is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $prefetchRoot = Join-Path $sourceRoot 'Windows\Prefetch'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $prefetchRoot -Force | Out-Null
        'pf' | Out-File -LiteralPath (Join-Path $prefetchRoot 'APP.EXE-12345678.pf') -Encoding ASCII

        try {
            $result = Invoke-IbisPrefetch `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'prefetch'
            $result.Status | Should Be 'Failed'
            $result.SourcePrefetchFileCount | Should Be 1
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds $MFT at the mounted source root' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'MountedRoot'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $sourceRoot '$MFT') -Encoding ASCII

        try {
            Find-IbisNtfsArtifactPath -SourceRoot $sourceRoot -ArtifactName '$MFT' | Should Be (Join-Path $sourceRoot '$MFT')
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds $MFT in a nearby Velociraptor ntfs upload folder' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\uploads\auto\C%3A'
        $ntfsRoot = Join-Path $tempRoot 'Collection\uploads\ntfs\%5C%5C.%5CC%3A'
        $mftPath = Join-Path $ntfsRoot '$MFT'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $ntfsRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath $mftPath -Encoding ASCII

        try {
            Find-IbisNtfsArtifactPath -SourceRoot $sourceRoot -ArtifactName '$MFT' | Should Be $mftPath
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds the USN Journal $J in a nearby Velociraptor ntfs upload folder' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\uploads\auto\C%3A'
        $extendRoot = Join-Path $tempRoot 'Collection\uploads\ntfs\%5C%5C.%5CC%3A\$Extend'
        $usnPath = Join-Path $extendRoot '$UsnJrnl%3A$J'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'usn' | Out-File -LiteralPath $usnPath -Encoding ASCII

        try {
            Find-IbisUsnJournalPath -SourceRoot $sourceRoot | Should Be $usnPath
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds renamed and standalone extracted USN Journal $J files under $Extend' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\uploads\auto\C%3A'
        $extendRoot = Join-Path $tempRoot 'Collection\uploads\ntfs\%5C%5C.%5CC%3A\$Extend'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null

        try {
            foreach ($name in @('$UsnJrnl_$J', '$UsnJrnl-$J', '$J', '$UsnJrnl')) {
                $filePath = Join-Path $extendRoot $name
                'usn' | Out-File -LiteralPath $filePath -Encoding ASCII
                Find-IbisUsnJournalPath -SourceRoot $sourceRoot | Should Be $filePath
                Remove-Item -LiteralPath $filePath -Force
            }
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'prefers the canonical encoded USN Journal name and records discovery details' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\uploads\auto\C%3A'
        $ntfsRoot = Join-Path $tempRoot 'Collection\uploads\ntfs\%5C%5C.%5CC%3A'
        $extendRoot = Join-Path $ntfsRoot '$Extend'
        $outputRoot = Join-Path $tempRoot 'Output'
        $canonicalPath = Join-Path $extendRoot '$UsnJrnl%3A$J'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $ntfsRoot '$MFT') -Encoding ASCII
        'usn' | Out-File -LiteralPath $canonicalPath -Encoding ASCII
        'alternate' | Out-File -LiteralPath (Join-Path $extendRoot '$UsnJrnl_$J') -Encoding ASCII

        try {
            Find-IbisUsnJournalPath -SourceRoot $sourceRoot | Should Be $canonicalPath
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $usn = $summary.LocatedArtifacts | Where-Object { $_.Name -eq '$UsnJrnl:$J' } | Select-Object -First 1

            $usn.DiscoveryMethod | Should Be 'NtfsUploadEncodedJournalStream'
            $usn.DiscoveryConfidence | Should Be 'High'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'treats a USN Journal stream path as present when its base file exists' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $extendRoot = Join-Path $tempRoot '$Extend'
        $basePath = Join-Path $extendRoot '$UsnJrnl'
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'usn' | Out-File -LiteralPath $basePath -Encoding ASCII

        try {
            Test-IbisNtfsSpecialFilePath -Path ($basePath + ':$J') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips NTFS metadata cleanly when no supported files are found' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'ntfs-metadata'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues NTFS metadata processing with failures noted when MFTECmd is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $sourceRoot '$MFT') -Encoding ASCII

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'ntfs-metadata'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues NTFS metadata processing without a host folder when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $sourceRoot '$MFT') -Encoding ASCII

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname ''

            $result.ModuleId | Should Be 'ntfs-metadata'
            $result.Status | Should Be 'Failed'
            $result.HostOutputRoot | Should Be $outputRoot
            Test-Path -LiteralPath (Join-Path $outputRoot 'NTFS-Metadata\_Working\NTFS-Metadata.json') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'marks USN Journal processing ready only when both $J and $MFT are found' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\uploads\auto\C%3A'
        $ntfsRoot = Join-Path $tempRoot 'Collection\uploads\ntfs\%5C%5C.%5CC%3A'
        $extendRoot = Join-Path $ntfsRoot '$Extend'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $ntfsRoot '$MFT') -Encoding ASCII
        'usn' | Out-File -LiteralPath (Join-Path $extendRoot '$UsnJrnl%3A$J') -Encoding ASCII

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $usn = $summary.LocatedArtifacts | Where-Object { $_.Name -eq '$UsnJrnl:$J' } | Select-Object -First 1

            $result.Status | Should Be 'Failed'
            $usn.Found | Should Be $true
            $usn.ReadyToProcess | Should Be $true
            $usn.OutputFileName | Should Be 'TESTHOST-MFTECmd-UsnJrnl-J-Output.csv'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds an encoded USN Journal name under $Extend at a plain source root' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Export'
        $extendRoot = Join-Path $sourceRoot '$Extend'
        $usnPath = Join-Path $extendRoot '$UsnJrnl%3A$J'
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'usn' | Out-File -LiteralPath $usnPath -Encoding ASCII
        'idx' | Out-File -LiteralPath ($usnPath + '.idx') -Encoding ASCII

        try {
            Find-IbisUsnJournalPath -SourceRoot $sourceRoot | Should Be $usnPath
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'does not take a Velociraptor index file for the USN Journal' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Export'
        $extendRoot = Join-Path $sourceRoot '$Extend'
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'idx' | Out-File -LiteralPath (Join-Path $extendRoot '$J.idx') -Encoding ASCII

        try {
            Find-IbisUsnJournalPath -SourceRoot $sourceRoot | Should Be $null
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'treats only a readable zero-byte file as an empty artefact' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        $emptyPath = Join-Path $tempRoot 'empty'
        $fullPath = Join-Path $tempRoot 'full'
        New-Item -ItemType File -Path $emptyPath -Force | Out-Null
        'data' | Out-File -LiteralPath $fullPath -Encoding ASCII

        try {
            Test-IbisEmptyArtifactFile -Path $emptyPath | Should Be $true
            Test-IbisEmptyArtifactFile -Path $fullPath | Should Be $false
            Test-IbisEmptyArtifactFile -Path (Join-Path $tempRoot 'missing') | Should Be $false
            Test-IbisEmptyArtifactFile -Path '' | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'finds only the timestamped $MFT CSV that MFTECmd writes during a $J pass' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        foreach ($name in @('20261124023259_MFTECmd_$MFT_Output.csv', 'TESTHOST-MFTECmd-MFT-Output.csv', '20261124023259_MFTECmd_$J_Output.csv', 'MFTECmd_$MFT_Output.csv')) {
            'csv' | Out-File -LiteralPath (Join-Path $tempRoot $name) -Encoding ASCII
        }

        try {
            $found = @(Get-IbisMftECmdTimestampedMftOutput -OutputDirectory $tempRoot)
            $found.Count | Should Be 1
            $found[0].Name | Should Be '20261124023259_MFTECmd_$MFT_Output.csv'
            @(Get-IbisMftECmdTimestampedMftOutput -OutputDirectory (Join-Path $tempRoot 'missing')).Count | Should Be 0
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips an empty USN Journal and still processes $MFT on its own' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Export'
        $extendRoot = Join-Path $sourceRoot '$Extend'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $sourceRoot '$MFT') -Encoding ASCII
        New-Item -ItemType File -Path (Join-Path $extendRoot '$J') -Force | Out-Null

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $usn = $summary.LocatedArtifacts | Where-Object { $_.Name -eq '$UsnJrnl:$J' } | Select-Object -First 1

            $usn.Found | Should Be $true
            $usn.Empty | Should Be $true
            $usn.ReadyToProcess | Should Be $false
            $usn.Message | Should Match 'empty \(0 bytes\)'
            @($summary.ToolResults).Count | Should Be 1
            $summary.ToolResults[0].ArtifactName | Should Be '$MFT'
            $summary.ToolResults[0].Pass | Should Be 'MftOnly'
            $result.Message | Should Match 'USN Journal \$J is empty'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'runs the USN Journal pass first and falls back to an $MFT-only pass when it fails' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Export'
        $extendRoot = Join-Path $sourceRoot '$Extend'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $extendRoot -Force | Out-Null
        'mft' | Out-File -LiteralPath (Join-Path $sourceRoot '$MFT') -Encoding ASCII
        'usn' | Out-File -LiteralPath (Join-Path $extendRoot '$J') -Encoding ASCII

        try {
            $result = Invoke-IbisNtfsMetadata -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $toolResults = @($summary.ToolResults)

            $result.Status | Should Be 'Failed'
            $summary.MftCsvFromJournalPass | Should Be $false
            $toolResults.Count | Should Be 2
            $toolResults[0].ArtifactName | Should Be '$UsnJrnl:$J'
            $toolResults[0].Pass | Should Be 'UsnJournalWithMft'
            $toolResults[1].ArtifactName | Should Be '$MFT'
            $toolResults[1].Pass | Should Be 'MftOnly'
            $toolResults[1].FallbackReason | Should Be 'the USN Journal pass failed'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis SRUM and user artefacts' {
    It 'marks SRUM and user artefact modules as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $srum = $config.modules | Where-Object { $_.id -eq 'srum' } | Select-Object -First 1
        $users = $config.modules | Where-Object { $_.id -eq 'user-artifacts' } | Select-Object -First 1

        $srum.status | Should Be 'implemented'
        $users.status | Should Be 'implemented'
    }

    It 'calculates the standard SRUM database path' {
        Get-IbisSrumDatabasePath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Windows\System32\sru\SRUDB.dat'
    }

    It 'renames SrumECmd timestamped CSV outputs to the host naming format' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $tempRoot '20260427005500_SrumECmd_AppResourceUseInfo_Output.csv') -Encoding ASCII

        try {
            $renamed = @(Rename-IbisSrumECmdOutput -OutputDirectory $tempRoot -Hostname 'TESTHOST')

            $renamed.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $tempRoot 'TESTHOST-SrumECmd-AppResourceUseInfo_Output.csv') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips SRUM cleanly when required source files are absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisSrum `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues SRUM processing with failures noted when SrumECmd is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $srumRoot = Join-Path $sourceRoot 'Windows\System32\sru'
        $hiveRoot = Join-Path $sourceRoot 'Windows\System32\config'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $srumRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $hiveRoot -Force | Out-Null
        'srum' | Out-File -LiteralPath (Join-Path $srumRoot 'SRUDB.dat') -Encoding ASCII
        'software' | Out-File -LiteralPath (Join-Path $hiveRoot 'SOFTWARE') -Encoding ASCII

        try {
            $result = Invoke-IbisSrum `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'srum'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Registry-Hives\_Working\Prepared-Hives\SOFTWARE\SOFTWARE') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'discovers user profile artefact paths' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $profileRoot = Join-Path $sourceRoot 'Users\Alice'
        $defaultRoot = Join-Path $sourceRoot 'Users\Default'

        New-Item -ItemType Directory -Path $profileRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $defaultRoot -Force | Out-Null

        try {
            $profiles = @(Get-IbisUserProfile -SourceRoot $sourceRoot)

            $profiles.Count | Should Be 2
            @($profiles.UserName) -contains 'Alice' | Should Be $true
            @($profiles.UserName) -contains 'Default' | Should Be $true
            $aliceProfile = $profiles | Where-Object { $_.UserName -eq 'Alice' } | Select-Object -First 1
            $aliceProfile.NtUserPath | Should Be (Join-Path $profileRoot 'NTUSER.dat')
            $aliceProfile.UsrClassPath | Should Be (Join-Path $profileRoot 'AppData\Local\Microsoft\Windows\UsrClass.dat')
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'copies PSReadLine history for a user profile' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'PSReadLine'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null
        'Get-Process' | Out-File -LiteralPath (Join-Path $sourceRoot 'ConsoleHost_history.txt') -Encoding ASCII

        try {
            $result = Copy-IbisPSReadLineHistory -SourceDirectory $sourceRoot -OutputDirectory $outputRoot -Hostname 'TESTHOST' -UserName 'Alice'

            $result.Status | Should Be 'Completed'
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST-Alice-PSReadLine-ConsoleHost_history.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'PSReadLine\ConsoleHost_history.txt') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'normalizes user artefact tool output names' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $jumpListRoot = Join-Path $tempRoot 'JumpLists'
        $lnkRoot = Join-Path $tempRoot 'RecentLNKs'
        $shellBagRoot = Join-Path $tempRoot 'ShellBags'

        New-Item -ItemType Directory -Path $jumpListRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $lnkRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $shellBagRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $jumpListRoot '20260425062602_AutomaticDestinations.csv') -Encoding ASCII
        New-Item -ItemType Directory -Path (Join-Path $jumpListRoot '20260425062602_CustomDestinations') | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $lnkRoot '20260425062603_LECmd_Output.csv') -Encoding ASCII
        'csv' | Out-File -LiteralPath (Join-Path $shellBagRoot 'Alice_NTUSER.csv') -Encoding ASCII
        'csv' | Out-File -LiteralPath (Join-Path $shellBagRoot 'Alice_UsrClass.csv') -Encoding ASCII

        try {
            @(Rename-IbisUserArtifactToolOutput -OutputDirectory $jumpListRoot -Hostname 'TESTHOST' -UserName 'Alice' -ToolName 'JLECmd').Count | Should Be 2
            @(Rename-IbisUserArtifactToolOutput -OutputDirectory $lnkRoot -Hostname 'TESTHOST' -UserName 'Alice' -ToolName 'LECmd').Count | Should Be 1
            @(Rename-IbisUserArtifactToolOutput -OutputDirectory $shellBagRoot -Hostname 'TESTHOST' -UserName 'Alice' -ToolName 'SBECmd').Count | Should Be 2

            Test-Path -LiteralPath (Join-Path $jumpListRoot 'TESTHOST-Alice-JLECmd-AutomaticDestinations.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $jumpListRoot 'TESTHOST-Alice-JLECmd-CustomDestinations') | Should Be $true
            Test-Path -LiteralPath (Join-Path $lnkRoot 'TESTHOST-Alice-LECmd-Output.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $shellBagRoot 'TESTHOST-Alice-SBECmd-NTUSER.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $shellBagRoot 'TESTHOST-Alice-SBECmd-UsrClass.csv') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips user artefacts cleanly when no user profiles exist' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.UserCount | Should Be 0
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues user artefact processing with failures noted when tools are missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $profileRoot = Join-Path $sourceRoot 'Users\Alice'
        $psReadLineRoot = Join-Path $profileRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $psReadLineRoot -Force | Out-Null
        'ntuser' | Out-File -LiteralPath (Join-Path $profileRoot 'NTUSER.dat') -Encoding ASCII
        'Get-ChildItem' | Out-File -LiteralPath (Join-Path $psReadLineRoot 'ConsoleHost_history.txt') -Encoding ASCII

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'user-artifacts'
            $result.Status | Should Be 'Failed'
            $result.UserCount | Should Be 1
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\_Working\Prepared-Hives\Alice-NTUSER\NTUSER.dat') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Alice\PSReadLine\TESTHOST-Alice-PSReadLine-ConsoleHost_history.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Alice\PSReadLine\PSReadLine\ConsoleHost_history.txt') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'does not create a host folder when processing user profiles with a blank hostname' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $aliceRoot = Join-Path $sourceRoot 'Users\Alice'
        $defaultRoot = Join-Path $sourceRoot 'Users\Default'
        $psReadLineRoot = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $psReadLineRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $defaultRoot -Force | Out-Null
        'Get-Date' | Out-File -LiteralPath (Join-Path $psReadLineRoot 'ConsoleHost_history.txt') -Encoding ASCII

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname ''

            $result.UserCount | Should Be 2
            $result.HostOutputRoot | Should Be $outputRoot
            Test-Path -LiteralPath (Join-Path $outputRoot 'Users\Alice\PSReadLine\Alice-PSReadLine-ConsoleHost_history.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'Users\Default') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues processing later user artefacts and profiles when one user tool throws' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $toolsRoot = Join-Path $tempRoot 'Tools'
        $badToolPath = Join-Path $toolsRoot 'bad-tool.txt'
        $aliceRoot = Join-Path $sourceRoot 'Users\Alice'
        $bobRoot = Join-Path $sourceRoot 'Users\Bob'
        $aliceRecent = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $bobRecent = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $alicePsReadLine = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        $bobPsReadLine = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'

        $jumpListFolders = @(
            (Join-Path $aliceRecent 'AutomaticDestinations'),
            (Join-Path $aliceRecent 'CustomDestinations'),
            (Join-Path $bobRecent 'AutomaticDestinations'),
            (Join-Path $bobRecent 'CustomDestinations')
        )
        New-Item -ItemType Directory -Path (@($aliceRecent,$bobRecent,$alicePsReadLine,$bobPsReadLine,$toolsRoot) + $jumpListFolders) -Force | Out-Null
        'not an executable' | Out-File -LiteralPath $badToolPath -Encoding ASCII
        'Get-Date' | Out-File -LiteralPath (Join-Path $alicePsReadLine 'ConsoleHost_history.txt') -Encoding ASCII
        'Get-Process' | Out-File -LiteralPath (Join-Path $bobPsReadLine 'ConsoleHost_history.txt') -Encoding ASCII

        $toolDefinitions = @(
            [pscustomobject]@{
                id = 'zimmerman-jlecmd'
                name = 'Bad JLECmd'
                executablePath = 'bad-tool.txt'
            }
        )

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $toolsRoot `
                -ToolDefinitions $toolDefinitions `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.Status | Should Be 'Failed'
            $result.UserCount | Should Be 2
            @($result.Users).Count | Should Be 2

            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Alice\PSReadLine\TESTHOST-Alice-PSReadLine-ConsoleHost_history.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Bob\PSReadLine\TESTHOST-Bob-PSReadLine-ConsoleHost_history.txt') | Should Be $true

            $alice = @($result.Users | Where-Object { $_.UserName -eq 'Alice' } | Select-Object -First 1)[0]
            $bob = @($result.Users | Where-Object { $_.UserName -eq 'Bob' } | Select-Object -First 1)[0]
            # One JLECmd run per jump list folder, and the first failing must not
            # stop the second.
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-jlecmd' -and $_.Status -eq 'Failed' }).Count | Should Be 2
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-lecmd' }).Count | Should Be 1
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-sbecmd' }).Count | Should Be 1
            $alice.PSReadLine.Status | Should Be 'Completed'
            $bob.PSReadLine.Status | Should Be 'Completed'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues processing later artefacts and profiles when the first user is missing a target artefact path' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $aliceRoot = Join-Path $sourceRoot 'Users\Alice'
        $bobRoot = Join-Path $sourceRoot 'Users\Bob'
        $alicePsReadLine = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        $bobRecent = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $bobPsReadLine = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'

        New-Item -ItemType Directory -Path $alicePsReadLine,$bobRecent,$bobPsReadLine -Force | Out-Null
        'Get-Date' | Out-File -LiteralPath (Join-Path $alicePsReadLine 'ConsoleHost_history.txt') -Encoding ASCII
        'Get-Process' | Out-File -LiteralPath (Join-Path $bobPsReadLine 'ConsoleHost_history.txt') -Encoding ASCII

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST'

            $result.UserCount | Should Be 2

            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Alice\PSReadLine\TESTHOST-Alice-PSReadLine-ConsoleHost_history.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Users\Bob\PSReadLine\TESTHOST-Bob-PSReadLine-ConsoleHost_history.txt') | Should Be $true

            $alice = @($result.Users | Where-Object { $_.UserName -eq 'Alice' } | Select-Object -First 1)[0]
            $bob = @($result.Users | Where-Object { $_.UserName -eq 'Bob' } | Select-Object -First 1)[0]

            # No Recent folder at all, so both jump list folder runs skip.
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-jlecmd' -and $_.Status -eq 'Skipped' }).Count | Should Be 2
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-lecmd' -and $_.Status -eq 'Skipped' }).Count | Should Be 1
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-sbecmd' }).Count | Should Be 1
            $alice.PSReadLine.Status | Should Be 'Completed'
            $bob.PSReadLine.Status | Should Be 'Completed'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'detects hidden user artefact paths and writes per-user progress in order' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        $progressPath = Join-Path $tempRoot 'user-progress.jsonl'
        $aliceRoot = Join-Path $sourceRoot 'Users\Alice'
        $bobRoot = Join-Path $sourceRoot 'Users\Bob'
        $aliceRecent = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $bobRecent = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\Recent'
        $alicePsReadLine = Join-Path $aliceRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        $bobPsReadLine = Join-Path $bobRoot 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'

        $aliceAutomatic = Join-Path $aliceRecent 'AutomaticDestinations'
        $aliceCustom = Join-Path $aliceRecent 'CustomDestinations'
        New-Item -ItemType Directory -Path $aliceRecent,$bobRecent,$alicePsReadLine,$bobPsReadLine,$aliceAutomatic,$aliceCustom -Force | Out-Null
        'Get-Date' | Out-File -LiteralPath (Join-Path $alicePsReadLine 'ConsoleHost_history.txt') -Encoding ASCII
        'Get-Process' | Out-File -LiteralPath (Join-Path $bobPsReadLine 'ConsoleHost_history.txt') -Encoding ASCII
        (Get-Item -LiteralPath $aliceRecent -Force).Attributes = (Get-Item -LiteralPath $aliceRecent -Force).Attributes -bor [System.IO.FileAttributes]::Hidden
        # A hidden jump list folder is still a jump list folder.
        (Get-Item -LiteralPath $aliceAutomatic -Force).Attributes = (Get-Item -LiteralPath $aliceAutomatic -Force).Attributes -bor [System.IO.FileAttributes]::Hidden

        try {
            $result = Invoke-IbisUserArtifacts `
                -ToolsRoot $tempRoot `
                -ToolDefinitions @() `
                -SourceRoot $sourceRoot `
                -OutputRoot $outputRoot `
                -Hostname 'TESTHOST' `
                -ProgressPath $progressPath `
                -ProgressIndex 3 `
                -ProgressTotal 7

            $alice = @($result.Users | Where-Object { $_.UserName -eq 'Alice' } | Select-Object -First 1)[0]
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-jlecmd' -and $_.Status -eq 'Failed' }).Count | Should Be 2
            @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-lecmd' -and $_.Status -eq 'Failed' }).Count | Should Be 1

            $events = @(Get-Content -LiteralPath $progressPath | ConvertFrom-Json)
            $aliceEventIndexes = @()
            $bobEventIndexes = @()
            for ($eventIndex = 0; $eventIndex -lt $events.Count; $eventIndex++) {
                if ([string]$events[$eventIndex].Stage -like 'Alice / *') {
                    $aliceEventIndexes += $eventIndex
                }
                elseif ([string]$events[$eventIndex].Stage -like 'Bob / *') {
                    $bobEventIndexes += $eventIndex
                }
            }

            ($aliceEventIndexes.Count -gt 0) | Should Be $true
            ($bobEventIndexes.Count -gt 0) | Should Be $true
            (($aliceEventIndexes | Measure-Object -Maximum).Maximum -lt ($bobEventIndexes | Measure-Object -Minimum).Minimum) | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis Windows Event Log modules' {
    It 'marks EventLogs, DuckDB summaries, Hayabusa, Takajo, and Chainsaw modules as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        ($config.modules | Where-Object { $_.id -eq 'eventlogs' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'duckdb-eventlogs' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'hayabusa' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'takajo' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'chainsaw' } | Select-Object -First 1).status | Should Be 'implemented'
    }

    It 'calculates the standard Windows Event Log source path' {
        Get-IbisEventLogPath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Windows\System32\winevt\Logs'
    }

    It 'creates a separate EventLogs output directory for each tool' {
        Get-IbisEventLogToolOutputDirectory -OutputRoot 'C:\Export' -Hostname 'TESTHOST' -ToolFolder 'Hayabusa' | Should Be 'C:\Export\TESTHOST\EventLogs\Hayabusa'
    }

    It 'skips EvtxECmd cleanly when the event log folder is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisEvtxECmdEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues EvtxECmd processing with failures noted when the tool is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $eventLogRoot = Join-Path $sourceRoot 'Windows\System32\winevt\Logs'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        'evtx' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Security.evtx') -Encoding ASCII

        try {
            $result = Invoke-IbisEvtxECmdEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'eventlogs'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'calculates the EvtxECmd CSV path consumed by DuckDB summaries' {
        Get-IbisEvtxECmdCsvPath -OutputRoot 'C:\Export' -Hostname 'TESTHOST' | Should Be 'C:\Export\TESTHOST\EventLogs\EvtxECmd\TESTHOST-EvtxECmd-EventLogs-Output.csv'
    }

    It 'loads DuckDB event log query templates from editable SQL files' {
        $queries = @(Get-IbisDuckDbEventLogQueryDefinition -ProjectRoot $projectRoot)

        $queries.Count | Should Be 3
        @($queries | Where-Object { $_.Id -eq 'time-span' }).Count | Should Be 1
        @($queries | Where-Object { $_.Id -eq 'logons' }).Count | Should Be 1
        @($queries | Where-Object { $_.Id -eq 'outbound-rdp' }).Count | Should Be 1
        foreach ($query in $queries) {
            Test-Path -LiteralPath $query.QueryPath | Should Be $true
        }
    }

    It 'renders DuckDB SQL templates with escaped CSV paths' {
        $queries = @(Get-IbisDuckDbEventLogQueryDefinition -ProjectRoot $projectRoot)
        $sql = Expand-IbisDuckDbSqlTemplate -TemplatePath $queries[0].QueryPath -InputCsvPath "C:\Evidence\Bob's.csv" -OutputCsvPath "C:\Output\Result's.csv"

        $sql | Should Match "Bob''s.csv"
        $sql | Should Match "Result''s.csv"
        $sql | Should Not Match '\{\{INPUT_CSV\}\}'
        $sql | Should Not Match '\{\{OUTPUT_CSV\}\}'
    }

    It 'defines the supported user-session activity events and corrected labels' {
        $sql = Get-Content -LiteralPath (Join-Path $projectRoot 'queries\eventlogs\logons.sql') -Raw

        $sql | Should Match '4624, 4625, 4634, 4647, 4648, 4672, 4776, 4778, 4779, 4800, 4801, 4802, 4803'
        $sql | Should Match "4800 THEN 'WorkstationLock'"
        $sql | Should Match "4801 THEN 'WorkstationUnlock'"
        $sql | Should Match "4802 THEN 'ScreenSaverInvoked'"
        $sql | Should Match "4803 THEN 'ScreenSaverDismissed'"
        $sql | Should Match "4778 THEN 'WindowStationReconnect'"
        $sql | Should Match "4779 THEN 'WindowStationDisconnect'"
        $sql | Should Match "4776 THEN 'NTLMCredentialValidation'"
        $sql | Should Not Match "4776 THEN 'DCAuthenticationAttempt'"
    }

    It 'retains user-session correlation and source provenance fields' {
        $sql = Get-Content -LiteralPath (Join-Path $projectRoot 'queries\eventlogs\logons.sql') -Raw

        foreach ($fieldName in @('SecurityLogonID', 'TerminalSessionID', 'RelatedSessionID', 'SessionName', 'DisconnectReason', 'RecordNumber', 'EventRecordId', 'Level', 'Provider', 'ProcessId', 'ThreadId', 'Computer', 'ChunkNumber', 'UserId', 'HiddenRecord', 'SourceFile', 'Keywords', 'ExtraDataOffset', 'Payload')) {
            $sql | Should Match ([regex]::Escape($fieldName))
        }
        $sql | Should Match 'all_varchar = true'
        $sql | Should Match 'TRY_CAST\(TRIM\(EventId\) AS INTEGER\)'
    }

    It 'stages DuckDB results before replacing a final analyst-facing output' {
        $moduleText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw

        $moduleText | Should Match 'StagedOutputPath'
        $moduleText | Should Match 'Move-Item -LiteralPath \$stagedOutputPath -Destination \$outputPath -Force'
        $moduleText | Should Match 'any previous final output was preserved'
    }

    It 'includes representative synthetic rows for each newly covered workstation state event' {
        $events = @(Import-Csv -LiteralPath (Join-Path $projectRoot 'tests\fixtures\eventlogs\user-session-events.csv'))

        foreach ($eventId in @('4647', '4800', '4801', '4802', '4803')) {
            @($events | Where-Object { $_.EventId -eq $eventId }).Count | Should Be 1
        }
    }

    It 'skips DuckDB summaries cleanly when the EvtxECmd CSV is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $outputRoot = Join-Path $tempRoot 'Output'

        try {
            $result = Invoke-IbisDuckDbEventLogSummary -ToolsRoot $tempRoot -ToolDefinitions @() -OutputRoot $outputRoot -Hostname 'TESTHOST' -ProjectRoot $projectRoot

            $result.ModuleId | Should Be 'duckdb-eventlogs'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }

    It 'continues DuckDB summary processing with failures noted when DuckDB is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $outputRoot = Join-Path $tempRoot 'Output'
        $eventLogRoot = Join-Path $outputRoot 'TESTHOST\EventLogs\EvtxECmd'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        'TimeCreated,Channel,EventId' | Out-File -LiteralPath (Join-Path $eventLogRoot 'TESTHOST-EvtxECmd-EventLogs-Output.csv') -Encoding ASCII

        try {
            $result = Invoke-IbisDuckDbEventLogSummary -ToolsRoot $tempRoot -ToolDefinitions @() -OutputRoot $outputRoot -Hostname 'TESTHOST' -ProjectRoot $projectRoot

            $result.ModuleId | Should Be 'duckdb-eventlogs'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'moves an existing tool output directory to a timestamped backup' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $existing = Join-Path $tempRoot 'Takajo'
        $backupRoot = Join-Path $tempRoot 'Backups'
        New-Item -ItemType Directory -Path $existing -Force | Out-Null
        'old' | Out-File -LiteralPath (Join-Path $existing 'old.txt') -Encoding ASCII

        try {
            $backupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $existing -BackupRoot $backupRoot

            Test-Path -LiteralPath $existing | Should Be $false
            Test-Path -LiteralPath (Join-Path $backupPath 'old.txt') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues Hayabusa processing with failures noted when Hayabusa is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $eventLogRoot = Join-Path $sourceRoot 'Windows\System32\winevt\Logs'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        'evtx' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Security.evtx') -Encoding ASCII

        try {
            $result = Invoke-IbisHayabusaEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'hayabusa'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'calculates the Hayabusa JSONL path consumed by Takajo' {
        Get-IbisHayabusaJsonlPath -OutputRoot 'C:\Export' -Hostname 'TESTHOST' | Should Be 'C:\Export\TESTHOST\EventLogs\Hayabusa\TESTHOST-Hayabusa-EventLogs-SuperVerbose.jsonl'
    }

    It 'skips Takajo cleanly when the Hayabusa JSONL is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $outputRoot = Join-Path $tempRoot 'Output'

        try {
            $result = Invoke-IbisTakajoEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'takajo'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }

    It 'continues Takajo processing with failures noted when Takajo is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $outputRoot = Join-Path $tempRoot 'Output'
        $eventLogRoot = Join-Path $outputRoot 'TESTHOST\EventLogs\Hayabusa'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        '{}' | Out-File -LiteralPath (Join-Path $eventLogRoot 'TESTHOST-Hayabusa-EventLogs-SuperVerbose.jsonl') -Encoding ASCII

        try {
            $result = Invoke-IbisTakajoEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'takajo'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            $result.JsonPath | Should Match ([regex]::Escape('TESTHOST\EventLogs\Takajo\TESTHOST-Takajo.json'))
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\EventLogs\_Working\Takajo') | Should Be $false
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\EventLogs\_Working') | Should Be $false
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\EventLogs\Takajo\_Working') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'renames Chainsaw staged CSV outputs into its own EventLogs folder' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stagingRoot = Join-Path $tempRoot 'Chainsaw'
        $outputRoot = Join-Path $tempRoot 'EventLogs'
        New-Item -ItemType Directory -Path $stagingRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $stagingRoot 'detections.csv') -Encoding ASCII

        try {
            $moved = @(Rename-IbisChainsawOutput -StagingDirectory $stagingRoot -OutputDirectory $outputRoot -Hostname 'TESTHOST')

            $moved.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST-Chainsaw-detections.csv') | Should Be $true
            Test-Path -LiteralPath $stagingRoot | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'normalizes all Takajo result files, including nested automagic output files' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $takajoRoot = Join-Path $tempRoot 'Takajo'
        $nestedRoot = Join-Path $takajoRoot 'automagic\summary'
        $workingRoot = Join-Path $takajoRoot '_Working'
        New-Item -ItemType Directory -Path $nestedRoot -Force | Out-Null
        New-Item -ItemType Directory -Path $workingRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $takajoRoot 'timeline.csv') -Encoding ASCII
        'json' | Out-File -LiteralPath (Join-Path $nestedRoot 'findings.json') -Encoding ASCII
        'summary' | Out-File -LiteralPath (Join-Path $nestedRoot 'Summary.csv') -Encoding ASCII
        'work' | Out-File -LiteralPath (Join-Path $workingRoot 'TESTHOST-Takajo.json') -Encoding ASCII

        try {
            $renamed = @(Rename-IbisToolOutputFiles -SourceDirectory $takajoRoot -OutputDirectory $takajoRoot -Hostname 'TESTHOST' -ToolName 'Takajo')

            $renamed.Count | Should Be 3
            Test-Path -LiteralPath (Join-Path $takajoRoot 'TESTHOST-Takajo-timeline.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $nestedRoot 'TESTHOST-Takajo-findings.json') | Should Be $true
            Test-Path -LiteralPath (Join-Path $nestedRoot 'TESTHOST-Takajo-Summary.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $workingRoot 'TESTHOST-Takajo.json') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues Chainsaw processing with failures noted when Chainsaw is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $eventLogRoot = Join-Path $sourceRoot 'Windows\System32\winevt\Logs'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $eventLogRoot -Force | Out-Null
        'evtx' | Out-File -LiteralPath (Join-Path $eventLogRoot 'Security.evtx') -Encoding ASCII

        try {
            $result = Invoke-IbisChainsawEventLogs -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'chainsaw'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis remaining artefact modules' {
    It 'marks UAL, Browser History, Forensic webhistory, and USB modules as implemented' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        ($config.modules | Where-Object { $_.id -eq 'ual' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'ual' } | Select-Object -First 1).name | Should Be 'User Access Logs / SUM'
        ($config.modules | Where-Object { $_.id -eq 'ual' } | Select-Object -First 1).hint | Should Match 'Windows Server'
        ($config.modules | Where-Object { $_.id -eq 'browser-history' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'forensic-webhistory' } | Select-Object -First 1).status | Should Be 'implemented'
        ($config.modules | Where-Object { $_.id -eq 'usb' } | Select-Object -First 1).status | Should Be 'implemented'
    }

    It 'calculates the User Access Logs / SUM source path' {
        Get-IbisUserAccessLogPath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Windows\System32\LogFiles\Sum'
    }

    It 'calculates the browser history users source path' {
        Get-IbisBrowserHistoryUsersPath -SourceRoot 'E:\Evidence' | Should Be 'E:\Evidence\Users'
    }

    It 'groups browser-history tool output beneath WebHistory' {
        Get-IbisWebHistoryToolOutputDirectory -OutputRoot 'D:\Output' -Hostname 'TESTHOST' -ToolFolder 'BrowsingHistoryView' | Should Be 'D:\Output\TESTHOST\WebHistory\BrowsingHistoryView'
        Get-IbisWebHistoryToolOutputDirectory -OutputRoot 'D:\Output' -Hostname '' -ToolFolder 'ForensicWebHistory' | Should Be 'D:\Output\WebHistory\ForensicWebHistory'
    }

    It 'renames SumECmd timestamped CSV outputs to the host naming format' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $tempRoot '20260425062602_SumECmd_Output.csv') -Encoding ASCII

        try {
            $renamed = @(Rename-IbisSumECmdOutput -OutputDirectory $tempRoot -Hostname 'TESTHOST')

            $renamed.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $tempRoot 'TESTHOST-SumECmd-Output.csv') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips User Access Logs / SUM cleanly when the source folder is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisUserAccessLogsSum -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'ual'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues User Access Logs / SUM processing with failures noted when SumECmd is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $sumRoot = Join-Path $sourceRoot 'Windows\System32\LogFiles\Sum'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sumRoot -Force | Out-Null
        'ual' | Out-File -LiteralPath (Join-Path $sumRoot 'SystemIdentity.mdb') -Encoding ASCII

        try {
            $result = Invoke-IbisUserAccessLogsSum -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'ual'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips browser history cleanly when the Users folder is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisBrowsingHistoryView -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'browser-history'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'continues browser history processing with failures noted when BrowsingHistoryView is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $usersRoot = Join-Path $sourceRoot 'Users'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $usersRoot -Force | Out-Null

        try {
            $result = Invoke-IbisBrowsingHistoryView -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'browser-history'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
            $result.OutputPath | Should Be (Join-Path $outputRoot 'TESTHOST\WebHistory\BrowsingHistoryView\TESTHOST-BrowsingHistoryView-All-Users.csv')
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'does not prefix BrowsingHistoryView output filenames when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $usersRoot = Join-Path $sourceRoot 'Users'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $usersRoot -Force | Out-Null

        try {
            $result = Invoke-IbisBrowsingHistoryView -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname ''

            $result.OutputPath | Should Be (Join-Path $outputRoot 'WebHistory\BrowsingHistoryView\BrowsingHistoryView-All-Users.csv')
            $result.OutputPath.Contains('\HOST\') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'renames Forensic webhistory staged outputs to the host naming format' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stagingRoot = Join-Path $tempRoot 'Staging'
        $outputRoot = Join-Path $tempRoot 'Output'
        $nestedRoot = Join-Path $stagingRoot 'chrome'
        New-Item -ItemType Directory -Path $nestedRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $nestedRoot 'history.csv') -Encoding ASCII

        try {
            $moved = @(Move-IbisForensicWebHistoryOutput -StagingDirectory $stagingRoot -OutputDirectory $outputRoot -Hostname 'TESTHOST')

            $moved.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST-ForensicWebHistory-chrome-history.csv') | Should Be $true
            Test-Path -LiteralPath $stagingRoot | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'renames Forensic webhistory staged outputs without a hostname prefix when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $stagingRoot = Join-Path $tempRoot 'Staging'
        $outputRoot = Join-Path $tempRoot 'Output'
        $nestedRoot = Join-Path $stagingRoot 'chrome'
        New-Item -ItemType Directory -Path $nestedRoot -Force | Out-Null
        'csv' | Out-File -LiteralPath (Join-Path $nestedRoot 'history.csv') -Encoding ASCII

        try {
            $moved = @(Move-IbisForensicWebHistoryOutput -StagingDirectory $stagingRoot -OutputDirectory $outputRoot -Hostname '')

            $moved.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'ForensicWebHistory-chrome-history.csv') | Should Be $true
            Test-Path -LiteralPath $stagingRoot | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips Forensic webhistory cleanly when the source root is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        try {
            $result = Invoke-IbisForensicWebHistory -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'forensic-webhistory'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }

    It 'continues Forensic webhistory processing with failures noted when the tool is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisForensicWebHistory -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'forensic-webhistory'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips USB artefacts cleanly when the source root is absent' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'

        try {
            $result = Invoke-IbisParseUsbArtifacts -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'usb'
            $result.Status | Should Be 'Skipped'
            $result.JsonPath | Should Be $null
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }

    It 'continues USB artefact processing with failures noted when parseusbs is missing' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $outputRoot = Join-Path $tempRoot 'Output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisParseUsbArtifacts -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'

            $result.ModuleId | Should Be 'usb'
            $result.Status | Should Be 'Failed'
            Test-Path -LiteralPath $result.JsonPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis Velociraptor Results copy-out' {
    It 'finds and copies Results near the source root' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\Uploads\auto\C'
        $resultsRoot = Join-Path $tempRoot 'Collection\Results'
        $outputRoot = Join-Path $tempRoot 'Output'
        $resultFile = Join-Path $resultsRoot 'artifact.csv'

        New-Item -ItemType Directory -Path $sourceRoot | Out-Null
        New-Item -ItemType Directory -Path $resultsRoot | Out-Null
        'header,value' | Out-File -LiteralPath $resultFile -Encoding ASCII

        try {
            $found = Find-IbisVelociraptorResultsPath -SourceRoot $sourceRoot
            $found | Should Be $resultsRoot

            $result = Invoke-IbisVelociraptorResultsCopy -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $result.Status | Should Be 'Completed'
            $result.SourceItemCount | Should Be 1
            $result.CopiedItemCount | Should Be 1
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Velociraptor-Results\artifact.csv') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'copies Results directly under the output root when hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\Uploads\auto\C'
        $resultsRoot = Join-Path $tempRoot 'Collection\Results'
        $outputRoot = Join-Path $tempRoot 'Output'
        $resultFile = Join-Path $resultsRoot 'artifact.csv'

        New-Item -ItemType Directory -Path $sourceRoot | Out-Null
        New-Item -ItemType Directory -Path $resultsRoot | Out-Null
        'header,value' | Out-File -LiteralPath $resultFile -Encoding ASCII

        try {
            $result = Invoke-IbisVelociraptorResultsCopy -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname ''
            $result.Status | Should Be 'Completed'
            $result.OutputPath | Should Be (Join-Path $outputRoot 'Velociraptor-Results')
            Test-Path -LiteralPath (Join-Path $outputRoot 'Velociraptor-Results\artifact.csv') | Should Be $true
            Test-Path -LiteralPath (Join-Path $outputRoot 'HOST') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips cleanly when no Results folder exists near the source root' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\Uploads\auto\C'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot | Out-Null

        try {
            $found = Find-IbisVelociraptorResultsPath -SourceRoot $sourceRoot
            $found | Should Be $null

            $result = Invoke-IbisVelociraptorResultsCopy -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $result.Status | Should Be 'Skipped'
            $result.SourcePath | Should Be $null
            $result.SourceItemCount | Should Be 0
            $result.CopiedItemCount | Should Be 0
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Velociraptor-Results') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips cleanly when a Results folder exists but contains no files' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Collection\Uploads\auto\C'
        $resultsRoot = Join-Path $tempRoot 'Collection\Results'
        $emptyArtifactRoot = Join-Path $resultsRoot 'EmptyArtifact'
        $outputRoot = Join-Path $tempRoot 'Output'

        New-Item -ItemType Directory -Path $sourceRoot | Out-Null
        New-Item -ItemType Directory -Path $emptyArtifactRoot | Out-Null

        try {
            $result = Invoke-IbisVelociraptorResultsCopy -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'TESTHOST'
            $result.Status | Should Be 'Skipped'
            $result.SourcePath | Should Be $resultsRoot
            $result.SourceItemCount | Should Be 1
            $result.CopiedItemCount | Should Be 0
            Test-Path -LiteralPath (Join-Path $outputRoot 'TESTHOST\Velociraptor-Results') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}


Describe 'Ibis Eric Zimmerman .NET 10 tool metadata' {
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $config = Get-IbisConfig -ProjectRoot $projectRoot
    $zimmermanTools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config | Where-Object { $_.id -like 'zimmerman-*' })

    It 'finds the Eric Zimmerman tool definitions' {
        ($zimmermanTools.Count -gt 0) | Should Be $true
    }

    It 'downloads every Eric Zimmerman tool from the current .NET download path' {
        # Eric Zimmerman dropped the framework version from the download path when
        # the tools moved to .NET 10. The old net9 path now returns 404, so a
        # stale URL here would fail every EZTool download.
        foreach ($tool in $zimmermanTools) {
            $tool.downloadUrl | Should Match '^https://download\.ericzimmermanstools\.com/net/'
            $tool.downloadUrl | Should Not Match 'net9'
        }
    }

    It 'installs every Eric Zimmerman tool under the same net folder as Get-ZimmermanTools' {
        # Get-ZimmermanTools saves .NET 10 builds to <Dest>\net, with no version
        # in the folder name. Matching it lets both installers share one folder.
        foreach ($tool in $zimmermanTools) {
            $tool.installDirectory | Should Match '^EZTools\\net(\\|$)'
            $tool.executablePath | Should Match '^EZTools\\net\\'
        }
    }

    It 'treats any EZTools framework folder as a shared install directory' {
        # The shared-folder rule must not be pinned to one framework version, or
        # the next move would quietly back up unrelated tools.
        $coreText = Get-Content -LiteralPath (Join-Path $projectRoot 'modules\Ibis.Core.psm1') -Raw
        $coreText | Should Match "installDirectory -like 'EZTools\\net\*'"
    }
}

Describe 'Ibis release asset pattern handling' {
    It 'accepts a single asset pattern as a string' {
        $patterns = @(Get-IbisToolAssetPattern -ToolDefinition ([pscustomobject]@{ assetPattern = 'one.zip' }))
        $patterns.Count | Should Be 1
        $patterns[0] | Should Be 'one.zip'
    }

    It 'keeps an ordered list of asset patterns' {
        $patterns = @(Get-IbisToolAssetPattern -ToolDefinition ([pscustomobject]@{ assetPattern = @('new.tar.gz', 'old.zip') }))
        $patterns.Count | Should Be 2
        $patterns[0] | Should Be 'new.tar.gz'
        $patterns[1] | Should Be 'old.zip'
    }

    It 'ignores blank asset patterns' {
        $patterns = @(Get-IbisToolAssetPattern -ToolDefinition ([pscustomobject]@{ assetPattern = @('good.zip', '', $null) }))
        $patterns.Count | Should Be 1
    }

    It 'returns nothing when no asset pattern is configured' {
        $patterns = @(Get-IbisToolAssetPattern -ToolDefinition ([pscustomobject]@{ }))
        $patterns.Count | Should Be 0
    }

    It 'lists both DuckDB CLI asset names so a rename does not break the download' {
        # The reported failure was "No GitHub release asset matching
        # 'duckdb_cli-windows-amd64.zip' was found". DuckDB 2.0.0 renamed the
        # asset and changed it to .tar.gz, so both names are listed.
        $projectRoot = Split-Path -Parent $PSScriptRoot
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $duckdb = Get-IbisToolDefinitionById -ToolDefinitions $tools -Id 'duckdb'

        $patterns = @(Get-IbisToolAssetPattern -ToolDefinition $duckdb)
        $patterns[0] | Should Be 'duckdb-cli-windows-amd64.tar.gz'
        ($patterns -contains 'duckdb_cli-windows-amd64.zip') | Should Be $true
    }

    It 'lets DuckDB take its package type from the resolved asset' {
        $projectRoot = Split-Path -Parent $PSScriptRoot
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $duckdb = Get-IbisToolDefinitionById -ToolDefinitions $tools -Id 'duckdb'

        [string]::IsNullOrWhiteSpace($duckdb.packageType) | Should Be $true
        Resolve-IbisToolPackageType -ToolDefinition $duckdb -DownloadUrl 'https://github.com/duckdb/duckdb/releases/download/v2.0.0/duckdb-cli-windows-amd64.tar.gz' | Should Be 'tar.gz'
        Resolve-IbisToolPackageType -ToolDefinition $duckdb -DownloadUrl 'https://github.com/duckdb/duckdb/releases/download/v1.4.2/duckdb_cli-windows-amd64.zip' | Should Be 'zip'
    }
}

Describe 'Ibis package type resolution' {
    It 'prefers a declared package type' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ packageType = 'zip' }) -DownloadUrl 'https://example.test/thing.tar.gz' | Should Be 'zip'
    }

    It 'detects a tar.gz download' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/path/tool-windows-amd64.tar.gz' | Should Be 'tar.gz'
    }

    It 'detects a tgz download' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/tool.tgz' | Should Be 'tar.gz'
    }

    It 'detects a zip download' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/tool.zip' | Should Be 'zip'
    }

    It 'falls back to a single file download' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/tool.exe' | Should Be 'file'
    }

    It 'ignores a query string when detecting the package type' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/tool.tar.gz?token=abc' | Should Be 'tar.gz'
    }

    It 'finds the Windows tar executable for tar.gz releases' {
        # Windows 10 1803 and later ship bsdtar, so a .tar.gz asset needs no
        # extra tool. The 7-Zip path stays as a fallback only.
        $tarPath = Get-IbisTarPath
        [string]::IsNullOrWhiteSpace($tarPath) | Should Be $false
        Test-Path -LiteralPath $tarPath -PathType Leaf | Should Be $true
    }
}

Describe 'Ibis .NET runtime prerequisite' {
    It 'reports the .NET 10 runtime as present when a matching shared runtime exists' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($tempRoot, 'shared', 'Microsoft.NETCore.App', '10.0.3')) -Force | Out-Null
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($tempRoot, 'shared', 'Microsoft.WindowsDesktop.App', '10.0.3')) -Force | Out-Null

        try {
            $status = Get-IbisDotNetRuntimeStatus -DotNetRoot $tempRoot
            $status.Present | Should Be $true
            $status.MinimumMajorVersion | Should Be 10
            ($status.MatchingRuntimeVersions -contains '10.0.3') | Should Be $true
            ($status.MatchingDesktopRuntimeVersions -contains '10.0.3') | Should Be $true
            $status.Message | Should Match '\.NET 10 runtime detected'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'reports the .NET 10 runtime as missing when only an older runtime exists' {
        # This is the state of an analyst VM that was ready for the .NET 9
        # EZTools. Every EZTool would exit with a framework error instead.
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($tempRoot, 'shared', 'Microsoft.NETCore.App', '9.0.21')) -Force | Out-Null

        try {
            $status = Get-IbisDotNetRuntimeStatus -DotNetRoot $tempRoot
            $status.Present | Should Be $false
            ($status.RuntimeVersions -contains '9.0.21') | Should Be $true
            $status.Message | Should Match '9\.0\.21'
            $status.Message | Should Match 'need the \.NET 10 runtime'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'reports the .NET runtime as missing when no runtime folder exists' {
        $status = Get-IbisDotNetRuntimeStatus -DotNetRoot ([System.IO.Path]::Combine('E:\NoSuchDrive', 'dotnet'))
        $status.Present | Should Be $false
        $status.RuntimeVersions.Count | Should Be 0
        $status.Message | Should Match 'No \.NET runtime was detected'
    }

    It 'orders runtime versions numerically rather than as text' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        foreach ($version in @('10.0.2', '10.0.13', '9.0.21')) {
            New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($tempRoot, 'shared', 'Microsoft.NETCore.App', $version)) -Force | Out-Null
        }

        try {
            $status = Get-IbisDotNetRuntimeStatus -DotNetRoot $tempRoot
            $status.HighestRuntimeVersion | Should Be '10.0.13'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'treats a preview runtime folder as a usable runtime' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($tempRoot, 'shared', 'Microsoft.NETCore.App', '10.0.0-rc.2.25451.107')) -Force | Out-Null

        try {
            (Get-IbisDotNetRuntimeStatus -DotNetRoot $tempRoot).Present | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'links to the matching Microsoft download page' {
        (Get-IbisDotNetRuntimeStatus -DotNetRoot 'E:\NoSuchDrive\dotnet').MicrosoftUrl | Should Be 'https://dotnet.microsoft.com/download/dotnet/10.0'
    }

    It 'shows the .NET runtime beside the Visual C++ check in the runtime prerequisites step' {
        $guiText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Gui.psm1') -Raw

        $guiText | Should Match '\$dotNetStatusLabel'
        $guiText | Should Match '\$runtimePrereqGroup\.Controls\.Add\(\$dotNetStatusLabel\)'
        $guiText | Should Match '\$openDotNetPageButton\.Add_Click'
        $guiText | Should Match 'Get-IbisDotNetRuntimeStatus'
        # The step is only ready when both runtimes are present.
        $guiText | Should Match '\$runtimeReady = \(\$vcStatus\.Present -and \$dotNetStatus\.Present\)'
    }
}

Describe 'Ibis launcher' {
    $projectRoot = Split-Path -Parent $PSScriptRoot
    $launcherPath = Join-Path $projectRoot 'Ibis.cmd'

    It 'ships a double-click launcher beside Run-Ibis.ps1' {
        Test-Path -LiteralPath $launcherPath -PathType Leaf | Should Be $true
    }

    $launcherText = if (Test-Path -LiteralPath $launcherPath -PathType Leaf) { Get-Content -LiteralPath $launcherPath -Raw } else { '' }

    It 'starts Run-Ibis.ps1 without changing the machine execution policy' {
        # -ExecutionPolicy Bypass applies to the new process only, which is what
        # saves the analyst from changing the policy by hand.
        $launcherText | Should Match '-NoProfile -ExecutionPolicy Bypass -File'
        $launcherText | Should Match 'Run-Ibis\.ps1'
        $launcherText | Should Not Match 'Set-ExecutionPolicy'
    }

    It 'asks for Administrator rights before starting' {
        # Defender exclusions and Windows long paths both need elevation.
        $launcherText | Should Match 'fltmc'
        $launcherText | Should Match '-Verb RunAs'
    }

    It 'still starts Ibis when elevation is declined' {
        # The analyst stays in control: a declined UAC prompt must not block a
        # read-only triage run.
        $launcherText | Should Match 'IBIS_ELEVATED'
        $launcherText | Should Match 'cannot add Defender exclusions'
        $launcherText | Should Match '/noadmin'
    }

    It 'does not re-prompt for elevation in a loop' {
        $launcherText | Should Match '/elevated'
    }

    It 'unblocks the launcher along with the PowerShell files' {
        # A launcher still carrying the internet-origin mark raises a SmartScreen
        # warning the moment the analyst double-clicks it, before Ibis can say
        # anything. It is the first file touched, so it is unblocked with the rest.
        $files = @(Get-IbisProjectScriptFile -ProjectRoot 'C:\Tools\Ibis')
        ($files | Where-Object { $_ -like '*\Ibis.cmd' }).Count | Should Be 1
        ($files | Where-Object { $_ -like '*\Run-Ibis.ps1' }).Count | Should Be 1
    }

    It 'keeps CRLF line endings so cmd.exe parses its labels' {
        $bytes = [System.IO.File]::ReadAllBytes($launcherPath)
        $text = [System.Text.Encoding]::ASCII.GetString($bytes)
        ([regex]::Matches($text, "`n").Count -gt 0) | Should Be $true
        # Every newline must be part of a CRLF pair.
        ([regex]::Matches($text, "`n").Count) | Should Be ([regex]::Matches($text, "`r`n").Count)
    }
}

Describe 'Ibis replayed hive promotion' {
    function New-IbisTestReplayRoot {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path (Join-Path $root 'staging') -Force | Out-Null
        New-Item -ItemType Directory -Path (Join-Path $root 'cache') -Force | Out-Null
        $root
    }

    It 'prefers a replayed hive that kept its own name' {
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            'exact' | Out-File -LiteralPath (Join-Path $staging 'NTUSER.dat') -Encoding ASCII
            'other' | Out-File -LiteralPath (Join-Path $staging 'C__Working_NTUSER.dat') -Encoding ASCII

            $chosen = Select-IbisReplayedHiveFile -StagingDirectory $staging -HiveFileName 'NTUSER.dat'
            $chosen.Name | Should Be 'NTUSER.dat'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'takes the renamed hive rla 2026.10 writes' {
        # rla 2026.10 names the output drive_profile_name even without --cn, so
        # the cleaned NTUSER.dat arrives as something like C__Working_NTUSER.dat.
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            'replayed' | Out-File -LiteralPath (Join-Path $staging 'C__Working_NTUSER.dat') -Encoding ASCII

            $chosen = Select-IbisReplayedHiveFile -StagingDirectory $staging -HiveFileName 'NTUSER.dat'
            $chosen.Name | Should Be 'C__Working_NTUSER.dat'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'finds a hive rla rebuilt under its original path' {
        # If --nop is ignored, rla recreates <out>\C\Users\User\NTUSER.dat.
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            $nested = [System.IO.Path]::Combine($staging, 'C', 'Users', 'User')
            New-Item -ItemType Directory -Path $nested -Force | Out-Null
            'replayed' | Out-File -LiteralPath (Join-Path $nested 'NTUSER.dat') -Encoding ASCII

            $chosen = Select-IbisReplayedHiveFile -StagingDirectory $staging -HiveFileName 'NTUSER.dat'
            $chosen.Name | Should Be 'NTUSER.dat'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'ignores transaction logs when choosing the replayed hive' {
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            'log1' | Out-File -LiteralPath (Join-Path $staging 'NTUSER.DAT.LOG1') -Encoding ASCII
            'log2' | Out-File -LiteralPath (Join-Path $staging 'NTUSER.DAT.LOG2') -Encoding ASCII
            'idx' | Out-File -LiteralPath (Join-Path $staging 'NTUSER.DAT.LOG2.idx') -Encoding ASCII
            'replayed' | Out-File -LiteralPath (Join-Path $staging 'C__Working_NTUSER.dat') -Encoding ASCII

            $chosen = Select-IbisReplayedHiveFile -StagingDirectory $staging -HiveFileName 'NTUSER.dat'
            $chosen.Name | Should Be 'C__Working_NTUSER.dat'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'returns nothing when rla wrote no hive' {
        $root = New-IbisTestReplayRoot
        try {
            Select-IbisReplayedHiveFile -StagingDirectory (Join-Path $root 'staging') -HiveFileName 'NTUSER.dat' | Should Be $null
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'returns nothing when the staging folder is absent' {
        Select-IbisReplayedHiveFile -StagingDirectory ([System.IO.Path]::Combine('E:\NoSuchDrive', 'staging')) -HiveFileName 'NTUSER.dat' | Should Be $null
    }

    It 'replaces the cached hive with the replayed one' {
        # This is the whole point: without it, every later tool reads the dirty
        # hive while the cleaned one sits unused beside it.
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            $hivePath = Join-Path (Join-Path $root 'cache') 'NTUSER.dat'
            'dirty' | Out-File -LiteralPath $hivePath -Encoding ASCII
            'replayed' | Out-File -LiteralPath (Join-Path $staging 'C__Working_NTUSER.dat') -Encoding ASCII

            $promotion = Update-IbisPreparedHiveFromReplay -StagingDirectory $staging -HivePath $hivePath

            $promotion.Promoted | Should Be $true
            $promotion.ReplayedHiveName | Should Be 'C__Working_NTUSER.dat'
            (Get-Content -LiteralPath $hivePath) | Should Be 'replayed'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'leaves the cached hive alone when rla wrote nothing' {
        $root = New-IbisTestReplayRoot
        try {
            $hivePath = Join-Path (Join-Path $root 'cache') 'NTUSER.dat'
            'cached' | Out-File -LiteralPath $hivePath -Encoding ASCII

            $promotion = Update-IbisPreparedHiveFromReplay -StagingDirectory (Join-Path $root 'staging') -HivePath $hivePath

            $promotion.Promoted | Should Be $false
            $promotion.ReplayedHivePath | Should Be $null
            (Get-Content -LiteralPath $hivePath) | Should Be 'cached'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'clears the read-only attribute on the promoted hive' {
        $root = New-IbisTestReplayRoot
        try {
            $staging = Join-Path $root 'staging'
            $hivePath = Join-Path (Join-Path $root 'cache') 'NTUSER.dat'
            'dirty' | Out-File -LiteralPath $hivePath -Encoding ASCII
            $replayedPath = Join-Path $staging 'C__Working_NTUSER.dat'
            'replayed' | Out-File -LiteralPath $replayedPath -Encoding ASCII
            (Get-Item -LiteralPath $replayedPath -Force).IsReadOnly = $true

            [void](Update-IbisPreparedHiveFromReplay -StagingDirectory $staging -HivePath $hivePath)

            (Get-Item -LiteralPath $hivePath -Force).IsReadOnly | Should Be $false
        }
        finally {
            Get-ChildItem -LiteralPath $root -Recurse -File -Force | ForEach-Object { $_.IsReadOnly = $false }
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'runs rla into a staging folder of its own' {
        # The hive cache already holds the hive and its transaction logs, so rla
        # must not write into it: there would be no reliable way to tell the
        # replayed hive apart from everything else there.
        $coreText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Core.psm1') -Raw

        $coreText | Should Match "replayStagingDirectory = Join-Path \`$OutputDirectory '_rla'"
        $coreText | Should Match "'--out', \`$replayStagingDirectory, '--nop'"
        $coreText | Should Match 'Update-IbisPreparedHiveFromReplay -StagingDirectory \$replayStagingDirectory'
    }
}

Describe 'Ibis process exit reporting' {
    It 'names a normal exit by its code' {
        Format-IbisProcessExitCode -ExitCode 0 | Should Be 'code 0'
        Format-IbisProcessExitCode -ExitCode 1 | Should Be 'code 1'
    }

    It 'names a missing exit code' {
        Format-IbisProcessExitCode -ExitCode $null | Should Be 'no exit code'
    }

    It 'names the crash Hayabusa 4.2.0 died with' {
        # -1073740791 is 0xC0000409. Reported as a plain code it reads like the
        # tool chose to stop, and sends the analyst hunting for a bad option.
        Format-IbisProcessExitCode -ExitCode -1073740791 | Should Be 'crash 0xC0000409 (stack buffer overrun)'
    }

    It 'names other common Windows crashes' {
        Format-IbisProcessExitCode -ExitCode -1073741819 | Should Be 'crash 0xC0000005 (access violation)'
        Format-IbisProcessExitCode -ExitCode -1073740940 | Should Be 'crash 0xC0000374 (heap corruption)'
        Format-IbisProcessExitCode -ExitCode -1073741571 | Should Be 'crash 0xC00000FD (stack overflow)'
    }

    It 'still reports an unrecognised crash as a crash' {
        Format-IbisProcessExitCode -ExitCode -1073741000 | Should Match '^crash 0x[0-9A-F]{8}$'
    }

    It 'tells a crash apart from a non-zero exit' {
        Test-IbisProcessCrashed -ExitCode -1073740791 | Should Be $true
        Test-IbisProcessCrashed -ExitCode 1 | Should Be $false
        Test-IbisProcessCrashed -ExitCode 0 | Should Be $false
        Test-IbisProcessCrashed -ExitCode $null | Should Be $false
    }
}

Describe 'Ibis failed tool output capture' {
    It 'saves stdout as well as stderr' {
        # JLECmd exited 1 with an empty stderr: the Eric Zimmerman tools report
        # parse problems on stdout, so saving stderr alone left nothing to read.
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        try {
            $saved = @(Save-IbisToolOutputForFailure -WorkingDirectory $tempRoot -BaseFileName 'JLECmd' -ProcessResult ([pscustomobject]@{
                StandardOutput = 'Could not parse one jump list'
                StandardError = 'some error text'
            }))

            $saved.Count | Should Be 2
            Test-Path -LiteralPath (Join-Path $tempRoot 'JLECmd.stdout.txt') | Should Be $true
            Test-Path -LiteralPath (Join-Path $tempRoot 'JLECmd.stderr.txt') | Should Be $true
            (Get-Content -LiteralPath (Join-Path $tempRoot 'JLECmd.stdout.txt') -Raw) | Should Match 'Could not parse one jump list'
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
        }
    }

    It 'skips a stream that has nothing in it' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        try {
            $saved = @(Save-IbisToolOutputForFailure -WorkingDirectory $tempRoot -BaseFileName 'JLECmd' -ProcessResult ([pscustomobject]@{
                StandardOutput = 'only stdout here'
                StandardError = '   '
            }))

            $saved.Count | Should Be 1
            Test-Path -LiteralPath (Join-Path $tempRoot 'JLECmd.stderr.txt') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
        }
    }

    It 'writes nothing when both streams are empty' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        try {
            $saved = @(Save-IbisToolOutputForFailure -WorkingDirectory $tempRoot -BaseFileName 'JLECmd' -ProcessResult ([pscustomobject]@{
                StandardOutput = ''
                StandardError = ''
            }))

            $saved.Count | Should Be 0
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) { Remove-Item -LiteralPath $tempRoot -Recurse -Force }
        }
    }

    It 'handles a missing process result without throwing' {
        @(Save-IbisToolOutputForFailure -WorkingDirectory 'E:\NoSuchDrive\working' -BaseFileName 'JLECmd' -ProcessResult $null).Count | Should Be 0
    }

    It 'keeps failed user artefact diagnostics under _Working' {
        # Diagnostics belong beside the results, not among them.
        $coreText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Core.psm1') -Raw
        $coreText | Should Match "Save-IbisToolOutputForFailure ``\r?\n\s+-WorkingDirectory \(Join-Path \`$OutputDirectory '_Working'\)"
    }
}

Describe 'Ibis incomplete Hayabusa timeline handling' {
    It 'names the quarantined timeline so nothing reads it as a timeline' {
        $name = Get-IbisIncompleteHayabusaTimelineName -TimelinePath 'C:\Export\HOST\EventLogs\Hayabusa\HOST-Hayabusa-EventLogs-SuperVerbose.jsonl'
        $name | Should Be 'HOST-Hayabusa-EventLogs-SuperVerbose.incomplete.jsonl.txt'
        $name | Should Not Match '\.jsonl$'
    }

    It 'moves a timeline from a crashed run into _Working' {
        # Left in place, Takajo reads a truncated timeline as a finished one and
        # every Takajo result is quietly built on part of the evidence.
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        try {
            $timelinePath = Join-Path $tempRoot 'HOST-Hayabusa-EventLogs-SuperVerbose.jsonl'
            'partial line' | Out-File -LiteralPath $timelinePath -Encoding UTF8
            $workingDirectory = Join-Path $tempRoot '_Working'

            $moved = Move-IbisIncompleteHayabusaTimeline -TimelinePath $timelinePath -WorkingDirectory $workingDirectory

            Test-Path -LiteralPath $timelinePath | Should Be $false
            Test-Path -LiteralPath $moved | Should Be $true
            $moved | Should Match 'incomplete\.jsonl\.txt$'
            (Get-Content -LiteralPath $moved -Raw) | Should Match 'partial line'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'does nothing when the crashed run wrote no timeline' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        try {
            Move-IbisIncompleteHayabusaTimeline -TimelinePath (Join-Path $tempRoot 'absent.jsonl') -WorkingDirectory (Join-Path $tempRoot '_Working') | Should Be $null
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'tells Takajo to point at the incomplete timeline rather than say Hayabusa never ran' {
        $coreText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Core.psm1') -Raw
        $coreText | Should Match 'Takajo skipped because the Hayabusa JSONL timeline is incomplete'
    }

    It 'moves the incomplete timeline aside when the JSONL pass fails' {
        $coreText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Core.psm1') -Raw
        $coreText | Should Match 'Move-IbisIncompleteHayabusaTimeline -TimelinePath \$hayabusaJsonlPath'
    }

    It 'saves Hayabusa output when a pass fails' {
        # Hayabusa was the one tool whose output was never kept, which is why a
        # crash left only an exit code to go on.
        $coreText = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'modules\Ibis.Core.psm1') -Raw
        $coreText | Should Match "Suffix 'Hayabusa-csv'"
        $coreText | Should Match "Suffix 'Hayabusa-jsonl'"
    }
}

Describe 'Ibis ParseUSBs empty event log handling' {
    function New-IbisTestUsbSource {
        param([hashtable]$EventLogs)

        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $configDirectory = [System.IO.Path]::Combine($root, 'source', 'Windows', 'System32', 'config')
        $logDirectory = [System.IO.Path]::Combine($root, 'source', 'Windows', 'System32', 'winevt', 'Logs')
        New-Item -ItemType Directory -Path $configDirectory -Force | Out-Null
        New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($root, 'source', 'Users')) -Force | Out-Null
        'SYSTEM' | Out-File -LiteralPath (Join-Path $configDirectory 'SYSTEM') -Encoding ASCII
        'SOFTWARE' | Out-File -LiteralPath (Join-Path $configDirectory 'SOFTWARE') -Encoding ASCII

        foreach ($logName in $EventLogs.Keys) {
            $path = Join-Path $logDirectory $logName
            if ($EventLogs[$logName] -eq 0) {
                [System.IO.File]::WriteAllBytes($path, @())
            }
            else {
                [System.IO.File]::WriteAllBytes($path, (New-Object byte[] $EventLogs[$logName]))
            }
        }

        [pscustomobject]@{
            Root = $root
            SourceRoot = Join-Path $root 'source'
            StagingDirectory = Join-Path $root 'staging'
        }
    }

    It 'leaves an empty USB event log out of the staging area' {
        # ParseUSBs memory-maps every event log it finds and dies on an empty one
        # with 'cannot mmap an empty file', losing the registry and LNK results
        # as well. An empty channel is normal in a triage collection.
        $fixture = New-IbisTestUsbSource -EventLogs @{
            'Microsoft-Windows-Partition%4Diagnostic.evtx' = 0
            'Microsoft-Windows-Storsvc%4Diagnostic.evtx' = 2048
        }
        try {
            $staging = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $fixture.SourceRoot -StagingDirectory $fixture.StagingDirectory

            $staging.EventLogCount | Should Be 1
            $staging.EventLogs[0].Name | Should Be 'Microsoft-Windows-Storsvc%4Diagnostic.evtx'
            $staging.SkippedEventLogCount | Should Be 1
            $staging.SkippedEventLogs[0].Name | Should Be 'Microsoft-Windows-Partition%4Diagnostic.evtx'
            $staging.SkippedEventLogs[0].Reason | Should Match 'empty'
            $staging.Message | Should Match 'empty event log'

            $stagedLogDirectory = [System.IO.Path]::Combine($fixture.StagingDirectory, 'Windows', 'System32', 'winevt', 'Logs')
            Test-Path -LiteralPath (Join-Path $stagedLogDirectory 'Microsoft-Windows-Partition%4Diagnostic.evtx') | Should Be $false
            Test-Path -LiteralPath (Join-Path $stagedLogDirectory 'Microsoft-Windows-Storsvc%4Diagnostic.evtx') | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $fixture.Root -Recurse -Force
        }
    }

    It 'stages both USB event logs when neither is empty' {
        $fixture = New-IbisTestUsbSource -EventLogs @{
            'Microsoft-Windows-Partition%4Diagnostic.evtx' = 1024
            'Microsoft-Windows-Storsvc%4Diagnostic.evtx' = 2048
        }
        try {
            $staging = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $fixture.SourceRoot -StagingDirectory $fixture.StagingDirectory

            $staging.EventLogCount | Should Be 2
            $staging.SkippedEventLogCount | Should Be 0
            $staging.Message | Should Not Match 'empty event log'
        }
        finally {
            Remove-Item -LiteralPath $fixture.Root -Recurse -Force
        }
    }

    It 'reports no event logs when every one of them is empty' {
        $fixture = New-IbisTestUsbSource -EventLogs @{
            'Microsoft-Windows-Partition%4Diagnostic.evtx' = 0
            'Microsoft-Windows-Storsvc%4Diagnostic.evtx' = 0
        }
        try {
            $staging = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $fixture.SourceRoot -StagingDirectory $fixture.StagingDirectory

            $staging.EventLogCount | Should Be 0
            $staging.SkippedEventLogCount | Should Be 2
        }
        finally {
            Remove-Item -LiteralPath $fixture.Root -Recurse -Force
        }
    }
}

Describe 'Ibis JLECmd jump list folders' {
    It 'points JLECmd at the two jump list folders, not at Recent' {
        # JLECmd 2026.10 hands every entry under Recent to its custom jump list
        # reader, including both jump list folders and desktop.ini, so it exits
        # 1 on every profile even when each real jump list parsed.
        $folders = @(Get-IbisJumpListSourceFolder -RecentPath 'E:\Users\Alice\AppData\Roaming\Microsoft\Windows\Recent' -OutputDirectory 'F:\Out\Alice\JumpLists')

        $folders.Count | Should Be 2
        $folders[0].SourceDirectory | Should Be 'E:\Users\Alice\AppData\Roaming\Microsoft\Windows\Recent\AutomaticDestinations'
        $folders[1].SourceDirectory | Should Be 'E:\Users\Alice\AppData\Roaming\Microsoft\Windows\Recent\CustomDestinations'
        foreach ($folder in $folders) {
            $folder.SourceDirectory | Should Not Be 'E:\Users\Alice\AppData\Roaming\Microsoft\Windows\Recent'
        }
    }

    It 'gives each JLECmd run its own output folder' {
        # Both runs write files with the same base names, so a shared folder
        # would let the second run overwrite the first run's CSV.
        $folders = @(Get-IbisJumpListSourceFolder -RecentPath 'E:\Recent' -OutputDirectory 'F:\Out\JumpLists')

        $folders[0].OutputDirectory | Should Be 'F:\Out\JumpLists\AutomaticDestinations'
        $folders[1].OutputDirectory | Should Be 'F:\Out\JumpLists\CustomDestinations'
        $folders[0].OutputDirectory | Should Not Be $folders[1].OutputDirectory
    }

    It 'names each run so the summary tells them apart' {
        $folders = @(Get-IbisJumpListSourceFolder -RecentPath 'E:\Recent' -OutputDirectory 'F:\Out\JumpLists')

        $folders[0].Artifact | Should Be 'JumpLists (Automatic)'
        $folders[1].Artifact | Should Be 'JumpLists (Custom)'
    }

    It 'builds the JLECmd arguments for one folder' {
        (Get-IbisJlecmdArgumentList -SourceDirectory 'E:\Recent\AutomaticDestinations' -OutputDirectory 'F:\Out\JumpLists\AutomaticDestinations') -join ' ' |
            Should Be '-d E:\Recent\AutomaticDestinations --all --csv F:\Out\JumpLists\AutomaticDestinations --html F:\Out\JumpLists\AutomaticDestinations -q --fd'
    }

    It 'skips only the missing jump list folder and still reads the other' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'Evidence'
        $recent = Join-Path $sourceRoot 'Users\Alice\AppData\Roaming\Microsoft\Windows\Recent'
        New-Item -ItemType Directory -Path (Join-Path $recent 'AutomaticDestinations') -Force | Out-Null
        'desktop.ini content' | Out-File -LiteralPath (Join-Path $recent 'desktop.ini') -Encoding ASCII

        try {
            $result = Invoke-IbisUserArtifacts -ToolsRoot $tempRoot -ToolDefinitions @() -SourceRoot $sourceRoot -OutputRoot (Join-Path $tempRoot 'Output') -Hostname 'TESTHOST'
            $alice = @($result.Users | Where-Object { $_.UserName -eq 'Alice' })[0]
            $jumpListResults = @($alice.ToolResults | Where-Object { $_.ToolId -eq 'zimmerman-jlecmd' })

            $jumpListResults.Count | Should Be 2
            $automatic = @($jumpListResults | Where-Object { $_.SourceDirectory -like '*\AutomaticDestinations' })[0]
            $custom = @($jumpListResults | Where-Object { $_.SourceDirectory -like '*\CustomDestinations' })[0]
            # The tool is not configured here, so the present folder fails at the
            # tool lookup, which proves it was attempted. The absent one skips.
            $automatic.Status | Should Be 'Failed'
            $custom.Status | Should Be 'Skipped'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }
}

Describe 'Ibis MSI tool packages' {
    It 'detects an msi download' {
        Resolve-IbisToolPackageType -ToolDefinition ([pscustomobject]@{ }) -DownloadUrl 'https://example.test/LogParser.msi' | Should Be 'msi'
    }

    It 'defines Log Parser as a hash-checked MSI under the tools root' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $tools = @(Get-IbisToolDefinition -ProjectRoot $projectRoot -Config $config)
        $logParser = Get-IbisToolDefinitionById -ToolDefinitions $tools -Id 'logparser'

        $logParser | Should Not BeNullOrEmpty
        $logParser.DefinitionError | Should BeNullOrEmpty
        Resolve-IbisToolPackageType -ToolDefinition $logParser -DownloadUrl $logParser.downloadUrl | Should Be 'msi'
        $logParser.downloadUrl | Should Match '^https://download\.microsoft\.com/.+/LogParser\.msi$'
        $logParser.sha256 | Should Match '^[0-9A-F]{64}$'
        $logParser.publishFromExecutableParent | Should Be $true
        $logParser.defenderExclusionRecommended | Should BeNullOrEmpty
        Get-IbisToolExpectedPath -ToolsRoot 'C:\DFIR\Tools' -ToolDefinition $logParser | Should Be 'C:\DFIR\Tools\LogParser\LogParser.exe'
        Get-IbisToolInstallDirectory -ToolsRoot 'C:\DFIR\Tools' -ToolDefinition $logParser | Should Be 'C:\DFIR\Tools\LogParser'
    }

    It 'quotes msiexec property values the way msiexec expects' {
        # msiexec rejects "TARGETDIR=C:\a b" and opens a help window that waits
        # for a click, so the value is quoted after the equals sign.
        $arguments = Get-IbisMsiExecArgumentString -PackagePath 'C:\Temp dir\d\LogParser.msi' -TargetDirectory 'C:\Temp dir\x\' -LogPath 'C:\DFIR\Tools\logparser-msiexec.log'

        $arguments | Should Be '/a "C:\Temp dir\d\LogParser.msi" /qn TARGETDIR="C:\Temp dir\x" /L*v "C:\DFIR\Tools\logparser-msiexec.log"'
    }

    It 'refuses an msiexec path that contains a double quote' {
        # Pester 3.4 'Should Throw' gave a false failure here under PowerShell 7
        # in a full run only, so the throw is caught explicitly.
        $message = $null
        try {
            Get-IbisMsiExecArgumentString -PackagePath 'C:\a"b.msi' -TargetDirectory 'C:\x' -LogPath 'C:\x.log' | Out-Null
        }
        catch {
            $message = $_.Exception.Message
        }

        $message | Should Match 'double quote'
    }

    It 'passes a raw argument string to the process unchanged' {
        $cmdPath = [System.IO.Path]::Combine($env:SystemRoot, 'System32', 'cmd.exe')
        $result = Invoke-IbisProcessCapture -FilePath $cmdPath -ArgumentString '/c echo TARGETDIR="C:\a b"'

        $result.ExitCode | Should Be 0
        $result.StandardOutput.Trim() | Should Be 'TARGETDIR="C:\a b"'
        $result.CommandLine | Should Match ([regex]::Escape('/c echo TARGETDIR="C:\a b"') + '$')
    }

    It 'names common msiexec exit codes' {
        Get-IbisMsiExecExitCodeMessage -ExitCode 1618 | Should Match 'code 1618 \(another installation is already in progress'
        Get-IbisMsiExecExitCodeMessage -ExitCode 1639 | Should Match 'invalid command line'
        Get-IbisMsiExecExitCodeMessage -ExitCode 42 | Should Be 'msiexec exited with code 42.'
        Get-IbisMsiExecExitCodeMessage -ExitCode $null | Should Be 'msiexec gave no exit code.'
    }

    It 'checks a file against an expected SHA-256 in any letter case' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        $file = Join-Path $tempRoot 'payload.bin'
        [System.IO.File]::WriteAllBytes($file, [byte[]](1, 2, 3))

        try {
            $expected = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash
            (Test-IbisFileHash -LiteralPath $file -ExpectedSha256 $expected.ToLowerInvariant()).Matches | Should Be $true

            $mismatch = Test-IbisFileHash -LiteralPath $file -ExpectedSha256 ('0' * 64)
            $mismatch.Matches | Should Be $false
            $mismatch.Actual | Should Be $expected
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'publishes only the folder that holds the executable from an MSI administrative image' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $extractRoot = Join-Path $tempRoot 'x'
        $programRoot = [System.IO.Path]::Combine($extractRoot, 'program files', 'Log Parser 2.2')
        New-Item -ItemType Directory -Path (Join-Path $programRoot 'Samples\LogParser.exe-not-here') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $programRoot 'LogParser.exe') -Value 'exe'
        Set-Content -LiteralPath (Join-Path $extractRoot 'LogParser.msi') -Value 'msi'
        $tool = [pscustomobject]@{ id = 'logparser'; name = 'Log Parser'; executablePath = 'LogParser\LogParser.exe'; publishFromExecutableParent = $true }

        try {
            Get-IbisToolPublishSource -ExtractDirectory $extractRoot -ToolDefinition $tool | Should Be $programRoot

            Remove-Item -LiteralPath (Join-Path $programRoot 'LogParser.exe') -Force
            Get-IbisToolPublishSource -ExtractDirectory $extractRoot -ToolDefinition $tool | Should Be $extractRoot
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'installs nothing when the downloaded file fails its hash check' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $toolsRoot = Join-Path $tempRoot 'Tools'
        $tool = [pscustomobject]@{
            id = 'hash-test'
            name = 'Hash Test'
            executablePath = 'HashTest\HashTest.exe'
            installDirectory = 'HashTest'
            packageType = 'msi'
            downloadUrl = 'https://example.test/HashTest.msi'
            sha256 = ('0' * 64)
        }

        Mock -ModuleName Ibis.Core Invoke-IbisDownloadFile { Set-Content -LiteralPath $DestinationPath -Value 'not the real package' }
        Mock -ModuleName Ibis.Core Expand-IbisMsiPackage { throw 'Expand-IbisMsiPackage must not run after a hash mismatch.' }

        try {
            { Invoke-IbisInstallTool -ToolsRoot $toolsRoot -ToolDefinition $tool } | Should Throw 'SHA-256'
            Assert-MockCalled -ModuleName Ibis.Core Expand-IbisMsiPackage -Times 0 -Exactly
            Test-Path -LiteralPath (Join-Path $toolsRoot 'HashTest\HashTest.exe') | Should Be $false
        }
        finally {
            if (Test-Path -LiteralPath $tempRoot) {
                Remove-Item -LiteralPath $tempRoot -Recurse -Force
            }
        }
    }
}

Describe 'Ibis IIS config copy-out' {
    $fixturePath = Join-Path $projectRoot 'tests\fixtures\iis\applicationHost.config'

    function New-IbisIisTestEvidence {
        param([string]$Root)

        $configDirectory = [System.IO.Path]::Combine($Root, 'Windows\System32\inetsrv\config')
        foreach ($directory in @($configDirectory, [System.IO.Path]::Combine($Root, 'inetpub\wwwroot\uploads'), [System.IO.Path]::Combine($Root, 'inetpub\history\CFGHISTORY_0000000001'), [System.IO.Path]::Combine($Root, 'Sites\intranet'), [System.IO.Path]::Combine($Root, 'Sites\FREB\W3SVC2'))) {
            New-Item -ItemType Directory -Path $directory -Force | Out-Null
        }
        Copy-Item -LiteralPath $fixturePath -Destination $configDirectory
        Set-Content -LiteralPath ([System.IO.Path]::Combine($Root, 'inetpub\history\CFGHISTORY_0000000001\applicationHost.config')) -Value 'history'
        Set-Content -LiteralPath ([System.IO.Path]::Combine($Root, 'inetpub\wwwroot\web.config')) -Value 'root'
        Set-Content -LiteralPath ([System.IO.Path]::Combine($Root, 'inetpub\wwwroot\uploads\web.config')) -Value 'uploads'
        Set-Content -LiteralPath ([System.IO.Path]::Combine($Root, 'Sites\intranet\web.config')) -Value 'intranet'
        Set-Content -LiteralPath ([System.IO.Path]::Combine($Root, 'Sites\FREB\W3SVC2\fr000001.xml')) -Value '<failedRequest />'
    }

    It 'maps configured IIS paths onto the evidence source root' {
        $root = 'E:\Evidence\C'

        $resolved = Resolve-IbisIisEvidencePath -SourceRoot $root -Path '%SystemDrive%\inetpub\logs\LogFiles\W3SVC1'
        $resolved.InEvidence | Should Be $true
        $resolved.EvidencePath | Should Be 'E:\Evidence\C\inetpub\logs\LogFiles\W3SVC1'

        (Resolve-IbisIisEvidencePath -SourceRoot $root -Path 'c:\Sites\intranet').EvidencePath | Should Be 'E:\Evidence\C\Sites\intranet'
        (Resolve-IbisIisEvidencePath -SourceRoot $root -Path '%windir%\System32\LogFiles').EvidencePath | Should Be 'E:\Evidence\C\Windows\System32\LogFiles'
    }

    It 'says why a configured path is not in the evidence' {
        $root = 'E:\Evidence\C'

        $otherDrive = Resolve-IbisIisEvidencePath -SourceRoot $root -Path 'D:\IISLogs'
        $otherDrive.InEvidence | Should Be $false
        $otherDrive.Reason | Should Match 'drive D:'

        (Resolve-IbisIisEvidencePath -SourceRoot $root -Path '\\fileserver\logs').Reason | Should Match 'network share'
        (Resolve-IbisIisEvidencePath -SourceRoot $root -Path '%CustomRoot%\logs').Reason | Should Match 'environment variable'
        (Resolve-IbisIisEvidencePath -SourceRoot $root -Path '').InEvidence | Should Be $false
    }

    It 'builds a site table from applicationHost.config' {
        $summary = Get-IbisIisApplicationHostSummary -ApplicationHostConfigPath $fixturePath -SourceRoot 'E:\Evidence\C'
        $sites = @($summary.Sites)

        @($sites | ForEach-Object { $_.Service }) -join ',' | Should Be 'W3SVC1,W3SVC2,FTPSVC3'

        $default = $sites | Where-Object { $_.Service -eq 'W3SVC1' }
        $default.SiteName | Should Be 'Default Web Site'
        $default.LogFolderEvidence | Should Be 'E:\Evidence\C\inetpub\logs\LogFiles\W3SVC1'
        $default.PhysicalPathEvidence | Should Be 'E:\Evidence\C\inetpub\wwwroot'
        $default.OtherPhysicalPaths | Should Be 'D:\Apps\api'

        $intranet = $sites | Where-Object { $_.Service -eq 'W3SVC2' }
        $intranet.LogFolder | Should Be 'D:\IISLogs\W3SVC2'
        $intranet.LogFolderInEvidence | Should Be $false

        $ftp = $sites | Where-Object { $_.Service -eq 'FTPSVC3' }
        $ftp.Protocols | Should Be 'ftp'
        $ftp.LogFolderEvidence | Should Be 'E:\Evidence\C\inetpub\logs\LogFiles\FTPSVC3'

        @($summary.FailedRequestTraceDirectories | ForEach-Object { $_.EvidencePath }) -contains 'E:\Evidence\C\Sites\FREB' | Should Be $true
        $summary.HasStoredCredentials | Should Be $true
    }

    It 'points every site at the one W3SVC folder under central W3C logging' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null
        $configPath = Join-Path $tempRoot 'applicationHost.config'
        Set-Content -LiteralPath $configPath -Value '<configuration><system.applicationHost><log centralLogFileMode="CentralW3C"><centralW3CLogFile directory="%SystemDrive%\CentralLogs" /></log><sites><site name="A" id="4"><bindings><binding protocol="http" bindingInformation="*:80:" /></bindings></site></sites></system.applicationHost></configuration>'

        try {
            $site = @((Get-IbisIisApplicationHostSummary -ApplicationHostConfigPath $configPath -SourceRoot 'E:\Evidence\C').Sites)[0]
            $site.Service | Should Be 'W3SVC4'
            $site.LogMode | Should Be 'CentralW3C'
            $site.LogFolderEvidence | Should Be 'E:\Evidence\C\CentralLogs\W3SVC'
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'skips without creating output when there is no IIS evidence' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'source'
        $outputRoot = Join-Path $tempRoot 'output'
        New-Item -ItemType Directory -Path $sourceRoot -Force | Out-Null

        try {
            $result = Invoke-IbisIisConfig -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'WEB01'
            $result.Status | Should Be 'Skipped'
            Test-Path -LiteralPath $outputRoot | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'copies IIS config, history, web.config and trace files and leaves the source unchanged' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'source'
        $outputRoot = Join-Path $tempRoot 'output'
        New-IbisIisTestEvidence -Root $sourceRoot
        $hiddenConfig = [System.IO.Path]::Combine($sourceRoot, 'inetpub\wwwroot\uploads\web.config')
        (Get-Item -LiteralPath $hiddenConfig -Force).Attributes = 'Hidden, ReadOnly'
        # Files only: Windows updates folder times lazily, so a folder time read
        # just after the files were written can change without any new write.
        # Files only: Windows updates folder times lazily, so a folder time read
        # just after the files were written can change without any new write.
        $sourceBefore = @(Get-ChildItem -LiteralPath $sourceRoot -Recurse -Force -File | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.FullName, $_.Length, $_.LastWriteTimeUtc.Ticks, $_.Attributes })

        try {
            $result = Invoke-IbisIisConfig -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'WEB01'
            $configOutput = [System.IO.Path]::Combine($outputRoot, 'WEB01\IIS\Config')

            $result.ModuleId | Should Be 'iis-config'
            $result.Status | Should Be 'Completed With Warnings'
            $result.OutputDirectory | Should Be $configOutput
            foreach ($relative in @('Windows\System32\inetsrv\config\applicationHost.config', 'inetpub\history\CFGHISTORY_0000000001\applicationHost.config', 'inetpub\wwwroot\web.config', 'inetpub\wwwroot\uploads\web.config', 'Sites\intranet\web.config', 'Sites\FREB\W3SVC2\fr000001.xml')) {
                Test-Path -LiteralPath ([System.IO.Path]::Combine($configOutput, $relative)) | Should Be $true
            }
            (Get-Item -LiteralPath ([System.IO.Path]::Combine($configOutput, 'inetpub\wwwroot\uploads\web.config')) -Force).IsReadOnly | Should Be $false

            $sites = @(Import-Csv -LiteralPath (Join-Path $configOutput 'WEB01-IIS-Sites.csv'))
            $sites.Count | Should Be 3
            ($sites | Where-Object { $_.Service -eq 'W3SVC1' }).SiteName | Should Be 'Default Web Site'

            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $result.JsonPath | Should Be ([System.IO.Path]::Combine($configOutput, '_Working\WEB01-IIS-Config.json'))
            (@($summary.Warnings) -join ' ') | Should Match 'D:\\IISLogs\\W3SVC2'
            (@($summary.Warnings) -join ' ') | Should Match 'D:\\Apps\\api'
            (@($summary.Warnings) -join ' ') | Should Match 'stored credentials'
            @($summary.CopiedFiles | Where-Object { $_.Sha256 -match '^[0-9A-F]{64}$' }).Count | Should Be @($summary.CopiedFiles).Count

            $sourceAfter = @(Get-ChildItem -LiteralPath $sourceRoot -Recurse -Force -File | ForEach-Object { '{0}|{1}|{2}|{3}' -f $_.FullName, $_.Length, $_.LastWriteTimeUtc.Ticks, $_.Attributes })
            ($sourceAfter -join "`n") | Should Be ($sourceBefore -join "`n")
        }
        finally {
            Get-ChildItem -LiteralPath $tempRoot -Recurse -Force -File | ForEach-Object { $_.Attributes = 'Normal' }
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'writes no host folder or prefix when the hostname is blank' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'source'
        $outputRoot = Join-Path $tempRoot 'output'
        New-IbisIisTestEvidence -Root $sourceRoot

        try {
            $result = Invoke-IbisIisConfig -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname ''
            $result.OutputPath | Should Be ([System.IO.Path]::Combine($outputRoot, 'IIS\Config\IIS-Sites.csv'))
            Test-Path -LiteralPath $result.OutputPath | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'still copies files when applicationHost.config is not valid XML' {
        $tempRoot = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $sourceRoot = Join-Path $tempRoot 'source'
        $outputRoot = Join-Path $tempRoot 'output'
        New-IbisIisTestEvidence -Root $sourceRoot
        Set-Content -LiteralPath ([System.IO.Path]::Combine($sourceRoot, 'Windows\System32\inetsrv\config\applicationHost.config')) -Value '<configuration><broken>'

        try {
            $result = Invoke-IbisIisConfig -SourceRoot $sourceRoot -OutputRoot $outputRoot -Hostname 'WEB01'
            $result.Status | Should Be 'Completed With Warnings'
            $result.Message | Should Match 'could not be read as XML'
            $result.OutputPath | Should BeNullOrEmpty
            Test-Path -LiteralPath ([System.IO.Path]::Combine($outputRoot, 'WEB01\IIS\Config\inetpub\wwwroot\web.config')) | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $tempRoot -Recurse -Force
        }
    }

    It 'lists the IIS config module under the IIS logs group' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $module = $config.modules | Where-Object { $_.id -eq 'iis-config' }

        Get-IbisModuleGroupName -Module $module | Should Be 'IIS logs'
        $module.status | Should Be 'implemented'
    }
}

Describe 'Ibis IIS W3C log checks' {
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $header = "#Software: Microsoft Internet Information Services 10.0`r`n#Version: 1.0`r`n#Date: 2026-11-30 00:00:00`r`n"
    $fieldsA = "#Fields: date time c-ip cs-uri-stem sc-status`r`n"
    $fieldsB = "#Fields: date time c-ip cs-uri-stem sc-status time-taken`r`n"

    function New-IbisTestTempRoot {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $root -Force | Out-Null
        $root
    }

    function Write-IbisTestLog {
        param([string]$Path, [string]$Text)
        $parent = Split-Path -Path $Path -Parent
        if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
        [System.IO.File]::WriteAllText($Path, $Text, $utf8)
    }

    It 'finds rows Log Parser would join, split or lose, with their line numbers' {
        # Log Parser 2.2 -i:W3C joins a short row to the next row, pushes extra
        # fields into the last column, and stops with no CSV on a cut-off last
        # row. Ibis must find these rows before Log Parser sees them.
        $root = New-IbisTestTempRoot
        $path = Join-Path $root 'u_ex261130.log'
        Write-IbisTestLog -Path $path -Text ($header + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`nbroken line here`r`n2026-11-30 00:00:03 10.0.0.9 /c 200 extra`r`n2026-11-30 00:00:04 10.0.0.9 /d 200`r`n2026-11-30 00:00:05 10.0")

        try {
            $scan = Get-IbisIisW3CLogScan -LiteralPath $path
            $scan.IsW3C | Should Be $true
            $scan.DataRowCount | Should Be 2
            $scan.BadRowCount | Should Be 3
            @($scan.BadRows | ForEach-Object { $_.LineNumber }) -join ',' | Should Be '6,7,9'
            $scan.BadRows[0].Reason | Should Be '3 fields, expected 5'
            $scan.BadRows[1].Reason | Should Be '6 fields, expected 5'
            $scan.BadRows[2].Reason | Should Match 'cut off'
            $scan.NeedsRepair | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'flags NUL bytes and rows before any #Fields line' {
        $root = New-IbisTestTempRoot
        $path = Join-Path $root 'u_ex261130.log'
        $bytes = $utf8.GetBytes("#Software: x`r`n2026-11-30 00:00:00 early row`r`n" + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`n") + [byte[]](0, 0, 0, 13, 10)
        [System.IO.File]::WriteAllBytes($path, $bytes)

        try {
            $scan = Get-IbisIisW3CLogScan -LiteralPath $path
            $scan.DataRowCount | Should Be 1
            $scan.BadRows[0].Reason | Should Be 'row before any #Fields directive'
            $scan.BadRows[1].Reason | Should Match 'NUL bytes'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'accepts a clean log with a byte order mark, blank lines, a repeated header and no final newline' {
        $root = New-IbisTestTempRoot
        $path = Join-Path $root 'u_ex261130.log'
        $text = $header + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`n`r`n" + $header + $fieldsA + "2026-11-30 05:00:01 10.0.0.9 /b 200"
        [System.IO.File]::WriteAllText($path, $text, (New-Object System.Text.UTF8Encoding($true)))

        try {
            $scan = Get-IbisIisW3CLogScan -LiteralPath $path
            $scan.IsW3C | Should Be $true
            $scan.DataRowCount | Should Be 2
            $scan.BadRowCount | Should Be 0
            $scan.Signatures.Length | Should Be 1
            $scan.NeedsRepair | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'does not treat a non-W3C log as W3C' {
        $root = New-IbisTestTempRoot
        $path = Join-Path $root 'nc261130.log'
        Write-IbisTestLog -Path $path -Text "10.0.0.1 - - [30/Nov/2026:00:00:01 +0000] `"GET / HTTP/1.1`" 200 10`r`n"

        try {
            (Get-IbisIisW3CLogScan -LiteralPath $path).IsW3C | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'writes a fixed copy that keeps every line number and only one #Fields set' {
        $root = New-IbisTestTempRoot
        $source = Join-Path $root 'u_ex261130.log'
        Write-IbisTestLog -Path $source -Text ($header + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`nbroken`r`n" + $fieldsB + "2026-11-30 06:00:01 10.0.0.9 /x 200 5`r`n2026-11-30 06:00:02 10.0")
        $sourceBefore = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash

        try {
            $scan = Get-IbisIisW3CLogScan -LiteralPath $source
            $scan.Signatures.Length | Should Be 2

            $first = Join-Path $root 'stage\part1\u_ex261130.log'
            Write-IbisIisW3CFilteredCopy -SourcePath $source -DestinationPath $first -Signature $scan.Signatures[0] | Should Be 1
            $firstLines = @(Get-Content -LiteralPath $first)
            $firstLines.Count | Should Be $scan.LineCount
            $firstLines[4] | Should Be '2026-11-30 00:00:01 10.0.0.9 /a 200'
            $firstLines[5] | Should Be '#Remark: line removed by Ibis'
            $firstLines[6] | Should Be '#Remark: line removed by Ibis'
            $firstLines[7] | Should Be '#Remark: line removed by Ibis'

            $second = Join-Path $root 'stage\part2\u_ex261130.log'
            Write-IbisIisW3CFilteredCopy -SourcePath $source -DestinationPath $second -Signature $scan.Signatures[1] | Should Be 1
            $secondLines = @(Get-Content -LiteralPath $second)
            $secondLines[3] | Should Be '#Remark: line removed by Ibis'
            $secondLines[6] | Should Be $fieldsB.TrimEnd()
            $secondLines[7] | Should Be '2026-11-30 06:00:01 10.0.0.9 /x 200 5'
            $secondLines[8] | Should Be '#Remark: line removed by Ibis'

            (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash | Should Be $sourceBefore
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'sends a live System32 path through Sysnative for the 32-bit Log Parser' {
        $system32Path = [System.IO.Path]::Combine($env:SystemRoot, 'System32\LogFiles\HTTPERR\httperr1.log')
        $expected = $system32Path
        if ([Environment]::Is64BitOperatingSystem) {
            $expected = [System.IO.Path]::Combine($env:SystemRoot, 'Sysnative\LogFiles\HTTPERR\httperr1.log')
        }

        ConvertTo-IbisWow64VisiblePath -Path $system32Path | Should Be $expected
        ConvertTo-IbisWow64VisiblePath -Path 'E:\Evidence\C\Windows\System32\LogFiles\HTTPERR\httperr1.log' | Should Be 'E:\Evidence\C\Windows\System32\LogFiles\HTTPERR\httperr1.log'
    }

    It 'builds the Log Parser command with W3C input and UTF-8 output' {
        $arguments = @(Get-IbisLogParserArgumentList -OutputPath 'C:\Out dir\WEB01-IIS-W3SVC1.csv' -InputPaths @('E:\Evidence C%3A\W3SVC1\u_ex261129.log', 'E:\Evidence C%3A\W3SVC1\u_ex261130.log') -Utf8Input)

        $arguments[0] | Should Be "SELECT * INTO 'C:\Out dir\WEB01-IIS-W3SVC1.csv' FROM 'E:\Evidence C%3A\W3SVC1\u_ex261129.log', 'E:\Evidence C%3A\W3SVC1\u_ex261130.log'"
        ($arguments -contains '-i:W3C') | Should Be $true
        ($arguments -contains '-i:IISW3C') | Should Be $false
        ($arguments -contains '-o:CSV') | Should Be $true
        ($arguments -contains '-oCodepage:65001') | Should Be $true
        ($arguments -contains '-e:-1') | Should Be $true
        ($arguments -contains '-iCodepage:65001') | Should Be $true
        (@(Get-IbisLogParserArgumentList -OutputPath 'C:\o.csv' -InputPaths @('C:\ex261130.log')) -contains '-iCodepage:65001') | Should Be $false
    }

    It 'reports a Log Parser error code as an error, not a crash' {
        Get-IbisLogParserExitCodeMessage -ExitCode -2147221020 | Should Match '0x800401E4'
        Get-IbisLogParserExitCodeMessage -ExitCode -2147221020 | Should Match 'not a crash'
        Get-IbisLogParserExitCodeMessage -ExitCode 1 | Should Match 'parse errors'
        Get-IbisLogParserExitCodeMessage -ExitCode 2 | Should Be 'Log Parser exited with code 2.'
        Get-IbisLogParserExitCodeMessage -ExitCode $null | Should Be 'Log Parser gave no exit code.'
    }

    It 'reads row counts and errors from Log Parser output' {
        $stats = ConvertFrom-IbisLogParserOutput -Text "Task completed with parse errors.`r`nParse errors:`r`n3 parse errors occurred during processing`r`n`r`nStatistics:`r`n-----------`r`nElements processed: 12`r`nElements output:    9`r`nExecution time:     0.01 seconds"
        $stats.ElementsProcessed | Should Be 12
        $stats.ElementsOutput | Should Be 9
        $stats.ParseErrorCount | Should Be 3

        $failed = ConvertFrom-IbisLogParserOutput -Text "Error: Log row too long`r`nLogFile `"E:\x\u_ex261130.log`", Row number 6"
        $failed.ElementsOutput | Should BeNullOrEmpty
        $failed.ErrorText | Should Match 'Log row too long'
    }
}

Describe 'Ibis IIS log discovery and Log Parser planning' {
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $header = "#Software: Microsoft Internet Information Services 10.0`r`n#Version: 1.0`r`n#Date: 2026-11-30 00:00:00`r`n#Fields: date time c-ip cs-uri-stem sc-status`r`n"
    $fixturePath = Join-Path $projectRoot 'tests\fixtures\iis\applicationHost.config'

    function New-IbisTestTempRoot {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $root -Force | Out-Null
        $root
    }

    function Write-IbisTestLog {
        param([string]$Path, [string]$Text)
        $parent = Split-Path -Path $Path -Parent
        if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
        [System.IO.File]::WriteAllText($Path, $Text, $utf8)
    }

    It 'finds default, legacy, configured, hidden and HTTPERR log folders' {
        $root = New-IbisTestTempRoot
        $source = Join-Path $root 'C'
        foreach ($relative in @('inetpub\logs\LogFiles\W3SVC1', 'inetpub\logs\LogFiles\FTPSVC3', 'inetpub\logs\LogFiles\NotAService', 'Windows\System32\LogFiles\W3SVC1', 'Windows\System32\LogFiles\Sum', 'Windows\System32\LogFiles\HTTPERR', 'CustomLogs\W3SVC4', 'CustomLogs\W3SVC9')) {
            New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($source, $relative)) -Force | Out-Null
        }
        (Get-Item -LiteralPath ([System.IO.Path]::Combine($source, 'inetpub\logs\LogFiles\FTPSVC3')) -Force).Attributes = 'Hidden, Directory'
        $configPath = Join-Path $root 'applicationHost.config'
        Set-Content -LiteralPath $configPath -Value '<configuration><system.applicationHost><sites><site name="Shop" id="4"><bindings><binding protocol="https" bindingInformation="*:443:" /></bindings><logFile directory="C:\CustomLogs" /></site><site name="Old" id="5"><bindings><binding protocol="http" bindingInformation="*:8080:" /></bindings><logFile directory="D:\Logs" /></site></sites></system.applicationHost></configuration>'

        try {
            $summary = Get-IbisIisApplicationHostSummary -ApplicationHostConfigPath $configPath -SourceRoot $source
            $discovery = Get-IbisIisLogLocation -SourceRoot $source -ApplicationHostSummary $summary
            $locations = @($discovery.Locations)

            @($locations | ForEach-Object { $_.OutputName }) -join ',' | Should Be 'W3SVC4,FTPSVC3,W3SVC1,W3SVC1-2,W3SVC9,HTTPERR'
            ($locations | Where-Object { $_.OutputName -eq 'W3SVC4' }).SiteName | Should Be 'Shop'
            ($locations | Where-Object { $_.OutputName -eq 'W3SVC1-2' }).Path | Should Be ([System.IO.Path]::Combine($source, 'Windows\System32\LogFiles\W3SVC1'))
            @($discovery.OffEvidence | ForEach-Object { $_.Service }) -join ',' | Should Be 'W3SVC5'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'reads clean logs in place and fixes copies of damaged ones' {
        $root = New-IbisTestTempRoot
        $serviceFolder = [System.IO.Path]::Combine($root, 'C\inetpub\logs\LogFiles\W3SVC1')
        Write-IbisTestLog -Path (Join-Path $serviceFolder 'u_ex261128.log') -Text ($header + "2026-11-28 00:00:01 10.0.0.9 /a 200`r`n2026-11-28 00:00:02 10.0.0.9 /b 200`r`n")
        Write-IbisTestLog -Path (Join-Path $serviceFolder 'u_ex261129.log') -Text ($header + "2026-11-29 00:00:01 10.0.0.9 /a 200`r`nbroken`r`n")
        Write-IbisTestLog -Path (Join-Path $serviceFolder 'u_ex261201.log') -Text ''
        Write-IbisTestLog -Path (Join-Path $serviceFolder 'nc261202.log') -Text "10.0.0.1 - - [02/Dec/2026:00:00:01 +0000] `"GET / HTTP/1.1`" 200 10`r`n"
        $location = [pscustomobject]@{ Service = 'W3SVC1'; OutputName = 'W3SVC1'; Path = $serviceFolder; Origin = 'test'; SiteName = 'Default Web Site' }
        $outputDirectory = Join-Path $root 'out'
        $workingDirectory = Join-Path $outputDirectory '_Working'

        try {
            $plan = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory $outputDirectory -WorkingDirectory $workingDirectory -Hostname 'WEB01'

            $plan.LogFileCount | Should Be 4
            $plan.UsableFileCount | Should Be 2
            @($plan.ExcludedFiles).Count | Should Be 2
            (@($plan.ExcludedFiles | ForEach-Object { $_.Reason }) -join ' ') | Should Match 'Zero-byte'
            (@($plan.ExcludedFiles | ForEach-Object { $_.Reason }) -join ' ') | Should Match 'Not W3C'
            $plan.BadRowCount | Should Be 1
            $plan.Utf8Input | Should Be $true
            @($plan.Parts).Count | Should Be 1

            $part = $plan.Parts[0]
            $part.OutputPath | Should Be (Join-Path $outputDirectory 'WEB01-IIS-W3SVC1.csv')
            $part.ExpectedRows | Should Be 3
            $part.InputPaths[0] | Should Be (Join-Path $serviceFolder 'u_ex261128.log')
            $part.InputPaths[1] | Should Be ([System.IO.Path]::Combine($workingDirectory, 'stage\W3SVC1\part1\u_ex261129.log'))
            $part.StagedFiles[0].Reason | Should Be 'bad rows left out'
            Test-Path -LiteralPath $part.InputPaths[1] | Should Be $true
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'writes one CSV per #Fields set and uses no host prefix when the hostname is blank' {
        $root = New-IbisTestTempRoot
        $serviceFolder = Join-Path $root 'W3SVC2'
        Write-IbisTestLog -Path (Join-Path $serviceFolder 'ex261130.log') -Text ($header + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`n#Fields: date time c-ip cs-uri-stem sc-status time-taken`r`n2026-11-30 06:00:01 10.0.0.9 /x 200 5`r`n")
        $location = [pscustomobject]@{ Service = 'W3SVC2'; OutputName = 'W3SVC2'; Path = $serviceFolder; Origin = 'test'; SiteName = '' }

        try {
            $plan = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory (Join-Path $root 'out') -WorkingDirectory (Join-Path $root 'out\_Working') -Hostname ''

            @($plan.Parts).Count | Should Be 2
            Split-Path -Path $plan.Parts[0].OutputPath -Leaf | Should Be 'IIS-W3SVC2.csv'
            Split-Path -Path $plan.Parts[1].OutputPath -Leaf | Should Be 'IIS-W3SVC2-part2.csv'
            $plan.Parts[1].Fields | Should Be 'date time c-ip cs-uri-stem sc-status time-taken'
            $plan.Parts[1].ExpectedRows | Should Be 1
            $plan.Utf8Input | Should Be $false
            ($plan.Parts[0].ArgumentList -contains '-iCodepage:65001') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'stages files when the paths will not fit on one command line or contain a quote' {
        $root = New-IbisTestTempRoot
        $serviceFolder = Join-Path $root "O'Brien\W3SVC1"
        foreach ($day in 1..3) {
            Write-IbisTestLog -Path (Join-Path $serviceFolder ('u_ex2611{0:D2}.log' -f $day)) -Text ($header + "2026-11-01 00:00:01 10.0.0.9 /a 200`r`n")
        }
        $location = [pscustomobject]@{ Service = 'W3SVC1'; OutputName = 'W3SVC1'; Path = $serviceFolder; Origin = 'test'; SiteName = '' }
        $workingDirectory = Join-Path $root 'out\_Working'

        try {
            $quoted = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory (Join-Path $root 'out') -WorkingDirectory $workingDirectory
            @($quoted.Parts[0].StagedFiles).Count | Should Be 3
            $quoted.Parts[0].StagedFiles[0].Reason | Should Match 'single quote'

            $wildcard = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory (Join-Path $root 'out') -WorkingDirectory $workingDirectory -MaxCommandLength 10
            @($wildcard.Parts[0].InputPaths).Count | Should Be 1
            $wildcard.Parts[0].InputPaths[0] | Should Be ([System.IO.Path]::Combine($workingDirectory, 'stage\W3SVC1\part1\*.log'))
            $wildcard.Parts[0].ExpectedRows | Should Be 3
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'skips without creating output when there are no IIS logs' {
        $root = New-IbisTestTempRoot
        $source = Join-Path $root 'C'
        New-Item -ItemType Directory -Path ([System.IO.Path]::Combine($source, 'inetpub\logs\LogFiles\W3SVC1')) -Force | Out-Null

        try {
            $result = Invoke-IbisIisLogParser -ToolsRoot (Join-Path $root 'Tools') -ToolDefinitions @() -SourceRoot $source -OutputRoot (Join-Path $root 'out') -Hostname 'WEB01'
            $result.Status | Should Be 'Skipped'
            Test-Path -LiteralPath (Join-Path $root 'out') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'fails and writes a summary when the logs exist but Log Parser is missing' {
        $root = New-IbisTestTempRoot
        $source = Join-Path $root 'C'
        Write-IbisTestLog -Path ([System.IO.Path]::Combine($source, 'inetpub\logs\LogFiles\W3SVC1\u_ex261130.log')) -Text ($header + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`n")
        $tool = [pscustomobject]@{ id = 'logparser'; name = 'Log Parser'; executablePath = 'LogParser\LogParser.exe'; installDirectory = 'LogParser' }

        try {
            $result = Invoke-IbisIisLogParser -ToolsRoot (Join-Path $root 'Tools') -ToolDefinitions @($tool) -SourceRoot $source -OutputRoot (Join-Path $root 'out') -Hostname 'WEB01'
            $result.ModuleId | Should Be 'iis-logparser'
            $result.Status | Should Be 'Failed'
            $result.Message | Should Match 'missing'
            $result.OutputDirectory | Should Be ([System.IO.Path]::Combine($root, 'out\WEB01\IIS\LogParser'))
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw | ConvertFrom-Json
            $summary.Services[0].Service | Should Be 'W3SVC1'
            $summary.Services[0].Status | Should Be 'Failed'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'lists the Log Parser module under the IIS logs group after the config module' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $ids = @($config.modules | Where-Object { (Get-IbisModuleGroupName -Module $_) -eq 'IIS logs' } | ForEach-Object { $_.id })

        $ids -join ',' | Should Be 'iis-config,iis-logparser,iis-juntei'
    }
}

Describe 'Ibis IIS Log Parser parts note' {
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $header = "#Software: Microsoft Internet Information Services 10.0`r`n#Version: 1.0`r`n#Date: 2026-11-30 00:00:00`r`n"
    $fieldsA = "#Fields: date time c-ip cs-uri-stem sc-status`r`n"
    $fieldsB = "#Fields: date time c-ip cs-uri-stem sc-status time-taken`r`n"

    function New-IbisPartsTestPlan {
        param([string]$Root, [string]$Hostname = 'WEB01')
        $serviceFolder = Join-Path $Root 'W3SVC1'
        New-Item -ItemType Directory -Path $serviceFolder -Force | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $serviceFolder 'u_ex261129.log'), ($header + $fieldsA + "2026-11-29 00:00:01 10.0.0.9 /a 200`r`n"), $utf8)
        [System.IO.File]::WriteAllText((Join-Path $serviceFolder 'u_ex261130.log'), ($header + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /b 200`r`n" + $header + $fieldsB + "2026-11-30 06:00:01 10.0.0.9 /x 200 5`r`n2026-11-30 06:00:02 10.0.0.9 /y 200 7`r`n"), $utf8)
        $location = [pscustomobject]@{ Service = 'W3SVC1'; OutputName = 'W3SVC1'; Path = $serviceFolder; Origin = 'test'; SiteName = 'Default Web Site' }
        New-IbisIisLogParserServicePlan -Location $location -OutputDirectory (Join-Path $Root 'out') -WorkingDirectory (Join-Path $Root 'out\_Working') -Hostname $Hostname
    }

    It 'records where each set of columns first appears' {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())

        try {
            $plan = New-IbisPartsTestPlan -Root $root
            $plan.Parts[0].FirstSeenPath | Should Be ([System.IO.Path]::Combine($root, 'W3SVC1\u_ex261129.log'))
            $plan.Parts[0].FirstSeenLine | Should Be 4
            $plan.Parts[1].FirstSeenPath | Should Be ([System.IO.Path]::Combine($root, 'W3SVC1\u_ex261130.log'))
            $plan.Parts[1].FirstSeenLine | Should Be 9
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'writes a note beside the CSVs that explains each part' {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())

        try {
            $plan = New-IbisPartsTestPlan -Root $root
            $partResults = @(
                [pscustomobject]@{ Part = 1; RowsOutput = 2; Status = 'Completed'; Message = '2 row(s) written.' },
                [pscustomobject]@{ Part = 2; RowsOutput = 2; Status = 'Completed'; Message = '2 row(s) written.' }
            )
            $notePath = Write-IbisIisLogParserPartsNote -Plan $plan -PartResults $partResults -OutputDirectory (Join-Path $root 'out') -Hostname 'WEB01'

            $notePath | Should Be ([System.IO.Path]::Combine($root, 'out\WEB01-IIS-W3SVC1-Parts-Explained.txt'))
            $text = [System.IO.File]::ReadAllText($notePath)
            $text | Should Match 'IIS log columns changed: W3SVC1 \(Default Web Site\)'
            $text | Should Match 'Part 1: WEB01-IIS-W3SVC1\.csv'
            $text | Should Match 'Part 2: WEB01-IIS-W3SVC1-part2\.csv'
            $text | Should Match ('First seen: ' + [regex]::Escape([System.IO.Path]::Combine($root, 'W3SVC1\u_ex261130.log')) + ', line 9')
            $text | Should Match 'Rows: 2 good row\(s\) in the logs; Log Parser wrote 2'
            $text | Should Match 'Compared with part 1: added time-taken; removed none'
            $text | Should Match 'No rows are duplicated'
            $text | Should Match 'WEB01-IIS-LogParser\.json'
            ($text -replace "`r`n", '') | Should Not Match "`n"
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'names the note without a host prefix when the hostname is blank' {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())

        try {
            $plan = New-IbisPartsTestPlan -Root $root -Hostname ''
            $notePath = Write-IbisIisLogParserPartsNote -Plan $plan -OutputDirectory (Join-Path $root 'out') -Hostname ''

            Split-Path -Path $notePath -Leaf | Should Be 'IIS-W3SVC1-Parts-Explained.txt'
            [System.IO.File]::ReadAllText($notePath) | Should Match 'Part 2: IIS-W3SVC1-part2\.csv'
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }

    It 'writes no note when there is only one set of columns' {
        $root = Join-Path ([System.IO.Path]::GetTempPath()) ([System.Guid]::NewGuid().ToString())
        $serviceFolder = Join-Path $root 'W3SVC2'
        New-Item -ItemType Directory -Path $serviceFolder -Force | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $serviceFolder 'u_ex261130.log'), ($header + $fieldsA + "2026-11-30 00:00:01 10.0.0.9 /a 200`r`n" + $header + $fieldsA + "2026-11-30 05:00:01 10.0.0.9 /b 200`r`n"), $utf8)
        $location = [pscustomobject]@{ Service = 'W3SVC2'; OutputName = 'W3SVC2'; Path = $serviceFolder; Origin = 'test'; SiteName = '' }

        try {
            $plan = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory (Join-Path $root 'out') -WorkingDirectory (Join-Path $root 'out\_Working') -Hostname 'WEB01'
            @($plan.Parts).Count | Should Be 1
            Write-IbisIisLogParserPartsNote -Plan $plan -OutputDirectory (Join-Path $root 'out') -Hostname 'WEB01' | Should BeNullOrEmpty
            Test-Path -LiteralPath (Join-Path $root 'out\WEB01-IIS-W3SVC2-Parts-Explained.txt') | Should Be $false
        }
        finally {
            Remove-Item -LiteralPath $root -Recurse -Force
        }
    }
}

Describe 'Ibis GUI file audit log' {
    It 'writes every changed tool file to the session log in one pass' {
        $root = Join-Path $TestDrive 'tools'
        [void][IO.Directory]::CreateDirectory($root)
        $log = Join-Path $TestDrive 'session.log'
        & (Get-Module Ibis.Gui) {
            param($Root, $Log)
            $before = Get-IbisFileSystemSnapshot -RootPath $Root
            foreach ($number in 1..300) { Set-Content -LiteralPath (Join-Path $Root "rule$number.yml") -Value 'x' }
            $after = Get-IbisFileSystemSnapshot -RootPath $Root
            Add-IbisFileSystemChangeLog -Before $before -After $after -Context 'tool download/install' -LogFilePath $Log
        } $root $log

        $lines = @(Get-Content -LiteralPath $log)
        $lines.Count | Should Be 301
        $lines[0] | Should Match 'File audit for tool download/install: 300 created, 0 updated, 0 removed\.$'
        @($lines | Where-Object { $_ -match '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ \[INFO\] File created: ' }).Count | Should Be 300
    }
}

Describe 'Ibis evidence root discovery' {
    BeforeEach {
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N').Substring(0, 8))
        [void][IO.Directory]::CreateDirectory($root)
        $newVelociraptorCollection = {
            param([string]$Collection)
            $auto = [IO.Path]::Combine($Collection, 'uploads\auto\C%3A')
            foreach ($relative in 'Windows\System32\config', 'Windows\System32\winevt\Logs', 'Windows\Prefetch', 'Users\Example') {
                [void][IO.Directory]::CreateDirectory([IO.Path]::Combine($auto, $relative))
            }
            $ntfs = [IO.Path]::Combine($Collection, 'uploads\ntfs\%5C%5C.%5CC%3A')
            [void][IO.Directory]::CreateDirectory([IO.Path]::Combine($ntfs, '$Extend'))
            [IO.File]::WriteAllText([IO.Path]::Combine($ntfs, '$MFT'), 'mft')
            [IO.File]::WriteAllText([IO.Path]::Combine($ntfs, '$Extend\$UsnJrnl%3A$J'), 'usn')
            $auto
        }
    }

    It 'uses a selected system root as it is' {
        [void][IO.Directory]::CreateDirectory((Join-Path $root 'Windows\System32'))
        $result = Resolve-IbisEvidenceRoot -SourceRoot $root
        $result.Status | Should Be 'Direct'
        $result.EvidenceRoot | Should Be $root
    }

    It 'finds the auto upload root in a Velociraptor collection and still finds NTFS metadata from it' {
        $auto = & $newVelociraptorCollection (Join-Path $root 'Collection-WEB01')
        $result = Resolve-IbisEvidenceRoot -SourceRoot (Join-Path $root 'Collection-WEB01')
        $result.Status | Should Be 'Found'
        $result.EvidenceRoot | Should Be $auto
        $result.Message | Should Match 'found under the selected source'

        $ntfs = Join-Path $root 'Collection-WEB01\uploads\ntfs\%5C%5C.%5CC%3A'
        Find-IbisNtfsArtifactPath -SourceRoot $result.EvidenceRoot -ArtifactName '$MFT' | Should Be (Join-Path $ntfs '$MFT')
        Find-IbisUsnJournalPath -SourceRoot $result.EvidenceRoot | Should Be (Join-Path $ntfs '$Extend\$UsnJrnl%3A$J')
    }

    It 'finds NTFS metadata when the selected source is the collection itself' {
        $collection = Join-Path $root 'Collection-WEB01'
        [void](& $newVelociraptorCollection $collection)
        $ntfs = Join-Path $collection 'uploads\ntfs\%5C%5C.%5CC%3A'
        Find-IbisNtfsArtifactPath -SourceRoot $collection -ArtifactName '$MFT' | Should Be (Join-Path $ntfs '$MFT')
        Find-IbisUsnJournalPath -SourceRoot $collection | Should Be (Join-Path $ntfs '$Extend\$UsnJrnl%3A$J')
    }

    It 'treats auto and ntfs uploads in one collection as one host and prefers the fuller root' {
        $auto = & $newVelociraptorCollection (Join-Path $root 'Collection')
        [void][IO.Directory]::CreateDirectory((Join-Path $root 'Collection\uploads\ntfs\%5C%5C.%5CC%3A\Windows\System32'))
        $result = Resolve-IbisEvidenceRoot -SourceRoot $root
        $result.Status | Should Be 'Found'
        $result.EvidenceRoot | Should Be $auto
        $result.Candidates.Count | Should Be 2
        $result.Message | Should Match 'same collection also has'
    }

    It 'stops rather than guess when the source holds more than one collection' {
        [void](& $newVelociraptorCollection (Join-Path $root 'HOST1'))
        [void](& $newVelociraptorCollection (Join-Path $root 'HOST2'))
        $result = Resolve-IbisEvidenceRoot -SourceRoot $root
        $result.Status | Should Be 'Ambiguous'
        $result.EvidenceRoot | Should Be $root
        $result.Message | Should Match 'HOST1'
        $result.Message | Should Match 'HOST2'
    }

    It 'finds a KAPE triage root through a hidden wrapper folder' {
        $wrapper = Join-Path $root 'Export'
        $kape = Join-Path $wrapper 'KAPE\C'
        [void][IO.Directory]::CreateDirectory((Join-Path $kape 'Windows\Prefetch'))
        [IO.File]::SetAttributes($wrapper, [IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::Directory)
        $result = Resolve-IbisEvidenceRoot -SourceRoot $root
        $result.Status | Should Be 'Found'
        $result.EvidenceRoot | Should Be $kape
    }

    It 'does not follow a junction into another tree' {
        $other = Join-Path $TestDrive ('other-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        [void][IO.Directory]::CreateDirectory((Join-Path $other 'C\Windows\System32'))
        $selected = Join-Path $root 'Selected'
        [void][IO.Directory]::CreateDirectory($selected)
        cmd.exe /c mklink /J "$(Join-Path $selected 'link')" "$other" | Out-Null
        $result = Resolve-IbisEvidenceRoot -SourceRoot $selected
        $result.Status | Should Be 'NotFound'
        $result.EvidenceRoot | Should Be $selected
    }

    It 'keeps the selected folder when nothing is found' {
        [void][IO.Directory]::CreateDirectory((Join-Path $root 'Documents\Windows'))
        $result = Resolve-IbisEvidenceRoot -SourceRoot $root
        $result.Status | Should Be 'NotFound'
        $result.EvidenceRoot | Should Be $root
        $result.Message | Should Match 'selected folder only'
    }
}

Describe 'Ibis module cautions' {
    It 'marks the Juntei full collection with a warning symbol and puts the caution first in the hover help' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $module = $config.modules | Where-Object { $_.id -eq 'juntei' }
        $display = Get-IbisModuleDisplay -Module $module
        $symbol = [string][char]0x26A0
        $display.HasCaution | Should Be $true
        $display.Text | Should Be "Juntei (full collection) $symbol"
        $display.ToolTip.StartsWith("$symbol Slow and large.") | Should Be $true
        $display.ToolTip | Should Match '\$MFT'
        $display.ToolTip | Should Match ([regex]::Escape([string]$module.hint))
    }

    It 'marks the Juntei sorted timeline for its time and temporary disk space' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        $display = Get-IbisModuleDisplay -Module ($config.modules | Where-Object { $_.id -eq 'juntei-timeline' })
        $display.HasCaution | Should Be $true
        $display.Text | Should Be ("Juntei sorted timeline " + [string][char]0x26A0)
        $display.ToolTip | Should Match 'free disk space'
    }

    It 'leaves a module without a caution unchanged' {
        $display = Get-IbisModuleDisplay -Module ([pscustomobject]@{ name = 'Prefetch'; hint = 'Runs PECmd.' })
        $display.HasCaution | Should Be $false
        $display.Text | Should Be 'Prefetch'
        $display.ToolTip | Should Be 'Runs PECmd.'
    }

    It 'gives every caution in config.json a non-empty text' {
        $config = Get-IbisConfig -ProjectRoot $projectRoot
        foreach ($module in @($config.modules | Where-Object { $_.PSObject.Properties.Name -contains 'caution' })) {
            [string]::IsNullOrWhiteSpace([string]$module.caution) | Should Be $false
        }
    }
}

Describe 'Ibis running tool heartbeat' {
    It 'calls the heartbeat while a quiet tool runs and ignores a failing heartbeat' {
        $script:beats = @()
        $shell = (Get-Process -Id $PID).Path
        $result = Invoke-IbisProcessCapture -FilePath $shell -ArgumentList @('-NoProfile', '-Command', 'Start-Sleep -Seconds 4') -HeartbeatSeconds 1 -Heartbeat {
            param($Elapsed)
            $script:beats += $Elapsed
            throw 'a broken heartbeat must not stop the tool'
        }
        $result.ExitCode | Should Be 0
        ($script:beats.Count -ge 2) | Should Be $true
        ($script:beats[0] -ge 1) | Should Be $true
    }

    It 'reports elapsed time, files and size written so far, and the newest file' {
        $watch = Join-Path $TestDrive 'stage'
        Get-IbisRunningToolMessage -ElapsedSeconds 45 -WatchPath $watch | Should Be 'Still running after 45s.'
        [void][IO.Directory]::CreateDirectory((Join-Path $watch 'WEB01\FileSystem'))
        Get-IbisRunningToolMessage -ElapsedSeconds 750 -WatchPath $watch | Should Be 'Still running after 12m 30s. Nothing written so far yet.'
        Set-Content -LiteralPath (Join-Path $watch 'WEB01\first.csv') -Value 'a'
        $newest = Join-Path $watch 'WEB01\FileSystem\MFT.csv'
        [IO.File]::WriteAllBytes($newest, (New-Object byte[] (2MB)))
        (Get-Item -LiteralPath $newest).LastWriteTimeUtc = [DateTime]::UtcNow.AddMinutes(1)
        Get-IbisRunningToolMessage -ElapsedSeconds 7300 -WatchPath $watch | Should Be 'Still running after 2h 1m. 2 file(s), 2.0 MiB written so far. Newest: WEB01\FileSystem\MFT.csv.'
    }
}
