function Get-IbisConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $configPath = Join-Path $ProjectRoot 'config.json'
    if (-not (Test-Path -LiteralPath $configPath)) {
        throw "Ibis config was not found at: $configPath"
    }

    $config = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
    $localSettingsPath = Join-Path $ProjectRoot 'config.local.json'
    if (Test-Path -LiteralPath $localSettingsPath -PathType Leaf) {
        try {
            $localSettings = Get-Content -LiteralPath $localSettingsPath -Raw | ConvertFrom-Json
            foreach ($propertyName in @('defaultToolsRoot', 'defaultSourceRoot', 'defaultOutputRoot', 'completionBeepEnabled')) {
                $property = $localSettings.PSObject.Properties[$propertyName]
                if ($null -ne $property) {
                    $config.$propertyName = $property.Value
                }
            }
        }
        catch {
            throw "Ibis local settings could not be read at ${localSettingsPath}: $($_.Exception.Message)"
        }
    }

    $config
}

function Save-IbisConfigPathSetting {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [string]$ToolsRoot,

        [string]$SourceRoot,

        [string]$OutputRoot,

        [bool]$CompletionBeepEnabled
    )

    $configPath = Join-Path $ProjectRoot 'config.json'
    if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
        throw "Ibis config was not found at: $configPath"
    }

    $localSettingsPath = Join-Path $ProjectRoot 'config.local.json'
    $settings = [ordered]@{}
    if (Test-Path -LiteralPath $localSettingsPath -PathType Leaf) {
        try {
            $existingSettings = Get-Content -LiteralPath $localSettingsPath -Raw | ConvertFrom-Json
            foreach ($property in $existingSettings.PSObject.Properties) {
                $settings[$property.Name] = $property.Value
            }
        }
        catch {
            throw "Ibis local settings could not be read at ${localSettingsPath}: $($_.Exception.Message)"
        }
    }

    if ($PSBoundParameters.ContainsKey('ToolsRoot')) {
        $settings.defaultToolsRoot = $ToolsRoot
    }
    if ($PSBoundParameters.ContainsKey('SourceRoot')) {
        $settings.defaultSourceRoot = $SourceRoot
    }
    if ($PSBoundParameters.ContainsKey('OutputRoot')) {
        $settings.defaultOutputRoot = $OutputRoot
    }
    if ($PSBoundParameters.ContainsKey('CompletionBeepEnabled')) {
        $settings.completionBeepEnabled = $CompletionBeepEnabled
    }

    [pscustomobject]$settings | ConvertTo-Json -Depth 20 | Out-File -LiteralPath $localSettingsPath -Encoding UTF8
    Get-IbisConfig -ProjectRoot $ProjectRoot
}

function Get-IbisToolDefinition {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot,

        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    $toolDefinitionRoot = Join-Path $ProjectRoot $Config.toolDefinitionPath
    if (-not (Test-Path -LiteralPath $toolDefinitionRoot)) {
        return @()
    }

    $definitions = @()
    $files = Get-ChildItem -LiteralPath $toolDefinitionRoot -Filter '*.json' -File -Force | Sort-Object Name
    foreach ($file in $files) {
        try {
            $definition = Get-Content -LiteralPath $file.FullName -Raw | ConvertFrom-Json
            $definition | Add-Member -NotePropertyName DefinitionPath -NotePropertyValue $file.FullName -Force
            $definitions += $definition
        }
        catch {
            $definitions += [pscustomobject]@{
                id = $file.BaseName
                name = $file.BaseName
                executablePath = ''
                downloadUrl = ''
                manualUrl = ''
                notes = "Definition could not be parsed: $($_.Exception.Message)"
                DefinitionPath = $file.FullName
                DefinitionError = $_.Exception.Message
            }
        }
    }

    $definitions
}

function Test-IbisToolStatus {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object[]]$ToolDefinitions
    )

    foreach ($tool in $ToolDefinitions) {
        $installState = $null
        if ($tool.executablePath) {
            $installState = Test-IbisToolInstallState -ToolsRoot $ToolsRoot -ToolDefinition $tool
            $expectedPath = $installState.ExpectedPath
            $present = $installState.Present
            $status = $installState.Status
        }
        elseif ($tool.DefinitionError) {
            $expectedPath = $null
            $present = $false
            $status = 'Definition Error'
        }
        else {
            $expectedPath = $null
            $present = $false
            $status = 'Missing'
        }

        [pscustomobject]@{
            Id = $tool.id
            Name = $tool.name
            Status = $status
            Present = $present
            ExpectedPath = $expectedPath
            Assessment = $installState
            Message = if ($installState) { $installState.Message } else { $null }
            DownloadUrl = $tool.downloadUrl
            ManualUrl = $tool.manualUrl
            Notes = $tool.notes
        }
    }
}

function Get-IbisToolSetSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolStatuses,

        # The Defender step state. Downloading without exclusions is the common
        # failure, so step 5 is not ready until step 2 is.
        [ValidateSet('Ready', 'Attention', 'Blocked', 'Unknown')]
        [string]$DefenderState = 'Unknown'
    )

    # The tool list is taller than its box. A missing tool must not depend on
    # the analyst scrolling to find it, so problems sort first and the step
    # heading reports the count.
    # 'Missing' means nothing is there. Any other status without the expected
    # executable (Partial, Needs Normalization, Ambiguous Existing Versions,
    # Install Incomplete) means files are there but Ibis cannot run the tool, so
    # it is just as unusable and is reported apart only so the fix is clear.
    $isNotInstalled = { param($Status) (-not $Status.Present) -and ([string]::IsNullOrWhiteSpace([string]$Status.Status) -or [string]$Status.Status -in @('Missing', 'Definition Error')) }
    $isUnusable = { param($Status) (-not $Status.Present) -and -not (& $isNotInstalled $Status) }

    $index = 0
    $ranked = foreach ($status in $ToolStatuses) {
        $rank = if ($status.Present) { 2 } elseif (& $isUnusable $status) { 1 } else { 0 }
        [pscustomobject]@{ Rank = $rank; Index = $index; Status = $status }
        $index++
    }
    $sorted = @($ranked | Sort-Object Rank, Index | ForEach-Object { $_.Status })

    $total = @($ToolStatuses).Count
    $missingCount = @($ToolStatuses | Where-Object { & $isNotInstalled $_ }).Count
    $incompleteCount = @($ToolStatuses | Where-Object { & $isUnusable $_ }).Count
    $presentCount = $total - $missingCount - $incompleteCount

    $parts = @()
    if ($missingCount -gt 0) {
        $parts += "$missingCount of $total tools missing."
    }
    if ($incompleteCount -gt 0) {
        $noun = if ($incompleteCount -eq 1) { 'tool has' } else { 'tools have' }
        $parts += "$incompleteCount $noun files but cannot run (see Status)."
    }

    if ($total -eq 0) {
        $state = 'Blocked'
        $headline = 'No tool definitions were loaded.'
    }
    elseif ($parts.Count -gt 0) {
        $state = 'Blocked'
        $headline = ($parts -join ' ') + ' Click Download Missing Tools. Problems are listed first below.'
    }
    else {
        $state = 'Ready'
        $headline = "All $total tools present."
    }

    $stepState = $state
    if ($state -eq 'Ready' -and $DefenderState -ne 'Ready') {
        $stepState = 'Attention'
    }

    [pscustomobject]@{
        Total = $total
        PresentCount = $presentCount
        MissingCount = $missingCount
        IncompleteCount = $incompleteCount
        State = $state
        StepState = $stepState
        Headline = $headline
        SortedStatuses = $sorted
    }
}

function Get-IbisToolAcquisitionPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$ToolStatuses
    )

    foreach ($status in $ToolStatuses) {
        if (-not $status.Present) {
            $source = $status.DownloadUrl
            if ([string]::IsNullOrWhiteSpace($source) -or $source -eq 'latest-release') {
                $source = $status.ManualUrl
            }

            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Status = $status.Status
                ExpectedPath = $status.ExpectedPath
                AcquisitionSource = $source
                Notes = $status.Notes
                Message = $status.Message
                ExistingFiles = if ($status.Assessment) { @($status.Assessment.VersionedExecutables) } else { @() }
            }
        }
    }
}

function Format-IbisToolAcquisitionPlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$AcquisitionPlan
    )

    if ($AcquisitionPlan.Count -eq 0) {
        return 'All configured tools are present.'
    }

    $lines = @()
    $lines += 'Ibis tool guidance'
    $lines += '=================='
    $lines += ''
    foreach ($item in $AcquisitionPlan) {
        $lines += $item.Name
        if (-not [string]::IsNullOrWhiteSpace([string]$item.Status)) {
            $lines += ('  Assessment:    {0}' -f $item.Status)
        }
        $lines += ('  Expected path: {0}' -f $item.ExpectedPath)
        $lines += ('  Get from:      {0}' -f $item.AcquisitionSource)
        if (-not [string]::IsNullOrWhiteSpace($item.Notes)) {
            $lines += ('  Notes:         {0}' -f $item.Notes)
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$item.Message)) {
            $lines += ('  Detail:        {0}' -f $item.Message)
        }
        if ($item.ExistingFiles -and $item.ExistingFiles.Count -gt 0) {
            $lines += ('  Existing:      {0}' -f (($item.ExistingFiles | ForEach-Object { $_.Name }) -join ', '))
        }
        $lines += ''
    }

    $lines -join [Environment]::NewLine
}

function Write-IbisProgressEvent {
    [CmdletBinding()]
    param(
        [string]$ProgressPath,

        [string]$ToolId,

        [string]$ToolName,

        [string]$Stage,

        [string]$Message,

        [int]$Index = 0,

        [int]$Total = 0,

        [string]$Status = 'Info'
    )

    if ([string]::IsNullOrWhiteSpace($ProgressPath)) {
        return
    }

    $directory = Split-Path -Path $ProgressPath -Parent
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }

    $progressEvent = [pscustomobject]@{
        Time = (Get-Date).ToString('s')
        ToolId = $ToolId
        ToolName = $ToolName
        Stage = $Stage
        Message = $Message
        Index = $Index
        Total = $Total
        Status = $Status
    }

    $line = ($progressEvent | ConvertTo-Json -Compress -Depth 4) + [Environment]::NewLine
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        $stream = $null
        $writer = $null
        try {
            $stream = [System.IO.FileStream]::new(
                $ProgressPath,
                [System.IO.FileMode]::Append,
                [System.IO.FileAccess]::Write,
                [System.IO.FileShare]::ReadWrite
            )
            $writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false))
            $writer.Write($line)
            return
        }
        catch {
            if ($attempt -eq 10) {
                throw
            }
            Start-Sleep -Milliseconds (25 * $attempt)
        }
        finally {
            if ($writer) {
                $writer.Dispose()
            }
            elseif ($stream) {
                $stream.Dispose()
            }
        }
    }
}

function Get-IbisToolDefinitionById {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$Id
    )

    $ToolDefinitions | Where-Object { $_.id -eq $Id } | Select-Object -First 1
}

function Get-IbisModuleGroupName {
    [CmdletBinding()]
    param(
        $Module,

        [string]$DefaultValue = 'Other'
    )

    if ($null -eq $Module) { return $DefaultValue }
    $groupName = [string]$Module.group
    if ([string]::IsNullOrWhiteSpace($groupName)) { return $DefaultValue }
    $groupName.Trim()
}

function Split-IbisModuleBlockColumn {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [int[]]$BlockRows,

        [int]$ColumnCount = 3
    )

    $blockCount = $BlockRows.Count
    if ($blockCount -eq 0) { return @() }
    if ($ColumnCount -lt 1) { $ColumnCount = 1 }
    if ($ColumnCount -gt $blockCount) { $ColumnCount = $blockCount }

    # Blocks keep their order and each column takes a run of them, so the
    # only choice is where the columns break. There are few enough groups to
    # try every set of breaks and keep the best.
    #
    # Best means the shortest tallest column, so nothing falls below the
    # fold. Ties are settled on the most even spread, because two answers
    # can be equally tall while one leaves a column nearly empty.
    $breakPositions = New-Object "int[]" ($ColumnCount - 1)
    for ($index = 0; $index -lt $breakPositions.Count; $index++) { $breakPositions[$index] = $index }

    $bestAssignment = $null
    $bestTallest = [int]::MaxValue
    $bestSpread = [long]::MaxValue

    while ($true) {
        $assignment = New-Object "int[]" $blockCount
        $column = 0
        for ($index = 0; $index -lt $blockCount; $index++) {
            if ($column -lt $breakPositions.Count -and $index -gt $breakPositions[$column]) { $column++ }
            $assignment[$index] = $column
        }

        $tallest = 0
        $spread = [long]0
        for ($column = 0; $column -lt $ColumnCount; $column++) {
            $rows = 0
            for ($index = 0; $index -lt $blockCount; $index++) {
                if ($assignment[$index] -ne $column) { continue }
                # One blank row separates two groups sharing a column.
                if ($rows -gt 0) { $rows++ }
                $rows += $BlockRows[$index]
            }
            if ($rows -gt $tallest) { $tallest = $rows }
            $spread += ([long]$rows * $rows)
        }

        if ($tallest -lt $bestTallest -or ($tallest -eq $bestTallest -and $spread -lt $bestSpread)) {
            $bestTallest = $tallest
            $bestSpread = $spread
            $bestAssignment = $assignment
        }

        if ($breakPositions.Count -eq 0) { break }

        # Step to the next set of break positions, in order.
        $moved = $breakPositions.Count - 1
        while ($moved -ge 0 -and $breakPositions[$moved] -eq ($blockCount - $breakPositions.Count + $moved - 1)) { $moved-- }
        if ($moved -lt 0) { break }
        $breakPositions[$moved]++
        for ($index = $moved + 1; $index -lt $breakPositions.Count; $index++) {
            $breakPositions[$index] = $breakPositions[$index - 1] + 1
        }
    }

    $bestAssignment
}

function Resolve-IbisToolDownloadUrl {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    if ([string]::IsNullOrWhiteSpace($ToolDefinition.downloadUrl)) {
        throw "No download URL is configured for $($ToolDefinition.name)."
    }

    if ($ToolDefinition.downloadUrl -ne 'latest-release') {
        return $ToolDefinition.downloadUrl
    }

    if ([string]::IsNullOrWhiteSpace($ToolDefinition.githubRepo)) {
        throw "$($ToolDefinition.name) uses latest-release but has no githubRepo metadata."
    }

    $assetPatterns = @(Get-IbisToolAssetPattern -ToolDefinition $ToolDefinition)
    if ($assetPatterns.Count -eq 0) {
        throw "$($ToolDefinition.name) uses latest-release but has no assetPattern metadata."
    }

    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $apiUrl = 'https://api.github.com/repos/{0}/releases/latest' -f $ToolDefinition.githubRepo
    $release = Invoke-RestMethod -Uri $apiUrl -UseBasicParsing

    # Patterns are tried in order so a tool definition can list the current asset
    # name first and earlier names after it. Upstream projects rename release
    # assets (DuckDB went from duckdb_cli-windows-amd64.zip to
    # duckdb-cli-windows-amd64.tar.gz), and a single hard-coded name turns that
    # rename into a download failure the analyst cannot fix from the GUI.
    foreach ($assetPattern in $assetPatterns) {
        $asset = $release.assets | Where-Object { $_.name -like $assetPattern } | Select-Object -First 1
        if ($asset) {
            return $asset.browser_download_url
        }
    }

    $availableNames = @($release.assets | ForEach-Object { $_.name }) -join ', '
    $patternText = ($assetPatterns | ForEach-Object { "'$_'" }) -join ', '
    throw "No GitHub release asset matching $patternText was found for $($ToolDefinition.githubRepo). Assets in the latest release: $availableNames"
}

function Get-IbisToolAssetPattern {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    # assetPattern may be a single string or an ordered list of strings.
    @(@($ToolDefinition.assetPattern) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
}

function Resolve-IbisToolPackageType {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition,

        [string]$DownloadUrl
    )

    $packageType = [string]$ToolDefinition.packageType
    if (-not [string]::IsNullOrWhiteSpace($packageType)) {
        return $packageType.ToLowerInvariant()
    }

    # With no declared packageType, the resolved URL decides. This lets a
    # latest-release tool switch archive format upstream without an edit here.
    $path = $DownloadUrl
    if (-not [string]::IsNullOrWhiteSpace($path)) {
        try {
            $path = ([uri]$DownloadUrl).AbsolutePath
        }
        catch {
        }
    }

    if ($path -like '*.tar.gz' -or $path -like '*.tgz') {
        return 'tar.gz'
    }
    if ($path -like '*.zip') {
        return 'zip'
    }
    if ($path -like '*.msi') {
        return 'msi'
    }

    'file'
}

function Get-IbisToolInstallDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    $relativeDirectory = $ToolDefinition.installDirectory
    if ([string]::IsNullOrWhiteSpace($relativeDirectory)) {
        $relativeDirectory = Split-Path -Path $ToolDefinition.executablePath -Parent
    }

    if ([string]::IsNullOrWhiteSpace($relativeDirectory) -or $relativeDirectory -eq '.') {
        return $ToolsRoot
    }

    Join-Path $ToolsRoot $relativeDirectory
}

function Get-IbisToolExpectedPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    Join-Path $ToolsRoot $ToolDefinition.executablePath
}

function Test-IbisIsAdministrator {
    [CmdletBinding()]
    param()

    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-IbisDefenderExclusionRecommendation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object[]]$ToolDefinitions
    )

    foreach ($tool in $ToolDefinitions) {
        if ($tool.defenderExclusionRecommended -eq $true) {
            [pscustomobject]@{
                Id = $tool.id
                Name = $tool.name
                Path = (Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $tool)
                Reason = $tool.defenderExclusionReason
            }
        }
    }
}

function Get-IbisDefenderExclusionStatus {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object[]]$ToolDefinitions
    )

    $recommendations = @(Get-IbisDefenderExclusionRecommendation -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions)
    $isAdministrator = Test-IbisIsAdministrator
    $mpPreferenceCommand = Get-Command Get-MpPreference -ErrorAction SilentlyContinue
    if ($null -eq $mpPreferenceCommand) {
        foreach ($recommendation in $recommendations) {
            [pscustomobject]@{
                Id = $recommendation.Id
                Name = $recommendation.Name
                Path = $recommendation.Path
                Present = $false
                Status = 'Unavailable'
                Message = 'Get-MpPreference is not available on this system.'
                Reason = $recommendation.Reason
                IsAdministrator = $isAdministrator
                IsAuthoritative = $false
            }
        }
        return
    }

    try {
        $preferences = Get-MpPreference -ErrorAction Stop
        $existingExclusions = @($preferences.ExclusionPath)
        foreach ($recommendation in $recommendations) {
            $resolvedRecommendation = Resolve-IbisComparablePath -Path $recommendation.Path
            $present = $false
            foreach ($existingExclusion in $existingExclusions) {
                $resolvedExclusion = Resolve-IbisComparablePath -Path $existingExclusion
                # Resolve-IbisComparablePath returns $null for a blank path, and
                # $null -eq $null would otherwise report a false match.
                if ([string]::IsNullOrWhiteSpace($resolvedExclusion) -or [string]::IsNullOrWhiteSpace($resolvedRecommendation)) {
                    continue
                }
                if ($resolvedExclusion -eq $resolvedRecommendation) {
                    $present = $true
                    break
                }
            }

            [pscustomobject]@{
                Id = $recommendation.Id
                Name = $recommendation.Name
                Path = $recommendation.Path
                Present = $present
                Status = $(if ($present) { 'Present' } else { 'Missing' })
                Message = $(if ($present) { 'Defender exclusion is present.' } elseif ($isAdministrator) { 'Defender exclusion is missing.' } else { 'Defender exclusion was not visible from a standard-user session. Run as Administrator for an authoritative check.' })
                Reason = $recommendation.Reason
                IsAdministrator = $isAdministrator
                IsAuthoritative = $isAdministrator
            }
        }
    }
    catch {
        $message = $_.Exception.Message
        if (-not $isAdministrator) {
            $message = "$message Run as Administrator for an authoritative Defender exclusion check."
        }

        foreach ($recommendation in $recommendations) {
            [pscustomobject]@{
                Id = $recommendation.Id
                Name = $recommendation.Name
                Path = $recommendation.Path
                Present = $false
                Status = 'Failed'
                Message = $message
                Reason = $recommendation.Reason
                IsAdministrator = $isAdministrator
                IsAuthoritative = $false
            }
        }
    }
}

function Get-IbisModuleDisplay {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object]$Module)

    # A module may carry a caution in config.json, for work that is slow or
    # large. Mark its checkbox with the amber warning symbol and put the
    # caution first in the hover help, so it is seen before the module is run.
    $text = [string]$Module.name
    $toolTip = [string]$Module.hint
    $caution = [string]$Module.caution
    if (-not [string]::IsNullOrWhiteSpace($caution)) {
        $symbol = (Get-IbisSetupStepIndicator -State 'Attention').Symbol
        $text = "$text $symbol"
        $toolTip = ("$symbol $caution`r`n`r`n$toolTip").Trim()
    }

    [pscustomobject]@{
        Text = $text
        ToolTip = $toolTip
        HasCaution = -not [string]::IsNullOrWhiteSpace($caution)
    }
}

function Get-IbisSetupStepIndicator {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Ready', 'Attention', 'Blocked', 'Unknown')]
        [string]$State
    )

    # Symbols are built from code points rather than written literally, because
    # Windows PowerShell 5.1 reads a .psm1 without a byte order mark as ANSI and
    # would mangle them.
    switch ($State) {
        'Ready' {
            [pscustomobject]@{
                State = $State
                Symbol = [string][char]0x2714
                Description = 'Ready'
                Red = 0; Green = 110; Blue = 40
            }
        }
        'Attention' {
            [pscustomobject]@{
                State = $State
                Symbol = [string][char]0x26A0
                Description = 'Needs attention'
                Red = 176; Green = 112; Blue = 0
            }
        }
        'Blocked' {
            [pscustomobject]@{
                State = $State
                Symbol = [string][char]0x2716
                Description = 'Blocked'
                Red = 168; Green = 0; Blue = 0
            }
        }
        default {
            [pscustomobject]@{
                State = 'Unknown'
                Symbol = [string][char]0x003F
                Description = 'Not checked yet'
                Red = 96; Green = 96; Blue = 96
            }
        }
    }
}

function Get-IbisToolDownloadReadiness {
    [CmdletBinding()]
    param(
        [string]$ToolsRoot,

        [object[]]$ToolDefinitions,

        # Supplying statuses avoids a second Defender query, and lets tests cover
        # every outcome without Defender being installed.
        [object[]]$ExclusionStatus
    )

    # Downloading before the Defender exclusions exist is the most common way a
    # first run goes wrong: Defender quarantines Hayabusa or Chainsaw rule content
    # mid-extraction, and the tool looks broken rather than blocked.
    if ($null -eq $ExclusionStatus) {
        $ExclusionStatus = @(Get-IbisDefenderExclusionStatus -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions)
    }

    $statuses = @($ExclusionStatus)
    $missing = @($statuses | Where-Object { $_.Status -eq 'Missing' })
    $failed = @($statuses | Where-Object { $_.Status -eq 'Failed' })
    $unavailable = @($statuses | Where-Object { $_.Status -eq 'Unavailable' })
    $isAdministrator = [bool](@($statuses | Where-Object { $_.IsAdministrator }).Count -gt 0)

    if ($statuses.Count -eq 0) {
        $status = 'NoneRecommended'
        $shouldWarn = $false
        $headline = 'No Defender exclusions are recommended for the configured tools.'
        $detail = @()
    }
    elseif ($unavailable.Count -eq $statuses.Count) {
        # Microsoft Defender is not the active scanner here, so there is nothing
        # for Ibis to exclude and nothing useful to warn about.
        $status = 'DefenderUnavailable'
        $shouldWarn = $false
        $headline = 'Microsoft Defender is not available on this machine, so no exclusions are needed.'
        $detail = @()
    }
    elseif ($failed.Count -gt 0) {
        $status = 'CheckFailed'
        $shouldWarn = $true
        $headline = 'The Defender exclusion check failed, so Ibis cannot confirm the tools are protected.'
        $detail = @($failed | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Message })
    }
    elseif ($missing.Count -gt 0 -and -not $isAdministrator) {
        $status = 'NotAuthoritative'
        $shouldWarn = $true
        $headline = 'Ibis is not running as Administrator, so it cannot confirm the Defender exclusions are in place.'
        $detail = @($missing | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Path })
    }
    elseif ($missing.Count -gt 0) {
        $status = 'ExclusionsMissing'
        $shouldWarn = $true
        $headline = '{0} of {1} recommended Defender exclusions are missing.' -f $missing.Count, $statuses.Count
        $detail = @($missing | ForEach-Object { '{0}: {1}' -f $_.Name, $_.Path })
    }
    else {
        $status = 'Ready'
        $shouldWarn = $false
        $headline = 'All {0} recommended Defender exclusions are in place.' -f $statuses.Count
        $detail = @()
    }

    [pscustomobject]@{
        Status = $status
        ShouldWarn = $shouldWarn
        Headline = $headline
        Detail = @($detail)
        RecommendedCount = $statuses.Count
        MissingCount = $missing.Count
        IsAdministrator = $isAdministrator
    }
}

function Add-IbisDefenderExclusion {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object[]]$ToolDefinitions
    )

    $statuses = @(Get-IbisDefenderExclusionStatus -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions)
    if ($statuses.Count -eq 0) {
        return
    }

    $addPreferenceCommand = Get-Command Add-MpPreference -ErrorAction SilentlyContinue
    if ($null -eq $addPreferenceCommand) {
        foreach ($status in $statuses) {
            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Unavailable'
                Message = 'Add-MpPreference is not available on this system.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
        return
    }

    foreach ($status in $statuses) {
        if ($status.Present) {
            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Present'
                Message = 'Defender exclusion already exists.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
            continue
        }

        try {
            if (-not (Test-Path -LiteralPath $status.Path)) {
                New-Item -ItemType Directory -Path $status.Path -Force | Out-Null
            }

            if ($PSCmdlet.ShouldProcess($status.Path, 'Add Windows Defender exclusion')) {
                Add-MpPreference -ExclusionPath $status.Path -ErrorAction Stop
            }

            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Added'
                Message = 'Defender exclusion added.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
        catch {
            $message = $_.Exception.Message
            if (-not (Test-IbisIsAdministrator)) {
                $message = "$message Run as Administrator to add Defender exclusions."
            }

            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Failed'
                Message = $message
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
    }
}

function Remove-IbisDefenderExclusion {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object[]]$ToolDefinitions
    )

    $statuses = @(Get-IbisDefenderExclusionStatus -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions)
    if ($statuses.Count -eq 0) {
        return
    }

    $removePreferenceCommand = Get-Command Remove-MpPreference -ErrorAction SilentlyContinue
    if ($null -eq $removePreferenceCommand) {
        foreach ($status in $statuses) {
            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Unavailable'
                Message = 'Remove-MpPreference is not available on this system.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
        return
    }

    foreach ($status in $statuses) {
        if (-not $status.Present) {
            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Missing'
                Message = 'Defender exclusion is not present.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
            continue
        }

        try {
            if ($PSCmdlet.ShouldProcess($status.Path, 'Remove Windows Defender exclusion')) {
                Remove-MpPreference -ExclusionPath $status.Path -ErrorAction Stop
            }

            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Removed'
                Message = 'Defender exclusion removed.'
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
        catch {
            $message = $_.Exception.Message
            if (-not (Test-IbisIsAdministrator)) {
                $message = "$message Run as Administrator to remove Defender exclusions."
            }

            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Path = $status.Path
                Status = 'Failed'
                Message = $message
                IsAdministrator = (Test-IbisIsAdministrator)
            }
        }
    }
}

function Invoke-IbisDownloadFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    try {
        Start-BitsTransfer -Source $Uri -Destination $DestinationPath -ErrorAction Stop
    }
    catch {
        Invoke-WebRequest -Uri $Uri -OutFile $DestinationPath -UseBasicParsing
    }
}

function Get-IbisSevenZipPath {
    [CmdletBinding()]
    param()

    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles})) {
        $candidates += (Join-Path ${env:ProgramFiles} '7-Zip\7z.exe')
    }
    if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles(x86)})) {
        $candidates += (Join-Path ${env:ProgramFiles(x86)} '7-Zip\7z.exe')
    }
    foreach ($commandName in @('7z.exe', '7za.exe')) {
        $command = Get-Command $commandName -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($command) {
            $candidates += $command.Source
        }
    }

    foreach ($candidate in @($candidates | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    $null
}

function Expand-IbisArchiveWithSevenZip {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    $sevenZipPath = Get-IbisSevenZipPath
    if ([string]::IsNullOrWhiteSpace($sevenZipPath)) {
        throw '7-Zip fallback was not available. Install 7-Zip or enable Windows long paths, then retry.'
    }

    $result = Invoke-IbisProcessCapture `
        -FilePath $sevenZipPath `
        -ArgumentList @('x', '-y', "-o$DestinationPath", $LiteralPath) `
        -WorkingDirectory (Split-Path -Path $sevenZipPath -Parent)

    if ($result.ExitCode -ne 0) {
        throw "7-Zip fallback failed with exit code $($result.ExitCode). $($result.StandardError)"
    }
}

function Expand-IbisArchive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    try {
        Import-Module Microsoft.PowerShell.Archive -ErrorAction Stop
        Expand-Archive -LiteralPath $LiteralPath -DestinationPath $DestinationPath -Force
        return
    }
    catch {
        $archiveError = $_.Exception.Message
        try {
            Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
            [System.IO.Compression.ZipFile]::ExtractToDirectory($LiteralPath, $DestinationPath)
            return
        }
        catch {
            $dotNetError = $_.Exception.Message
            try {
                Expand-IbisArchiveWithSevenZip -LiteralPath $LiteralPath -DestinationPath $DestinationPath
                return
            }
            catch {
                throw "Unable to extract ZIP archive. Expand-Archive failed with: $archiveError. .NET fallback failed with: $dotNetError. 7-Zip fallback failed with: $($_.Exception.Message)"
            }
        }
    }
}

function Get-IbisTarPath {
    [CmdletBinding()]
    param()

    # Windows 10 1803 and later ship bsdtar as tar.exe under System32, so a
    # .tar.gz release asset needs no extra tool on a current analyst VM.
    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace(${env:SystemRoot})) {
        $candidates += [System.IO.Path]::Combine(${env:SystemRoot}, 'System32', 'tar.exe')
    }
    $command = Get-Command 'tar.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($command) {
        $candidates += $command.Source
    }

    foreach ($candidate in @($candidates | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $candidate -PathType Leaf) {
            return $candidate
        }
    }

    $null
}

function Expand-IbisTarArchive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    if (-not (Test-Path -LiteralPath $DestinationPath -PathType Container)) {
        New-Item -ItemType Directory -Path $DestinationPath -Force | Out-Null
    }

    $tarPath = Get-IbisTarPath
    $tarError = 'tar.exe was not found on this machine.'
    if (-not [string]::IsNullOrWhiteSpace($tarPath)) {
        $result = Invoke-IbisProcessCapture `
            -FilePath $tarPath `
            -ArgumentList @('-x', '-f', $LiteralPath, '-C', $DestinationPath) `
            -WorkingDirectory $DestinationPath

        if ($result.ExitCode -eq 0) {
            return
        }

        $tarError = "tar.exe exited with code $($result.ExitCode). $($result.StandardError)"
    }

    # 7-Zip needs two passes for a .tar.gz: one to produce the .tar, one to
    # unpack it. Keep the intermediate beside the download, not in the
    # destination, so the staged publish step only sees real tool files.
    $sevenZipPath = Get-IbisSevenZipPath
    if ([string]::IsNullOrWhiteSpace($sevenZipPath)) {
        throw "Unable to extract TAR archive. $tarError 7-Zip was not available either. Install 7-Zip, then retry."
    }

    $intermediateRoot = Join-Path (Split-Path -Path $LiteralPath -Parent) '_tar'
    if (-not (Test-Path -LiteralPath $intermediateRoot -PathType Container)) {
        New-Item -ItemType Directory -Path $intermediateRoot -Force | Out-Null
    }

    Expand-IbisArchiveWithSevenZip -LiteralPath $LiteralPath -DestinationPath $intermediateRoot
    $tarFile = @(Get-ChildItem -LiteralPath $intermediateRoot -Filter '*.tar' -File -Force) | Select-Object -First 1
    if ($null -eq $tarFile) {
        throw "Unable to extract TAR archive. $tarError 7-Zip did not produce a .tar file from $LiteralPath."
    }

    Expand-IbisArchiveWithSevenZip -LiteralPath $tarFile.FullName -DestinationPath $DestinationPath
}

function Get-IbisMsiExecArgumentString {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$PackagePath,

        [Parameter(Mandatory = $true)]
        [string]$TargetDirectory,

        [Parameter(Mandatory = $true)]
        [string]$LogPath
    )

    foreach ($value in @($PackagePath, $TargetDirectory, $LogPath)) {
        if ($value.Contains('"')) {
            throw "msiexec path contains a double quote: $value"
        }
    }

    # An administrative install (/a) only unpacks the package into TARGETDIR:
    # nothing is registered, nothing goes to Program Files, and no Programs and
    # Features entry is made. msiexec needs PROPERTY="value", not the usual
    # "PROPERTY=value"; given the usual form it opens a help window that waits
    # for a click, even with /qn. A trailing backslash would escape the closing
    # quote, so it is removed.
    $target = $TargetDirectory.TrimEnd('\')
    '/a "{0}" /qn TARGETDIR="{1}" /L*v "{2}"' -f $PackagePath, $target, $LogPath
}

function Get-IbisMsiExecExitCodeMessage {
    [CmdletBinding()]
    param(
        [AllowNull()]
        $ExitCode
    )

    if ($null -eq $ExitCode) {
        return 'msiexec gave no exit code.'
    }

    $code = [int]$ExitCode
    $meaning = switch ($code) {
        0 { 'success' }
        1602 { 'cancelled' }
        1603 { 'fatal error during installation' }
        1618 { 'another installation is already in progress; wait for it to finish, then retry' }
        1619 { 'the package could not be opened; the download may be damaged' }
        1620 { 'the package is not a valid Windows Installer package' }
        1639 { 'invalid command line' }
        3010 { 'success, restart required' }
        default { $null }
    }

    $text = 'msiexec exited with {0}' -f (Format-IbisProcessExitCode -ExitCode $code)
    if ($meaning) {
        $text = '{0} ({1})' -f $text, $meaning
    }
    $text + '.'
}

function Expand-IbisMsiPackage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath,

        [Parameter(Mandatory = $true)]
        [string]$LogPath,

        # msiexec shows a window that waits for a click on some errors, so it
        # gets a deadline. A small package unpacks in seconds.
        [int]$TimeoutSeconds = 600
    )

    if (-not (Test-Path -LiteralPath $DestinationPath -PathType Container)) {
        New-Item -ItemType Directory -Path $DestinationPath -Force | Out-Null
    }

    $msiExecPath = [System.IO.Path]::Combine(${env:SystemRoot}, 'System32', 'msiexec.exe')
    $argumentString = Get-IbisMsiExecArgumentString -PackagePath $LiteralPath -TargetDirectory $DestinationPath -LogPath $LogPath
    $result = Invoke-IbisProcessCapture -FilePath $msiExecPath -ArgumentString $argumentString -WorkingDirectory $DestinationPath -TimeoutSeconds $TimeoutSeconds

    if ($result.TimedOut) {
        throw "msiexec did not finish within $TimeoutSeconds second(s) and was stopped. Log: $LogPath. Command: $($result.CommandLine)"
    }
    if ($result.ExitCode -ne 0 -and $result.ExitCode -ne 3010) {
        throw "Unable to unpack MSI package. $(Get-IbisMsiExecExitCodeMessage -ExitCode $result.ExitCode) Log: $LogPath. Command: $($result.CommandLine)"
    }

    $result
}

function Test-IbisFileHash {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [Parameter(Mandatory = $true)]
        [string]$ExpectedSha256
    )

    $expected = $ExpectedSha256.Trim().ToUpperInvariant()
    $actual = (Get-FileHash -LiteralPath $LiteralPath -Algorithm SHA256).Hash.ToUpperInvariant()

    [pscustomobject]@{
        Path = $LiteralPath
        Algorithm = 'SHA256'
        Expected = $expected
        Actual = $actual
        Matches = ($expected -eq $actual)
    }
}

function Get-IbisLongPathsEnabled {
    [CmdletBinding()]
    param()

    try {
        $value = Get-ItemPropertyValue -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem' -Name 'LongPathsEnabled' -ErrorAction Stop
        [bool]([int]$value -eq 1)
    }
    catch {
        $false
    }
}

function Set-IbisLongPathsEnabled {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [bool]$Enabled
    )

    if ($PSCmdlet.ShouldProcess('HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem\LongPathsEnabled', "Set to $([int]$Enabled)")) {
        New-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem' -Name 'LongPathsEnabled' -PropertyType DWord -Value ([int]$Enabled) -Force -ErrorAction Stop | Out-Null
    }

    [pscustomobject]@{
        Enabled = (Get-IbisLongPathsEnabled)
        Requested = $Enabled
        IsAdministrator = (Test-IbisIsAdministrator)
        Message = if ($Enabled) { 'Windows long path support enabled. A restart may be required before all processes use the setting.' } else { 'Windows long path support disabled. A restart may be required before all processes use the setting.' }
    }
}

function Get-IbisVisualCppRedistributableStatus {
    [CmdletBinding()]
    param(
        [ValidateSet('x64', 'x86')]
        [string]$Architecture = 'x64'
    )

    $runtimeKey = "HKLM:\SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\$Architecture"
    $installed = $false
    $version = $null
    $source = $null
    $displayNames = @()

    try {
        if (Test-Path -LiteralPath $runtimeKey -PathType Container) {
            $runtime = Get-ItemProperty -LiteralPath $runtimeKey -ErrorAction Stop
            if ([int]$runtime.Installed -eq 1) {
                $installed = $true
                $version = [string]$runtime.Version
                $source = $runtimeKey
            }
        }
    }
    catch {
    }

    foreach ($uninstallRoot in @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
    )) {
        try {
            if (-not (Test-Path -LiteralPath $uninstallRoot -PathType Container)) {
                continue
            }

            foreach ($item in @(Get-ChildItem -LiteralPath $uninstallRoot -Force -ErrorAction SilentlyContinue)) {
                try {
                    $properties = Get-ItemProperty -LiteralPath $item.PSPath -ErrorAction Stop
                    $displayName = [string]$properties.DisplayName
                    if ($displayName -match 'Microsoft Visual C\+\+ (2015|2017|2019|2022|2015-2022).*Redistributable' -and $displayName -match "\($Architecture\)") {
                        $displayNames += $displayName
                        if (-not $installed) {
                            $installed = $true
                            $version = [string]$properties.DisplayVersion
                            $source = $item.PSPath
                        }
                    }
                }
                catch {
                }
            }
        }
        catch {
        }
    }

    $message = if ($installed) {
        "Microsoft Visual C++ Redistributable 2015+ ($Architecture) appears to be installed."
    }
    else {
        "Microsoft Visual C++ Redistributable 2015+ ($Architecture) was not detected. Some DFIR tools may fail to start until it is installed."
    }

    [pscustomobject]@{
        Present = $installed
        Architecture = $Architecture
        Version = $version
        Source = $source
        DisplayNames = @($displayNames | Select-Object -Unique)
        MicrosoftUrl = 'https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist'
        Message = $message
    }
}

function Get-IbisDotNetRuntimeRoot {
    [CmdletBinding()]
    param()

    # DOTNET_ROOT wins because an analyst VM can place the shared runtime outside
    # Program Files. The 64-bit install is what matters: the Eric Zimmerman tools
    # ship as 64-bit framework-dependent builds.
    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace(${env:DOTNET_ROOT})) {
        $candidates += ${env:DOTNET_ROOT}
    }
    if (-not [string]::IsNullOrWhiteSpace(${env:ProgramFiles})) {
        $candidates += [System.IO.Path]::Combine(${env:ProgramFiles}, 'dotnet')
    }
    $candidates += 'C:\Program Files\dotnet'

    foreach ($candidate in @($candidates | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $candidate -PathType Container) {
            return $candidate
        }
    }

    $null
}

function Get-IbisDotNetSharedRuntimeVersion {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [AllowNull()]
        [string]$DotNetRoot,

        [Parameter(Mandatory = $true)]
        [string]$FrameworkName
    )

    if ([string]::IsNullOrWhiteSpace($DotNetRoot)) {
        return @()
    }

    # Use Combine rather than Join-Path so a configured root on a drive that is
    # not present does not throw. Tests rely on that for offline paths.
    $frameworkRoot = [System.IO.Path]::Combine($DotNetRoot, 'shared', $FrameworkName)
    if (-not (Test-Path -LiteralPath $frameworkRoot -PathType Container)) {
        return @()
    }

    $versions = @()
    foreach ($directory in @(Get-ChildItem -LiteralPath $frameworkRoot -Directory -Force -ErrorAction SilentlyContinue)) {
        # A preview folder such as 10.0.0-rc.2.25451.107 is still a usable
        # runtime, so keep the numeric part and ignore the suffix.
        $numericPart = ($directory.Name -split '-', 2)[0]
        $parsed = $null
        if ([Version]::TryParse($numericPart, [ref]$parsed)) {
            $versions += [pscustomobject]@{
                Name = $directory.Name
                Version = $parsed
                Major = $parsed.Major
                Path = $directory.FullName
            }
        }
    }

    @($versions | Sort-Object -Property Version)
}

function Get-IbisDotNetRuntimeStatus {
    [CmdletBinding()]
    param(
        # The Eric Zimmerman tools moved from .NET 9 to .NET 10 builds, and the
        # download site now serves one framework-dependent build per tool. The
        # minimum is a parameter so a later move does not need a code change.
        [int]$MinimumMajorVersion = 10,

        # Supplying a root lets tests cover present, old-only, and missing
        # outcomes without installing or removing a real .NET runtime.
        [string]$DotNetRoot
    )

    if (-not $PSBoundParameters.ContainsKey('DotNetRoot')) {
        $DotNetRoot = Get-IbisDotNetRuntimeRoot
    }

    $consoleVersions = @(Get-IbisDotNetSharedRuntimeVersion -DotNetRoot $DotNetRoot -FrameworkName 'Microsoft.NETCore.App')
    $desktopVersions = @(Get-IbisDotNetSharedRuntimeVersion -DotNetRoot $DotNetRoot -FrameworkName 'Microsoft.WindowsDesktop.App')

    $matchingConsole = @($consoleVersions | Where-Object { $_.Major -ge $MinimumMajorVersion })
    $matchingDesktop = @($desktopVersions | Where-Object { $_.Major -ge $MinimumMajorVersion })
    $present = ($matchingConsole.Count -gt 0)

    $highest = $null
    if ($consoleVersions.Count -gt 0) {
        $highest = [string]$consoleVersions[-1].Name
    }

    $downloadUrl = 'https://dotnet.microsoft.com/download/dotnet/{0}.0' -f $MinimumMajorVersion

    if ($present) {
        $message = ".NET {0} runtime detected ({1})." -f $MinimumMajorVersion, (@($matchingConsole | ForEach-Object { $_.Name }) -join ', ')
    }
    elseif ($consoleVersions.Count -gt 0) {
        # This is the common state right after Eric Zimmerman's move to .NET 10:
        # the VM has an older runtime, so every EZTool starts and then exits with
        # a framework-missing error that does not mention Ibis.
        $message = ".NET {0} runtime was not detected. Installed runtimes: {1}. Eric Zimmerman's tools need the .NET {0} runtime and will not start without it." -f $MinimumMajorVersion, (@($consoleVersions | ForEach-Object { $_.Name }) -join ', ')
    }
    else {
        $message = "No .NET runtime was detected. Eric Zimmerman's tools need the .NET {0} Desktop Runtime (x64) and will not start without it." -f $MinimumMajorVersion
    }

    [pscustomobject]@{
        Present = $present
        MinimumMajorVersion = $MinimumMajorVersion
        DotNetRoot = $DotNetRoot
        RuntimeVersions = @($consoleVersions | ForEach-Object { $_.Name })
        DesktopRuntimeVersions = @($desktopVersions | ForEach-Object { $_.Name })
        MatchingRuntimeVersions = @($matchingConsole | ForEach-Object { $_.Name })
        MatchingDesktopRuntimeVersions = @($matchingDesktop | ForEach-Object { $_.Name })
        HighestRuntimeVersion = $highest
        MicrosoftUrl = $downloadUrl
        Message = $message
    }
}

function Get-IbisProjectScriptFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    # Ibis.cmd is listed with the scripts because it carries the same
    # internet-origin mark after a Windows Explorer extraction, and it is the
    # first thing the analyst double-clicks. Left marked, it raises a SmartScreen
    # warning before Ibis gets a chance to explain anything.
    @(
        (Join-Path $ProjectRoot 'Ibis.cmd'),
        (Join-Path $ProjectRoot 'Run-Ibis.ps1'),
        (Join-Path $ProjectRoot 'modules\Ibis.Core.psm1'),
        (Join-Path $ProjectRoot 'modules\Ibis.Gui.psm1')
    )
}

function Get-IbisPowerShellReadiness {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    $projectFiles = @(Get-IbisProjectScriptFile -ProjectRoot $ProjectRoot)
    $executionPolicies = @()
    $policyError = $null
    try {
        $executionPolicies = @(Get-ExecutionPolicy -List -ErrorAction Stop | ForEach-Object {
            [pscustomobject]@{
                Scope = [string]$_.Scope
                ExecutionPolicy = [string]$_.ExecutionPolicy
            }
        })
    }
    catch {
        $policyError = $_.Exception.Message
    }

    $effectivePolicy = $null
    try {
        $effectivePolicy = [string](Get-ExecutionPolicy -ErrorAction Stop)
    }
    catch {
        if ([string]::IsNullOrWhiteSpace($policyError)) {
            $policyError = $_.Exception.Message
        }
    }

    $enforcedPolicy = @($executionPolicies | Where-Object {
        $_.Scope -in @('MachinePolicy', 'UserPolicy') -and $_.ExecutionPolicy -ne 'Undefined'
    })

    $fileStatuses = @()
    foreach ($projectFile in $projectFiles) {
        $exists = Test-Path -LiteralPath $projectFile -PathType Leaf
        $zoneIdentifier = $null
        if ($exists) {
            try {
                $zoneIdentifier = Get-Content -LiteralPath ($projectFile + ':Zone.Identifier') -Raw -ErrorAction Stop
            }
            catch {
            }
        }

        $fileStatuses += [pscustomobject]@{
            Path = $projectFile
            Exists = $exists
            HasZoneIdentifier = -not [string]::IsNullOrWhiteSpace($zoneIdentifier)
            ZoneIdentifier = $zoneIdentifier
        }
    }

    $backgroundImport = [pscustomobject]@{
        Passed = $false
        ErrorMessage = $null
        ErrorRecords = @()
    }
    $coreModulePath = Join-Path $ProjectRoot 'modules\Ibis.Core.psm1'
    if (Test-Path -LiteralPath $coreModulePath -PathType Leaf) {
        $backgroundPowerShell = [PowerShell]::Create()
        try {
            $importScript = {
                param([string]$ModulePath)
                $ErrorActionPreference = 'Stop'
                Import-Module -Name $ModulePath -Force -ErrorAction Stop
                'Ibis core module import passed.'
            }
            [void]$backgroundPowerShell.AddScript($importScript)
            [void]$backgroundPowerShell.AddArgument($coreModulePath)
            $handle = $backgroundPowerShell.BeginInvoke()
            try {
                [void]$backgroundPowerShell.EndInvoke($handle)
                $backgroundImport.Passed = -not $backgroundPowerShell.HadErrors
            }
            catch {
                $backgroundImport.ErrorMessage = $_.Exception.Message
            }

            $backgroundImport.ErrorRecords = @($backgroundPowerShell.Streams.Error | ForEach-Object { $_.ToString() })
            if (-not $backgroundImport.Passed -and $backgroundImport.ErrorRecords.Count -gt 0) {
                $backgroundImport.ErrorMessage = $backgroundImport.ErrorRecords[0]
            }
        }
        catch {
            $backgroundImport.ErrorMessage = $_.Exception.Message
        }
        finally {
            $backgroundPowerShell.Dispose()
        }
    }
    else {
        $backgroundImport.ErrorMessage = "Ibis core module was not found at: $coreModulePath"
    }

    $guidance = @()
    if ($enforcedPolicy.Count -gt 0) {
        $policyNames = ($enforcedPolicy | ForEach-Object { "$($_.Scope)=$($_.ExecutionPolicy)" }) -join ', '
        $guidance += "PowerShell execution policy is enforced by policy: $policyNames. Ibis cannot override Group Policy; ask IT to allow or sign Ibis."
    }
    elseif ($effectivePolicy -in @('AllSigned', 'Restricted')) {
        $guidance += "Effective PowerShell execution policy is $effectivePolicy. This can block Ibis modules or background work. Relaunch with an approved process-only execution policy, or ask IT for guidance."
    }
    elseif (-not [string]::IsNullOrWhiteSpace($policyError)) {
        $guidance += "Unable to determine the effective PowerShell execution policy: $policyError"
    }

    $markedFiles = @($fileStatuses | Where-Object { $_.HasZoneIdentifier })
    if ($markedFiles.Count -gt 0) {
        $guidance += "$($markedFiles.Count) Ibis file(s) are marked as downloaded from the internet. After verifying this trusted checkout, use Unblock Ibis Files."
    }
    if (-not $backgroundImport.Passed) {
        $guidance += "Background PowerShell import failed: $($backgroundImport.ErrorMessage)"
    }
    if ($guidance.Count -eq 0) {
        $guidance += 'PowerShell readiness passed. Ibis can start its background tool download runspace.'
    }

    [pscustomobject]@{
        Status = if ($backgroundImport.Passed -and $guidance.Count -eq 1 -and $guidance[0] -like 'PowerShell readiness passed*') { 'Ready' } elseif ($backgroundImport.Passed) { 'Warning' } else { 'Blocked' }
        CanStartBackgroundWork = $backgroundImport.Passed
        EffectiveExecutionPolicy = $effectivePolicy
        ExecutionPolicies = $executionPolicies
        EnforcedPolicies = $enforcedPolicy
        PolicyError = $policyError
        Files = $fileStatuses
        MarkedFiles = $markedFiles
        BackgroundImport = $backgroundImport
        Guidance = $guidance
    }
}

function Unblock-IbisProjectScriptFile {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectRoot
    )

    foreach ($projectFile in @(Get-IbisProjectScriptFile -ProjectRoot $ProjectRoot)) {
        $hasZoneIdentifier = $false
        if (Test-Path -LiteralPath $projectFile -PathType Leaf) {
            try {
                $hasZoneIdentifier = -not [string]::IsNullOrWhiteSpace((Get-Content -LiteralPath ($projectFile + ':Zone.Identifier') -Raw -ErrorAction Stop))
            }
            catch {
            }
        }

        $status = 'Skipped'
        $message = 'File is not marked as downloaded from the internet.'
        if (-not (Test-Path -LiteralPath $projectFile -PathType Leaf)) {
            $message = 'File was not found.'
        }
        elseif ($hasZoneIdentifier -and $PSCmdlet.ShouldProcess($projectFile, 'Remove internet-origin mark from trusted Ibis file')) {
            try {
                Unblock-File -LiteralPath $projectFile -ErrorAction Stop
                $status = 'Unblocked'
                $message = 'Removed the internet-origin mark.'
            }
            catch {
                $status = 'Failed'
                $message = $_.Exception.Message
            }
        }

        [pscustomobject]@{
            Path = $projectFile
            Status = $status
            Message = $message
        }
    }
}

function New-IbisToolInstallWorkspace {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    $id = [System.Guid]::NewGuid().ToString()
    $shortId = $id.Substring(0, 8)
    $installDirectory = Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition

    if ($ToolDefinition.defenderExclusionRecommended -eq $true) {
        if (-not (Test-Path -LiteralPath $installDirectory)) {
            New-Item -ItemType Directory -Path $installDirectory -Force | Out-Null
        }
        $workspaceRoot = Join-Path (Join-Path $installDirectory '_s') $shortId
    }
    else {
        $workspaceRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('IbisToolInstall-' + $id)
    }

    $downloadDirectory = Join-Path $workspaceRoot 'd'
    $extractDirectory = Join-Path $workspaceRoot 'x'
    New-Item -ItemType Directory -Path $downloadDirectory -Force | Out-Null
    New-Item -ItemType Directory -Path $extractDirectory -Force | Out-Null

    [pscustomobject]@{
        Root = $workspaceRoot
        DownloadDirectory = $downloadDirectory
        ExtractDirectory = $extractDirectory
        InstallDirectory = $installDirectory
        IsDefenderAware = ($ToolDefinition.defenderExclusionRecommended -eq $true)
    }
}

function Get-IbisToolPublishSource {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ExtractDirectory,

        [object]$ToolDefinition
    )

    if ($ToolDefinition -and $ToolDefinition.renameExtractedDirectoryFrom) {
        return $ExtractDirectory
    }

    # An MSI administrative install mirrors the install tree
    # (program files\Log Parser 2.2\...) and leaves a copy of the package
    # beside it. Publish only the folder that holds the executable.
    if ($ToolDefinition -and $ToolDefinition.publishFromExecutableParent -eq $true -and -not [string]::IsNullOrWhiteSpace([string]$ToolDefinition.executablePath)) {
        $executableName = Split-Path -Path ([string]$ToolDefinition.executablePath) -Leaf
        $match = @(Get-ChildItem -LiteralPath $ExtractDirectory -Filter $executableName -File -Recurse -Force -ErrorAction SilentlyContinue |
            Sort-Object @{ Expression = { $_.FullName.Split('\').Count } }, FullName) | Select-Object -First 1
        if ($match) {
            return $match.DirectoryName
        }
    }

    $items = @(Get-ChildItem -LiteralPath $ExtractDirectory -Force)
    $directories = @($items | Where-Object { $_.PSIsContainer })
    $files = @($items | Where-Object { -not $_.PSIsContainer })

    if ($directories.Count -eq 1 -and $files.Count -eq 0) {
        return $directories[0].FullName
    }

    $ExtractDirectory
}

function Backup-IbisToolInstallDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallDirectory,

        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [object]$ToolDefinition
    )

    if (-not (Test-Path -LiteralPath $InstallDirectory)) {
        return $null
    }

    $items = @()
    if ((Resolve-IbisComparablePath -Path $InstallDirectory) -eq (Resolve-IbisComparablePath -Path $ToolsRoot)) {
        if ($ToolDefinition -and $ToolDefinition.renameExtractedDirectoryTo) {
            $candidate = Join-Path $ToolsRoot $ToolDefinition.renameExtractedDirectoryTo
            if (Test-Path -LiteralPath $candidate) {
                $items += Get-Item -LiteralPath $candidate -Force
            }
        }
        if ($ToolDefinition -and $ToolDefinition.renameExtractedDirectoryFrom) {
            $candidate = Join-Path $ToolsRoot $ToolDefinition.renameExtractedDirectoryFrom
            if (Test-Path -LiteralPath $candidate) {
                $items += Get-Item -LiteralPath $candidate -Force
            }
        }
    }
    else {
        $items = @(Get-ChildItem -LiteralPath $InstallDirectory -Force | Where-Object {
            $_.Name -ne '_ibis-staging' -and $_.Name -ne '_ibis-backup'
        })
    }

    if ($items.Count -eq 0) {
        return $null
    }

    $backupRoot = Join-Path $InstallDirectory '_ibis-backup'
    $backupPath = Join-Path $backupRoot (Get-Date -Format 'yyyyMMdd-HHmmss')
    New-Item -ItemType Directory -Path $backupPath -Force | Out-Null

    foreach ($item in $items) {
        Move-Item -LiteralPath $item.FullName -Destination $backupPath -Force
    }

    $backupPath
}

function Publish-IbisStagedToolInstall {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagedSourcePath,

        [Parameter(Mandatory = $true)]
        [string]$InstallDirectory,

        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [object]$ToolDefinition
    )

    if (-not (Test-Path -LiteralPath $InstallDirectory)) {
        New-Item -ItemType Directory -Path $InstallDirectory -Force | Out-Null
    }

    $backupPath = $null
    $items = @(Get-ChildItem -LiteralPath $StagedSourcePath -Force)
    foreach ($item in $items) {
        $destinationPath = Join-Path $InstallDirectory $item.Name
        if (Test-Path -LiteralPath $destinationPath) {
            if ($null -eq $backupPath) {
                $backupPath = New-IbisToolBackupPath -InstallDirectory $InstallDirectory
            }
            Move-Item -LiteralPath $destinationPath -Destination $backupPath -Force
        }
        Move-Item -LiteralPath $item.FullName -Destination $InstallDirectory -Force
    }

    $backupPath
}

function New-IbisToolBackupPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallDirectory
    )

    $backupRoot = Join-Path $InstallDirectory '_ibis-backup'
    $backupPath = Join-Path $backupRoot (Get-Date -Format 'yyyyMMdd-HHmmss')
    $suffix = 0
    while (Test-Path -LiteralPath $backupPath) {
        $suffix++
        $backupPath = Join-Path $backupRoot ('{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), $suffix)
    }

    New-Item -ItemType Directory -Path $backupPath -Force | Out-Null
    $backupPath
}

function Clear-IbisToolPreviousInstall {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    $installDirectory = Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
    if (-not (Test-Path -LiteralPath $installDirectory -PathType Container)) {
        return $null
    }

    $items = @()
    if ((Resolve-IbisComparablePath -Path $installDirectory) -eq (Resolve-IbisComparablePath -Path $ToolsRoot)) {
        foreach ($folderName in @($ToolDefinition.renameExtractedDirectoryTo, $ToolDefinition.renameExtractedDirectoryFrom)) {
            if (-not [string]::IsNullOrWhiteSpace($folderName)) {
                $path = Join-Path $ToolsRoot $folderName
                if (Test-Path -LiteralPath $path) {
                    $items += Get-Item -LiteralPath $path -Force
                }
            }
        }
    }
    elseif ($ToolDefinition.installDirectory -like 'EZTools\net*') {
        $expectedPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
        if (Test-Path -LiteralPath $expectedPath) {
            $items += Get-Item -LiteralPath $expectedPath -Force
        }
    }
    else {
        $items = @(Get-ChildItem -LiteralPath $installDirectory -Force | Where-Object {
            $_.Name -ne '_ibis-backup' -and $_.Name -ne '_s' -and $_.Name -ne '_ibis-staging'
        })
    }

    if ($items.Count -eq 0) {
        return $null
    }

    $backupPath = New-IbisToolBackupPath -InstallDirectory $installDirectory
    foreach ($item in $items) {
        if ($PSCmdlet.ShouldProcess($item.FullName, "Archive previous $($ToolDefinition.name) install")) {
            Move-Item -LiteralPath $item.FullName -Destination $backupPath -Force
        }
    }
    $backupPath
}

function Get-IbisToolFileVersion {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.FileInfo]$File
    )

    $version = $null
    try {
        $versionInfo = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($File.FullName)
        if (-not [string]::IsNullOrWhiteSpace($versionInfo.ProductVersion)) {
            $version = $versionInfo.ProductVersion
        }
        elseif (-not [string]::IsNullOrWhiteSpace($versionInfo.FileVersion)) {
            $version = $versionInfo.FileVersion
        }
    }
    catch {
    }

    [pscustomobject]@{
        Name = $File.Name
        Path = $File.FullName
        Version = $version
        Length = $File.Length
        LastWriteTime = $File.LastWriteTime
    }
}

function Remove-IbisEmptyToolWorkspaceDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallDirectory
    )

    foreach ($workspaceName in @('_s', '_ibis-staging')) {
        $workspacePath = Join-Path $InstallDirectory $workspaceName
        if (-not (Test-Path -LiteralPath $workspacePath -PathType Container)) {
            continue
        }

        $items = @(Get-ChildItem -LiteralPath $workspacePath -Force -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($items.Count -eq 0) {
            Remove-Item -LiteralPath $workspacePath -Force -ErrorAction SilentlyContinue
        }
    }
}

function Get-IbisToolInstallAssessment {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    $expectedPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
    $installDirectory = Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
    $canonicalPresent = Test-Path -LiteralPath $expectedPath -PathType Leaf
    $versionedExecutables = @()
    if ($ToolDefinition.renameExecutablePattern) {
        $versionedExecutables = @(Get-IbisExecutableRenameCandidate -InstallDirectory $installDirectory -Pattern $ToolDefinition.renameExecutablePattern |
            Where-Object { (Resolve-IbisComparablePath -Path $_.FullName) -ne (Resolve-IbisComparablePath -Path $expectedPath) } |
            ForEach-Object { Get-IbisToolFileVersion -File $_ })
    }

    $status = 'Missing'
    $message = 'Expected executable is missing.'
    if ($canonicalPresent) {
        $status = if ($versionedExecutables.Count -gt 0) { 'Present with legacy files' } else { 'Present' }
        $message = if ($versionedExecutables.Count -gt 0) {
            "Expected executable is present; $($versionedExecutables.Count) versioned executable(s) also remain."
        }
        else {
            'Expected executable is present.'
        }
    }
    elseif ($versionedExecutables.Count -eq 1) {
        $status = 'Needs Normalization'
        $message = "Found versioned executable '$($versionedExecutables[0].Name)' but not the configured canonical filename. Download Missing Tools can install the latest release, or use Reinstall Selected to archive it first."
    }
    elseif ($versionedExecutables.Count -gt 1) {
        $status = 'Ambiguous Existing Versions'
        $message = "Found $($versionedExecutables.Count) versioned executables but not the configured canonical filename. Reinstall Selected will archive the active tool folder and install the latest release."
    }
    elseif (Test-Path -LiteralPath $installDirectory -PathType Container) {
        $items = @(Get-ChildItem -LiteralPath $installDirectory -Force | Where-Object {
            $_.Name -ne '_ibis-staging' -and $_.Name -ne '_s' -and $_.Name -ne '_ibis-backup'
        })
        if ((Resolve-IbisComparablePath -Path $installDirectory) -eq (Resolve-IbisComparablePath -Path $ToolsRoot) -and $ToolDefinition.renameExtractedDirectoryTo) {
            $toolFolder = Join-Path $ToolsRoot $ToolDefinition.renameExtractedDirectoryTo
            $items = if (Test-Path -LiteralPath $toolFolder) { @(Get-Item -LiteralPath $toolFolder -Force) } else { @() }
        }
        if ($items.Count -gt 0) {
            $status = 'Partial'
            $message = 'Install directory contains files, but the expected executable is missing.'
        }
    }

    [pscustomobject]@{
        Id = $ToolDefinition.id
        Name = $ToolDefinition.name
        Status = $status
        Present = $canonicalPresent
        ExpectedPath = $expectedPath
        InstallDirectory = $installDirectory
        VersionedExecutables = @($versionedExecutables)
        Message = $message
    }
}

function Test-IbisToolInstallState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition
    )

    Get-IbisToolInstallAssessment -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
}

function Invoke-IbisInstallTool {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition,

        [string]$ProgressPath,

        [int]$ProgressIndex = 0,

        [int]$ProgressTotal = 0,

        [switch]$ForceReinstall
    )

    $installState = Test-IbisToolInstallState -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
    $expectedPath = $installState.ExpectedPath
    if ($installState.Present -and -not $ForceReinstall) {
        Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Present' -Message 'Tool already present.' -Index $ProgressIndex -Total $ProgressTotal -Status 'Skipped'
        return [pscustomobject]@{
            Id = $ToolDefinition.id
            Name = $ToolDefinition.name
            Status = 'Present'
            ExpectedPath = $expectedPath
            Message = 'Tool already present.'
        }
    }

    Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Resolve' -Message 'Resolving download URL.' -Index $ProgressIndex -Total $ProgressTotal
    $downloadUrl = Resolve-IbisToolDownloadUrl -ToolDefinition $ToolDefinition
    $installDirectory = Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
    $backupPath = $null
    $packageType = Resolve-IbisToolPackageType -ToolDefinition $ToolDefinition -DownloadUrl $downloadUrl

    if ($PSCmdlet.ShouldProcess($ToolDefinition.name, "Download and install to $installDirectory")) {
        if (-not (Test-Path -LiteralPath $ToolsRoot)) {
            New-Item -ItemType Directory -Path $ToolsRoot | Out-Null
        }

        Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Workspace' -Message 'Creating install workspace.' -Index $ProgressIndex -Total $ProgressTotal
        $workspace = New-IbisToolInstallWorkspace -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
        try {
            $downloadFileName = $ToolDefinition.downloadFileName
            if ([string]::IsNullOrWhiteSpace($downloadFileName)) {
                $downloadFileName = Split-Path -Path ([uri]$downloadUrl).AbsolutePath -Leaf
            }
            if ([string]::IsNullOrWhiteSpace($downloadFileName)) {
                $downloadFileName = $ToolDefinition.id + '.download'
            }

            $downloadPath = Join-Path $workspace.DownloadDirectory $downloadFileName
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Download' -Message "Downloading $downloadFileName." -Index $ProgressIndex -Total $ProgressTotal
            Invoke-IbisDownloadFile -Uri $downloadUrl -DestinationPath $downloadPath
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Downloaded' -Message "Downloaded $downloadFileName." -Index $ProgressIndex -Total $ProgressTotal

            if (-not [string]::IsNullOrWhiteSpace([string]$ToolDefinition.sha256)) {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Verify' -Message "Checking SHA-256 of $downloadFileName." -Index $ProgressIndex -Total $ProgressTotal
                $hashCheck = Test-IbisFileHash -LiteralPath $downloadPath -ExpectedSha256 ([string]$ToolDefinition.sha256)
                if (-not $hashCheck.Matches) {
                    throw "SHA-256 of $downloadFileName does not match the tool definition. Expected $($hashCheck.Expected), got $($hashCheck.Actual). Nothing was installed. The file at $downloadUrl may have changed upstream; check it before updating the definition."
                }
            }

            if ($packageType -eq 'msi') {
                # The msiexec log goes in the tools root, not the workspace,
                # because the workspace is removed when this step ends and the
                # log is the only useful evidence when unpacking fails.
                $msiLogPath = Join-Path $ToolsRoot ($ToolDefinition.id + '-msiexec.log')
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Extract' -Message 'Unpacking MSI package (administrative install, nothing is registered).' -Index $ProgressIndex -Total $ProgressTotal
                $msiResult = Expand-IbisMsiPackage -LiteralPath $downloadPath -DestinationPath $workspace.ExtractDirectory -LogPath $msiLogPath
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Command' -Message $msiResult.CommandLine -Index $ProgressIndex -Total $ProgressTotal
                Remove-Item -LiteralPath $msiLogPath -Force -ErrorAction SilentlyContinue
            }
            elseif ($packageType -eq 'zip') {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Extract' -Message 'Extracting ZIP archive.' -Index $ProgressIndex -Total $ProgressTotal
                Expand-IbisArchive -LiteralPath $downloadPath -DestinationPath $workspace.ExtractDirectory
            }
            elseif ($packageType -eq 'tar.gz') {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Extract' -Message 'Extracting TAR archive.' -Index $ProgressIndex -Total $ProgressTotal
                Expand-IbisTarArchive -LiteralPath $downloadPath -DestinationPath $workspace.ExtractDirectory
            }
            elseif ($packageType -eq 'file') {
                $targetName = $ToolDefinition.downloadFileName
                if ([string]::IsNullOrWhiteSpace($targetName)) {
                    $targetName = Split-Path -Path $ToolDefinition.executablePath -Leaf
                }
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Copy' -Message "Copying $targetName into staging." -Index $ProgressIndex -Total $ProgressTotal
                Copy-Item -LiteralPath $downloadPath -Destination (Join-Path $workspace.ExtractDirectory $targetName) -Force
            }
            else {
                throw "Unsupported packageType '$packageType' for $($ToolDefinition.name)."
            }

            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Publish' -Message "Publishing files to $installDirectory." -Index $ProgressIndex -Total $ProgressTotal
            $publishSource = Get-IbisToolPublishSource -ExtractDirectory $workspace.ExtractDirectory -ToolDefinition $ToolDefinition
            $publishedExecutableRelativePath = $null
            if ($ToolDefinition.renameExecutablePattern) {
                $stagedCandidates = @(Get-IbisExecutableRenameCandidate -InstallDirectory $publishSource -Pattern $ToolDefinition.renameExecutablePattern)
                if ($ToolDefinition.id -eq 'juntei' -and $stagedCandidates.Count -ne 1) {
                    throw "Expected one Juntei executable in the staged ZIP, found $($stagedCandidates.Count). The existing installation was left in place."
                }
                if ($stagedCandidates.Count -eq 1) {
                    $publishedExecutableRelativePath = $stagedCandidates[0].FullName.Substring($publishSource.Length).TrimStart('\', '/')
                }
            }
            if ($ForceReinstall) {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'ArchivePrevious' -Message 'Archiving previous tool files before reinstall.' -Index $ProgressIndex -Total $ProgressTotal
                $backupPath = Clear-IbisToolPreviousInstall -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
            }
            $publishBackupPath = Publish-IbisStagedToolInstall -StagedSourcePath $publishSource -InstallDirectory $installDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
            if ($publishBackupPath) {
                $backupPath = $publishBackupPath
            }
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'PostInstall' -Message 'Running post-install checks.' -Index $ProgressIndex -Total $ProgressTotal
            Invoke-IbisToolPostInstall -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition -PublishedExecutableRelativePath $publishedExecutableRelativePath
        }
        finally {
            if ($workspace -and (Test-Path -LiteralPath $workspace.Root)) {
                try {
                    Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage 'Cleanup' -Message 'Removing install workspace.' -Index $ProgressIndex -Total $ProgressTotal
                    Remove-Item -LiteralPath $workspace.Root -Recurse -Force
                }
                catch {
                    Write-Warning "Unable to remove Ibis install workspace: $($workspace.Root). $($_.Exception.Message)"
                }
            }
            Remove-IbisEmptyToolWorkspaceDirectory -InstallDirectory $installDirectory
        }
    }

    $present = Test-Path -LiteralPath $expectedPath -PathType Leaf
    $status = 'Installed'
    $message = 'Tool installed.'
    if (-not $present) {
        $status = 'Install Incomplete'
        $message = 'Download completed, but expected executable was not found. Manual review is needed.'
    }

    Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $ToolDefinition.id -ToolName $ToolDefinition.name -Stage $status -Message $message -Index $ProgressIndex -Total $ProgressTotal -Status $(if ($present) { 'Completed' } else { 'Warning' })

    [pscustomobject]@{
        Id = $ToolDefinition.id
        Name = $ToolDefinition.name
        Status = $status
        ExpectedPath = $expectedPath
        DownloadUrl = $downloadUrl
        BackupPath = $backupPath
        Message = $message
    }
}

function Invoke-IbisInstallMissingTools {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [string[]]$ToolIds,

        [string]$ProgressPath,

        [switch]$ForceReinstall
    )

    $statuses = @(Test-IbisToolStatus -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions)
    $missing = @($statuses | Where-Object { -not $_.Present })
    if ($ForceReinstall -and $ToolIds -and $ToolIds.Count -gt 0) {
        $missing = @($statuses | Where-Object { $ToolIds -contains $_.Id })
    }
    elseif ($ToolIds -and $ToolIds.Count -gt 0) {
        $missing = @($missing | Where-Object { $ToolIds -contains $_.Id })
    }

    $total = $missing.Count
    Write-IbisProgressEvent -ProgressPath $ProgressPath -Stage 'Start' -Message "Starting install for $total missing tool(s)." -Index 0 -Total $total
    $index = 0
    foreach ($status in $missing) {
        $index++
        $definition = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id $status.Id
        if ($null -eq $definition) {
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $status.Id -ToolName $status.Name -Stage 'Skipped' -Message 'No matching tool definition was found.' -Index $index -Total $total -Status 'Warning'
            [pscustomobject]@{
                Id = $status.Id
                Name = $status.Name
                Status = 'Skipped'
                ExpectedPath = $status.ExpectedPath
                Message = 'No matching tool definition was found.'
            }
            continue
        }

        try {
            if ($PSCmdlet.ShouldProcess($definition.name, 'Install missing Ibis tool')) {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $definition.id -ToolName $definition.name -Stage 'ToolStart' -Message "Starting $($definition.name)." -Index $index -Total $total
                Invoke-IbisInstallTool -ToolsRoot $ToolsRoot -ToolDefinition $definition -ProgressPath $ProgressPath -ProgressIndex $index -ProgressTotal $total -ForceReinstall:$ForceReinstall
            }
        }
        catch {
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId $definition.id -ToolName $definition.name -Stage 'Failed' -Message $_.Exception.Message -Index $index -Total $total -Status 'Failed'
            [pscustomobject]@{
                Id = $definition.id
                Name = $definition.name
                Status = 'Failed'
                ExpectedPath = (Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $definition)
                Message = $_.Exception.Message
            }
        }
    }

    Write-IbisProgressEvent -ProgressPath $ProgressPath -Stage 'Finished' -Message 'Install run finished.' -Index $total -Total $total -Status 'Completed'
}

function Invoke-IbisToolPostInstall {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [object]$ToolDefinition,

        [string]$PublishedExecutableRelativePath
    )

    if ($ToolDefinition.renameExtractedDirectoryFrom -and $ToolDefinition.renameExtractedDirectoryTo) {
        $fromPath = Join-Path $ToolsRoot $ToolDefinition.renameExtractedDirectoryFrom
        $toPath = Join-Path $ToolsRoot $ToolDefinition.renameExtractedDirectoryTo
        if (Test-Path -LiteralPath $fromPath) {
            if (Test-Path -LiteralPath $toPath) {
                $backupPath = New-IbisToolBackupPath -InstallDirectory $ToolsRoot
                Move-Item -LiteralPath $toPath -Destination $backupPath -Force
            }
            Rename-Item -LiteralPath $fromPath -NewName $ToolDefinition.renameExtractedDirectoryTo
        }
    }

    if ($ToolDefinition.renameExecutablePattern -and $ToolDefinition.renameExecutableTo) {
        $installDirectory = Get-IbisToolInstallDirectory -ToolsRoot $ToolsRoot -ToolDefinition $ToolDefinition
        $target = Join-Path $installDirectory $ToolDefinition.renameExecutableTo
        $publishedCandidate = $null
        if (-not [string]::IsNullOrWhiteSpace($PublishedExecutableRelativePath)) {
            $candidatePath = Join-Path $installDirectory $PublishedExecutableRelativePath
            if (Test-Path -LiteralPath $candidatePath -PathType Leaf) {
                $publishedCandidate = Get-Item -LiteralPath $candidatePath -Force
            }
        }
        if ($publishedCandidate) {
            if ((Resolve-IbisComparablePath -Path $publishedCandidate.FullName) -ne (Resolve-IbisComparablePath -Path $target)) {
                Move-Item -LiteralPath $publishedCandidate.FullName -Destination $target -Force
            }
        }
        else {
            $renameCandidates = @(Get-IbisExecutableRenameCandidate -InstallDirectory $installDirectory -Pattern $ToolDefinition.renameExecutablePattern)
            if ($renameCandidates.Count -eq 1 -and (Resolve-IbisComparablePath -Path $renameCandidates[0].FullName) -ne (Resolve-IbisComparablePath -Path $target)) {
                Move-Item -LiteralPath $renameCandidates[0].FullName -Destination $target -Force
            }
        }
    }
}

function Get-IbisExecutableRenameCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallDirectory,

        [Parameter(Mandatory = $true)]
        [string]$Pattern
    )

    if (-not (Test-Path -LiteralPath $InstallDirectory -PathType Container)) {
        return @()
    }

    Get-ChildItem -LiteralPath $InstallDirectory -Filter $Pattern -File -Recurse -Force -ErrorAction SilentlyContinue |
        Where-Object {
            $relativePath = $_.FullName.Substring($InstallDirectory.Length).TrimStart('\', '/')
            $pathParts = $relativePath -split '[\\/]'
            -not ($pathParts -contains '_ibis-backup') -and -not ($pathParts -contains '_ibis-staging') -and -not ($pathParts -contains '_s')
        } |
        Sort-Object FullName
}

function New-IbisCommandSpec {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolId,

        [Parameter(Mandatory = $true)]
        [string]$FilePath,

        [string[]]$ArgumentList = @(),

        [string]$WorkingDirectory,

        [string]$Description,

        [string]$ExpectedOutputPath
    )

    [pscustomobject]@{
        ToolId = $ToolId
        FilePath = $FilePath
        ArgumentList = @($ArgumentList)
        WorkingDirectory = $WorkingDirectory
        Description = $Description
        ExpectedOutputPath = $ExpectedOutputPath
    }
}

function ConvertTo-IbisCommandLine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$CommandSpec
    )

    $parts = @()
    $parts += ConvertTo-IbisQuotedArgument -Value $CommandSpec.FilePath
    foreach ($argument in $CommandSpec.ArgumentList) {
        $parts += ConvertTo-IbisQuotedArgument -Value $argument
    }

    $parts -join ' '
}

function ConvertTo-IbisQuotedArgument {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Value
    )

    if ($null -eq $Value) {
        return '""'
    }

    $escaped = $Value -replace '"', '\"'
    if ($escaped -match '\s|["]') {
        return '"' + $escaped + '"'
    }

    $escaped
}

function Resolve-IbisComparablePath {
    [CmdletBinding()]
    param(
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $null
    }

    try {
        ([System.IO.Path]::GetFullPath($Path)).TrimEnd('\', '/')
    }
    catch {
        $Path.TrimEnd('\', '/')
    }
}

function Test-IbisPathInsideRoot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [string]$RootPath
    )

    $resolvedPath = Resolve-IbisComparablePath -Path $Path
    $resolvedRoot = Resolve-IbisComparablePath -Path $RootPath
    if ([string]::IsNullOrWhiteSpace($resolvedPath) -or [string]::IsNullOrWhiteSpace($resolvedRoot)) {
        return $false
    }

    if ([string]::Equals($resolvedPath, $resolvedRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $true
    }

    $rootWithSeparator = $resolvedRoot
    if (-not $rootWithSeparator.EndsWith('\') -and -not $rootWithSeparator.EndsWith('/')) {
        $rootWithSeparator += [System.IO.Path]::DirectorySeparatorChar
    }

    $resolvedPath.StartsWith($rootWithSeparator, [System.StringComparison]::OrdinalIgnoreCase)
}

function Test-IbisSourceWriteBoundary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$WritablePaths
    )

    $violations = @()
    foreach ($item in $WritablePaths) {
        if ($null -eq $item) {
            continue
        }

        $name = [string]$item.Name
        $path = [string]$item.Path
        if ([string]::IsNullOrWhiteSpace($name)) {
            $name = 'Writable path'
        }
        if ([string]::IsNullOrWhiteSpace($path)) {
            continue
        }

        $insideSource = Test-IbisPathInsideRoot -Path $path -RootPath $SourceRoot
        if ($insideSource) {
            $violations += [pscustomobject]@{
                Name = $name
                Path = $path
                SourceRoot = $SourceRoot
            }
        }
    }

    [pscustomobject]@{
        SourceRoot = $SourceRoot
        Passed = ($violations.Count -eq 0)
        Violations = $violations
        Message = if ($violations.Count -eq 0) {
            'Writable paths are outside the evidence source root.'
        }
        else {
            'One or more writable paths are inside the evidence source root.'
        }
    }
}

function Test-IbisEvidenceRoot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $checks = @(
        @{ Name = 'Windows registry hives'; RelativePath = 'Windows\System32\config'; Required = $true },
        @{ Name = 'Windows Event Logs'; RelativePath = 'Windows\System32\winevt\Logs'; Required = $false },
        @{ Name = 'Prefetch'; RelativePath = 'Windows\Prefetch'; Required = $false },
        @{ Name = 'Amcache'; RelativePath = 'Windows\appcompat\Programs'; Required = $false },
        @{ Name = 'Users'; RelativePath = 'Users'; Required = $true }
    )

    $results = @()
    foreach ($check in $checks) {
        $path = Join-Path $SourceRoot $check.RelativePath
        $exists = Test-Path -LiteralPath $path
        $results += [pscustomobject]@{
            Name = $check.Name
            RelativePath = $check.RelativePath
            Path = $path
            Required = [bool]$check.Required
            Present = [bool]$exists
        }
    }

    $requiredMissing = @($results | Where-Object { $_.Required -and -not $_.Present })
    [pscustomobject]@{
        SourceRoot = $SourceRoot
        Present = Test-Path -LiteralPath $SourceRoot
        LooksLikeWindowsEvidence = ($requiredMissing.Count -eq 0)
        Checks = $results
    }
}

function Test-IbisSystemRootCandidate {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    # A system root holds a Windows folder with at least one of these, the same
    # test Juntei's auto-parse uses. A triage collection may lack System32.
    $windows = [System.IO.Path]::Combine($Path, 'Windows')
    foreach ($name in 'System32', 'Prefetch', 'appcompat') {
        if (Test-Path -LiteralPath ([System.IO.Path]::Combine($windows, $name)) -PathType Container) { return $true }
    }
    $false
}

function Get-IbisSystemRootScore {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    $score = 0
    foreach ($check in @(
        @{ RelativePath = 'Windows\System32\config'; Weight = 4 },
        @{ RelativePath = 'Users'; Weight = 2 },
        @{ RelativePath = 'Windows\System32\winevt\Logs'; Weight = 1 },
        @{ RelativePath = 'Windows\Prefetch'; Weight = 1 }
    )) {
        if (Test-Path -LiteralPath ([System.IO.Path]::Combine($Path, $check.RelativePath)) -PathType Container) { $score += $check.Weight }
    }
    $score
}

function Resolve-IbisEvidenceRoot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$SourceRoot,

        # Deep enough for KAPE and Velociraptor layouts such as
        # <collection>\uploads\auto\C%3A, with room for one or two wrapper folders.
        [int]$MaxDepth = 6,

        [int]$MaxDirectories = 5000
    )

    $result = [pscustomobject]@{
        SelectedRoot = $SourceRoot
        EvidenceRoot = $SourceRoot
        Status = 'NotFound'
        Candidates = @()
        Message = ''
    }
    if ([string]::IsNullOrWhiteSpace($SourceRoot) -or -not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        $result.Message = "Source folder not found: $SourceRoot"
        return $result
    }
    if (Test-IbisSystemRootCandidate -Path $SourceRoot) {
        $result.Status = 'Direct'
        $result.Message = "The selected source is a Windows system root: $SourceRoot"
        return $result
    }

    # Breadth first, hidden-aware, never through a junction or symbolic link.
    # Do not search inside a root once found, or inside any Windows folder.
    $found = New-Object System.Collections.Generic.List[string]
    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue(@{ Path = $SourceRoot; Depth = 0 })
    $visited = 0
    $truncated = $false
    while ($queue.Count) {
        $item = $queue.Dequeue()
        if ($item.Depth -ge $MaxDepth) { continue }
        foreach ($child in @(Get-ChildItem -LiteralPath $item.Path -Directory -Force -ErrorAction SilentlyContinue)) {
            if ($child.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { continue }
            if (++$visited -gt $MaxDirectories) { $truncated = $true; break }
            if (Test-IbisSystemRootCandidate -Path $child.FullName) {
                $found.Add($child.FullName)
                continue
            }
            if ($child.Name -ieq 'Windows') { continue }
            $queue.Enqueue(@{ Path = $child.FullName; Depth = $item.Depth + 1 })
        }
        if ($truncated) { break }
    }

    $candidates = @(foreach ($path in $found) {
        # Roots inside one Velociraptor uploads folder belong to one collection:
        # uploads\auto\C%3A and uploads\ntfs\%5C%5C.%5CC%3A are the same host.
        $collectionMatch = [regex]::Match($path, '^(?<Collection>.*?\\uploads)\\', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        $collection = if ($collectionMatch.Success) { $collectionMatch.Groups['Collection'].Value } else { $path }
        [pscustomobject]@{
            Path = $path
            Collection = $collection
            Score = Get-IbisSystemRootScore -Path $path
            IsAuto = ($path -match '\\uploads\\auto\\')
        }
    })
    $result.Candidates = @($candidates | Sort-Object @{ Expression = 'Score'; Descending = $true }, @{ Expression = 'IsAuto'; Descending = $true }, @{ Expression = { $_.Path.Length } })
    $limit = if ($truncated) { " The search stopped after $MaxDirectories folders, so it may be incomplete." } else { '' }

    if (-not $candidates.Count) {
        $result.Message = "No Windows system root (a Windows folder with System32, Prefetch or appcompat) was found in $SourceRoot or up to $MaxDepth folders below it.$limit Modules will look in the selected folder only."
        return $result
    }

    $collections = @($candidates | Select-Object -ExpandProperty Collection -Unique)
    if ($collections.Count -gt 1) {
        $result.Status = 'Ambiguous'
        $result.Message = "The selected source holds Windows system roots from $($collections.Count) collections. Select one of these folders: " + (($result.Candidates | ForEach-Object { $_.Path }) -join '; ') + ".$limit"
        return $result
    }

    $result.Status = 'Found'
    $result.EvidenceRoot = $result.Candidates[0].Path
    $result.Message = "Using the Windows system root $($result.EvidenceRoot), found under the selected source $SourceRoot."
    if ($result.Candidates.Count -gt 1) {
        $others = @($result.Candidates | Select-Object -Skip 1 | ForEach-Object { $_.Path })
        $result.Message += " The same collection also has: $($others -join '; '). NTFS metadata is still found from the uploads\ntfs folder."
    }
    $result.Message += $limit
    $result
}

function Find-IbisVelociraptorResultsPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $candidates = @()
    $current = $SourceRoot
    for ($i = 0; $i -lt 5; $i++) {
        if ([string]::IsNullOrWhiteSpace($current)) {
            break
        }

        $candidates += Join-Path $current 'Results'
        $parent = Split-Path -Path $current -Parent
        if ($parent -eq $current) {
            break
        }
        $current = $parent
    }

    foreach ($candidate in $candidates | Select-Object -Unique) {
        if (Test-Path -LiteralPath $candidate -PathType Container) {
            return $candidate
        }
    }

    $null
}

function Invoke-IbisVelociraptorResultsCopy {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $resultsPath = Find-IbisVelociraptorResultsPath -SourceRoot $SourceRoot
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''

    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $destinationRoot = Join-Path $hostOutputRoot 'Velociraptor-Results'
    $destinationPath = $destinationRoot

    if ($null -eq $resultsPath) {
        return [pscustomobject]@{
            ModuleId = 'velociraptor-results'
            Status = 'Skipped'
            SourcePath = $null
            OutputPath = $destinationPath
            SourceItemCount = 0
            CopiedItemCount = 0
            Message = 'No Velociraptor Results folder was found near the source root.'
        }
    }

    $sourceItems = @(Get-ChildItem -LiteralPath $resultsPath -Recurse -Force -ErrorAction SilentlyContinue)
    $sourceFiles = @($sourceItems | Where-Object { -not $_.PSIsContainer })
    if ($sourceFiles.Count -eq 0) {
        return [pscustomobject]@{
            ModuleId = 'velociraptor-results'
            Status = 'Skipped'
            SourcePath = $resultsPath
            OutputPath = $destinationPath
            SourceItemCount = $sourceItems.Count
            CopiedItemCount = 0
            Message = 'Velociraptor Results folder was found, but it did not contain any files.'
        }
    }

    if ($PSCmdlet.ShouldProcess($resultsPath, "Copy Velociraptor Results to $destinationPath")) {
        if (-not (Test-Path -LiteralPath $destinationRoot)) {
            New-Item -ItemType Directory -Path $destinationRoot -Force | Out-Null
        }

        $items = Get-ChildItem -LiteralPath $resultsPath -Force
        foreach ($item in $items) {
            Copy-Item -LiteralPath $item.FullName -Destination $destinationPath -Recurse -Force
        }
    }

    $copiedItems = @()
    if (Test-Path -LiteralPath $destinationPath -PathType Container) {
        $copiedItems = @(Get-ChildItem -LiteralPath $destinationPath -Recurse -Force -ErrorAction SilentlyContinue)
    }

    $status = 'Completed'
    $message = "Velociraptor Results copied. $($sourceItems.Count) source item(s), $($copiedItems.Count) copied item(s)."
    if ($copiedItems.Count -lt $sourceItems.Count) {
        $status = 'Completed With Warnings'
        $message = "Velociraptor Results copied, but destination item count is lower than the source count. Source: $($sourceItems.Count), destination: $($copiedItems.Count)."
    }

    [pscustomobject]@{
        ModuleId = 'velociraptor-results'
        Status = $status
        SourcePath = $resultsPath
        OutputPath = $destinationPath
        SourceItemCount = $sourceItems.Count
        CopiedItemCount = $copiedItems.Count
        Message = $message
    }
}

function ConvertTo-IbisSafeFileName {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Value,

        [string]$DefaultValue = 'HOST'
    )

    if ([string]::IsNullOrWhiteSpace($Value)) {
        $Value = $DefaultValue
    }

    $invalidPattern = '[{0}]' -f ([regex]::Escape((-join [System.IO.Path]::GetInvalidFileNameChars())))
    $safe = $Value -replace $invalidPattern, '_'
    if ([string]::IsNullOrWhiteSpace($safe)) {
        return $DefaultValue
    }

    $safe
}

function Get-IbisHostFilePrefix {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Hostname
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    if ([string]::IsNullOrWhiteSpace($safeHost)) {
        return ''
    }

    '{0}-' -f $safeHost
}

function New-IbisHostPrefixedFileName {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$Suffix
    )

    (Get-IbisHostFilePrefix -Hostname $Hostname) + $Suffix
}

function Format-IbisHostPrefixedValue {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$Format,

        [object[]]$ArgumentList = @()
    )

    (Get-IbisHostFilePrefix -Hostname $Hostname) + ($Format -f $ArgumentList)
}

function Get-IbisHostOutputRoot {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $trimmedOutputRoot = $OutputRoot.TrimEnd([char[]]@('\', '/'))
    if ([string]::IsNullOrWhiteSpace($safeHost)) {
        return $trimmedOutputRoot
    }

    $leaf = [System.IO.Path]::GetFileName($trimmedOutputRoot)
    if ($leaf -and $leaf.Equals($safeHost, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $trimmedOutputRoot
    }

    Join-Path $trimmedOutputRoot $safeHost
}

function Get-IbisSystemHivePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [ValidateSet('SAM', 'SECURITY', 'SOFTWARE', 'SYSTEM')]
        [string]$HiveName
    )

    [System.IO.Path]::Combine($SourceRoot, ('Windows\System32\config\{0}' -f $HiveName))
}

function Get-IbisWindowsRegistryHiveName {
    [CmdletBinding()]
    param()

    @('SAM', 'SECURITY', 'SOFTWARE', 'SYSTEM')
}

function Test-IbisRegistryHiveTransactionState {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath
    )

    if (-not (Test-Path -LiteralPath $HivePath -PathType Leaf)) {
        return [pscustomobject]@{
            HivePath = $HivePath
            Status = 'Missing'
            IsDirty = $null
            ExitCode = $null
            Message = 'Hive was not found.'
            StandardOutput = ''
            StandardError = ''
        }
    }

    $regRipper = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'regripper'
    if ($null -eq $regRipper) {
        return [pscustomobject]@{
            HivePath = $HivePath
            Status = 'Unknown'
            IsDirty = $null
            ExitCode = $null
            Message = 'RegRipper is not configured, so hive transaction state could not be checked.'
            StandardOutput = ''
            StandardError = ''
        }
    }

    $ripPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $regRipper
    if (-not (Test-Path -LiteralPath $ripPath -PathType Leaf)) {
        return [pscustomobject]@{
            HivePath = $HivePath
            Status = 'Unknown'
            IsDirty = $null
            ExitCode = $null
            Message = "RegRipper is missing at: $ripPath"
            StandardOutput = ''
            StandardError = ''
        }
    }

    try {
        $result = Invoke-IbisProcessCapture `
            -FilePath $ripPath `
            -ArgumentList @('-r', $HivePath, '-d') `
            -WorkingDirectory (Split-Path -Path $ripPath -Parent)
        $combinedOutput = @($result.StandardOutput, $result.StandardError) -join [Environment]::NewLine

        if ($combinedOutput -match 'The hive \(.+\) is dirty\.|Hive is dirty|is dirty') {
            $status = 'Dirty'
            $isDirty = $true
            $message = 'Hive appears dirty; transaction logs may need to be replayed.'
        }
        elseif ($combinedOutput -match 'Hive is not dirty|is not dirty|not dirty') {
            $status = 'Clean'
            $isDirty = $false
            $message = 'Hive is not dirty.'
        }
        else {
            $status = 'Unknown'
            $isDirty = $null
            $message = 'RegRipper completed, but Ibis could not determine whether the hive is dirty.'
        }

        [pscustomobject]@{
            HivePath = $HivePath
            Status = $status
            IsDirty = $isDirty
            ExitCode = $result.ExitCode
            CommandLine = $result.CommandLine
            Message = $message
            StandardOutput = $result.StandardOutput
            StandardError = $result.StandardError
        }
    }
    catch {
        [pscustomobject]@{
            HivePath = $HivePath
            Status = 'Unknown'
            IsDirty = $null
            ExitCode = $null
            Message = "Hive transaction state check failed: $($_.Exception.Message)"
            StandardOutput = ''
            StandardError = ''
        }
    }
}

function Copy-IbisEvidenceFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath
    )

    Copy-Item -LiteralPath $SourcePath -Destination $DestinationPath -Force -ErrorAction Stop

    # Evidence is normally mounted or held read-only.  Copy-Item carries the
    # read-only attribute onto the working copy, which would stop tools such as
    # rla and ParseUSBs from writing a replayed hive into our own cache. Clearing
    # it on the copy keeps the source untouched and the working copy usable.
    $copiedFile = Get-Item -LiteralPath $DestinationPath -Force
    if ($copiedFile.IsReadOnly) {
        $copiedFile.IsReadOnly = $false
    }

    $copiedFile
}

function Copy-IbisRegistryHiveToCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceHivePath,

        [Parameter(Mandatory = $true)]
        [string]$CacheDirectory
    )

    if (-not (Test-Path -LiteralPath $CacheDirectory)) {
        New-Item -ItemType Directory -Path $CacheDirectory -Force | Out-Null
    }

    $hiveName = Split-Path -Path $SourceHivePath -Leaf
    $destinationHivePath = Join-Path $CacheDirectory $hiveName
    Copy-IbisEvidenceFile -SourcePath $SourceHivePath -DestinationPath $destinationHivePath | Out-Null

    $sourceDirectory = Split-Path -Path $SourceHivePath -Parent
    $transactionLogs = @(Get-ChildItem -LiteralPath $sourceDirectory -Filter "$hiveName.LOG*" -File -Force -ErrorAction SilentlyContinue)
    foreach ($log in $transactionLogs) {
        Copy-IbisEvidenceFile -SourcePath $log.FullName -DestinationPath (Join-Path $CacheDirectory $log.Name) | Out-Null
    }

    [pscustomobject]@{
        HivePath = $destinationHivePath
        TransactionLogCount = $transactionLogs.Count
        TransactionLogs = @($transactionLogs | ForEach-Object { $_.Name })
    }
}

function Find-IbisUsbEventLogCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$EventLogDirectory,

        [Parameter(Mandatory = $true)]
        [string]$CanonicalName
    )

    # Velociraptor percent-encodes the '%' in a channel name, so the on-disk name
    # for Microsoft-Windows-Partition%4Diagnostic.evtx becomes ...Partition%254Diagnostic.evtx.
    # Prefer the canonical name, then the encoded collection form.
    $candidates = @(
        [pscustomobject]@{ Name = $CanonicalName; DiscoveryMethod = 'Canonical name' },
        [pscustomobject]@{ Name = $CanonicalName.Replace('%', '%25'); DiscoveryMethod = 'Velociraptor encoded name' }
    )

    foreach ($candidate in $candidates) {
        $candidatePath = Join-Path $EventLogDirectory $candidate.Name
        if (Test-Path -LiteralPath $candidatePath -PathType Leaf) {
            return [pscustomobject]@{
                CanonicalName = $CanonicalName
                SourceName = $candidate.Name
                SourcePath = $candidatePath
                DiscoveryMethod = $candidate.DiscoveryMethod
            }
        }
    }

    $null
}

function Copy-IbisParseUsbEvidenceToStaging {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$StagingDirectory
    )

    $sourceConfigDirectory = Join-Path $SourceRoot 'Windows\System32\config'
    $stagingConfigDirectory = Join-Path $StagingDirectory 'Windows\System32\config'
    if (-not (Test-Path -LiteralPath $sourceConfigDirectory -PathType Container)) {
        return [pscustomobject]@{
            Status = 'Skipped'
            SourceConfigDirectory = $sourceConfigDirectory
            StagingDirectory = $StagingDirectory
            StagingConfigDirectory = $stagingConfigDirectory
            FileCount = 0
            Files = @()
            Message = 'Windows registry configuration directory was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $stagingConfigDirectory)) {
        New-Item -ItemType Directory -Path $stagingConfigDirectory -Force | Out-Null
    }

    # Copy all top-level configuration files so each hive retains its transaction logs
    # and any auxiliary registry files ParseUSBs may need, while never exposing source
    # evidence to a tool that can replay transactions in place.
    $sourceFiles = @(Get-ChildItem -LiteralPath $sourceConfigDirectory -File -Force -ErrorAction Stop)
    foreach ($sourceFile in $sourceFiles) {
        Copy-IbisEvidenceFile -SourcePath $sourceFile.FullName -DestinationPath (Join-Path $stagingConfigDirectory $sourceFile.Name) | Out-Null
    }

    # ParseUSBs volume mode expects a Windows-volume layout.  Preserve only the
    # artefacts it uses for additional USB context rather than copying whole profiles.
    $stagedUserHives = @()
    $stagedLnkFiles = @()
    $profiles = @(Get-IbisUserProfile -SourceRoot $SourceRoot)
    foreach ($profile in $profiles) {
        $stagedProfileDirectory = Join-Path (Join-Path $StagingDirectory 'Users') $profile.UserName
        if (Test-Path -LiteralPath $profile.NtUserPath -PathType Leaf) {
            $cachedHive = Copy-IbisRegistryHiveToCache -SourceHivePath $profile.NtUserPath -CacheDirectory $stagedProfileDirectory
            $stagedUserHives += [pscustomobject]@{
                UserName = $profile.UserName
                SourceHivePath = $profile.NtUserPath
                HivePath = $cachedHive.HivePath
                TransactionLogCount = $cachedHive.TransactionLogCount
                TransactionLogs = $cachedHive.TransactionLogs
                IsDefaultProfile = ($profile.UserName -like 'Default*')
            }
        }

        # LNK files can exist outside Recent.  Copy the LNK files only, retaining
        # their relative locations so ParseUSBs can report the original profile path.
        $sourceLnkFiles = @(Get-ChildItem -LiteralPath $profile.ProfilePath -Filter '*.lnk' -File -Recurse -Force -ErrorAction SilentlyContinue)
        foreach ($sourceLnkFile in $sourceLnkFiles) {
            $relativePath = $sourceLnkFile.FullName.Substring($profile.ProfilePath.Length).TrimStart('\', '/')
            $destinationLnkPath = Join-Path $stagedProfileDirectory $relativePath
            $destinationLnkDirectory = Split-Path -Path $destinationLnkPath -Parent
            if (-not (Test-Path -LiteralPath $destinationLnkDirectory)) {
                New-Item -ItemType Directory -Path $destinationLnkDirectory -Force | Out-Null
            }
            Copy-IbisEvidenceFile -SourcePath $sourceLnkFile.FullName -DestinationPath $destinationLnkPath | Out-Null
            $stagedLnkFiles += [pscustomobject]@{ UserName = $profile.UserName; SourcePath = $sourceLnkFile.FullName; StagingPath = $destinationLnkPath }
        }
    }

    $stagedEventLogs = @()
    $skippedEventLogs = @()
    $eventLogDirectory = Join-Path $SourceRoot 'Windows\System32\winevt\Logs'
    $stagingEventLogDirectory = Join-Path $StagingDirectory 'Windows\System32\winevt\Logs'
    $usbEventLogNames = @('Microsoft-Windows-Partition%4Diagnostic.evtx', 'Microsoft-Windows-Storsvc%4Diagnostic.evtx')
    foreach ($eventLogName in $usbEventLogNames) {
        $candidate = Find-IbisUsbEventLogCandidate -EventLogDirectory $eventLogDirectory -CanonicalName $eventLogName
        if ($null -ne $candidate) {
            # A zero-byte event log is normal in a triage collection: the channel
            # exists but nothing was captured. ParseUSBs memory-maps every log it
            # finds and dies on an empty one with 'cannot mmap an empty file',
            # which loses the registry and LNK results as well. Leave it out.
            $candidateLength = 0
            try {
                $candidateLength = (Get-Item -LiteralPath $candidate.SourcePath -Force).Length
            }
            catch {
                $candidateLength = 0
            }

            if ($candidateLength -le 0) {
                $skippedEventLogs += [pscustomobject]@{
                    Name = $eventLogName
                    SourceName = $candidate.SourceName
                    DiscoveryMethod = $candidate.DiscoveryMethod
                    SourcePath = $candidate.SourcePath
                    SourceLength = $candidateLength
                    Reason = 'The event log is empty, and ParseUSBs cannot memory-map an empty file.'
                }
                continue
            }

            if (-not (Test-Path -LiteralPath $stagingEventLogDirectory)) {
                New-Item -ItemType Directory -Path $stagingEventLogDirectory -Force | Out-Null
            }

            # Stage under the canonical Windows name whatever the collection called it,
            # because ParseUSBs looks for that exact name during volume processing.
            $stagingEventLogPath = Join-Path $stagingEventLogDirectory $eventLogName
            Copy-IbisEvidenceFile -SourcePath $candidate.SourcePath -DestinationPath $stagingEventLogPath | Out-Null
            $stagedEventLogs += [pscustomobject]@{
                Name = $eventLogName
                SourceName = $candidate.SourceName
                DiscoveryMethod = $candidate.DiscoveryMethod
                SourcePath = $candidate.SourcePath
                StagingPath = $stagingEventLogPath
            }
        }
    }

    [pscustomobject]@{
        Status = 'Staged'
        SourceConfigDirectory = $sourceConfigDirectory
        StagingDirectory = $StagingDirectory
        StagingConfigDirectory = $stagingConfigDirectory
        FileCount = $sourceFiles.Count
        Files = @($sourceFiles | ForEach-Object { $_.Name })
        SystemHivePath = Join-Path $stagingConfigDirectory 'SYSTEM'
        SoftwareHivePath = Join-Path $stagingConfigDirectory 'SOFTWARE'
        UserHives = $stagedUserHives
        UserHiveCount = $stagedUserHives.Count
        LnkFiles = $stagedLnkFiles
        LnkFileCount = $stagedLnkFiles.Count
        EventLogs = $stagedEventLogs
        EventLogCount = $stagedEventLogs.Count
        SkippedEventLogs = $skippedEventLogs
        SkippedEventLogCount = $skippedEventLogs.Count
        Message = if ($skippedEventLogs.Count -gt 0) {
            'Copied ParseUSBs registry, user-hive, LNK, and supported event-log evidence to the staging area. {0} empty event log(s) were left out: {1}.' -f $skippedEventLogs.Count, ((@($skippedEventLogs | ForEach-Object { $_.SourceName })) -join ', ')
        }
        else {
            'Copied ParseUSBs registry, user-hive, LNK, and supported event-log evidence to the staging area.'
        }
    }
}

function Select-IbisReplayedHiveFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingDirectory,

        [Parameter(Mandatory = $true)]
        [string]$HiveFileName
    )

    if (-not (Test-Path -LiteralPath $StagingDirectory -PathType Container)) {
        return $null
    }

    # rla decides the output file name itself. With --nop and no --cn, rla 2026.03
    # and earlier wrote the hive under its own name; rla 2026.10 writes the
    # collision-proof drive_profile_name form instead, for example
    # C__Working_NTUSER.dat. Rather than predict the name, take whatever hive rla
    # left behind. -Recurse covers the --nop-is-ignored case, where rla rebuilds
    # the original path under the output directory.
    $candidates = @(Get-ChildItem -LiteralPath $StagingDirectory -File -Recurse -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notmatch '\.LOG\d*(\.idx)?$' })

    if ($candidates.Count -eq 0) {
        return $null
    }

    $exactMatch = @($candidates | Where-Object { $_.Name -eq $HiveFileName })
    if ($exactMatch.Count -ge 1) {
        return $exactMatch[0]
    }

    if ($candidates.Count -eq 1) {
        return $candidates[0]
    }

    @($candidates | Sort-Object -Property LastWriteTimeUtc -Descending)[0]
}

function Update-IbisPreparedHiveFromReplay {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingDirectory,

        [Parameter(Mandatory = $true)]
        [string]$HivePath
    )

    # Without this step the replayed hive sits unused beside the cached copy and
    # every later tool reads the dirty original, which is the quiet kind of wrong.
    $hiveFileName = Split-Path -Path $HivePath -Leaf
    $replayed = Select-IbisReplayedHiveFile -StagingDirectory $StagingDirectory -HiveFileName $hiveFileName

    if ($null -eq $replayed) {
        return [pscustomobject]@{
            Promoted = $false
            ReplayedHiveName = $null
            ReplayedHivePath = $null
            Message = 'rla did not write a replayed hive, so the cached copy was left as it was.'
        }
    }

    try {
        Copy-Item -LiteralPath $replayed.FullName -Destination $HivePath -Force -ErrorAction Stop
        $promotedFile = Get-Item -LiteralPath $HivePath -Force
        if ($promotedFile.IsReadOnly) {
            $promotedFile.IsReadOnly = $false
        }

        [pscustomobject]@{
            Promoted = $true
            ReplayedHiveName = $replayed.Name
            ReplayedHivePath = $replayed.FullName
            Message = "Replayed hive '$($replayed.Name)' replaced the cached copy."
        }
    }
    catch {
        [pscustomobject]@{
            Promoted = $false
            ReplayedHiveName = $replayed.Name
            ReplayedHivePath = $replayed.FullName
            Message = "Replayed hive '$($replayed.Name)' could not replace the cached copy: $($_.Exception.Message)"
        }
    }
}

function Invoke-IbisRegistryHiveTransactionReplay {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    $rla = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-rla'
    if ($null -eq $rla) {
        return [pscustomobject]@{
            Status = 'Skipped'
            ExitCode = $null
            Message = 'rla is not configured, so registry transaction logs could not be replayed.'
            StandardOutput = ''
            StandardError = ''
        }
    }

    $rlaPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $rla
    if (-not (Test-Path -LiteralPath $rlaPath -PathType Leaf)) {
        return [pscustomobject]@{
            Status = 'Skipped'
            ExitCode = $null
            Message = "rla is missing at: $rlaPath"
            StandardOutput = ''
            StandardError = ''
        }
    }

    # rla writes into an empty staging folder of its own rather than straight into
    # the hive cache. The cache already holds the hive and its transaction logs,
    # and rla names its output file itself, so a shared folder gives no reliable
    # way to tell the replayed hive from everything else sitting there.
    $replayStagingDirectory = Join-Path $OutputDirectory '_rla'
    try {
        if (Test-Path -LiteralPath $replayStagingDirectory) {
            Remove-Item -LiteralPath $replayStagingDirectory -Recurse -Force -ErrorAction SilentlyContinue
        }
        New-Item -ItemType Directory -Path $replayStagingDirectory -Force | Out-Null
    }
    catch {
        return [pscustomobject]@{
            Status = 'Failed'
            ExitCode = $null
            Message = "Could not create the rla staging folder: $($_.Exception.Message)"
            StandardOutput = ''
            StandardError = ''
        }
    }

    try {
        $result = Invoke-IbisProcessCapture `
            -FilePath $rlaPath `
            -ArgumentList @('-f', $HivePath, '--out', $replayStagingDirectory, '--nop') `
            -WorkingDirectory (Split-Path -Path $rlaPath -Parent)
        $combinedOutput = @($result.StandardOutput, $result.StandardError) -join [Environment]::NewLine

        $status = 'Completed'
        $message = 'rla completed.'
        if ($combinedOutput -match 'There was an error|error occurred|exception') {
            $status = 'Failed'
            $message = 'rla reported an error while replaying transaction logs.'
        }
        elseif ($combinedOutput -match 'At least one transaction log was applied') {
            $message = 'rla applied at least one transaction log.'
        }
        elseif ($combinedOutput -match 'is not dirty') {
            $message = 'rla reported that the hive was not dirty.'
        }
        elseif ($combinedOutput -match 'is dirty, but no logs were found|no logs were found') {
            $status = 'Completed With Warnings'
            $message = 'rla reported that the hive is dirty, but no transaction logs were found.'
        }
        elseif ($result.ExitCode -ne 0) {
            $status = 'Failed'
            $message = "rla exited with code $($result.ExitCode)."
        }

        $promotion = [pscustomobject]@{
            Promoted = $false
            ReplayedHiveName = $null
            ReplayedHivePath = $null
            Message = 'rla did not complete, so the cached copy was left as it was.'
        }
        if ($status -ne 'Failed') {
            $promotion = Update-IbisPreparedHiveFromReplay -StagingDirectory $replayStagingDirectory -HivePath $HivePath
            if ($promotion.Promoted) {
                $message = '{0} {1}' -f $message, $promotion.Message
            }
            elseif ($promotion.ReplayedHivePath) {
                $status = 'Completed With Warnings'
                $message = $promotion.Message
            }
        }

        [pscustomobject]@{
            Status = $status
            ExitCode = $result.ExitCode
            CommandLine = $result.CommandLine
            Message = $message
            ReplayedHivePromoted = $promotion.Promoted
            ReplayedHiveName = $promotion.ReplayedHiveName
            StandardOutput = $result.StandardOutput
            StandardError = $result.StandardError
        }
    }
    catch {
        [pscustomobject]@{
            Status = 'Failed'
            ExitCode = $null
            Message = "rla failed: $($_.Exception.Message)"
            ReplayedHivePromoted = $false
            ReplayedHiveName = $null
            StandardOutput = ''
            StandardError = ''
        }
    }
    finally {
        if (Test-Path -LiteralPath $replayStagingDirectory) {
            Remove-Item -LiteralPath $replayStagingDirectory -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Get-IbisCachedRegistryHivePreparation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$MetadataPath,

        [Parameter(Mandatory = $true)]
        [string]$SourceHivePath
    )

    if (-not (Test-Path -LiteralPath $MetadataPath -PathType Leaf)) {
        return $null
    }

    try {
        $cached = Get-Content -LiteralPath $MetadataPath -Raw | ConvertFrom-Json
        if (-not (Test-Path -LiteralPath $cached.PreparedHivePath -PathType Leaf)) {
            return $null
        }

        $sourceItem = Get-Item -LiteralPath $SourceHivePath -Force -ErrorAction Stop
        if ($cached.SourceLength -ne $sourceItem.Length) {
            return $null
        }
        if ($null -ne $cached.SourceLastWriteTimeUtcTicks) {
            $sourceDeltaTicks = [math]::Abs(([int64]$cached.SourceLastWriteTimeUtcTicks) - $sourceItem.LastWriteTimeUtc.Ticks)
            if ($sourceDeltaTicks -gt [TimeSpan]::TicksPerSecond) {
                return $null
            }
        }
        else {
            try {
                $cachedLastWrite = [datetime]::Parse(
                    [string]$cached.SourceLastWriteTimeUtc,
                    [Globalization.CultureInfo]::InvariantCulture,
                    [Globalization.DateTimeStyles]::RoundtripKind
                )
            }
            catch {
                return $null
            }
            $lastWriteDelta = [math]::Abs(($cachedLastWrite.ToUniversalTime() - $sourceItem.LastWriteTimeUtc.ToUniversalTime()).TotalSeconds)
            if ($lastWriteDelta -gt 1) {
                return $null
            }
        }

        $cached | Add-Member -NotePropertyName CacheHit -NotePropertyValue $true -Force
        $cached
    }
    catch {
        $null
    }
}

function Invoke-IbisPrepareRegistryHive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [ValidateSet('SAM', 'SECURITY', 'SOFTWARE', 'SYSTEM')]
        [string]$HiveName
    )

    $sourceHivePath = Get-IbisSystemHivePath -SourceRoot $SourceRoot -HiveName $HiveName
    Invoke-IbisPrepareRegistryHiveFile `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -SourceHivePath $sourceHivePath `
        -OutputRoot $OutputRoot `
        -Hostname $Hostname `
        -HiveName $HiveName `
        -CacheGroup 'Registry-Hives'
}

function Invoke-IbisPrepareRegistryHiveFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceHivePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$HiveName,

        [string]$CacheGroup = 'Registry-Hives',

        [string]$CacheKey
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    if ([string]::IsNullOrWhiteSpace($CacheKey)) {
        $CacheKey = $HiveName
    }
    $safeCacheGroup = ConvertTo-IbisSafeFileName -Value $CacheGroup -DefaultValue 'Registry-Hives'
    $safeHiveName = ConvertTo-IbisSafeFileName -Value $HiveName -DefaultValue 'Hive'
    $safeCacheKey = ConvertTo-IbisSafeFileName -Value $CacheKey -DefaultValue $safeHiveName
    $cacheRoot = Join-Path $hostOutputRoot (Join-Path $safeCacheGroup '_Working\Prepared-Hives')
    $hiveCacheDirectory = Join-Path $cacheRoot $safeCacheKey
    $metadataPath = Join-Path $hiveCacheDirectory ('{0}-Ibis-Hive-Preparation.json' -f $safeCacheKey)

    if (-not (Test-Path -LiteralPath $SourceHivePath -PathType Leaf)) {
        return [pscustomobject]@{
            HiveName = $HiveName
            Status = 'Skipped'
            SourceHivePath = $SourceHivePath
            PreparedHivePath = $null
            CacheDirectory = $hiveCacheDirectory
            CacheHit = $false
            IsDirtyBefore = $null
            IsDirtyAfter = $null
            TransactionLogCount = 0
            CheckBefore = $null
            Replay = $null
            CheckAfter = $null
            Message = 'Source hive was not found.'
        }
    }

    $cached = Get-IbisCachedRegistryHivePreparation -MetadataPath $metadataPath -SourceHivePath $SourceHivePath
    if ($null -ne $cached) {
        return $cached
    }

    $sourceItem = Get-Item -LiteralPath $SourceHivePath -Force
    $copyResult = Copy-IbisRegistryHiveToCache -SourceHivePath $SourceHivePath -CacheDirectory $hiveCacheDirectory
    $checkBefore = Test-IbisRegistryHiveTransactionState -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $copyResult.HivePath

    $replay = $null
    $checkAfter = $null
    $status = 'Prepared'
    $message = 'Hive was copied to the prepared hive cache.'

    if ($checkBefore.IsDirty -eq $true) {
        $replay = Invoke-IbisRegistryHiveTransactionReplay `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -HivePath $copyResult.HivePath `
            -OutputDirectory $hiveCacheDirectory
        $checkAfter = Test-IbisRegistryHiveTransactionState -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $copyResult.HivePath

        if ($checkAfter.IsDirty -eq $false) {
            $status = 'Cleaned'
            $message = 'Hive was dirty and transaction replay appears to have cleaned it.'
        }
        elseif ($checkAfter.IsDirty -eq $true) {
            $status = 'Prepared With Warnings'
            $message = 'Hive still appears dirty after transaction replay. Processing will continue using the cached copy.'
        }
        else {
            $status = 'Prepared With Warnings'
            $message = 'Hive transaction replay was attempted, but the final dirty state could not be confirmed.'
        }
    }
    elseif ($checkBefore.IsDirty -eq $false) {
        $status = 'Prepared'
        $message = 'Hive was not dirty and was cached for processing.'
    }
    else {
        $status = 'Prepared With Warnings'
        $message = 'Hive was cached, but its dirty state could not be determined.'
    }

    $prepared = [pscustomobject]@{
        HiveName = $HiveName
        CacheGroup = $safeCacheGroup
        CacheKey = $safeCacheKey
        Status = $status
        SourceHivePath = $SourceHivePath
        SourceLength = $sourceItem.Length
        SourceLastWriteTimeUtc = $sourceItem.LastWriteTimeUtc.ToString('o')
        SourceLastWriteTimeUtcTicks = $sourceItem.LastWriteTimeUtc.Ticks
        PreparedHivePath = $copyResult.HivePath
        CacheDirectory = $hiveCacheDirectory
        CacheHit = $false
        IsDirtyBefore = $checkBefore.IsDirty
        IsDirtyAfter = $(if ($null -ne $checkAfter) { $checkAfter.IsDirty } else { $checkBefore.IsDirty })
        TransactionLogCount = $copyResult.TransactionLogCount
        TransactionLogs = @($copyResult.TransactionLogs)
        CheckBefore = $checkBefore
        Replay = $replay
        CheckAfter = $checkAfter
        Message = $message
    }

    $prepared | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $metadataPath -Encoding UTF8
    $prepared
}

function Invoke-IbisPrepareRegistryHives {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST',

        [string[]]$HiveNames = @()
    )

    if ($HiveNames.Count -eq 0) {
        $HiveNames = @(Get-IbisWindowsRegistryHiveName)
    }

    foreach ($hiveName in $HiveNames) {
        Invoke-IbisPrepareRegistryHive `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -SourceRoot $SourceRoot `
            -OutputRoot $OutputRoot `
            -Hostname $Hostname `
            -HiveName $hiveName
    }
}

function Set-IbisProcessCancellationCheck {
    [CmdletBinding()]
    param(
        [scriptblock]$ScriptBlock
    )

    # Lets a caller (normally the processing runspace) tell Ibis how to ask
    # whether the analyst has requested cancellation, without threading a
    # parameter through every processing module signature.
    $script:IbisProcessCancellationCheck = $ScriptBlock
}

function Clear-IbisProcessCancellationCheck {
    [CmdletBinding()]
    param()

    $script:IbisProcessCancellationCheck = $null
}

function Test-IbisProcessCancellationRequested {
    [CmdletBinding()]
    param()

    if ($null -eq $script:IbisProcessCancellationCheck) {
        return $false
    }

    try {
        [bool](& $script:IbisProcessCancellationCheck)
    }
    catch {
        # A broken cancellation check must never stop processing.
        $false
    }
}

function Stop-IbisProcessTree {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [int]$ProcessId
    )

    # taskkill /T also stops child processes, which matters because several
    # DFIR tools launch helpers of their own.
    try {
        $arguments = @('/PID', $ProcessId.ToString(), '/T', '/F')
        $killer = [System.Diagnostics.Process]::Start((New-Object System.Diagnostics.ProcessStartInfo -Property @{
            FileName = 'taskkill.exe'
            Arguments = ($arguments -join ' ')
            UseShellExecute = $false
            CreateNoWindow = $true
            RedirectStandardOutput = $true
            RedirectStandardError = $true
        }))
        if ($null -ne $killer) {
            [void]$killer.WaitForExit(10000)
            $killer.Dispose()
            return $true
        }
    }
    catch {
    }

    try {
        $process = Get-Process -Id $ProcessId -ErrorAction Stop
        $process.Kill()
        return $true
    }
    catch {
        return $false
    }
}

function Invoke-IbisProcessCapture {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FilePath,

        [string[]]$ArgumentList = @(),

        # A command line passed to the process exactly as given. Use it only for
        # a tool whose parser does not follow the usual Windows quoting rules:
        # msiexec rejects "PROPERTY=value with spaces" and needs
        # PROPERTY="value with spaces". When set, ArgumentList is ignored.
        [string]$ArgumentString,

        [string]$WorkingDirectory,

        # 0 means wait indefinitely.  Forensic parsers can legitimately run for
        # hours, so Ibis does not impose a default deadline on evidence work.
        [int]$TimeoutSeconds = 0,

        # Called with the elapsed seconds every HeartbeatSeconds while the tool
        # runs. Some tools print nothing until they end, so this lets a module
        # say the tool is still working. A failing heartbeat is ignored.
        [scriptblock]$Heartbeat,

        [int]$HeartbeatSeconds = 30
    )

    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $FilePath
    $startInfo.UseShellExecute = $false
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $startInfo.CreateNoWindow = $true
    try {
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        $startInfo.StandardOutputEncoding = $utf8NoBom
        $startInfo.StandardErrorEncoding = $utf8NoBom
    }
    catch {
    }
    if (-not [string]::IsNullOrWhiteSpace($WorkingDirectory)) {
        $startInfo.WorkingDirectory = $WorkingDirectory
    }

    if ($PSBoundParameters.ContainsKey('ArgumentString')) {
        $startInfo.Arguments = $ArgumentString
        $commandLine = ((ConvertTo-IbisQuotedArgument -Value $FilePath), $ArgumentString) -join ' '
        $ArgumentList = @($ArgumentString)
    }
    else {
        $quotedArguments = @()
        foreach ($argument in $ArgumentList) {
            $quotedArguments += ConvertTo-IbisQuotedArgument -Value $argument
        }
        $startInfo.Arguments = $quotedArguments -join ' '
        $commandLine = ConvertTo-IbisCommandLine -CommandSpec ([pscustomobject]@{
            FilePath = $FilePath
            ArgumentList = @($ArgumentList)
        })
    }

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $startInfo
    $timedOut = $false
    $cancelled = $false
    $stopped = $false
    try {
        [void]$process.Start()
        $processId = $process.Id

        # Drain both pipes concurrently so a noisy tool cannot fill one and block.
        $stdoutTask = $process.StandardOutput.ReadToEndAsync()
        $stderrTask = $process.StandardError.ReadToEndAsync()

        $started = [DateTime]::UtcNow
        $nextHeartbeat = $started.AddSeconds([math]::Max(1, $HeartbeatSeconds))
        while (-not $process.WaitForExit(500)) {
            if ($null -ne $Heartbeat -and [DateTime]::UtcNow -ge $nextHeartbeat) {
                $nextHeartbeat = [DateTime]::UtcNow.AddSeconds([math]::Max(1, $HeartbeatSeconds))
                try {
                    [void](& $Heartbeat ([int]([DateTime]::UtcNow - $started).TotalSeconds))
                }
                catch {
                }
            }

            if ($TimeoutSeconds -gt 0 -and ([DateTime]::UtcNow - $started).TotalSeconds -ge $TimeoutSeconds) {
                $timedOut = $true
            }
            elseif (Test-IbisProcessCancellationRequested) {
                $cancelled = $true
            }

            if ($timedOut -or $cancelled) {
                $stopped = Stop-IbisProcessTree -ProcessId $processId
                [void]$process.WaitForExit(30000)
                break
            }
        }

        $stdoutTask.Wait(30000) | Out-Null
        $stderrTask.Wait(30000) | Out-Null
        $stdout = if ($stdoutTask.IsCompleted) { $stdoutTask.Result } else { '' }
        $stderr = if ($stderrTask.IsCompleted) { $stderrTask.Result } else { '' }
        $exitCode = if ($process.HasExited) { $process.ExitCode } else { $null }
    }
    finally {
        if ($null -ne $process) {
            $process.Dispose()
        }
    }

    if ($timedOut) {
        $stderr = (("Ibis stopped this tool after {0} second(s) because it exceeded the configured timeout." -f $TimeoutSeconds), $stderr) -join [Environment]::NewLine
    }
    elseif ($cancelled) {
        $stderr = ('Ibis stopped this tool because the analyst cancelled the run.', $stderr) -join [Environment]::NewLine
    }

    [pscustomobject]@{
        FilePath = $FilePath
        Arguments = @($ArgumentList)
        CommandLine = $commandLine
        WorkingDirectory = $WorkingDirectory
        ExitCode = $exitCode
        StandardOutput = $stdout
        StandardError = $stderr
        TimedOut = $timedOut
        Cancelled = $cancelled
        Stopped = $stopped
    }
}

function Format-IbisElapsedTime {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][int]$Seconds)

    $span = [TimeSpan]::FromSeconds([math]::Max(0, $Seconds))
    if ($span.TotalHours -ge 1) { return '{0}h {1}m' -f [int][math]::Floor($span.TotalHours), $span.Minutes }
    if ($span.TotalMinutes -ge 1) { return '{0}m {1}s' -f $span.Minutes, $span.Seconds }
    '{0}s' -f $span.Seconds
}

function Get-IbisRunningToolMessage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][int]$ElapsedSeconds,

        # A folder or file the tool writes while it runs. Optional.
        [string]$WatchPath,

        [string]$WatchLabel = 'written so far'
    )

    $message = "Still running after $(Format-IbisElapsedTime -Seconds $ElapsedSeconds)."
    if ([string]::IsNullOrWhiteSpace($WatchPath) -or -not (Test-Path -LiteralPath $WatchPath)) {
        return $message
    }

    $item = Get-Item -LiteralPath $WatchPath -Force -ErrorAction SilentlyContinue
    $files = if ($item -and $item.PSIsContainer) {
        @(Get-ChildItem -LiteralPath $WatchPath -Recurse -File -Force -ErrorAction SilentlyContinue)
    }
    elseif ($item) { @($item) }
    else { @() }
    if (-not $files.Count) {
        return "$message Nothing $WatchLabel yet."
    }

    $bytes = [long]0
    $newest = $files[0]
    foreach ($file in $files) {
        $bytes += $file.Length
        if ($file.LastWriteTimeUtc -gt $newest.LastWriteTimeUtc) { $newest = $file }
    }
    $size = if ($bytes -ge 1GB) { '{0:N2} GiB' -f ($bytes / 1GB) } else { '{0:N1} MiB' -f ($bytes / 1MB) }
    $name = $newest.Name
    if ($item.PSIsContainer -and $newest.FullName.StartsWith($item.FullName, [StringComparison]::OrdinalIgnoreCase)) {
        $name = $newest.FullName.Substring($item.FullName.Length).TrimStart('\', '/')
    }
    "$message $($files.Count) file(s), $size $WatchLabel. Newest: $name."
}

function Invoke-IbisRegRipperPlugin {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath,

        [Parameter(Mandatory = $true)]
        [string]$Plugin,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    $regRipper = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'regripper'
    if ($null -eq $regRipper) {
        throw 'RegRipper is not configured.'
    }

    $ripPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $regRipper
    if (-not (Test-Path -LiteralPath $ripPath -PathType Leaf)) {
        throw "RegRipper is missing at: $ripPath"
    }

    if (-not (Test-Path -LiteralPath $HivePath -PathType Leaf)) {
        return [pscustomobject]@{
            Plugin = $Plugin
            HivePath = $HivePath
            OutputPath = $OutputPath
            Status = 'Skipped'
            ExitCode = $null
            Message = 'Hive was not found.'
        }
    }

    $outputDirectory = Split-Path -Path $OutputPath -Parent
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }

    $result = Invoke-IbisProcessCapture `
        -FilePath $ripPath `
        -ArgumentList @('-r', $HivePath, '-p', $Plugin) `
        -WorkingDirectory (Split-Path -Path $ripPath -Parent)

    $result.StandardOutput | Out-File -LiteralPath $OutputPath -Encoding UTF8
    if ($result.ExitCode -ne 0) {
        $errorPath = $OutputPath + '.stderr.txt'
        $result.StandardError | Out-File -LiteralPath $errorPath -Encoding UTF8
    }

    $status = 'Completed'
    $message = 'RegRipper plugin completed.'
    if ($result.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "RegRipper plugin exited with code $($result.ExitCode)."
    }

    [pscustomobject]@{
        Plugin = $Plugin
        HivePath = $HivePath
        OutputPath = $OutputPath
        Status = $status
        ExitCode = $result.ExitCode
        CommandLine = $result.CommandLine
        Message = $message
    }
}

function Invoke-IbisRegRipperHiveMode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath,

        [Parameter(Mandatory = $true)]
        [ValidateSet('All', 'Timeline')]
        [string]$Mode,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    $regRipper = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'regripper'
    if ($null -eq $regRipper) {
        return [pscustomobject]@{
            Mode = $Mode
            HivePath = $HivePath
            OutputPath = $OutputPath
            Status = 'Failed'
            ExitCode = $null
            Message = 'RegRipper is not configured.'
        }
    }

    $ripPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $regRipper
    if (-not (Test-Path -LiteralPath $ripPath -PathType Leaf)) {
        return [pscustomobject]@{
            Mode = $Mode
            HivePath = $HivePath
            OutputPath = $OutputPath
            Status = 'Failed'
            ExitCode = $null
            Message = "RegRipper is missing at: $ripPath"
        }
    }

    if (-not (Test-Path -LiteralPath $HivePath -PathType Leaf)) {
        return [pscustomobject]@{
            Mode = $Mode
            HivePath = $HivePath
            OutputPath = $OutputPath
            Status = 'Skipped'
            ExitCode = $null
            Message = 'Hive was not found.'
        }
    }

    $outputDirectory = Split-Path -Path $OutputPath -Parent
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }

    $modeArgument = '-a'
    if ($Mode -eq 'Timeline') {
        $modeArgument = '-aT'
    }

    $result = Invoke-IbisProcessCapture `
        -FilePath $ripPath `
        -ArgumentList @('-r', $HivePath, $modeArgument) `
        -WorkingDirectory (Split-Path -Path $ripPath -Parent)

    $result.StandardOutput | Out-File -LiteralPath $OutputPath -Encoding UTF8
    if ($result.ExitCode -ne 0) {
        $result.StandardError | Out-File -LiteralPath ($OutputPath + '.stderr.txt') -Encoding UTF8
    }

    $status = 'Completed'
    $message = 'RegRipper hive mode completed.'
    if ($result.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "RegRipper exited with code $($result.ExitCode)."
    }
    elseif ((Test-Path -LiteralPath $OutputPath -PathType Leaf) -and ((Get-Item -LiteralPath $OutputPath -Force).Length -eq 0)) {
        $status = 'Completed With Warnings'
        $message = 'RegRipper output file was created, but it is empty.'
    }

    [pscustomobject]@{
        Mode = $Mode
        HivePath = $HivePath
        OutputPath = $OutputPath
        Status = $status
        ExitCode = $result.ExitCode
        CommandLine = $result.CommandLine
        Message = $message
    }
}

function Invoke-IbisWindowsRegistryHives {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'Registry-Hives'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $preparedHives = @(Invoke-IbisPrepareRegistryHives `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -SourceRoot $SourceRoot `
        -OutputRoot $OutputRoot `
        -Hostname $safeHost)

    $ripResults = @()
    foreach ($preparedHive in $preparedHives) {
        if ([string]::IsNullOrWhiteSpace($preparedHive.PreparedHivePath)) {
            continue
        }

        $allOutputPath = Join-Path $outputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}.txt' -ArgumentList @($preparedHive.HiveName))
        $ripResults += Invoke-IbisRegRipperHiveMode `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -HivePath $preparedHive.PreparedHivePath `
            -Mode 'All' `
            -OutputPath $allOutputPath

        $timelineOutputPath = Join-Path $outputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-TLN.txt' -ArgumentList @($preparedHive.HiveName))
        $ripResults += Invoke-IbisRegRipperHiveMode `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -HivePath $preparedHive.PreparedHivePath `
            -Mode 'Timeline' `
            -OutputPath $timelineOutputPath
    }

    $softwareHive = $preparedHives | Where-Object { $_.HiveName -eq 'SOFTWARE' } | Select-Object -First 1
    if ($null -ne $softwareHive -and -not [string]::IsNullOrWhiteSpace($softwareHive.PreparedHivePath)) {
        $runOutputPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'RR-SOFTWARE-Run-AutoStart.txt')
        try {
            $ripResults += Invoke-IbisRegRipperPlugin `
                -ToolsRoot $ToolsRoot `
                -ToolDefinitions $ToolDefinitions `
                -HivePath $softwareHive.PreparedHivePath `
                -Plugin 'run' `
                -OutputPath $runOutputPath
        }
        catch {
            $ripResults += [pscustomobject]@{
                Plugin = 'run'
                HivePath = $softwareHive.PreparedHivePath
                OutputPath = $runOutputPath
                Status = 'Failed'
                ExitCode = $null
                Message = $_.Exception.Message
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Registry-Hives.json')
    $payload = [pscustomobject]@{
        ModuleId = 'registry'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        PreparedHives = $preparedHives
        RegRipperResults = $ripResults
    }
    $payload | ConvertTo-Json -Depth 10 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $failed = @($ripResults | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($preparedHives | Where-Object { $_.Status -match 'Warnings' })
    $warnings += @($ripResults | Where-Object { $_.Status -match 'Warnings' })
    $processed = @($preparedHives | Where-Object { -not [string]::IsNullOrWhiteSpace($_.PreparedHivePath) })

    $status = 'Completed'
    $message = "Registry hive processing completed for $($processed.Count) hive(s)."
    if ($failed.Count -gt 0) {
        $status = 'Failed'
        $message = "$($failed.Count) RegRipper operation(s) failed. See registry summary JSON for details."
    }
    elseif ($warnings.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = "Registry hive processing completed with $($warnings.Count) warning(s). See registry summary JSON for details."
    }

    [pscustomobject]@{
        ModuleId = 'registry'
        Status = $status
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        PreparedHiveCount = $processed.Count
        Message = $message
    }
}

function Invoke-IbisHayabusaRuleUpdate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions
    )

    $hayabusa = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'hayabusa'
    if ($null -eq $hayabusa) {
        return [pscustomobject]@{
            ModuleId = 'hayabusa-rule-update'
            ToolId = 'hayabusa'
            Status = 'Failed'
            ExitCode = $null
            CommandLine = $null
            WorkingDirectory = $null
            StandardOutput = $null
            StandardError = $null
            Message = 'Hayabusa is not configured.'
        }
    }

    $hayabusaPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $hayabusa
    if (-not (Test-Path -LiteralPath $hayabusaPath -PathType Leaf)) {
        return [pscustomobject]@{
            ModuleId = 'hayabusa-rule-update'
            ToolId = $hayabusa.id
            Status = 'Failed'
            ExitCode = $null
            CommandLine = $null
            WorkingDirectory = Split-Path -Path $hayabusaPath -Parent
            StandardOutput = $null
            StandardError = $null
            Message = "Hayabusa is missing at: $hayabusaPath"
        }
    }

    $workingDirectory = Split-Path -Path $hayabusaPath -Parent
    $processResult = Invoke-IbisProcessCapture `
        -FilePath $hayabusaPath `
        -ArgumentList @('update-rules') `
        -WorkingDirectory $workingDirectory

    $status = 'Completed'
    $message = 'Hayabusa rules updated.'
    if ($processResult.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "Hayabusa update-rules exited with code $($processResult.ExitCode)."
    }

    [pscustomobject]@{
        ModuleId = 'hayabusa-rule-update'
        ToolId = $hayabusa.id
        Status = $status
        ExitCode = $processResult.ExitCode
        CommandLine = $processResult.CommandLine
        WorkingDirectory = $workingDirectory
        StandardOutput = $processResult.StandardOutput
        StandardError = $processResult.StandardError
        Message = $message
    }
}

function Get-IbisAmcacheHivePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\appcompat\Programs\Amcache.hve')
}

function Invoke-IbisAmcacheParser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputFileName
    )

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-amcacheparser'
    $outputPath = Join-Path $OutputDirectory $OutputFileName
    if ($null -eq $tool) {
        return [pscustomobject]@{
            ToolId = 'zimmerman-amcacheparser'
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Failed'
            ExitCode = $null
            Message = 'AmcacheParser is not configured.'
        }
    }

    $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
    if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Failed'
            ExitCode = $null
            Message = "AmcacheParser is missing at: $toolPath"
        }
    }

    if (-not (Test-Path -LiteralPath $HivePath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Skipped'
            ExitCode = $null
            Message = 'Amcache hive was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $result = Invoke-IbisProcessCapture `
        -FilePath $toolPath `
        -ArgumentList @('-f', $HivePath, '--csv', $OutputDirectory, '--csvf', $OutputFileName) `
        -WorkingDirectory (Split-Path -Path $toolPath -Parent)

    if ($result.ExitCode -ne 0) {
        $result.StandardError | Out-File -LiteralPath ($outputPath + '.stderr.txt') -Encoding UTF8
    }

    $status = 'Completed'
    $message = 'AmcacheParser completed.'
    if ($result.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "AmcacheParser exited with code $($result.ExitCode)."
    }
    elseif (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
        $status = 'Completed With Warnings'
        $message = 'AmcacheParser completed, but the expected CSV was not found.'
    }
    elseif ((Get-Item -LiteralPath $outputPath -Force).Length -eq 0) {
        $status = 'Completed With Warnings'
        $message = 'AmcacheParser output CSV was created, but it is empty.'
    }

    [pscustomobject]@{
        ToolId = $tool.id
        HivePath = $HivePath
        OutputPath = $outputPath
        Status = $status
        ExitCode = $result.ExitCode
        CommandLine = $result.CommandLine
        Message = $message
    }
}

function Invoke-IbisAmcache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'Amcache'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $sourceHivePath = Get-IbisAmcacheHivePath -SourceRoot $SourceRoot

    $preparedHive = Invoke-IbisPrepareRegistryHiveFile `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -SourceHivePath $sourceHivePath `
        -OutputRoot $OutputRoot `
        -Hostname $safeHost `
        -HiveName 'Amcache.hve' `
        -CacheGroup 'Amcache' `
        -CacheKey 'Amcache'

    if ([string]::IsNullOrWhiteSpace($preparedHive.PreparedHivePath)) {
        return [pscustomobject]@{
            ModuleId = 'amcache'
            Status = 'Skipped'
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            PreparedHive = $preparedHive
            Message = 'Amcache.hve was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $toolResults = @()
    $toolResults += Invoke-IbisAmcacheParser `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -HivePath $preparedHive.PreparedHivePath `
        -OutputDirectory $outputDirectory `
        -OutputFileName (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EZ-Amcache.csv')

    $toolResults += Invoke-IbisRegRipperHiveMode `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -HivePath $preparedHive.PreparedHivePath `
        -Mode 'All' `
        -OutputPath (Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'RR-Amcache.txt'))

    $toolResults += Invoke-IbisRegRipperHiveMode `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -HivePath $preparedHive.PreparedHivePath `
        -Mode 'Timeline' `
        -OutputPath (Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'RR-Amcache-TLN.txt'))

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Amcache.json')
    $payload = [pscustomobject]@{
        ModuleId = 'amcache'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        PreparedHive = $preparedHive
        ToolResults = $toolResults
    }
    $payload | ConvertTo-Json -Depth 10 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $failed = @($toolResults | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($toolResults | Where-Object { $_.Status -match 'Warnings' })
    if ($preparedHive.Status -match 'Warnings') {
        $warnings += $preparedHive
    }

    $status = 'Completed'
    $message = 'Amcache processing completed.'
    if ($failed.Count -gt 0) {
        $status = 'Failed'
        $message = "$($failed.Count) Amcache operation(s) failed. See Amcache summary JSON for details."
    }
    elseif ($warnings.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = "Amcache processing completed with $($warnings.Count) warning(s). See Amcache summary JSON for details."
    }

    [pscustomobject]@{
        ModuleId = 'amcache'
        Status = $status
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        PreparedHive = $preparedHive
        Message = $message
    }
}

function Invoke-IbisAppCompatCacheParser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$HivePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputFileName
    )

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-appcompatcacheparser'
    $outputPath = Join-Path $OutputDirectory $OutputFileName
    if ($null -eq $tool) {
        return [pscustomobject]@{
            ToolId = 'zimmerman-appcompatcacheparser'
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Failed'
            ExitCode = $null
            Message = 'AppCompatCacheParser is not configured.'
        }
    }

    $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
    if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Failed'
            ExitCode = $null
            Message = "AppCompatCacheParser is missing at: $toolPath"
        }
    }

    if (-not (Test-Path -LiteralPath $HivePath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            HivePath = $HivePath
            OutputPath = $outputPath
            Status = 'Skipped'
            ExitCode = $null
            Message = 'SYSTEM hive was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $result = Invoke-IbisProcessCapture `
        -FilePath $toolPath `
        -ArgumentList @('-f', $HivePath, '--csv', $OutputDirectory, '--csvf', $OutputFileName) `
        -WorkingDirectory (Split-Path -Path $toolPath -Parent)

    if ($result.ExitCode -ne 0) {
        $result.StandardError | Out-File -LiteralPath ($outputPath + '.stderr.txt') -Encoding UTF8
    }

    $status = 'Completed'
    $message = 'AppCompatCacheParser completed.'
    if ($result.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "AppCompatCacheParser exited with code $($result.ExitCode)."
    }
    elseif (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
        $status = 'Completed With Warnings'
        $message = 'AppCompatCacheParser completed, but the expected CSV was not found.'
    }
    elseif ((Get-Item -LiteralPath $outputPath -Force).Length -eq 0) {
        $status = 'Completed With Warnings'
        $message = 'AppCompatCacheParser output CSV was created, but it is empty.'
    }

    [pscustomobject]@{
        ToolId = $tool.id
        HivePath = $HivePath
        OutputPath = $outputPath
        Status = $status
        ExitCode = $result.ExitCode
        CommandLine = $result.CommandLine
        Message = $message
    }
}

function Invoke-IbisAppCompatCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'AppCompatCache-ShimCache'
    $workingsDirectory = Join-Path $outputDirectory '_Working'

    $preparedHive = Invoke-IbisPrepareRegistryHive `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -SourceRoot $SourceRoot `
        -OutputRoot $OutputRoot `
        -Hostname $safeHost `
        -HiveName 'SYSTEM'

    if ([string]::IsNullOrWhiteSpace($preparedHive.PreparedHivePath)) {
        return [pscustomobject]@{
            ModuleId = 'appcompatcache'
            Status = 'Skipped'
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            PreparedHive = $preparedHive
            Message = 'SYSTEM hive was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $toolResult = Invoke-IbisAppCompatCacheParser `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -HivePath $preparedHive.PreparedHivePath `
        -OutputDirectory $outputDirectory `
        -OutputFileName (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EZ-AppCompatCacheParser-Output.csv')

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'AppCompatCache-ShimCache.json')
    $payload = [pscustomobject]@{
        ModuleId = 'appcompatcache'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        PreparedHive = $preparedHive
        ToolResults = @($toolResult)
    }
    $payload | ConvertTo-Json -Depth 10 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'AppCompatCache/ShimCache processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = 'AppCompatCacheParser failed. See AppCompatCache/ShimCache summary JSON for details.'
    }
    elseif ($toolResult.Status -match 'Warnings' -or $preparedHive.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = 'AppCompatCache/ShimCache processing completed with warning(s). See summary JSON for details.'
    }

    [pscustomobject]@{
        ModuleId = 'appcompatcache'
        Status = $status
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        PreparedHive = $preparedHive
        Message = $message
    }
}

function Get-IbisPrefetchPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\Prefetch')
}

function Rename-IbisPrefetchOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        return @()
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $renamed = @()
    $files = @(Get-ChildItem -LiteralPath $OutputDirectory -File -Force -ErrorAction SilentlyContinue)
    foreach ($file in $files) {
        $regexMatch = [regex]::Match($file.Name, '^\d+_(PECmd_.+)$')
        if ($regexMatch.Success) {
            if ([string]::IsNullOrWhiteSpace($safeHost)) {
                $newName = $regexMatch.Groups[1].Value
            }
            else {
                $newName = '{0}_{1}' -f $safeHost, $regexMatch.Groups[1].Value
            }
            $newPath = Join-Path $file.DirectoryName $newName
            Move-Item -LiteralPath $file.FullName -Destination $newPath -Force
            $renamed += [pscustomobject]@{
                OriginalPath = $file.FullName
                NewPath = $newPath
            }
        }
    }

    $renamed
}

function Invoke-IbisPrefetch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisPrefetchPath -SourceRoot $SourceRoot
    $outputDirectory = Join-Path $hostOutputRoot 'Prefetch'
    $workingsDirectory = Join-Path $outputDirectory '_Working'

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ModuleId = 'prefetch'
            Status = 'Skipped'
            SourceDirectory = $sourceDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'Prefetch folder was not found. This can be normal on Windows Server systems.'
        }
    }

    $prefetchFiles = @(Get-ChildItem -LiteralPath $sourceDirectory -Filter '*.pf' -File -Force -ErrorAction SilentlyContinue)
    if ($prefetchFiles.Count -eq 0) {
        return [pscustomobject]@{
            ModuleId = 'prefetch'
            Status = 'Skipped'
            SourceDirectory = $sourceDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'Prefetch folder was found, but it did not contain any .pf files.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-pecmd'
    $toolResult = $null
    $renamedOutputs = @()
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{
            ToolId = 'zimmerman-pecmd'
            SourceDirectory = $sourceDirectory
            OutputDirectory = $outputDirectory
            Status = 'Failed'
            ExitCode = $null
            Message = 'PECmd is not configured.'
        }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourceDirectory = $sourceDirectory
                OutputDirectory = $outputDirectory
                Status = 'Failed'
                ExitCode = $null
                Message = "PECmd is missing at: $toolPath"
            }
        }
        else {
            $processResult = Invoke-IbisProcessCapture `
                -FilePath $toolPath `
                -ArgumentList @('-d', $sourceDirectory, '--csv', $outputDirectory) `
                -WorkingDirectory (Split-Path -Path $toolPath -Parent)

            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'PECmd.stderr.txt')) -Encoding UTF8
            }

            $renamedOutputs = @(Rename-IbisPrefetchOutput -OutputDirectory $outputDirectory -Hostname $safeHost)
            $outputFiles = @(Get-ChildItem -LiteralPath $outputDirectory -File -Force -ErrorAction SilentlyContinue)

            $status = 'Completed'
            $message = 'PECmd completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "PECmd exited with code $($processResult.ExitCode)."
            }
            elseif ($outputFiles.Count -eq 0) {
                $status = 'Completed With Warnings'
                $message = 'PECmd completed, but no output files were found.'
            }

            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourceDirectory = $sourceDirectory
                OutputDirectory = $outputDirectory
                Status = $status
                ExitCode = $processResult.ExitCode
                CommandLine = $processResult.CommandLine
                Message = $message
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Prefetch.json')
    $payload = [pscustomobject]@{
        ModuleId = 'prefetch'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        SourceDirectory = $sourceDirectory
        SourcePrefetchFileCount = $prefetchFiles.Count
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        ToolResults = @($toolResult)
        RenamedOutputs = @($renamedOutputs)
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Prefetch processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = 'PECmd failed. See Prefetch summary JSON for details.'
    }
    elseif ($toolResult.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = 'Prefetch processing completed with warning(s). See summary JSON for details.'
    }

    [pscustomobject]@{
        ModuleId = 'prefetch'
        Status = $status
        SourceDirectory = $sourceDirectory
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        SourcePrefetchFileCount = $prefetchFiles.Count
        Message = $message
    }
}

function Find-IbisNtfsArtifactPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [ValidateSet('$MFT', '$J')]
        [string]$ArtifactName
    )

    $candidatePaths = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    $addCandidate = {
        param([string]$Path)

        if ([string]::IsNullOrWhiteSpace($Path)) {
            return
        }

        $key = $Path.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $candidatePaths.Add($Path)
        }
    }

    $current = $SourceRoot
    for ($i = 0; $i -lt 7; $i++) {
        if ([string]::IsNullOrWhiteSpace($current)) {
            break
        }

        & $addCandidate ([System.IO.Path]::Combine($current, $ArtifactName))
        & $addCandidate ([System.IO.Path]::Combine($current, 'uploads\ntfs\%5C%5C.%5CC%3A', $ArtifactName))
        & $addCandidate ([System.IO.Path]::Combine($current, 'ntfs\%5C%5C.%5CC%3A', $ArtifactName))

        foreach ($ntfsRoot in @(
            [System.IO.Path]::Combine($current, 'uploads\ntfs'),
            [System.IO.Path]::Combine($current, 'ntfs')
        )) {
            if (Test-Path -LiteralPath $ntfsRoot -PathType Container) {
                foreach ($deviceDirectory in @(Get-ChildItem -LiteralPath $ntfsRoot -Directory -Force -ErrorAction SilentlyContinue)) {
                    & $addCandidate (Join-Path $deviceDirectory.FullName $ArtifactName)
                }
            }
        }

        $parent = Split-Path -Path $current -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $current) {
            break
        }
        $current = $parent
    }

    foreach ($candidatePath in $candidatePaths) {
        if (Test-Path -LiteralPath $candidatePath -PathType Leaf) {
            return $candidatePath
        }
    }

    $null
}

function Test-IbisNtfsSpecialFilePath {
    [CmdletBinding()]
    param(
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $false
    }

    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        return $true
    }

    $usnStreamMatch = [regex]::Match($Path, '^(?<BasePath>.*\\\$UsnJrnl):\$J$')
    if ($usnStreamMatch.Success) {
        return (Test-Path -LiteralPath $usnStreamMatch.Groups['BasePath'].Value -PathType Leaf)
    }

    $false
}

function Find-IbisUsnJournalCandidate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $candidatePaths = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $addCandidate = {
        param(
            [string]$Path,
            [string]$DiscoveryMethod,
            [string]$DiscoveryConfidence = 'High',
            [bool]$AllowMountedStreamBase = $false
        )

        if ([string]::IsNullOrWhiteSpace($Path)) {
            return
        }

        $key = $Path.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $candidatePaths.Add([pscustomobject]@{
                Path = $Path
                DiscoveryMethod = $DiscoveryMethod
                DiscoveryConfidence = $DiscoveryConfidence
                AllowMountedStreamBase = $AllowMountedStreamBase
            })
        }
    }

    $addExtractedCandidates = {
        param([string]$ExtendDirectory)

        if (-not (Test-Path -LiteralPath $ExtendDirectory -PathType Container)) {
            return
        }

        # Velociraptor's encoded stream name, also found in exports copied out
        # of a collection to a plain folder.
        & $addCandidate ([System.IO.Path]::Combine($ExtendDirectory, '$UsnJrnl%3A$J')) 'EncodedJournalStream'

        foreach ($candidateFile in @(Get-ChildItem -LiteralPath $ExtendDirectory -File -Force -ErrorAction SilentlyContinue | Sort-Object Name)) {
            if ($candidateFile.Name -like '*.idx') {
                # Velociraptor's sparse index beside the stream, not the journal.
                continue
            }

            if ($candidateFile.Name -match '^\$UsnJrnl(?:[_\-.])\$J(?:\.[^\\/]+)?$') {
                & $addCandidate $candidateFile.FullName 'RenamedUsnJournalStream' 'Medium'
            }
            elseif ($candidateFile.Name -match '^\$J(?:\.[^\\/]+)?$') {
                & $addCandidate $candidateFile.FullName 'StandaloneJStream' 'Medium'
            }
            elseif ($candidateFile.Name -ieq '$UsnJrnl') {
                & $addCandidate $candidateFile.FullName 'FlattenedUsnJournalStream' 'Low'
            }
        }
    }

    try {
        $sourceRootPath = [System.IO.Path]::GetFullPath($SourceRoot)
        $rootPath = [System.IO.Path]::GetPathRoot($sourceRootPath)
        if ([string]::Equals($sourceRootPath.TrimEnd('\', '/'), $rootPath.TrimEnd('\', '/'), [System.StringComparison]::OrdinalIgnoreCase)) {
            $drive = [System.IO.Path]::GetPathRoot($sourceRootPath).TrimEnd('\', '/')
            if (-not [string]::Equals($drive, 'C:', [System.StringComparison]::OrdinalIgnoreCase)) {
                & $addCandidate ([System.IO.Path]::Combine($SourceRoot, '$Extend\$UsnJrnl:$J')) 'MountedNtfsJournalStream' 'High' $true
                & $addExtractedCandidates ([System.IO.Path]::Combine($SourceRoot, '$Extend'))
            }
        }
    }
    catch {
    }

    $current = $SourceRoot
    for ($i = 0; $i -lt 7; $i++) {
        if ([string]::IsNullOrWhiteSpace($current)) {
            break
        }

        & $addCandidate ([System.IO.Path]::Combine($current, 'uploads\ntfs\%5C%5C.%5CC%3A\$Extend\$UsnJrnl%3A$J')) 'VelociraptorEncodedJournalStream'
        & $addCandidate ([System.IO.Path]::Combine($current, 'ntfs\%5C%5C.%5CC%3A\$Extend\$UsnJrnl%3A$J')) 'NtfsUploadEncodedJournalStream'
        & $addExtractedCandidates ([System.IO.Path]::Combine($current, '$Extend'))

        foreach ($ntfsRoot in @(
            [System.IO.Path]::Combine($current, 'uploads\ntfs'),
            [System.IO.Path]::Combine($current, 'ntfs')
        )) {
            if (Test-Path -LiteralPath $ntfsRoot -PathType Container) {
                foreach ($deviceDirectory in @(Get-ChildItem -LiteralPath $ntfsRoot -Directory -Force -ErrorAction SilentlyContinue)) {
                    $extendDirectory = [System.IO.Path]::Combine($deviceDirectory.FullName, '$Extend')
                    & $addCandidate ([System.IO.Path]::Combine($extendDirectory, '$UsnJrnl%3A$J')) 'EncodedJournalStream'
                    & $addCandidate ([System.IO.Path]::Combine($extendDirectory, '$UsnJrnl:$J')) 'LiteralJournalStream'
                    & $addExtractedCandidates $extendDirectory
                }
            }
        }

        $parent = Split-Path -Path $current -Parent
        if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $current) {
            break
        }
        $current = $parent
    }

    foreach ($candidate in $candidatePaths) {
        $found = if ($candidate.AllowMountedStreamBase) {
            Test-IbisNtfsSpecialFilePath -Path $candidate.Path
        }
        else {
            Test-Path -LiteralPath $candidate.Path -PathType Leaf
        }

        if ($found) {
            return $candidate
        }
    }

    $null
}

function Find-IbisUsnJournalPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $candidate = Find-IbisUsnJournalCandidate -SourceRoot $SourceRoot
    if ($null -ne $candidate) {
        return $candidate.Path
    }

    $null
}

function Invoke-IbisMftECmdArtifact {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$ArtifactPath,

        [Parameter(Mandatory = $true)]
        [string]$ArtifactName,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputFileName,

        [string]$MftPath,

        [Parameter(Mandatory = $true)]
        [string]$WorkingsDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-mftecmd'
    if ($null -eq $tool) {
        return [pscustomobject]@{
            ToolId = 'zimmerman-mftecmd'
            ArtifactName = $ArtifactName
            SourcePath = $ArtifactPath
            MftPath = $MftPath
            OutputDirectory = $OutputDirectory
            OutputPath = Join-Path $OutputDirectory $OutputFileName
            Status = 'Failed'
            ExitCode = $null
            Message = 'MFTECmd is not configured.'
        }
    }

    $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
    if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            ArtifactName = $ArtifactName
            SourcePath = $ArtifactPath
            MftPath = $MftPath
            OutputDirectory = $OutputDirectory
            OutputPath = Join-Path $OutputDirectory $OutputFileName
            Status = 'Failed'
            ExitCode = $null
            Message = "MFTECmd is missing at: $toolPath"
        }
    }

    $argumentList = @('-f', $ArtifactPath)
    if (-not [string]::IsNullOrWhiteSpace($MftPath)) {
        $argumentList += @('-m', $MftPath)
    }
    $argumentList += @('--csv', $OutputDirectory, '--csvf', $OutputFileName)

    $processResult = Invoke-IbisProcessCapture `
        -FilePath $toolPath `
        -ArgumentList $argumentList `
        -WorkingDirectory (Split-Path -Path $toolPath -Parent)

    $savedOutputPaths = @()
    if ($processResult.ExitCode -ne 0) {
        # MFTECmd reports parse problems on stdout, so stderr alone can be empty.
        $baseName = Format-IbisHostPrefixedValue -Hostname $Hostname -Format 'MFTECmd-{0}' -ArgumentList @((ConvertTo-IbisSafeFileName -Value $ArtifactName))
        $savedOutputPaths = @(Save-IbisToolOutputForFailure -WorkingDirectory $WorkingsDirectory -BaseFileName $baseName -ProcessResult $processResult)
    }

    $outputPath = Join-Path $OutputDirectory $OutputFileName
    $status = 'Completed'
    $message = 'MFTECmd completed.'
    if ($processResult.ExitCode -ne 0) {
        $status = 'Failed'
        $message = "MFTECmd exited with $(Format-IbisProcessExitCode -ExitCode $processResult.ExitCode)."
    }
    elseif (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
        if ([string]$processResult.StandardOutput -match 'Not enough data found') {
            # MFTECmd exits 0 and writes nothing when a $J holds no records.
            $status = 'Skipped'
            $message = 'MFTECmd found no records to parse. The file is empty or holds no data.'
        }
        else {
            $status = 'Completed With Warnings'
            $message = 'MFTECmd completed, but the expected CSV output file was not found.'
        }
    }

    [pscustomobject]@{
        ToolId = $tool.id
        ArtifactName = $ArtifactName
        SourcePath = $ArtifactPath
        MftPath = $MftPath
        OutputDirectory = $OutputDirectory
        OutputPath = $outputPath
        Status = $status
        ExitCode = $processResult.ExitCode
        CommandLine = $processResult.CommandLine
        SavedOutputPaths = @($savedOutputPaths)
        Message = $message
    }
}

function Get-IbisMftECmdTimestampedMftOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    # The CSV MFTECmd 2026.10 and later writes for -m during a $J pass. --csvf
    # names only the $J CSV, so this one keeps MFTECmd's own timestamped name.
    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        return @()
    }

    @(Get-ChildItem -LiteralPath $OutputDirectory -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^\d{14}_MFTECmd_\$MFT_Output\.csv$' } |
        Sort-Object Name -Descending)
}

function Test-IbisEmptyArtifactFile {
    [CmdletBinding()]
    param(
        [string]$Path
    )

    # Only a readable file of zero bytes counts as empty. A stream path such as
    # X:\$Extend\$UsnJrnl:$J cannot be sized here, so MFTECmd decides for it.
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return $false
    }

    try {
        if (Test-Path -LiteralPath $Path -PathType Leaf) {
            return ((Get-Item -LiteralPath $Path -Force -ErrorAction Stop).Length -eq 0)
        }
    }
    catch {
    }

    $false
}

function Invoke-IbisNtfsMetadata {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'NTFS-Metadata'
    $workingsDirectory = Join-Path $outputDirectory '_Working'

    $mftPath = Find-IbisNtfsArtifactPath -SourceRoot $SourceRoot -ArtifactName '$MFT'
    $usnJournalCandidate = Find-IbisUsnJournalCandidate -SourceRoot $SourceRoot
    $usnJournalPath = if ($null -ne $usnJournalCandidate) { $usnJournalCandidate.Path } else { $null }
    $usnJournalEmpty = Test-IbisEmptyArtifactFile -Path $usnJournalPath
    $locatedArtifacts = @(
        [pscustomobject]@{
            Name = '$MFT'
            SourcePath = $mftPath
            MftPath = $null
            OutputFileName = (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'MFTECmd-MFT-Output.csv')
            Found = -not [string]::IsNullOrWhiteSpace($mftPath)
            ReadyToProcess = -not [string]::IsNullOrWhiteSpace($mftPath)
            Message = if ([string]::IsNullOrWhiteSpace($mftPath)) { '$MFT was not found.' } else { '$MFT was found.' }
        },
        [pscustomobject]@{
            Name = '$UsnJrnl:$J'
            SourcePath = $usnJournalPath
            MftPath = $mftPath
            DiscoveryMethod = if ($null -ne $usnJournalCandidate) { $usnJournalCandidate.DiscoveryMethod } else { $null }
            DiscoveryConfidence = if ($null -ne $usnJournalCandidate) { $usnJournalCandidate.DiscoveryConfidence } else { $null }
            OutputFileName = (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'MFTECmd-UsnJrnl-J-Output.csv')
            Found = -not [string]::IsNullOrWhiteSpace($usnJournalPath)
            Empty = $usnJournalEmpty
            ReadyToProcess = (-not [string]::IsNullOrWhiteSpace($usnJournalPath) -and -not [string]::IsNullOrWhiteSpace($mftPath) -and -not $usnJournalEmpty)
            Message = if ([string]::IsNullOrWhiteSpace($usnJournalPath)) {
                'USN Journal $J was not found.'
            }
            elseif ($usnJournalEmpty) {
                "USN Journal `$J was found at $usnJournalPath, but it is empty (0 bytes). There are no USN records to parse."
            }
            elseif ([string]::IsNullOrWhiteSpace($mftPath)) {
                'USN Journal $J was found, but $MFT was not found; MFTECmd requires $MFT for USN Journal processing.'
            }
            else {
                "USN Journal `$J and `$MFT were found via $($usnJournalCandidate.DiscoveryMethod) discovery."
            }
        }
    )

    if (@($locatedArtifacts | Where-Object { $_.ReadyToProcess }).Count -eq 0) {
        return [pscustomobject]@{
            ModuleId = 'ntfs-metadata'
            Status = 'Skipped'
            SourceRoot = $SourceRoot
            LocatedArtifacts = $locatedArtifacts
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'No processable NTFS metadata files were found. Checked the source root and nearby Velociraptor ntfs upload folders.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    # One MFTECmd pass where possible. With -m, MFTECmd 2026.10 and later parses
    # $MFT to resolve $J parent paths and also writes the full $MFT CSV, the same
    # bytes an $MFT-only pass gives. So run the $J pass first and keep that CSV.
    # Older MFTECmd, a failed $J pass, or no usable $J leave no $MFT CSV; only
    # then run the $MFT-only pass.
    $mftArtifact = $locatedArtifacts[0]
    $usnArtifact = $locatedArtifacts[1]
    $mftOutputPath = Join-Path $outputDirectory $mftArtifact.OutputFileName
    $toolResults = @()
    $renamedOutputs = @()
    $warnings = @()
    $mftCsvFromJournalPass = $false
    $fallbackReason = $null

    if ($usnArtifact.ReadyToProcess) {
        $existingTimestamped = @(Get-IbisMftECmdTimestampedMftOutput -OutputDirectory $outputDirectory | ForEach-Object { $_.FullName })
        $usnResult = Invoke-IbisMftECmdArtifact `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -ArtifactPath $usnArtifact.SourcePath `
            -ArtifactName $usnArtifact.Name `
            -OutputDirectory $outputDirectory `
            -OutputFileName $usnArtifact.OutputFileName `
            -MftPath $usnArtifact.MftPath `
            -WorkingsDirectory $workingsDirectory `
            -Hostname $safeHost
        $usnResult | Add-Member -NotePropertyName Pass -NotePropertyValue 'UsnJournalWithMft' -Force
        $toolResults += $usnResult

        $newTimestamped = @(Get-IbisMftECmdTimestampedMftOutput -OutputDirectory $outputDirectory | Where-Object { $existingTimestamped -notcontains $_.FullName })
        if ($usnResult.ExitCode -eq 0 -and $newTimestamped.Count -gt 0) {
            try {
                Move-Item -LiteralPath $newTimestamped[0].FullName -Destination $mftOutputPath -Force -ErrorAction Stop
                $renamedOutputs += [pscustomobject]@{ OriginalPath = $newTimestamped[0].FullName; NewPath = $mftOutputPath }
                $mftCsvFromJournalPass = $true
                $toolResults += [pscustomobject]@{
                    ToolId = $usnResult.ToolId
                    ArtifactName = $mftArtifact.Name
                    SourcePath = $mftArtifact.SourcePath
                    MftPath = $null
                    OutputDirectory = $outputDirectory
                    OutputPath = $mftOutputPath
                    Status = 'Completed'
                    Pass = 'SharedWithUsnJournal'
                    ExitCode = $usnResult.ExitCode
                    Message = 'MFTECmd wrote the $MFT CSV during the USN Journal pass, so $MFT was parsed once.'
                }
            }
            catch {
                $fallbackReason = "the `$MFT CSV from the USN Journal pass could not be renamed: $($_.Exception.Message)"
            }
        }
        elseif ($newTimestamped.Count -gt 0) {
            # The $J pass did not finish cleanly, so its $MFT CSV may be partial.
            # Keep it out of the analyst's folder.
            foreach ($partial in $newTimestamped) {
                $partialPath = Join-Path $workingsDirectory ($partial.Name + '.incomplete.txt')
                try {
                    Move-Item -LiteralPath $partial.FullName -Destination $partialPath -Force -ErrorAction Stop
                    $renamedOutputs += [pscustomobject]@{ OriginalPath = $partial.FullName; NewPath = $partialPath }
                    $warnings += "The USN Journal pass did not finish cleanly. Its partial `$MFT CSV was moved to $partialPath."
                }
                catch {
                    $warnings += "The USN Journal pass did not finish cleanly. Its partial `$MFT CSV at $($partial.FullName) could not be moved: $($_.Exception.Message)"
                }
            }
            $fallbackReason = 'the USN Journal pass did not finish cleanly'
        }
        elseif ($usnResult.ExitCode -eq 0) {
            $fallbackReason = 'the USN Journal pass wrote no $MFT CSV (MFTECmd before 2026.10, or no USN records)'
        }
        else {
            $fallbackReason = 'the USN Journal pass failed'
        }
    }

    if (-not $mftCsvFromJournalPass -and $mftArtifact.ReadyToProcess) {
        $mftResult = Invoke-IbisMftECmdArtifact `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -ArtifactPath $mftArtifact.SourcePath `
            -ArtifactName $mftArtifact.Name `
            -OutputDirectory $outputDirectory `
            -OutputFileName $mftArtifact.OutputFileName `
            -WorkingsDirectory $workingsDirectory `
            -Hostname $safeHost
        $mftResult | Add-Member -NotePropertyName Pass -NotePropertyValue 'MftOnly' -Force
        if ($fallbackReason) {
            $mftResult | Add-Member -NotePropertyName FallbackReason -NotePropertyValue $fallbackReason -Force
            $mftResult.Message = "$($mftResult.Message) Ran a separate `$MFT pass because $fallbackReason."
        }
        $toolResults += $mftResult
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'NTFS-Metadata.json')
    $payload = [pscustomobject]@{
        ModuleId = 'ntfs-metadata'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        LocatedArtifacts = $locatedArtifacts
        ToolResults = @($toolResults)
        MftCsvFromJournalPass = $mftCsvFromJournalPass
        RenamedOutputs = @($renamedOutputs)
        Warnings = @($warnings)
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'NTFS metadata processing completed.'
    if (@($toolResults | Where-Object { $_.Status -eq 'Failed' }).Count -gt 0) {
        $status = 'Failed'
        $message = 'MFTECmd failed for one or more NTFS metadata files. See summary JSON for details.'
    }
    elseif (@($toolResults | Where-Object { $_.Status -match 'Warnings' }).Count -gt 0 -or $warnings.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = 'NTFS metadata processing completed with warning(s). See summary JSON for details.'
    }
    if ($usnArtifact.Empty) {
        $message = "$message USN Journal `$J is empty, so only `$MFT was parsed."
    }

    [pscustomobject]@{
        ModuleId = 'ntfs-metadata'
        Status = $status
        SourceRoot = $SourceRoot
        LocatedArtifacts = $locatedArtifacts
        RenamedOutputs = @($renamedOutputs)
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Get-IbisSrumDatabasePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\System32\sru\SRUDB.dat')
}

function Invoke-IbisSrum {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $srumPath = Get-IbisSrumDatabasePath -SourceRoot $SourceRoot
    $outputDirectory = Join-Path $hostOutputRoot 'SRUM'
    $workingsDirectory = Join-Path $outputDirectory '_Working'

    $preparedSoftware = Invoke-IbisPrepareRegistryHive `
        -ToolsRoot $ToolsRoot `
        -ToolDefinitions $ToolDefinitions `
        -SourceRoot $SourceRoot `
        -OutputRoot $OutputRoot `
        -Hostname $safeHost `
        -HiveName 'SOFTWARE'

    if (-not (Test-Path -LiteralPath $srumPath -PathType Leaf) -or [string]::IsNullOrWhiteSpace($preparedSoftware.PreparedHivePath)) {
        $missing = @()
        if (-not (Test-Path -LiteralPath $srumPath -PathType Leaf)) { $missing += 'SRUDB.dat' }
        if ([string]::IsNullOrWhiteSpace($preparedSoftware.PreparedHivePath)) { $missing += 'SOFTWARE hive' }
        return [pscustomobject]@{
            ModuleId = 'srum'
            Status = 'Skipped'
            SourcePath = $srumPath
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            PreparedHive = $preparedSoftware
            Message = "Unable to process SRUM because required source item(s) were missing: $($missing -join ', ')."
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-srumecmd'
    $renamedOutputs = @()
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{
            ToolId = 'zimmerman-srumecmd'
            SourcePath = $srumPath
            OutputDirectory = $outputDirectory
            Status = 'Failed'
            ExitCode = $null
            Message = 'SrumECmd is not configured.'
        }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourcePath = $srumPath
                OutputDirectory = $outputDirectory
                Status = 'Failed'
                ExitCode = $null
                Message = "SrumECmd is missing at: $toolPath"
            }
        }
        else {
            $processResult = Invoke-IbisProcessCapture `
                -FilePath $toolPath `
                -ArgumentList @('-f', $srumPath, '-r', $preparedSoftware.PreparedHivePath, '--csv', $outputDirectory) `
                -WorkingDirectory (Split-Path -Path $toolPath -Parent)

            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'SrumECmd.stderr.txt')) -Encoding UTF8
            }

            $renamedOutputs = @(Rename-IbisSrumECmdOutput -OutputDirectory $outputDirectory -Hostname $safeHost)
            $outputFiles = @(Get-ChildItem -LiteralPath $outputDirectory -File -Force -ErrorAction SilentlyContinue)
            $status = 'Completed'
            $message = 'SrumECmd completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "SrumECmd exited with code $($processResult.ExitCode)."
            }
            elseif ($outputFiles.Count -eq 0) {
                $status = 'Completed With Warnings'
                $message = 'SrumECmd completed, but no output files were found.'
            }

            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourcePath = $srumPath
                OutputDirectory = $outputDirectory
                Status = $status
                ExitCode = $processResult.ExitCode
                CommandLine = $processResult.CommandLine
                RenamedOutputs = @($renamedOutputs)
                Message = $message
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'SRUM.json')
    $payload = [pscustomobject]@{
        ModuleId = 'srum'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        SourcePath = $srumPath
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        PreparedHive = $preparedSoftware
        ToolResults = @($toolResult)
        RenamedOutputs = @($renamedOutputs)
    }
    $payload | ConvertTo-Json -Depth 10 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'SRUM processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = 'SrumECmd failed. See SRUM summary JSON for details.'
    }
    elseif ($toolResult.Status -match 'Warnings' -or $preparedSoftware.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = 'SRUM processing completed with warning(s). See summary JSON for details.'
    }

    [pscustomobject]@{
        ModuleId = 'srum'
        Status = $status
        SourcePath = $srumPath
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        PreparedHive = $preparedSoftware
        Message = $message
    }
}

function Rename-IbisSrumECmdOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        return @()
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $renamed = @()
    $files = @(Get-ChildItem -LiteralPath $OutputDirectory -File -Force -ErrorAction SilentlyContinue)
    foreach ($file in $files) {
        $regexMatch = [regex]::Match($file.Name, '^\d+_SrumECmd_(.+)$')
        if ($regexMatch.Success) {
            $newName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'SrumECmd-{0}' -ArgumentList @($regexMatch.Groups[1].Value)
            $newPath = Join-Path $file.DirectoryName $newName
            Move-Item -LiteralPath $file.FullName -Destination $newPath -Force
            $renamed += [pscustomobject]@{
                OriginalPath = $file.FullName
                NewPath = $newPath
            }
        }
    }

    $renamed
}

function Get-IbisUserProfile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $usersRoot = Join-Path $SourceRoot 'Users'
    if (-not (Test-Path -LiteralPath $usersRoot -PathType Container)) {
        return @()
    }

    Get-ChildItem -LiteralPath $usersRoot -Directory -Force -ErrorAction SilentlyContinue | ForEach-Object {
        [pscustomobject]@{
            UserName = $_.Name
            ProfilePath = $_.FullName
            NtUserPath = Join-Path $_.FullName 'NTUSER.dat'
            UsrClassPath = Join-Path $_.FullName 'AppData\Local\Microsoft\Windows\UsrClass.dat'
            RecentPath = Join-Path $_.FullName 'AppData\Roaming\Microsoft\Windows\Recent'
            PSReadLinePath = Join-Path $_.FullName 'AppData\Roaming\Microsoft\Windows\PowerShell\PSReadLine'
        }
    }
}

function Get-IbisJumpListSourceFolder {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$RecentPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    # Always return both, present or not. A missing folder then shows up as its
    # own Skipped step, and one damaged folder cannot stop the other being read.
    @(
        [pscustomobject]@{
            Kind = 'Automatic'
            Artifact = 'JumpLists (Automatic)'
            SourceDirectory = [System.IO.Path]::Combine($RecentPath, 'AutomaticDestinations')
            OutputDirectory = [System.IO.Path]::Combine($OutputDirectory, 'AutomaticDestinations')
        },
        [pscustomobject]@{
            Kind = 'Custom'
            Artifact = 'JumpLists (Custom)'
            SourceDirectory = [System.IO.Path]::Combine($RecentPath, 'CustomDestinations')
            OutputDirectory = [System.IO.Path]::Combine($OutputDirectory, 'CustomDestinations')
        }
    )
}

function Get-IbisJlecmdArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    @('-d', $SourceDirectory, '--all', '--csv', $OutputDirectory, '--html', $OutputDirectory, '-q', '--fd')
}

function Invoke-IbisUserDirectoryTool {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$ToolId,

        [Parameter(Mandatory = $true)]
        [string]$SourceDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [string[]]$ArgumentList,

        [Parameter(Mandatory = $true)]
        [string]$Description,

        [string]$Hostname = 'HOST',

        [string]$UserName = 'User'
    )

    if (-not (Test-Path -LiteralPath $SourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ToolId = $ToolId
            Description = $Description
            UserName = $UserName
            Artifact = $Description
            Operation = 'Process source directory'
            SourceDirectory = $SourceDirectory
            OutputDirectory = $OutputDirectory
            Status = 'Skipped'
            ExitCode = $null
            Message = "$Description source directory was not found for user $UserName."
        }
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id $ToolId
    if ($null -eq $tool) {
        return [pscustomobject]@{
            ToolId = $ToolId
            Description = $Description
            UserName = $UserName
            Artifact = $Description
            Operation = 'Process source directory'
            SourceDirectory = $SourceDirectory
            OutputDirectory = $OutputDirectory
            Status = 'Failed'
            ExitCode = $null
            Message = "$Description tool is not configured for user $UserName."
        }
    }

    $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
    if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
        return [pscustomobject]@{
            ToolId = $tool.id
            Description = $Description
            UserName = $UserName
            Artifact = $Description
            Operation = 'Process source directory'
            SourceDirectory = $SourceDirectory
            OutputDirectory = $OutputDirectory
            Status = 'Failed'
            ExitCode = $null
            Message = "$Description tool is missing at: $toolPath for user $UserName."
        }
    }

    $beforeOutputFiles = @(Get-ChildItem -LiteralPath $OutputDirectory -File -Recurse -Force -ErrorAction SilentlyContinue)
    $result = Invoke-IbisProcessCapture `
        -FilePath $toolPath `
        -ArgumentList $ArgumentList `
        -WorkingDirectory (Split-Path -Path $toolPath -Parent)
    # Diagnostics belong under _Working, not among the analyst's results, and the
    # Eric Zimmerman tools report parse problems on stdout rather than stderr, so
    # saving stderr alone left nothing to read when JLECmd exited 1.
    $savedOutput = @()
    if ($result.ExitCode -ne 0) {
        $savedOutput = @(Save-IbisToolOutputForFailure `
            -WorkingDirectory (Join-Path $OutputDirectory '_Working') `
            -BaseFileName (($Description -replace '[\\/:*?"<>| ]', '_')) `
            -ProcessResult $result)
    }

    $renamedOutputs = @(Rename-IbisUserArtifactToolOutput -OutputDirectory $OutputDirectory -Hostname $Hostname -UserName $UserName -ToolName $Description)
    $afterOutputFiles = @(Get-ChildItem -LiteralPath $OutputDirectory -File -Recurse -Force -ErrorAction SilentlyContinue)
    $status = 'Completed'
    $message = "$Description completed."
    if ($result.ExitCode -ne 0) {
        $status = 'Failed'
        $message = if (Test-IbisProcessCrashed -ExitCode $result.ExitCode) {
            '{0} crashed: {1}.' -f $Description, (Format-IbisProcessExitCode -ExitCode $result.ExitCode)
        }
        else {
            '{0} exited with {1}.' -f $Description, (Format-IbisProcessExitCode -ExitCode $result.ExitCode)
        }
        if ($savedOutput.Count -gt 0) {
            $message = '{0} Tool output saved to {1}.' -f $message, ($savedOutput -join ', ')
        }
    }
    elseif ($afterOutputFiles.Count -le $beforeOutputFiles.Count) {
        $status = 'Completed With Warnings'
        $message = "$Description completed, but no new output files were found."
    }

    [pscustomobject]@{
        ToolId = $tool.id
        Description = $Description
        UserName = $UserName
        Artifact = $Description
        Operation = 'Process source directory'
        SourceDirectory = $SourceDirectory
        OutputDirectory = $OutputDirectory
        Status = $status
        ExitCode = $result.ExitCode
        ExitDescription = (Format-IbisProcessExitCode -ExitCode $result.ExitCode)
        Crashed = (Test-IbisProcessCrashed -ExitCode $result.ExitCode)
        CommandLine = $result.CommandLine
        RenamedOutputs = $renamedOutputs
        SavedOutput = $savedOutput
        Message = $message
    }
}

function Rename-IbisUserArtifactToolOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$UserName,

        [Parameter(Mandatory = $true)]
        [string]$ToolName
    )

    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        return @()
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $safeUserName = ConvertTo-IbisSafeFileName -Value $UserName -DefaultValue 'User'
    $safeToolName = ConvertTo-IbisSafeFileName -Value $ToolName -DefaultValue 'Tool'
    $renamed = @()

    $children = @(Get-ChildItem -LiteralPath $OutputDirectory -Force -ErrorAction SilentlyContinue)
    foreach ($child in $children) {
        $newName = $null
        if ($safeToolName -eq 'JLECmd' -and $child.Name -match '^\d+_(.+)$') {
            $newName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format '{0}-{1}-{2}' -ArgumentList @($safeUserName, $safeToolName, $Matches[1])
        }
        elseif ($safeToolName -eq 'LECmd' -and $child.Name -match '^\d+_LECmd_(.+)$') {
            $newName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format '{0}-{1}-{2}' -ArgumentList @($safeUserName, $safeToolName, $Matches[1])
        }
        elseif ($safeToolName -eq 'SBECmd' -and $child.Name -match '^(.+?)_(NTUSER|UsrClass)(.*)$') {
            $newName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format '{0}-{1}-{2}{3}' -ArgumentList @($safeUserName, $safeToolName, $Matches[2], $Matches[3])
        }

        if (-not [string]::IsNullOrWhiteSpace($newName) -and $newName -ne $child.Name) {
            $newPath = Join-Path $OutputDirectory $newName
            Move-Item -LiteralPath $child.FullName -Destination $newPath -Force
            $renamed += [pscustomobject]@{
                OriginalPath = $child.FullName
                NewPath = $newPath
            }
        }
    }

    $renamed
}

function Copy-IbisPSReadLineHistory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [string]$Hostname = 'HOST',

        [string]$UserName = 'User'
    )

    if (-not (Test-Path -LiteralPath $SourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ToolId = 'psreadline'
            Description = 'PSReadLine'
            UserName = $UserName
            Artifact = 'PSReadLine'
            Operation = 'Copy history'
            SourceDirectory = $SourceDirectory
            OutputDirectory = $OutputDirectory
            Status = 'Skipped'
            CopiedItemCount = 0
            Message = "PSReadLine source directory was not found for user $UserName."
        }
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $safeUserName = ConvertTo-IbisSafeFileName -Value $UserName -DefaultValue 'User'
    $copiedItems = @()
    $sourceFiles = @(Get-ChildItem -LiteralPath $SourceDirectory -File -Force -ErrorAction SilentlyContinue)
    foreach ($sourceFile in $sourceFiles) {
        $destinationName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format '{0}-PSReadLine-{1}' -ArgumentList @($safeUserName, $sourceFile.Name)
        $destinationPath = Join-Path $OutputDirectory $destinationName
        Copy-Item -LiteralPath $sourceFile.FullName -Destination $destinationPath -Force
        $copiedItems += Get-Item -LiteralPath $destinationPath -Force
    }

    $sourceDirectories = @(Get-ChildItem -LiteralPath $SourceDirectory -Directory -Force -ErrorAction SilentlyContinue)
    foreach ($sourceChildDirectory in $sourceDirectories) {
        Copy-Item -LiteralPath $sourceChildDirectory.FullName -Destination $OutputDirectory -Recurse -Force
        $copiedItems += Get-ChildItem -LiteralPath (Join-Path $OutputDirectory $sourceChildDirectory.Name) -Recurse -Force -ErrorAction SilentlyContinue
    }

    $status = 'Completed'
    $message = 'PSReadLine history copied.'
    if ($copiedItems.Count -eq 0) {
        $status = 'Completed With Warnings'
        $message = 'PSReadLine source was copied, but no files were found in the destination.'
    }

    [pscustomobject]@{
        ToolId = 'psreadline'
        Description = 'PSReadLine'
        UserName = $UserName
        Artifact = 'PSReadLine'
        Operation = 'Copy history'
        SourceDirectory = $SourceDirectory
        OutputDirectory = $OutputDirectory
        DestinationDirectory = $OutputDirectory
        Status = $status
        CopiedItemCount = $copiedItems.Count
        Message = $message
    }
}

function New-IbisUserArtifactIssue {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserName,

        [Parameter(Mandatory = $true)]
        [string]$Artifact,

        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [Parameter(Mandatory = $true)]
        [ValidateSet('Failed', 'Skipped')]
        [string]$Status,

        [Parameter(Mandatory = $true)]
        [string]$Message,

        [string]$ToolId,

        [string]$Description,

        [string]$SourcePath,

        [string]$SourceDirectory,

        [string]$OutputPath,

        [string]$OutputDirectory
    )

    if ([string]::IsNullOrWhiteSpace($ToolId)) {
        $ToolId = (@($UserName, $Artifact, $Operation) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }) -join '/'
    }
    if ([string]::IsNullOrWhiteSpace($Description)) {
        $Description = $Operation
    }

    [pscustomobject]@{
        ToolId = $ToolId
        Description = $Description
        UserName = $UserName
        Artifact = $Artifact
        Operation = $Operation
        SourcePath = $SourcePath
        SourceDirectory = $SourceDirectory
        OutputPath = $OutputPath
        OutputDirectory = $OutputDirectory
        Status = $Status
        ExitCode = $null
        Message = $Message
    }
}

function Add-IbisUserArtifactResultContext {
    [CmdletBinding()]
    param(
        [object]$Result,

        [string]$ToolId,

        [string]$Description,

        [Parameter(Mandatory = $true)]
        [string]$UserName,

        [Parameter(Mandatory = $true)]
        [string]$Artifact,

        [Parameter(Mandatory = $true)]
        [string]$Operation
    )

    foreach ($item in @($Result)) {
        if ($null -eq $item -or $item -is [string]) {
            continue
        }

        $propertyNames = @($item.PSObject.Properties.Name)
        if (-not [string]::IsNullOrWhiteSpace($ToolId) -and -not ($propertyNames -contains 'ToolId')) {
            $item | Add-Member -NotePropertyName ToolId -NotePropertyValue $ToolId
        }
        if (-not [string]::IsNullOrWhiteSpace($Description) -and -not ($propertyNames -contains 'Description')) {
            $item | Add-Member -NotePropertyName Description -NotePropertyValue $Description
        }
        if (-not ($propertyNames -contains 'UserName')) {
            $item | Add-Member -NotePropertyName UserName -NotePropertyValue $UserName
        }
        if (-not ($propertyNames -contains 'Artifact')) {
            $item | Add-Member -NotePropertyName Artifact -NotePropertyValue $Artifact
        }
        if (-not ($propertyNames -contains 'Operation')) {
            $item | Add-Member -NotePropertyName Operation -NotePropertyValue $Operation
        }
    }

    $Result
}

function Write-IbisUserArtifactProgressResult {
    [CmdletBinding()]
    param(
        [object]$Result,

        [string]$ProgressPath,

        [int]$ProgressIndex = 0,

        [int]$ProgressTotal = 0
    )

    if ([string]::IsNullOrWhiteSpace($ProgressPath) -or $null -eq $Result) {
        return
    }

    foreach ($item in @($Result)) {
        if ($null -eq $item -or $item -is [string]) {
            continue
        }

        $userName = [string]$item.UserName
        $artifact = [string]$item.Artifact
        $operation = [string]$item.Operation
        $status = [string]$item.Status
        $message = [string]$item.Message
        if ([string]::IsNullOrWhiteSpace($status)) {
            $status = 'Info'
        }
        if ([string]::IsNullOrWhiteSpace($message)) {
            $message = 'No message was provided.'
        }

        $context = @($userName, $artifact, $operation) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }
        $stage = 'User artefact'
        if ($context.Count -gt 0) {
            $stage = $context -join ' / '
        }

        Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'user-artifacts' -ToolName 'User artefacts' -Stage $stage -Message "${stage}: ${status} - ${message}" -Index $ProgressIndex -Total $ProgressTotal -Status $status

        if (-not [string]::IsNullOrWhiteSpace([string]$item.CommandLine)) {
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'user-artifacts' -ToolName 'User artefacts' -Stage 'Command line hint' -Message "${stage}: $($item.CommandLine)" -Index $ProgressIndex -Total $ProgressTotal -Status 'Info'
        }

        foreach ($renamedOutput in @($item.RenamedOutputs)) {
            if ($null -eq $renamedOutput) {
                continue
            }
            $originalPath = [string]$renamedOutput.OriginalPath
            $newPath = [string]$renamedOutput.NewPath
            if (-not [string]::IsNullOrWhiteSpace($originalPath) -and -not [string]::IsNullOrWhiteSpace($newPath)) {
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'user-artifacts' -ToolName 'User artefacts' -Stage 'File operation' -Message "${stage}: File moved/renamed: $originalPath -> $newPath" -Index $ProgressIndex -Total $ProgressTotal -Status 'Audit'
            }
        }
    }
}

function Invoke-IbisUserArtifactStep {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock,

        [Parameter(Mandatory = $true)]
        [string]$UserName,

        [Parameter(Mandatory = $true)]
        [string]$Artifact,

        [Parameter(Mandatory = $true)]
        [string]$Operation,

        [string]$ToolId,

        [string]$Description,

        [string]$SourcePath,

        [string]$SourceDirectory,

        [string]$OutputPath,

        [string]$OutputDirectory,

        [string]$ProgressPath,

        [int]$ProgressIndex = 0,

        [int]$ProgressTotal = 0
    )

    try {
        $result = & $ScriptBlock
        if ($null -eq $result) {
            $missingResult = New-IbisUserArtifactIssue -UserName $UserName -Artifact $Artifact -Operation $Operation -Status 'Failed' -ToolId $ToolId -Description $Description -SourcePath $SourcePath -SourceDirectory $SourceDirectory -OutputPath $OutputPath -OutputDirectory $OutputDirectory -Message "$Operation returned no result for user $UserName."
            Write-IbisUserArtifactProgressResult -Result $missingResult -ProgressPath $ProgressPath -ProgressIndex $ProgressIndex -ProgressTotal $ProgressTotal
            return $missingResult
        }

        $result = Add-IbisUserArtifactResultContext -Result $result -ToolId $ToolId -Description $Description -UserName $UserName -Artifact $Artifact -Operation $Operation
        Write-IbisUserArtifactProgressResult -Result $result -ProgressPath $ProgressPath -ProgressIndex $ProgressIndex -ProgressTotal $ProgressTotal
        $result
    }
    catch {
        $failure = New-IbisUserArtifactIssue -UserName $UserName -Artifact $Artifact -Operation $Operation -Status 'Failed' -ToolId $ToolId -Description $Description -SourcePath $SourcePath -SourceDirectory $SourceDirectory -OutputPath $OutputPath -OutputDirectory $OutputDirectory -Message "$Operation failed for user $UserName ($Artifact): $($_.Exception.Message)"
        Write-IbisUserArtifactProgressResult -Result $failure -ProgressPath $ProgressPath -ProgressIndex $ProgressIndex -ProgressTotal $ProgressTotal
        $failure
    }
}

function Invoke-IbisUserArtifacts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST',

        [string]$ProgressPath,

        [int]$ProgressIndex = 0,

        [int]$ProgressTotal = 0
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'Users'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $profiles = @(Get-IbisUserProfile -SourceRoot $SourceRoot)
    $progressSplat = @{
        ProgressPath = $ProgressPath
        ProgressIndex = $ProgressIndex
        ProgressTotal = $ProgressTotal
    }
    if ($profiles.Count -eq 0) {
        return [pscustomobject]@{
            ModuleId = 'user-artifacts'
            Status = 'Skipped'
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            UserCount = 0
            Message = 'No user profile directories were found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $userResults = @()
    foreach ($profile in $profiles) {
        $safeUserName = ConvertTo-IbisSafeFileName -Value $profile.UserName -DefaultValue 'User'
        $userOutputDirectory = Join-Path $outputDirectory $safeUserName

        $preparedHives = @()
        $toolResults = @()
        $psReadLineResult = $null

        try {
            if (-not (Test-Path -LiteralPath $userOutputDirectory)) {
                New-Item -ItemType Directory -Path $userOutputDirectory -Force -ErrorAction Stop | Out-Null
            }
        }
        catch {
            $issue = New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'Profile' -Operation 'Create user output directory' -Status 'Failed' -ToolId "$safeUserName/Profile/Create output directory" -Description 'Create user output directory' -SourceDirectory $profile.ProfilePath -OutputDirectory $userOutputDirectory -Message "Unable to create user output directory for ${safeUserName}: $($_.Exception.Message)"
            $toolResults += $issue
            Write-IbisUserArtifactProgressResult -Result $issue @progressSplat
            $userResults += [pscustomobject]@{
                UserName = $profile.UserName
                ProfilePath = $profile.ProfilePath
                OutputDirectory = $userOutputDirectory
                PreparedHives = $preparedHives
                ToolResults = $toolResults
                PSReadLine = $psReadLineResult
            }
            continue
        }

        if (Test-Path -LiteralPath $profile.NtUserPath -PathType Leaf) {
            $ntUser = Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'Prepare hive' -ToolId "$safeUserName/NTUSER/Prepare hive" -Description 'Prepare NTUSER.dat' -SourcePath $profile.NtUserPath -OutputDirectory $workingsDirectory -ScriptBlock {
                Invoke-IbisPrepareRegistryHiveFile `
                    -ToolsRoot $ToolsRoot `
                    -ToolDefinitions $ToolDefinitions `
                    -SourceHivePath $profile.NtUserPath `
                    -OutputRoot $OutputRoot `
                    -Hostname $safeHost `
                    -HiveName 'NTUSER.dat' `
                    -CacheGroup 'Users' `
                    -CacheKey ($safeUserName + '-NTUSER')
            }
            $preparedHives += $ntUser

            if ($ntUser.Status -eq 'Failed' -or [string]::IsNullOrWhiteSpace($ntUser.PreparedHivePath)) {
                $skipMessage = 'NTUSER.dat could not be prepared, so dependent RegRipper operations were skipped.'
                $ntUserSkips = @(
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper all' -Status 'Skipped' -ToolId "$safeUserName/NTUSER/RegRipper all" -Description 'RegRipper NTUSER all' -SourcePath $profile.NtUserPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper timeline' -Status 'Skipped' -ToolId "$safeUserName/NTUSER/RegRipper timeline" -Description 'RegRipper NTUSER timeline' -SourcePath $profile.NtUserPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper run plugin' -Status 'Skipped' -ToolId "$safeUserName/NTUSER/RegRipper run" -Description 'RegRipper NTUSER run plugin' -SourcePath $profile.NtUserPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper userassist plugin' -Status 'Skipped' -ToolId "$safeUserName/NTUSER/RegRipper userassist" -Description 'RegRipper NTUSER userassist plugin' -SourcePath $profile.NtUserPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                )
                $toolResults += $ntUserSkips
                Write-IbisUserArtifactProgressResult -Result $ntUserSkips @progressSplat
            }
            else {
                $ntUserAllOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-NTUSER.txt' -ArgumentList @($safeUserName))
                $ntUserTimelineOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-NTUSER-TLN.txt' -ArgumentList @($safeUserName))
                $ntUserRunOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-NTUSER-Run-AutoStart.txt' -ArgumentList @($safeUserName))
                $ntUserUserAssistOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-NTUSER-UserAssist.txt' -ArgumentList @($safeUserName))

                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper all' -ToolId "$safeUserName/NTUSER/RegRipper all" -Description 'RegRipper NTUSER all' -SourcePath $ntUser.PreparedHivePath -OutputPath $ntUserAllOutput -ScriptBlock {
                    Invoke-IbisRegRipperHiveMode -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $ntUser.PreparedHivePath -Mode 'All' -OutputPath $ntUserAllOutput
                }
                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper timeline' -ToolId "$safeUserName/NTUSER/RegRipper timeline" -Description 'RegRipper NTUSER timeline' -SourcePath $ntUser.PreparedHivePath -OutputPath $ntUserTimelineOutput -ScriptBlock {
                    Invoke-IbisRegRipperHiveMode -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $ntUser.PreparedHivePath -Mode 'Timeline' -OutputPath $ntUserTimelineOutput
                }
                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper run plugin' -ToolId "$safeUserName/NTUSER/RegRipper run" -Description 'RegRipper NTUSER run plugin' -SourcePath $ntUser.PreparedHivePath -OutputPath $ntUserRunOutput -ScriptBlock {
                    Invoke-IbisRegRipperPlugin -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $ntUser.PreparedHivePath -Plugin 'run' -OutputPath $ntUserRunOutput
                }
                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'RegRipper userassist plugin' -ToolId "$safeUserName/NTUSER/RegRipper userassist" -Description 'RegRipper NTUSER userassist plugin' -SourcePath $ntUser.PreparedHivePath -OutputPath $ntUserUserAssistOutput -ScriptBlock {
                    Invoke-IbisRegRipperPlugin -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $ntUser.PreparedHivePath -Plugin 'userassist' -OutputPath $ntUserUserAssistOutput
                }
            }
        }
        else {
            $issue = New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'NTUSER.dat' -Operation 'Prepare hive' -Status 'Skipped' -ToolId "$safeUserName/NTUSER/Prepare hive" -Description 'Prepare NTUSER.dat' -SourcePath $profile.NtUserPath -OutputDirectory $workingsDirectory -Message "NTUSER.dat was not found for user $safeUserName."
            $preparedHives += $issue
            Write-IbisUserArtifactProgressResult -Result $issue @progressSplat
        }

        if (Test-Path -LiteralPath $profile.UsrClassPath -PathType Leaf) {
            $usrClass = Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'Prepare hive' -ToolId "$safeUserName/UsrClass/Prepare hive" -Description 'Prepare UsrClass.dat' -SourcePath $profile.UsrClassPath -OutputDirectory $workingsDirectory -ScriptBlock {
                Invoke-IbisPrepareRegistryHiveFile `
                    -ToolsRoot $ToolsRoot `
                    -ToolDefinitions $ToolDefinitions `
                    -SourceHivePath $profile.UsrClassPath `
                    -OutputRoot $OutputRoot `
                    -Hostname $safeHost `
                    -HiveName 'UsrClass.dat' `
                    -CacheGroup 'Users' `
                    -CacheKey ($safeUserName + '-UsrClass')
            }
            $preparedHives += $usrClass

            if ($usrClass.Status -eq 'Failed' -or [string]::IsNullOrWhiteSpace($usrClass.PreparedHivePath)) {
                $skipMessage = 'UsrClass.dat could not be prepared, so dependent RegRipper operations were skipped.'
                $usrClassSkips = @(
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'RegRipper all' -Status 'Skipped' -ToolId "$safeUserName/UsrClass/RegRipper all" -Description 'RegRipper UsrClass all' -SourcePath $profile.UsrClassPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                    New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'RegRipper timeline' -Status 'Skipped' -ToolId "$safeUserName/UsrClass/RegRipper timeline" -Description 'RegRipper UsrClass timeline' -SourcePath $profile.UsrClassPath -OutputDirectory $userOutputDirectory -Message $skipMessage
                )
                $toolResults += $usrClassSkips
                Write-IbisUserArtifactProgressResult -Result $usrClassSkips @progressSplat
            }
            else {
                $usrClassAllOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-UsrClass.txt' -ArgumentList @($safeUserName))
                $usrClassTimelineOutput = Join-Path $userOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}-UsrClass-TLN.txt' -ArgumentList @($safeUserName))

                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'RegRipper all' -ToolId "$safeUserName/UsrClass/RegRipper all" -Description 'RegRipper UsrClass all' -SourcePath $usrClass.PreparedHivePath -OutputPath $usrClassAllOutput -ScriptBlock {
                    Invoke-IbisRegRipperHiveMode -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $usrClass.PreparedHivePath -Mode 'All' -OutputPath $usrClassAllOutput
                }
                $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'RegRipper timeline' -ToolId "$safeUserName/UsrClass/RegRipper timeline" -Description 'RegRipper UsrClass timeline' -SourcePath $usrClass.PreparedHivePath -OutputPath $usrClassTimelineOutput -ScriptBlock {
                    Invoke-IbisRegRipperHiveMode -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -HivePath $usrClass.PreparedHivePath -Mode 'Timeline' -OutputPath $usrClassTimelineOutput
                }
            }
        }
        else {
            $issue = New-IbisUserArtifactIssue -UserName $safeUserName -Artifact 'UsrClass.dat' -Operation 'Prepare hive' -Status 'Skipped' -ToolId "$safeUserName/UsrClass/Prepare hive" -Description 'Prepare UsrClass.dat' -SourcePath $profile.UsrClassPath -OutputDirectory $workingsDirectory -Message "UsrClass.dat was not found for user $safeUserName."
            $preparedHives += $issue
            Write-IbisUserArtifactProgressResult -Result $issue @progressSplat
        }

        $jumpListOutput = Join-Path $userOutputDirectory 'JumpLists'
        $recentLnkOutput = Join-Path $userOutputDirectory 'RecentLNKs'
        $shellBagOutput = Join-Path $userOutputDirectory 'ShellBags'
        # JLECmd 2026.10 hands every entry under Recent to its custom jump list
        # reader, including the AutomaticDestinations and CustomDestinations
        # folders themselves and desktop.ini. Those three always fail, so JLECmd
        # exits 1 on every profile even when each real jump list parsed. Point
        # it at the two jump list folders instead, one run each, and give each
        # run its own output folder so neither can overwrite the other's CSV.
        foreach ($jumpListFolder in @(Get-IbisJumpListSourceFolder -RecentPath $profile.RecentPath -OutputDirectory $jumpListOutput)) {
            $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact $jumpListFolder.Artifact -Operation 'Run JLECmd' -ToolId 'zimmerman-jlecmd' -Description 'JLECmd' -SourceDirectory $jumpListFolder.SourceDirectory -OutputDirectory $jumpListFolder.OutputDirectory -ScriptBlock {
                Invoke-IbisUserDirectoryTool -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -ToolId 'zimmerman-jlecmd' -SourceDirectory $jumpListFolder.SourceDirectory -OutputDirectory $jumpListFolder.OutputDirectory -ArgumentList (Get-IbisJlecmdArgumentList -SourceDirectory $jumpListFolder.SourceDirectory -OutputDirectory $jumpListFolder.OutputDirectory) -Description 'JLECmd' -Hostname $safeHost -UserName $safeUserName
            }
        }
        $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'RecentLNKs' -Operation 'Run LECmd' -ToolId 'zimmerman-lecmd' -Description 'LECmd' -SourceDirectory $profile.RecentPath -OutputDirectory $recentLnkOutput -ScriptBlock {
            Invoke-IbisUserDirectoryTool -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -ToolId 'zimmerman-lecmd' -SourceDirectory $profile.RecentPath -OutputDirectory $recentLnkOutput -ArgumentList @('-d', $profile.RecentPath, '--all', '--csv', $recentLnkOutput, '-q') -Description 'LECmd' -Hostname $safeHost -UserName $safeUserName
        }
        $toolResults += Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'ShellBags' -Operation 'Run SBECmd' -ToolId 'zimmerman-sbecmd' -Description 'SBECmd' -SourceDirectory $profile.ProfilePath -OutputDirectory $shellBagOutput -ScriptBlock {
            Invoke-IbisUserDirectoryTool -ToolsRoot $ToolsRoot -ToolDefinitions $ToolDefinitions -ToolId 'zimmerman-sbecmd' -SourceDirectory $profile.ProfilePath -OutputDirectory $shellBagOutput -ArgumentList @('-d', $profile.ProfilePath, '--csv', $shellBagOutput) -Description 'SBECmd' -Hostname $safeHost -UserName $safeUserName
        }

        $psReadLineOutput = Join-Path $userOutputDirectory 'PSReadLine'
        $psReadLineResult = Invoke-IbisUserArtifactStep @progressSplat -UserName $safeUserName -Artifact 'PSReadLine' -Operation 'Copy history' -ToolId 'psreadline' -Description 'PSReadLine' -SourceDirectory $profile.PSReadLinePath -OutputDirectory $psReadLineOutput -ScriptBlock {
            Copy-IbisPSReadLineHistory -SourceDirectory $profile.PSReadLinePath -OutputDirectory $psReadLineOutput -Hostname $safeHost -UserName $safeUserName
        }

        $userResults += [pscustomobject]@{
            UserName = $profile.UserName
            ProfilePath = $profile.ProfilePath
            OutputDirectory = $userOutputDirectory
            PreparedHives = $preparedHives
            ToolResults = $toolResults
            PSReadLine = $psReadLineResult
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'User-Artifacts.json')
    $payload = [pscustomobject]@{
        ModuleId = 'user-artifacts'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        Users = $userResults
    }
    $payload | ConvertTo-Json -Depth 12 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $toolResultsAll = @($userResults | ForEach-Object { $_.ToolResults })
    $preparedAll = @($userResults | ForEach-Object { $_.PreparedHives })
    $psReadLineAll = @($userResults | ForEach-Object { $_.PSReadLine } | Where-Object { $null -ne $_ })
    $allOperationResults = @($toolResultsAll + $preparedAll + $psReadLineAll)
    $failed = @($toolResultsAll | Where-Object { $_.Status -eq 'Failed' })
    $failed += @($preparedAll | Where-Object { $_.Status -eq 'Failed' })
    $failed += @($psReadLineAll | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($toolResultsAll | Where-Object { $_.Status -match 'Warnings' })
    $warnings += @($preparedAll | Where-Object { $_.Status -match 'Warnings' })
    $warnings += @($psReadLineAll | Where-Object { $_.Status -match 'Warnings' })
    $skipped = @($allOperationResults | Where-Object { $_.Status -eq 'Skipped' })
    $status = 'Completed'
    $message = "User artefact processing completed for $($profiles.Count) user profile(s)."
    if ($failed.Count -gt 0) {
        $status = 'Failed'
        $message = "$($failed.Count) user artefact operation(s) failed. See User Artifacts summary JSON for details."
    }
    elseif ($warnings.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = "User artefact processing completed with $($warnings.Count) warning(s). See summary JSON for details."
    }

    [pscustomobject]@{
        ModuleId = 'user-artifacts'
        Status = $status
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        UserCount = $profiles.Count
        Users = $userResults
        FailedItems = $failed
        SkippedItems = $skipped
        Message = $message
    }
}

function Get-IbisEventLogPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\System32\winevt\Logs')
}

function Get-IbisEventLogToolOutputDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$ToolFolder
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Join-Path $hostOutputRoot 'EventLogs') $ToolFolder
}

function Invoke-IbisEvtxECmdEventLogs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisEventLogPath -SourceRoot $SourceRoot
    $outputDirectory = Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'EvtxECmd'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $outputPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EvtxECmd-EventLogs-Output.csv')

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ModuleId = 'eventlogs'
            Status = 'Skipped'
            SourceDirectory = $sourceDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'Windows Event Log folder was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-evtxecmd'
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{
            ToolId = 'zimmerman-evtxecmd'
            SourceDirectory = $sourceDirectory
            OutputPath = $outputPath
            Status = 'Failed'
            ExitCode = $null
            Message = 'EvtxECmd is not configured.'
        }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourceDirectory = $sourceDirectory
                OutputPath = $outputPath
                Status = 'Failed'
                ExitCode = $null
                Message = "EvtxECmd is missing at: $toolPath"
            }
        }
        else {
            $processResult = Invoke-IbisProcessCapture `
                -FilePath $toolPath `
                -ArgumentList @('-d', $sourceDirectory, '--csv', $outputDirectory, '--csvf', (Split-Path -Path $outputPath -Leaf)) `
                -WorkingDirectory (Split-Path -Path $toolPath -Parent)
            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EvtxECmd.stderr.txt')) -Encoding UTF8
            }

            $status = 'Completed'
            $message = 'EvtxECmd completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "EvtxECmd exited with code $($processResult.ExitCode)."
            }
            elseif (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
                $status = 'Completed With Warnings'
                $message = 'EvtxECmd completed, but the expected CSV was not found.'
            }

            $toolResult = [pscustomobject]@{
                ToolId = $tool.id
                SourceDirectory = $sourceDirectory
                OutputPath = $outputPath
                Status = $status
                ExitCode = $processResult.ExitCode
                CommandLine = $processResult.CommandLine
                Message = $message
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EvtxECmd-EventLogs.json')
    $payload = [pscustomobject]@{
        ModuleId = 'eventlogs'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        SourceDirectory = $sourceDirectory
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        ToolResults = @($toolResult)
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Windows Event Log processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = 'EvtxECmd failed. See EventLogs summary JSON for details.'
    }
    elseif ($toolResult.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = 'Windows Event Log processing completed with warning(s). See summary JSON for details.'
    }

    [pscustomobject]@{
        ModuleId = 'eventlogs'
        Status = $status
        SourceDirectory = $sourceDirectory
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Get-IbisEvtxECmdCsvPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'EvtxECmd') (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'EvtxECmd-EventLogs-Output.csv')
}

function Get-IbisDuckDbEventLogQueryDefinition {
    [CmdletBinding()]
    param(
        [string]$ProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = Split-Path -Path $PSScriptRoot -Parent
    }

    $queryRoot = Join-Path $ProjectRoot 'queries\eventlogs'
    @(
        [pscustomobject]@{
            Id = 'time-span'
            Name = 'Event log time span'
            QueryPath = Join-Path $queryRoot 'time-span.sql'
            OutputFileNameFormat = 'DuckDB-Event-Log-Time-Span-Info.csv'
        }
        [pscustomobject]@{
            Id = 'logons'
            Name = 'Event log user-session activity'
            QueryPath = Join-Path $queryRoot 'logons.sql'
            OutputFileNameFormat = 'DuckDB-Event-Log-User-Logons.csv'
        }
        [pscustomobject]@{
            Id = 'outbound-rdp'
            Name = 'Event log outbound RDP'
            QueryPath = Join-Path $queryRoot 'outbound-rdp.sql'
            OutputFileNameFormat = 'DuckDB-Event-Log-Outbound-RDP.csv'
        }
    )
}

function ConvertTo-IbisDuckDbSqlLiteral {
    [CmdletBinding()]
    param(
        [string]$Value
    )

    if ($null -eq $Value) {
        return ''
    }

    $Value.Replace("'", "''")
}

function Expand-IbisDuckDbSqlTemplate {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TemplatePath,

        [Parameter(Mandatory = $true)]
        [string]$InputCsvPath,

        [Parameter(Mandatory = $true)]
        [string]$OutputCsvPath
    )

    $template = Get-Content -LiteralPath $TemplatePath -Raw
    $template = $template.Replace('{{INPUT_CSV}}', (ConvertTo-IbisDuckDbSqlLiteral -Value $InputCsvPath))
    $template.Replace('{{OUTPUT_CSV}}', (ConvertTo-IbisDuckDbSqlLiteral -Value $OutputCsvPath))
}

function Invoke-IbisDuckDbEventLogSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST',

        [string]$ProjectRoot
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'DuckDB'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $evtxCsvPath = Get-IbisEvtxECmdCsvPath -OutputRoot $OutputRoot -Hostname $safeHost

    if (-not (Test-Path -LiteralPath $evtxCsvPath -PathType Leaf)) {
        return [pscustomobject]@{
            ModuleId = 'duckdb-eventlogs'
            Status = 'Skipped'
            EvtxECmdCsvPath = $evtxCsvPath
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'DuckDB event log summaries skipped because EvtxECmd CSV output was not available. Run Windows Event Logs first.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'duckdb'
    $queryDefinitions = @(Get-IbisDuckDbEventLogQueryDefinition -ProjectRoot $ProjectRoot)
    $toolResults = @()
    $runToken = [System.Guid]::NewGuid().ToString('N')
    if ($null -eq $tool) {
        $toolResults += [pscustomobject]@{ ToolId = 'duckdb'; QueryId = 'all'; InputPath = $evtxCsvPath; Status = 'Failed'; ExitCode = $null; Message = 'DuckDB CLI is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResults += [pscustomobject]@{ ToolId = $tool.id; QueryId = 'all'; InputPath = $evtxCsvPath; Status = 'Failed'; ExitCode = $null; Message = "DuckDB CLI is missing at: $toolPath" }
        }
        else {
            foreach ($queryDefinition in $queryDefinitions) {
                $outputPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix $queryDefinition.OutputFileNameFormat)
                $renderedSqlPath = Join-Path $workingsDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'DuckDB-{0}.sql' -ArgumentList @($queryDefinition.Id))
                $stagedOutputPath = Join-Path $workingsDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'DuckDB-{0}-{1}.staged.csv' -ArgumentList @($queryDefinition.Id, $runToken))
                if (-not (Test-Path -LiteralPath $queryDefinition.QueryPath -PathType Leaf)) {
                    $toolResults += [pscustomobject]@{ ToolId = $tool.id; QueryId = $queryDefinition.Id; QueryPath = $queryDefinition.QueryPath; OutputPath = $outputPath; StagedOutputPath = $null; Published = $false; RenderedSqlPath = $null; Status = 'Failed'; ExitCode = $null; Message = "DuckDB SQL template was not found: $($queryDefinition.QueryPath)" }
                    continue
                }

                $sql = Expand-IbisDuckDbSqlTemplate -TemplatePath $queryDefinition.QueryPath -InputCsvPath $evtxCsvPath -OutputCsvPath $stagedOutputPath
                $sql | Out-File -LiteralPath $renderedSqlPath -Encoding UTF8
                $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList @('-c', $sql) -WorkingDirectory (Split-Path -Path $toolPath -Parent)
                $published = $false
                $publishError = $null
                if ($processResult.ExitCode -eq 0 -and (Test-Path -LiteralPath $stagedOutputPath -PathType Leaf)) {
                    try {
                        Move-Item -LiteralPath $stagedOutputPath -Destination $outputPath -Force -ErrorAction Stop
                        $published = $true
                    }
                    catch {
                        $publishError = $_.Exception.Message
                    }
                }
                if ($processResult.ExitCode -ne 0) {
                    $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'DuckDB-{0}.stderr.txt' -ArgumentList @($queryDefinition.Id))) -Encoding UTF8
                }
                elseif (-not [string]::IsNullOrWhiteSpace($publishError)) {
                    $publishError | Out-File -LiteralPath (Join-Path $workingsDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'DuckDB-{0}.stderr.txt' -ArgumentList @($queryDefinition.Id))) -Encoding UTF8
                }

                $status = 'Completed'
                $message = "$($queryDefinition.Name) completed."
                if ($processResult.ExitCode -ne 0) {
                    $status = 'Failed'
                    $message = "$($queryDefinition.Name) exited with code $($processResult.ExitCode); any previous final output was preserved."
                }
                elseif (-not [string]::IsNullOrWhiteSpace($publishError)) {
                    $status = 'Failed'
                    $message = "$($queryDefinition.Name) completed, but its staged output could not be published: $publishError"
                }
                elseif (-not $published) {
                    $status = 'Completed With Warnings'
                    $message = "$($queryDefinition.Name) completed, but the expected staged CSV was not found; any previous final output was preserved."
                }

                $toolResults += [pscustomobject]@{
                    ToolId = $tool.id
                    QueryId = $queryDefinition.Id
                    QueryPath = $queryDefinition.QueryPath
                    InputPath = $evtxCsvPath
                    OutputPath = $outputPath
                    StagedOutputPath = $stagedOutputPath
                    Published = $published
                    RenderedSqlPath = $renderedSqlPath
                    Status = $status
                    ExitCode = $processResult.ExitCode
                    CommandLine = $processResult.CommandLine
                    Message = $message
                }
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'DuckDB-EventLogs.json')
    $payload = [pscustomobject]@{
        ModuleId = 'duckdb-eventlogs'
        Created = (Get-Date).ToString('s')
        EvtxECmdCsvPath = $evtxCsvPath
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        QueryDefinitions = $queryDefinitions
        ToolResults = $toolResults
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $failed = @($toolResults | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($toolResults | Where-Object { $_.Status -match 'Warnings' })
    $status = 'Completed'
    $message = 'DuckDB event log summaries completed.'
    if ($failed.Count -gt 0) { $status = 'Failed'; $message = "$($failed.Count) DuckDB event log summarisation operation(s) failed. See summary JSON for details." }
    elseif ($warnings.Count -gt 0) { $status = 'Completed With Warnings'; $message = "DuckDB event log summaries completed with $($warnings.Count) warning(s). See summary JSON for details." }

    [pscustomobject]@{
        ModuleId = 'duckdb-eventlogs'
        Status = $status
        EvtxECmdCsvPath = $evtxCsvPath
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Move-IbisExistingDirectoryToBackup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$DirectoryPath,

        [Parameter(Mandatory = $true)]
        [string]$BackupRoot
    )

    if (-not (Test-Path -LiteralPath $DirectoryPath -PathType Container)) {
        return $null
    }

    if (-not (Test-Path -LiteralPath $BackupRoot)) {
        New-Item -ItemType Directory -Path $BackupRoot -Force | Out-Null
    }

    $backupPath = Join-Path $BackupRoot ((Split-Path -Path $DirectoryPath -Leaf) + '-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Move-Item -LiteralPath $DirectoryPath -Destination $backupPath -Force
    $backupPath
}

function Get-IbisHayabusaCapability {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$HayabusaPath,

        [string]$HelpText
    )

    # Hayabusa 4.0.0 merged csv-timeline and json-timeline into dfir-timeline and
    # dropped the old names entirely. Ibis supports both eras, so ask the installed
    # executable which commands it has rather than assuming a version.
    if ([string]::IsNullOrWhiteSpace($HelpText)) {
        try {
            $helpResult = Invoke-IbisProcessCapture -FilePath $HayabusaPath -ArgumentList @('help') -WorkingDirectory (Split-Path -Path $HayabusaPath -Parent) -TimeoutSeconds 120
            $HelpText = ($helpResult.StandardOutput, $helpResult.StandardError) -join [Environment]::NewLine
        }
        catch {
            $HelpText = ''
        }
    }

    $version = $null
    $versionMatch = [regex]::Match($HelpText, 'Hayabusa\s+v(\d+(?:\.\d+)*)')
    if ($versionMatch.Success) {
        $version = $versionMatch.Groups[1].Value
    }

    if ($HelpText -match '(?m)^\s*dfir-timeline\b') {
        $timelineCommand = 'dfir-timeline'
        $detectionMethod = 'Found dfir-timeline in the command list'
    }
    elseif ($HelpText -match '(?m)^\s*csv-timeline\b') {
        $timelineCommand = 'csv-timeline'
        $detectionMethod = 'Found csv-timeline in the command list'
    }
    else {
        # Ibis installs whatever the latest release is, so assume the current layout
        # when the help output cannot be read.
        $timelineCommand = 'dfir-timeline'
        $detectionMethod = 'Assumed current layout because the command list could not be read'
    }

    [pscustomobject]@{
        HayabusaPath = $HayabusaPath
        Version = $version
        TimelineCommand = $timelineCommand
        UsesOutputType = ($timelineCommand -eq 'dfir-timeline')
        DetectionMethod = $detectionMethod
    }
}

function Format-IbisProcessExitCode {
    [CmdletBinding()]
    param(
        [AllowNull()]
        $ExitCode
    )

    if ($null -eq $ExitCode) {
        return 'no exit code'
    }

    $code = [int]$ExitCode
    if ($code -ge 0) {
        return "code $code"
    }

    # A negative exit code is an unhandled Windows exception, not a tool saying
    # no. Reporting the raw number as if the tool chose it sends the analyst
    # looking for an option they got wrong, when the tool actually died.
    $unsigned = [uint32]('0x{0:X8}' -f $code)
    $hex = '0x{0:X8}' -f $unsigned
    $named = switch ($hex) {
        '0xC0000005' { 'access violation' }
        '0xC000001D' { 'illegal instruction' }
        '0xC0000025' { 'non-continuable exception' }
        '0xC000013A' { 'stopped by Ctrl+C' }
        '0xC0000374' { 'heap corruption' }
        '0xC00000FD' { 'stack overflow' }
        '0xC0000409' { 'stack buffer overrun' }
        '0xC0000017' { 'out of memory' }
        default { $null }
    }

    if ($named) {
        return "crash $hex ($named)"
    }

    "crash $hex"
}

function Test-IbisProcessCrashed {
    [CmdletBinding()]
    param(
        [AllowNull()]
        $ExitCode
    )

    if ($null -eq $ExitCode) {
        return $false
    }

    [bool]([int]$ExitCode -lt 0)
}

function Save-IbisToolOutputForFailure {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkingDirectory,

        [Parameter(Mandatory = $true)]
        [string]$BaseFileName,

        $ProcessResult
    )

    # A tool that dies often says why on stdout rather than stderr, and a tool
    # that crashes may say nothing at all. Keep whichever streams have text so
    # the next question can be answered from the output folder.
    $saved = @()
    if ($null -eq $ProcessResult) {
        return $saved
    }

    try {
        if (-not (Test-Path -LiteralPath $WorkingDirectory)) {
            New-Item -ItemType Directory -Path $WorkingDirectory -Force | Out-Null
        }

        foreach ($stream in @(
            [pscustomobject]@{ Suffix = 'stderr'; Text = $ProcessResult.StandardError },
            [pscustomobject]@{ Suffix = 'stdout'; Text = $ProcessResult.StandardOutput }
        )) {
            if ([string]::IsNullOrWhiteSpace($stream.Text)) {
                continue
            }

            $path = Join-Path $WorkingDirectory ('{0}.{1}.txt' -f $BaseFileName, $stream.Suffix)
            $stream.Text | Out-File -LiteralPath $path -Encoding UTF8
            $saved += $path
        }
    }
    catch {
        # Losing the diagnostic copy must not turn into a second failure.
    }

    $saved
}

function Get-IbisIncompleteHayabusaTimelineName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TimelinePath
    )

    # Keep the original name recognisable, and keep it off the .jsonl extension
    # so nothing picks it up as a timeline by pattern.
    $name = Split-Path -Path $TimelinePath -Leaf
    $stem = [System.IO.Path]::GetFileNameWithoutExtension($name)
    '{0}.incomplete.jsonl.txt' -f $stem
}

function Move-IbisIncompleteHayabusaTimeline {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$TimelinePath,

        [Parameter(Mandatory = $true)]
        [string]$WorkingDirectory
    )

    if (-not (Test-Path -LiteralPath $TimelinePath -PathType Leaf)) {
        return $null
    }

    try {
        if (-not (Test-Path -LiteralPath $WorkingDirectory)) {
            New-Item -ItemType Directory -Path $WorkingDirectory -Force | Out-Null
        }

        $destinationPath = Join-Path $WorkingDirectory (Get-IbisIncompleteHayabusaTimelineName -TimelinePath $TimelinePath)
        Move-Item -LiteralPath $TimelinePath -Destination $destinationPath -Force -ErrorAction Stop
        $destinationPath
    }
    catch {
        # If it cannot be moved it must stay where it is rather than be deleted;
        # the status and message still record that the run did not finish.
        $null
    }
}

function Get-IbisHayabusaTimelineArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Capability,

        [Parameter(Mandatory = $true)]
        [ValidateSet('csv', 'jsonl')]
        [string]$Format,

        [Parameter(Mandatory = $true)]
        [string]$SourceDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [string]$OutputProfile = 'super-verbose'
    )

    # -C overwrites an existing timeline. Without it Hayabusa refuses to write but
    # still exits 0, which would leave a stale file behind and look like success.
    #
    # The JSONL pass keeps Hayabusa's channel filter on, the same as the CSV pass.
    # -a (scan every evtx file) and -A (apply every rule to every channel) both
    # turn the filter off, so Hayabusa opens every log in the folder rather than
    # only the ones its rules read. On a real triage collection that made
    # Hayabusa 4.2.0 open Microsoft-Windows-Kernel-PnP%4Configuration.evtx,
    # request a single 10 GiB allocation, and abort with 0xC0000409, losing the
    # whole JSONL timeline Takajo depends on. Tested by hand on that collection:
    # with -A alone it still crashed on that file; with neither it finished.
    # The filter only skips logs no rule can match, so little is lost.
    #
    # -x (--recover-records, carve records from evtx slack space) is not passed
    # either. Hayabusa leaves it off by default and the CSV pass never used it.
    # It was not the cause of the crash above. Carving is a targeted recovery
    # step for cleared logs; run Hayabusa by hand with -x when a case needs it.
    if ($Capability.UsesOutputType) {
        if ($Format -eq 'csv') {
            return @('dfir-timeline', '-d', $SourceDirectory, '-t', 'csv', '--iso-8601', '-o', $OutputPath, '-w', '-C')
        }

        return @('dfir-timeline', '-d', $SourceDirectory, '-t', 'jsonl', '-U', '-w', '-p', $OutputProfile, '-o', $OutputPath, '-C')
    }

    # Hayabusa 3.x and earlier: separate commands, capitalised long options, and
    # -L to ask json-timeline for JSONL rather than JSON.
    if ($Format -eq 'csv') {
        return @('csv-timeline', '-d', $SourceDirectory, '--ISO-8601', '-o', $OutputPath, '-w', '-C')
    }

    @('json-timeline', '-d', $SourceDirectory, '-U', '-w', '-p', $OutputProfile, '-L', '-o', $OutputPath, '-C')
}

function Invoke-IbisHayabusaEventLogs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisEventLogPath -SourceRoot $SourceRoot
    $outputDirectory = Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Hayabusa'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $hayabusaCsvPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa-EventLogs-Output.csv')
    $hayabusaJsonlPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa-EventLogs-SuperVerbose.jsonl')

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ModuleId = 'hayabusa'
            Status = 'Skipped'
            SourceDirectory = $sourceDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'Windows Event Log folder was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $toolResults = @()
    $hayabusa = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'hayabusa'
    if ($null -eq $hayabusa) {
        $toolResults += [pscustomobject]@{ ToolId = 'hayabusa'; OutputPath = $hayabusaJsonlPath; Status = 'Failed'; ExitCode = $null; Message = 'Hayabusa is not configured.' }
    }
    else {
        $hayabusaPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $hayabusa
        if (-not (Test-Path -LiteralPath $hayabusaPath -PathType Leaf)) {
            $toolResults += [pscustomobject]@{ ToolId = $hayabusa.id; OutputPath = $hayabusaJsonlPath; Status = 'Failed'; ExitCode = $null; Message = "Hayabusa is missing at: $hayabusaPath" }
        }
        else {
            $capability = Get-IbisHayabusaCapability -HayabusaPath $hayabusaPath

            $csvArguments = Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'csv' -SourceDirectory $sourceDirectory -OutputPath $hayabusaCsvPath
            $csvResult = Invoke-IbisProcessCapture -FilePath $hayabusaPath -ArgumentList $csvArguments -WorkingDirectory (Split-Path -Path $hayabusaPath -Parent)
            $csvStatus = 'Completed'
            $csvMessage = 'Hayabusa CSV timeline completed.'
            $csvSavedOutput = @()
            if ($csvResult.ExitCode -ne 0) {
                $csvStatus = 'Failed'
                $csvMessage = if (Test-IbisProcessCrashed -ExitCode $csvResult.ExitCode) {
                    'Hayabusa CSV timeline crashed: {0}. Any CSV it had written is incomplete.' -f (Format-IbisProcessExitCode -ExitCode $csvResult.ExitCode)
                }
                else {
                    'Hayabusa CSV timeline exited with {0}.' -f (Format-IbisProcessExitCode -ExitCode $csvResult.ExitCode)
                }
                $csvSavedOutput = @(Save-IbisToolOutputForFailure -WorkingDirectory $workingsDirectory -BaseFileName (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa-csv') -ProcessResult $csvResult)
            }
            elseif (-not (Test-Path -LiteralPath $hayabusaCsvPath -PathType Leaf)) { $csvStatus = 'Completed With Warnings'; $csvMessage = 'Hayabusa CSV timeline completed, but the expected CSV was not found.' }
            $toolResults += [pscustomobject]@{ ToolId = $hayabusa.id; Mode = $capability.TimelineCommand + ' (csv)'; OutputPath = $hayabusaCsvPath; Status = $csvStatus; ExitCode = $csvResult.ExitCode; ExitDescription = (Format-IbisProcessExitCode -ExitCode $csvResult.ExitCode); Crashed = (Test-IbisProcessCrashed -ExitCode $csvResult.ExitCode); CommandLine = $csvResult.CommandLine; SavedOutput = $csvSavedOutput; Message = $csvMessage }

            $jsonArguments = Get-IbisHayabusaTimelineArgumentList -Capability $capability -Format 'jsonl' -SourceDirectory $sourceDirectory -OutputPath $hayabusaJsonlPath
            $jsonResult = Invoke-IbisProcessCapture -FilePath $hayabusaPath -ArgumentList $jsonArguments -WorkingDirectory (Split-Path -Path $hayabusaPath -Parent)
            $jsonStatus = 'Completed'
            $jsonMessage = 'Hayabusa JSONL timeline completed.'
            $jsonSavedOutput = @()
            $quarantinedJsonlPath = $null
            if ($jsonResult.ExitCode -ne 0) {
                $jsonStatus = 'Failed'
                $jsonMessage = if (Test-IbisProcessCrashed -ExitCode $jsonResult.ExitCode) {
                    'Hayabusa JSONL timeline crashed: {0}.' -f (Format-IbisProcessExitCode -ExitCode $jsonResult.ExitCode)
                }
                else {
                    'Hayabusa JSONL timeline exited with {0}.' -f (Format-IbisProcessExitCode -ExitCode $jsonResult.ExitCode)
                }
                $jsonSavedOutput = @(Save-IbisToolOutputForFailure -WorkingDirectory $workingsDirectory -BaseFileName (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa-jsonl') -ProcessResult $jsonResult)

                # A timeline from a run that died is truncated. Left where Takajo
                # expects it, it is read as a finished timeline and every Takajo
                # result is quietly built on part of the evidence. Move it into
                # _Working, where it is still available to look at by hand.
                $quarantinedJsonlPath = Move-IbisIncompleteHayabusaTimeline -TimelinePath $hayabusaJsonlPath -WorkingDirectory $workingsDirectory
                if ($quarantinedJsonlPath) {
                    $jsonMessage = '{0} The incomplete timeline was moved to {1} so Takajo does not read it as a finished one.' -f $jsonMessage, $quarantinedJsonlPath
                }
            }
            elseif (-not (Test-Path -LiteralPath $hayabusaJsonlPath -PathType Leaf)) { $jsonStatus = 'Completed With Warnings'; $jsonMessage = 'Hayabusa JSONL timeline completed, but the expected JSONL was not found.' }
            $toolResults += [pscustomobject]@{ ToolId = $hayabusa.id; Mode = $capability.TimelineCommand + ' (jsonl)'; OutputPath = $hayabusaJsonlPath; Status = $jsonStatus; ExitCode = $jsonResult.ExitCode; ExitDescription = (Format-IbisProcessExitCode -ExitCode $jsonResult.ExitCode); Crashed = (Test-IbisProcessCrashed -ExitCode $jsonResult.ExitCode); CommandLine = $jsonResult.CommandLine; SavedOutput = $jsonSavedOutput; IncompleteTimelinePath = $quarantinedJsonlPath; Message = $jsonMessage }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa.json')
    $payload = [pscustomobject]@{
        ModuleId = 'hayabusa'
        Created = (Get-Date).ToString('s')
        HayabusaVersion = if ($capability) { $capability.Version } else { $null }
        HayabusaTimelineCommand = if ($capability) { $capability.TimelineCommand } else { $null }
        HayabusaDetectionMethod = if ($capability) { $capability.DetectionMethod } else { $null }
        SourceRoot = $SourceRoot
        SourceDirectory = $sourceDirectory
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        ToolResults = $toolResults
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $failed = @($toolResults | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($toolResults | Where-Object { $_.Status -match 'Warnings' })
    $status = 'Completed'
    $message = 'Hayabusa processing completed.'
    if ($failed.Count -gt 0) { $status = 'Failed'; $message = "$($failed.Count) Hayabusa operation(s) failed. See summary JSON for details." }
    elseif ($warnings.Count -gt 0) { $status = 'Completed With Warnings'; $message = "Hayabusa processing completed with $($warnings.Count) warning(s). See summary JSON for details." }

    [pscustomobject]@{
        ModuleId = 'hayabusa'
        Status = $status
        SourceDirectory = $sourceDirectory
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Get-IbisHayabusaJsonlPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Hayabusa') (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Hayabusa-EventLogs-SuperVerbose.jsonl')
}

function Save-IbisTakajoStandardError {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkingDirectory,

        [string]$Hostname = '',

        [Parameter(Mandatory = $true)]
        [string]$Mode,

        $ProcessResult
    )

    # Only keep stderr that says something, so a clean run does not leave an empty
    # _Working folder beside the results.
    if ($null -eq $ProcessResult -or [string]::IsNullOrWhiteSpace($ProcessResult.StandardError)) {
        return $null
    }

    try {
        if (-not (Test-Path -LiteralPath $WorkingDirectory)) {
            New-Item -ItemType Directory -Path $WorkingDirectory -Force | Out-Null
        }
        $fileName = New-IbisHostPrefixedFileName -Hostname $Hostname -Suffix ('Takajo-{0}.stderr.txt' -f $Mode)
        $path = Join-Path $WorkingDirectory $fileName
        $ProcessResult.StandardError | Out-File -LiteralPath $path -Encoding UTF8
        return $path
    }
    catch {
        return $null
    }
}

function Get-IbisModuleFailureDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot
    )

    Join-Path $OutputRoot '_Ibis-Failures'
}

function Write-IbisModuleFailureSummary {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [string]$OutputRoot,

        [AllowEmptyString()]
        [string]$ModuleId,

        [string]$ModuleName = '',

        [string]$Hostname = '',

        [string]$Message = '',

        $ErrorRecord,

        [hashtable]$Context
    )

    # A module that throws used to leave nothing on disk, so an analyst reviewing
    # the output folder later had no record of the failure at all. Write the same
    # kind of summary JSON a completed module writes, so every selected module
    # accounts for itself.
    if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
        return $null
    }

    try {
        $failureDirectory = Get-IbisModuleFailureDirectory -OutputRoot $OutputRoot
        if (-not (Test-Path -LiteralPath $failureDirectory)) {
            New-Item -ItemType Directory -Path $failureDirectory -Force | Out-Null
        }

        $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
        $safeModuleId = ConvertTo-IbisSafeFileName -Value $ModuleId -DefaultValue 'module'
        $fileName = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix ('{0}-Failure.json' -f $safeModuleId)
        $summaryPath = Join-Path $failureDirectory $fileName

        $failureMessage = $Message
        $exceptionType = $null
        $scriptStackTrace = $null
        if ($null -ne $ErrorRecord) {
            if ([string]::IsNullOrWhiteSpace($failureMessage) -and $ErrorRecord.Exception) {
                $failureMessage = $ErrorRecord.Exception.Message
            }
            if ($ErrorRecord.Exception) {
                $exceptionType = $ErrorRecord.Exception.GetType().FullName
            }
            if ($ErrorRecord.PSObject.Properties['ScriptStackTrace']) {
                $scriptStackTrace = $ErrorRecord.ScriptStackTrace
            }
        }
        if ([string]::IsNullOrWhiteSpace($failureMessage)) {
            $failureMessage = 'The module failed without reporting a message.'
        }

        $payload = [pscustomobject]@{
            ModuleId = $ModuleId
            ModuleName = if ([string]::IsNullOrWhiteSpace($ModuleName)) { $ModuleId } else { $ModuleName }
            Created = (Get-Date).ToString('s')
            Status = 'Failed'
            Message = $failureMessage
            ExceptionType = $exceptionType
            ScriptStackTrace = $scriptStackTrace
            Hostname = $Hostname
            OutputRoot = $OutputRoot
            Context = if ($Context) { [pscustomobject]$Context } else { $null }
        }
        $payload | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $summaryPath -Encoding UTF8

        return $summaryPath
    }
    catch {
        # Never let the failure recorder become a second failure.
        return $null
    }
}

function Get-IbisToolErrorExcerpt {
    [CmdletBinding()]
    param(
        [string]$StandardError,

        [int]$MaximumLength = 300
    )

    if ([string]::IsNullOrWhiteSpace($StandardError)) {
        return ''
    }

    # Console tools often print a banner before the real error, so keep the last
    # few meaningful lines rather than the first.
    $lines = @($StandardError -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    if ($lines.Count -eq 0) {
        return ''
    }

    $selected = if ($lines.Count -gt 3) { $lines[-3..-1] } else { $lines }
    $excerpt = ($selected -join ' ')
    if ($excerpt.Length -gt $MaximumLength) {
        $excerpt = $excerpt.Substring(0, $MaximumLength) + '...'
    }

    $excerpt
}

function Invoke-IbisTakajoEventLogs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $takajoOutputDirectory = Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Takajo'
    $eventLogsDirectory = Split-Path -Path $takajoOutputDirectory -Parent
    # Takajo requires a non-existent output directory. Keep a backup workspace outside the
    # result directory while it runs and remove it when it has no material to preserve.
    $temporaryWorkspaceRoot = Join-Path $eventLogsDirectory '_Working'
    $temporaryWorkingsDirectory = Join-Path $temporaryWorkspaceRoot 'Takajo'
    $workingsDirectory = Join-Path $takajoOutputDirectory '_Working'
    $hayabusaJsonlPath = Get-IbisHayabusaJsonlPath -OutputRoot $OutputRoot -Hostname $safeHost
    $hasExistingTakajoDirectory = Test-Path -LiteralPath $takajoOutputDirectory -PathType Container
    $hasExistingTakajoOutput = $hasExistingTakajoDirectory -and @((Get-ChildItem -LiteralPath $takajoOutputDirectory -Force)).Count -gt 0

    if (-not (Test-Path -LiteralPath $hayabusaJsonlPath -PathType Leaf)) {
        # Hayabusa moves a timeline from a run that died into its own _Working
        # folder. Say so, rather than let the analyst think Hayabusa never ran.
        $incompleteTimelinePath = Join-Path (Join-Path (Split-Path -Path $hayabusaJsonlPath -Parent) '_Working') (Get-IbisIncompleteHayabusaTimelineName -TimelinePath $hayabusaJsonlPath)
        $skipMessage = if (Test-Path -LiteralPath $incompleteTimelinePath -PathType Leaf) {
            'Takajo skipped because the Hayabusa JSONL timeline is incomplete. Hayabusa did not finish, and its partial timeline is at {0}. Re-run Hayabusa, then Takajo.' -f $incompleteTimelinePath
        }
        else {
            'Takajo skipped because Hayabusa JSONL output was not available. Run Hayabusa first.'
        }

        return [pscustomobject]@{
            ModuleId = 'takajo'
            Status = 'Skipped'
            HayabusaJsonlPath = $hayabusaJsonlPath
            IncompleteTimelinePath = $(if (Test-Path -LiteralPath $incompleteTimelinePath -PathType Leaf) { $incompleteTimelinePath } else { $null })
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $takajoOutputDirectory
            JsonPath = $null
            Message = $skipMessage
        }
    }

    if (-not (Test-Path -LiteralPath $temporaryWorkingsDirectory)) { New-Item -ItemType Directory -Path $temporaryWorkingsDirectory -Force | Out-Null }
    if ($hasExistingTakajoDirectory -and -not $hasExistingTakajoOutput) {
        Remove-Item -LiteralPath $takajoOutputDirectory -Force
    }

    $toolResults = @()
    $takajo = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'takajo'
    if ($null -eq $takajo) {
        $toolResults += [pscustomobject]@{ ToolId = 'takajo'; Mode = 'all'; OutputPath = $takajoOutputDirectory; Status = 'Failed'; ExitCode = $null; Message = 'Takajo is not configured.' }
    }
    else {
        $takajoPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $takajo
        if (-not (Test-Path -LiteralPath $takajoPath -PathType Leaf)) {
            $toolResults += [pscustomobject]@{ ToolId = $takajo.id; Mode = 'all'; OutputPath = $takajoOutputDirectory; Status = 'Failed'; ExitCode = $null; Message = "Takajo is missing at: $takajoPath" }
        }
        else {
            $takajoBackup = if ($hasExistingTakajoOutput) { Move-IbisExistingDirectoryToBackup -DirectoryPath $takajoOutputDirectory -BackupRoot (Join-Path $temporaryWorkingsDirectory 'Takajo-Backups') } else { $null }
            $takajoResult = Invoke-IbisProcessCapture -FilePath $takajoPath -ArgumentList @('automagic', '-t', $hayabusaJsonlPath, '-o', $takajoOutputDirectory, '--skipProgressBar') -WorkingDirectory (Split-Path -Path $takajoPath -Parent)
            $takajoStatus = 'Completed'
            $takajoMessage = 'Takajo automagic completed.'
            $takajoErrorPath = Save-IbisTakajoStandardError -WorkingDirectory $temporaryWorkingsDirectory -Hostname $safeHost -Mode 'automagic' -ProcessResult $takajoResult
            if ($takajoResult.ExitCode -ne 0) {
                $takajoStatus = 'Failed'
                $takajoMessage = "Takajo automagic exited with code $($takajoResult.ExitCode)."
                $takajoExcerpt = Get-IbisToolErrorExcerpt -StandardError $takajoResult.StandardError
                if ($takajoExcerpt) { $takajoMessage = "$takajoMessage Takajo reported: $takajoExcerpt" }
            }
            elseif (-not (Test-Path -LiteralPath $takajoOutputDirectory -PathType Container)) { $takajoStatus = 'Completed With Warnings'; $takajoMessage = 'Takajo automagic completed, but the output folder was not found.' }
            $renamedAutomagicOutputs = @(Rename-IbisToolOutputFiles -SourceDirectory $takajoOutputDirectory -OutputDirectory $takajoOutputDirectory -Hostname $safeHost -ToolName 'Takajo')
            $automagicToolResult = [pscustomobject]@{ ToolId = $takajo.id; Mode = 'automagic'; OutputPath = $takajoOutputDirectory; BackupPath = $takajoBackup; RenamedOutputs = $renamedAutomagicOutputs; Status = $takajoStatus; ExitCode = $takajoResult.ExitCode; CommandLine = $takajoResult.CommandLine; StandardErrorPath = $takajoErrorPath; Message = $takajoMessage }
            $toolResults += $automagicToolResult

            if (-not (Test-Path -LiteralPath $takajoOutputDirectory)) { New-Item -ItemType Directory -Path $takajoOutputDirectory -Force | Out-Null }
            $stackCommands = @(
                'stack-cmdlines',
                'stack-computers',
                'stack-dns',
                'stack-ip-addresses',
                'stack-logons',
                'stack-processes',
                'stack-services',
                'stack-tasks',
                'stack-users'
            )
            foreach ($stackCommand in $stackCommands) {
                $stackOutputPath = Join-Path $takajoOutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'Takajo-{0}.csv' -ArgumentList @($stackCommand))
                # Use the long option name. '-s' is 'skipProgressBar' for most Takajo stack
                # commands but 'sourceUsers' for stack-users, so '-s' left the progress bar
                # on there, which crashes because Ibis redirects the console.
                $stackResult = Invoke-IbisProcessCapture -FilePath $takajoPath -ArgumentList @($stackCommand, '-t', $hayabusaJsonlPath, '-o', $stackOutputPath, '--skipProgressBar', '-q') -WorkingDirectory (Split-Path -Path $takajoPath -Parent)
                $stackStatus = 'Completed'
                $stackMessage = "$stackCommand completed."
                $stackErrorPath = Save-IbisTakajoStandardError -WorkingDirectory $temporaryWorkingsDirectory -Hostname $safeHost -Mode $stackCommand -ProcessResult $stackResult
                if ($stackResult.ExitCode -ne 0) {
                    $stackStatus = 'Failed'
                    $stackMessage = "$stackCommand exited with code $($stackResult.ExitCode)."
                    $stackExcerpt = Get-IbisToolErrorExcerpt -StandardError $stackResult.StandardError
                    if ($stackExcerpt) { $stackMessage = "$stackMessage Takajo reported: $stackExcerpt" }
                }
                elseif (-not (Test-Path -LiteralPath $stackOutputPath -PathType Leaf)) { $stackStatus = 'Completed With Warnings'; $stackMessage = "$stackCommand completed, but the expected CSV was not found. Takajo writes no CSV when nothing matched." }
                $toolResults += [pscustomobject]@{ ToolId = $takajo.id; Mode = $stackCommand; OutputPath = $stackOutputPath; Status = $stackStatus; ExitCode = $stackResult.ExitCode; CommandLine = $stackResult.CommandLine; StandardErrorPath = $stackErrorPath; Message = $stackMessage }
            }
            $renamedFinalOutputs = @(Rename-IbisToolOutputFiles -SourceDirectory $takajoOutputDirectory -OutputDirectory $takajoOutputDirectory -Hostname $safeHost -ToolName 'Takajo')
            $automagicToolResult.RenamedOutputs = @($automagicToolResult.RenamedOutputs) + $renamedFinalOutputs
            $renameFailures = @($automagicToolResult.RenamedOutputs | Where-Object { $_.Status -eq 'Failed' })
            if ($renameFailures.Count -gt 0 -and $automagicToolResult.Status -ne 'Failed') {
                $automagicToolResult.Status = 'Completed With Warnings'
                $automagicToolResult.Message = "Takajo automagic completed, but $($renameFailures.Count) file(s) could not be renamed. Check Microsoft Defender exclusions or the file lock details in the summary JSON."
            }
        }
    }

    if (-not (Test-Path -LiteralPath $takajoOutputDirectory)) {
        New-Item -ItemType Directory -Path $takajoOutputDirectory -Force | Out-Null
    }
    $hasTemporaryWorkspaceContent = (Test-Path -LiteralPath $temporaryWorkingsDirectory) -and @((Get-ChildItem -LiteralPath $temporaryWorkingsDirectory -Force)).Count -gt 0
    $movedWorkspaceToFinalDirectory = $false
    if ($hasTemporaryWorkspaceContent) {
        if (-not (Test-Path -LiteralPath $workingsDirectory)) {
            Move-Item -LiteralPath $temporaryWorkingsDirectory -Destination $workingsDirectory -Force
            $movedWorkspaceToFinalDirectory = $true
        }
        else {
            Get-ChildItem -LiteralPath $temporaryWorkingsDirectory -Force | ForEach-Object {
                $destinationPath = Join-Path $workingsDirectory $_.Name
                if (Test-Path -LiteralPath $destinationPath) {
                    $destinationPath = Join-Path $workingsDirectory ('Ibis-{0}-{1}' -f $_.Name, (Get-Date).ToString('yyyyMMdd-HHmmss'))
                }
                Move-Item -LiteralPath $_.FullName -Destination $destinationPath -Force
            }
            Remove-Item -LiteralPath $temporaryWorkingsDirectory -Force
        }
    }
    elseif (Test-Path -LiteralPath $temporaryWorkingsDirectory) {
        Remove-Item -LiteralPath $temporaryWorkingsDirectory -Force
    }
    if ($movedWorkspaceToFinalDirectory) {
        $temporaryBackupRoot = Join-Path $temporaryWorkingsDirectory 'Takajo-Backups'
        $finalBackupRoot = Join-Path $workingsDirectory 'Takajo-Backups'
        foreach ($toolResult in $toolResults) {
            if ($toolResult.PSObject.Properties['BackupPath'] -and $toolResult.BackupPath -and $toolResult.BackupPath.StartsWith($temporaryBackupRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
                $toolResult.BackupPath = $finalBackupRoot + $toolResult.BackupPath.Substring($temporaryBackupRoot.Length)
            }
        }
    }
    if ((Test-Path -LiteralPath $temporaryWorkspaceRoot) -and @((Get-ChildItem -LiteralPath $temporaryWorkspaceRoot -Force)).Count -eq 0) {
        Remove-Item -LiteralPath $temporaryWorkspaceRoot -Force
    }

    $summaryPath = Join-Path $takajoOutputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Takajo.json')
    $payload = [pscustomobject]@{
        ModuleId = 'takajo'
        Created = (Get-Date).ToString('s')
        HayabusaJsonlPath = $hayabusaJsonlPath
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $takajoOutputDirectory
        WorkingsDirectory = if (Test-Path -LiteralPath $workingsDirectory) { $workingsDirectory } else { $null }
        ToolResults = $toolResults
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $failed = @($toolResults | Where-Object { $_.Status -eq 'Failed' })
    $warnings = @($toolResults | Where-Object { $_.Status -match 'Warnings' })
    $status = 'Completed'
    $message = 'Takajo processing completed.'
    if ($failed.Count -gt 0) {
        $status = 'Failed'
        $failedModes = @($failed | ForEach-Object { $_.Mode }) -join ', '
        $message = "$($failed.Count) Takajo operation(s) failed ($failedModes). See $summaryPath for details."
    }
    elseif ($warnings.Count -gt 0) { $status = 'Completed With Warnings'; $message = "Takajo processing completed with $($warnings.Count) warning(s). See $summaryPath for details." }

    [pscustomobject]@{
        ModuleId = 'takajo'
        Status = $status
        HayabusaJsonlPath = $hayabusaJsonlPath
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $takajoOutputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Rename-IbisToolOutputFiles {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$ToolName
    )

    if (-not (Test-Path -LiteralPath $SourceDirectory -PathType Container)) {
        return @()
    }
    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $filePrefix = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix ($ToolName + '-')
    $sameDirectory = (Resolve-IbisComparablePath -Path $SourceDirectory) -eq (Resolve-IbisComparablePath -Path $OutputDirectory)
    $moved = @()
    $files = @(Get-ChildItem -LiteralPath $SourceDirectory -File -Recurse -Force -ErrorAction SilentlyContinue | Where-Object {
        $relativePath = $_.FullName.Substring($SourceDirectory.Length).TrimStart('\', '/')
        $pathParts = $relativePath -split '[\\/]'
        -not ($pathParts -contains '_Working')
    })
    foreach ($file in $files) {
        $relativeDirectory = $file.DirectoryName.Substring($SourceDirectory.Length).TrimStart('\', '/')
        $destinationDirectory = if ([string]::IsNullOrWhiteSpace($relativeDirectory)) { $OutputDirectory } else { Join-Path $OutputDirectory $relativeDirectory }
        if (-not (Test-Path -LiteralPath $destinationDirectory)) {
            New-Item -ItemType Directory -Path $destinationDirectory -Force | Out-Null
        }
        $destinationName = if ($file.Name.StartsWith($filePrefix, [System.StringComparison]::OrdinalIgnoreCase)) { $file.Name } else { $filePrefix + $file.Name }
        $destinationPath = Join-Path $destinationDirectory $destinationName
        if ($sameDirectory -and (Resolve-IbisComparablePath -Path $file.FullName) -eq (Resolve-IbisComparablePath -Path $destinationPath)) {
            continue
        }
        try {
            Move-Item -LiteralPath $file.FullName -Destination $destinationPath -Force -ErrorAction Stop
            $moved += [pscustomobject]@{ OriginalPath = $file.FullName; NewPath = $destinationPath; Status = 'Renamed'; Error = $null }
        }
        catch {
            # Defender or another process can temporarily block one result file. Preserve it
            # and let the calling module finish its remaining output and cleanup.
            $moved += [pscustomobject]@{ OriginalPath = $file.FullName; NewPath = $destinationPath; Status = 'Failed'; Error = $_.Exception.Message }
        }
    }

    if (-not $sameDirectory) {
        $remaining = @(Get-ChildItem -LiteralPath $SourceDirectory -Force -ErrorAction SilentlyContinue)
        if ($remaining.Count -eq 0) {
            Remove-Item -LiteralPath $SourceDirectory -Force
        }
    }

    $moved
}

function Rename-IbisChainsawOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    Rename-IbisToolOutputFiles -SourceDirectory $StagingDirectory -OutputDirectory $OutputDirectory -Hostname $Hostname -ToolName 'Chainsaw'
}

function Invoke-IbisChainsawEventLogs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisEventLogPath -SourceRoot $SourceRoot
    $outputDirectory = Get-IbisEventLogToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Chainsaw'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $chainsawStagingDirectory = Join-Path $workingsDirectory 'Staging'

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{ ModuleId = 'chainsaw'; Status = 'Skipped'; SourceDirectory = $sourceDirectory; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $null; Message = 'Windows Event Log folder was not found.' }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'chainsaw'
    $movedOutputs = @()
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'chainsaw'; OutputDirectory = $chainsawStagingDirectory; Status = 'Failed'; ExitCode = $null; Message = 'Chainsaw is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; OutputDirectory = $chainsawStagingDirectory; Status = 'Failed'; ExitCode = $null; Message = "Chainsaw is missing at: $toolPath" }
        }
        else {
            $toolDirectory = Split-Path -Path $toolPath -Parent
            $sigmaPath = Join-Path $toolDirectory 'sigma'
            $mappingPath = Join-Path $toolDirectory 'mappings\sigma-event-logs-all.yml'
            $rulesPath = Join-Path $toolDirectory 'rules'
            $backupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $chainsawStagingDirectory -BackupRoot (Join-Path $workingsDirectory 'Chainsaw-Backups')
            $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList @('hunt', $sourceDirectory, '-s', $sigmaPath, '--mapping', $mappingPath, '-r', $rulesPath, '--csv', '--output', $chainsawStagingDirectory, '--skip-errors') -WorkingDirectory $toolDirectory
            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Chainsaw.stderr.txt')) -Encoding UTF8
            }
            $movedOutputs = @(Rename-IbisChainsawOutput -StagingDirectory $chainsawStagingDirectory -OutputDirectory $outputDirectory -Hostname $safeHost)
            $status = 'Completed'
            $message = 'Chainsaw hunt completed.'
            if ($processResult.ExitCode -ne 0) { $status = 'Failed'; $message = "Chainsaw exited with code $($processResult.ExitCode)." }
            elseif ($movedOutputs.Count -eq 0) { $status = 'Completed With Warnings'; $message = 'Chainsaw completed, but no output files were found.' }
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; OutputDirectory = $outputDirectory; StagingDirectory = $chainsawStagingDirectory; BackupPath = $backupPath; Status = $status; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; MovedOutputs = $movedOutputs; Message = $message }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Chainsaw.json')
    $payload = [pscustomobject]@{ ModuleId = 'chainsaw'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; SourceDirectory = $sourceDirectory; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; ToolResults = @($toolResult) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Chainsaw event log processing completed.'
    if ($toolResult.Status -eq 'Failed') { $status = 'Failed'; $message = 'Chainsaw failed. See Chainsaw summary JSON for details.' }
    elseif ($toolResult.Status -match 'Warnings') { $status = 'Completed With Warnings'; $message = 'Chainsaw event log processing completed with warning(s). See summary JSON for details.' }

    [pscustomobject]@{ ModuleId = 'chainsaw'; Status = $status; SourceDirectory = $sourceDirectory; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $summaryPath; Message = $message }
}

function Get-IbisUserAccessLogPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\System32\LogFiles\Sum')
}

function Rename-IbisSumECmdOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        return @()
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $renamed = @()
    $files = @(Get-ChildItem -LiteralPath $OutputDirectory -File -Force -ErrorAction SilentlyContinue)
    foreach ($file in $files) {
        $regexMatch = [regex]::Match($file.Name, '^\d+_SumECmd_(.+)$')
        if ($regexMatch.Success) {
            $newName = Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'SumECmd-{0}' -ArgumentList @($regexMatch.Groups[1].Value)
            $newPath = Join-Path $file.DirectoryName $newName
            Move-Item -LiteralPath $file.FullName -Destination $newPath -Force
            $renamed += [pscustomobject]@{
                OriginalPath = $file.FullName
                NewPath = $newPath
            }
        }
    }

    $renamed
}

function Invoke-IbisUserAccessLogsSum {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisUserAccessLogPath -SourceRoot $SourceRoot
    $outputDirectory = Join-Path $hostOutputRoot 'User Access Logs (SUM)'
    $workingsDirectory = Join-Path $outputDirectory '_Working'

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{
            ModuleId = 'ual'
            Status = 'Skipped'
            SourceDirectory = $sourceDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'User Access Logs / SUM folder was not found.'
        }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'zimmerman-sumecmd'
    $renamedOutputs = @()
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'zimmerman-sumecmd'; SourceDirectory = $sourceDirectory; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = 'SumECmd is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceDirectory = $sourceDirectory; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = "SumECmd is missing at: $toolPath" }
        }
        else {
            $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList @('-d', $sourceDirectory, '--csv', $outputDirectory) -WorkingDirectory (Split-Path -Path $toolPath -Parent)
            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'SumECmd.stderr.txt')) -Encoding UTF8
            }

            $renamedOutputs = @(Rename-IbisSumECmdOutput -OutputDirectory $outputDirectory -Hostname $safeHost)
            $outputFiles = @(Get-ChildItem -LiteralPath $outputDirectory -File -Force -ErrorAction SilentlyContinue)

            $status = 'Completed'
            $message = 'SumECmd completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "SumECmd exited with code $($processResult.ExitCode)."
            }
            elseif ($outputFiles.Count -eq 0) {
                $status = 'Completed With Warnings'
                $message = 'SumECmd completed, but no output files were found.'
            }

            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceDirectory = $sourceDirectory; OutputDirectory = $outputDirectory; Status = $status; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; Message = $message }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'User-Access-Logs-SUM.json')
    $payload = [pscustomobject]@{ ModuleId = 'ual'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; SourceDirectory = $sourceDirectory; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; ToolResults = @($toolResult); RenamedOutputs = @($renamedOutputs) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'User Access Logs / SUM processing completed.'
    if ($toolResult.Status -eq 'Failed') { $status = 'Failed'; $message = 'SumECmd failed. See User Access Logs / SUM summary JSON for details.' }
    elseif ($toolResult.Status -match 'Warnings') { $status = 'Completed With Warnings'; $message = 'User Access Logs / SUM processing completed with warning(s). See summary JSON for details.' }

    [pscustomobject]@{ ModuleId = 'ual'; Status = $status; SourceDirectory = $sourceDirectory; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $summaryPath; Message = $message }
}

function Get-IbisBrowserHistoryUsersPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Users')
}

function Get-IbisWebHistoryToolOutputDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$ToolFolder
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Join-Path $hostOutputRoot 'WebHistory') $ToolFolder
}

function Invoke-IbisBrowsingHistoryView {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $sourceDirectory = Get-IbisBrowserHistoryUsersPath -SourceRoot $SourceRoot
    $outputDirectory = Get-IbisWebHistoryToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'BrowsingHistoryView'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $outputPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'BrowsingHistoryView-All-Users.csv')

    if (-not (Test-Path -LiteralPath $sourceDirectory -PathType Container)) {
        return [pscustomobject]@{ ModuleId = 'browser-history'; Status = 'Skipped'; SourceDirectory = $sourceDirectory; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; OutputPath = $outputPath; JsonPath = $null; Message = 'Users folder was not found.' }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'browsinghistoryview'
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'browsinghistoryview'; SourceDirectory = $sourceDirectory; OutputPath = $outputPath; Status = 'Failed'; ExitCode = $null; Message = 'BrowsingHistoryView is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceDirectory = $sourceDirectory; OutputPath = $outputPath; Status = 'Failed'; ExitCode = $null; Message = "BrowsingHistoryView is missing at: $toolPath" }
        }
        else {
            $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList @('/HistorySource', '3', '/HistorySourceFolder', $sourceDirectory, '/scomma', $outputPath, '/VisitTimeFilterType', '1') -WorkingDirectory (Split-Path -Path $toolPath -Parent)
            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'BrowsingHistoryView.stderr.txt')) -Encoding UTF8
            }

            $status = 'Completed'
            $message = 'BrowsingHistoryView completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "BrowsingHistoryView exited with code $($processResult.ExitCode)."
            }
            elseif (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) {
                $status = 'Completed With Warnings'
                $message = 'BrowsingHistoryView completed, but the expected CSV was not found.'
            }
            elseif ((Get-Item -LiteralPath $outputPath -Force).Length -eq 0) {
                $status = 'Completed With Warnings'
                $message = 'BrowsingHistoryView output CSV was created, but it is empty.'
            }

            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceDirectory = $sourceDirectory; OutputPath = $outputPath; Status = $status; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; Message = $message }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'BrowsingHistoryView.json')
    $payload = [pscustomobject]@{ ModuleId = 'browser-history'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; SourceDirectory = $sourceDirectory; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; OutputPath = $outputPath; ToolResults = @($toolResult) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Browser history processing completed.'
    if ($toolResult.Status -eq 'Failed') { $status = 'Failed'; $message = 'BrowsingHistoryView failed. See Browser history summary JSON for details.' }
    elseif ($toolResult.Status -match 'Warnings') { $status = 'Completed With Warnings'; $message = 'Browser history processing completed with warning(s). See summary JSON for details.' }

    [pscustomobject]@{ ModuleId = 'browser-history'; Status = $status; SourceDirectory = $sourceDirectory; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; OutputPath = $outputPath; JsonPath = $summaryPath; Message = $message }
}

function Move-IbisForensicWebHistoryOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$StagingDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname
    )

    if (-not (Test-Path -LiteralPath $StagingDirectory -PathType Container)) {
        return @()
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $moved = @()
    $files = @(Get-ChildItem -LiteralPath $StagingDirectory -File -Recurse -Force -ErrorAction SilentlyContinue)
    foreach ($file in $files) {
        $relativePath = $file.FullName.Substring($StagingDirectory.TrimEnd('\', '/').Length).TrimStart('\', '/')
        $safeRelativeName = ConvertTo-IbisSafeFileName -Value ($relativePath -replace '[\\/]+', '-')
        $newPath = Join-Path $OutputDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'ForensicWebHistory-{0}' -ArgumentList @($safeRelativeName))
        Move-Item -LiteralPath $file.FullName -Destination $newPath -Force
        $moved += [pscustomobject]@{
            OriginalPath = $file.FullName
            NewPath = $newPath
        }
    }

    $remainingFiles = @(Get-ChildItem -LiteralPath $StagingDirectory -File -Force -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1)
    if ($remainingFiles.Count -eq 0) {
        Remove-Item -LiteralPath $StagingDirectory -Recurse -Force
    }

    $moved
}

function Invoke-IbisForensicWebHistory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisWebHistoryToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'ForensicWebHistory'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $stagingDirectory = Join-Path $workingsDirectory 'ForensicWebHistory-Staging'

    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        return [pscustomobject]@{ ModuleId = 'forensic-webhistory'; Status = 'Skipped'; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $null; Message = 'Evidence source root was not found.' }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }
    $backupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $stagingDirectory -BackupRoot (Join-Path $workingsDirectory 'ForensicWebHistory-Staging-Backups')
    if (-not (Test-Path -LiteralPath $stagingDirectory)) { New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'forensic-webhistory'
    $movedOutputs = @()
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'forensic-webhistory'; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; StagingDirectory = $stagingDirectory; BackupPath = $backupPath; Status = 'Failed'; ExitCode = $null; Message = 'Forensic webhistory is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; StagingDirectory = $stagingDirectory; BackupPath = $backupPath; Status = 'Failed'; ExitCode = $null; Message = "Forensic webhistory is missing at: $toolPath" }
        }
        else {
            $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList @('scan', '-d', $SourceRoot, '-o', $stagingDirectory, '--date-format', 'iso') -WorkingDirectory (Split-Path -Path $toolPath -Parent)
            if ($processResult.ExitCode -ne 0) {
                $processResult.StandardError | Out-File -LiteralPath (Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'ForensicWebHistory.stderr.txt')) -Encoding UTF8
            }

            $movedOutputs = @(Move-IbisForensicWebHistoryOutput -StagingDirectory $stagingDirectory -OutputDirectory $outputDirectory -Hostname $safeHost)
            $status = 'Completed'
            $message = 'Forensic webhistory completed.'
            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "Forensic webhistory exited with code $($processResult.ExitCode)."
            }
            elseif ($movedOutputs.Count -eq 0) {
                $status = 'Completed With Warnings'
                $message = 'Forensic webhistory completed, but no output files were found.'
            }

            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; StagingDirectory = $stagingDirectory; BackupPath = $backupPath; Status = $status; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; MovedOutputs = $movedOutputs; Message = $message }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'ForensicWebHistory.json')
    $payload = [pscustomobject]@{ ModuleId = 'forensic-webhistory'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; StagingDirectory = $stagingDirectory; ToolResults = @($toolResult) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Forensic webhistory processing completed.'
    if ($toolResult.Status -eq 'Failed') { $status = 'Failed'; $message = 'Forensic webhistory failed. See summary JSON for details.' }
    elseif ($toolResult.Status -match 'Warnings') { $status = 'Completed With Warnings'; $message = 'Forensic webhistory processing completed with warning(s). See summary JSON for details.' }

    [pscustomobject]@{ ModuleId = 'forensic-webhistory'; Status = $status; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $summaryPath; Message = $message }
}

function Get-IbisUsbToolOutputDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$ToolFolder
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Join-Path $hostOutputRoot 'USB') $ToolFolder
}

function Get-IbisParseUsbArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Staging,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory
    )

    # Volume mode only.  ParseUSBs 1.8 crashes in explicit hive mode (-s/-w/-u) with
    # 'NameError: name ... is not defined', even with the tool's own documented syntax,
    # so that pass could never produce output.  Volume mode covers the same registry
    # hives and adds the USB event logs and user LNK files.
    if (-not (Test-Path -LiteralPath $Staging.StagingDirectory -PathType Container)) {
        throw 'The ParseUSBs staging directory was not found.'
    }
    if (-not (Test-Path -LiteralPath $Staging.SystemHivePath -PathType Leaf)) {
        throw 'The staged SYSTEM hive was not found.'
    }

    @('-v', $Staging.StagingDirectory.TrimEnd('\', '/'), '-o', 'csv', '-d', $OutputDirectory)
}

function Move-IbisParseUsbOutput {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)] [string]$StagingDirectory,
        [Parameter(Mandatory = $true)] [string]$OutputDirectory,
        [Parameter(Mandatory = $true)] [AllowEmptyString()] [string]$Hostname
    )

    if (-not (Test-Path -LiteralPath $StagingDirectory -PathType Container)) { return @() }
    if (-not (Test-Path -LiteralPath $OutputDirectory)) { New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null }
    $moved = @()
    foreach ($file in @(Get-ChildItem -LiteralPath $StagingDirectory -File -Recurse -Force -ErrorAction SilentlyContinue)) {
        $newName = New-IbisHostPrefixedFileName -Hostname $Hostname -Suffix ("ParseUSBs-{0}" -f $file.Name)
        $destinationPath = Join-Path $OutputDirectory $newName
        Move-Item -LiteralPath $file.FullName -Destination $destinationPath -Force
        $moved += [pscustomobject]@{ OriginalPath = $file.FullName; NewPath = $destinationPath }
    }
    $moved
}

function Invoke-IbisParseUsbArtifacts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisUsbToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'ParseUSBs'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $stagingDirectory = Join-Path $workingsDirectory 'ParseUSBs-Evidence-Staging'
    $stagingBackupRoot = Join-Path $workingsDirectory 'ParseUSBs-Evidence-Staging-Backups'
    $stagingResult = $null
    $stagingBackupPath = $null

    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        return [pscustomobject]@{ ModuleId = 'usb'; Status = 'Skipped'; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $null; Message = 'Evidence source root was not found.' }
    }

    if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }
    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'parseusbs'
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'parseusbs'; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = 'parseusbs is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = "parseusbs is missing at: $toolPath" }
        }
        else {
            try {
                $stagingBackupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $stagingDirectory -BackupRoot $stagingBackupRoot
                $stagingResult = Copy-IbisParseUsbEvidenceToStaging -SourceRoot $SourceRoot -StagingDirectory $stagingDirectory
                if ($stagingResult.Status -ne 'Staged') {
                    throw $stagingResult.Message
                }

                $stagedOutputDirectory = Join-Path $workingsDirectory 'ParseUSBs-Output'
                $stagedOutputBackupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $stagedOutputDirectory -BackupRoot (Join-Path $workingsDirectory 'ParseUSBs-Output-Backups')
                if (-not (Test-Path -LiteralPath $stagedOutputDirectory)) { New-Item -ItemType Directory -Path $stagedOutputDirectory -Force | Out-Null }

                $arguments = Get-IbisParseUsbArgumentList -Staging $stagingResult -OutputDirectory $stagedOutputDirectory
                $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList $arguments -WorkingDirectory (Split-Path -Path $toolPath -Parent)
                $logPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'ParseUSBs-Log.txt')
                $errorPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'ParseUSBs.stderr.txt')
                $processResult.StandardOutput | Out-File -LiteralPath $logPath -Encoding UTF8
                if ($processResult.ExitCode -ne 0 -or -not [string]::IsNullOrWhiteSpace($processResult.StandardError)) { $processResult.StandardError | Out-File -LiteralPath $errorPath -Encoding UTF8 }
                $movedOutputs = @(Move-IbisParseUsbOutput -StagingDirectory $stagedOutputDirectory -OutputDirectory $outputDirectory -Hostname $safeHost)

                # ParseUSBs writes no CSV when it observed no devices.  That is a finding
                # about the evidence, not a processing problem, so report it as a result.
                $noDevicesObserved = ($processResult.StandardOutput -match 'No USB device connections found')
                $toolStatus = 'Completed'
                $toolMessage = 'parseusbs completed against staged evidence.'
                if ($processResult.ExitCode -ne 0) {
                    $toolStatus = 'Failed'
                    $toolMessage = "parseusbs exited with code $($processResult.ExitCode)."
                }
                elseif ($movedOutputs.Count -eq 0 -and $noDevicesObserved) {
                    $toolMessage = 'parseusbs completed. No USB device connections were observed in the available artefacts.'
                }
                elseif ($movedOutputs.Count -eq 0) {
                    $toolStatus = 'Completed With Warnings'
                    $toolMessage = 'parseusbs completed, but no output files were found.'
                }

                $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $stagingDirectory; OriginalSourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; StagedOutputDirectory = $stagedOutputDirectory; StagedOutputBackupPath = $stagedOutputBackupPath; LogPath = $logPath; StandardErrorPath = $errorPath; StagingDirectory = $stagingDirectory; StagingBackupPath = $stagingBackupPath; Status = $toolStatus; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; NoDevicesObserved = [bool]$noDevicesObserved; MovedOutputs = $movedOutputs; Message = $toolMessage }
            }
            catch {
                $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; StagingDirectory = $stagingDirectory; StagingBackupPath = $stagingBackupPath; Status = 'Failed'; ExitCode = $null; Message = "ParseUSBs evidence staging failed: $($_.Exception.Message)" }
            }
        }
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'USB.json')
    $payload = [pscustomobject]@{ ModuleId = 'usb'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; StagingDirectory = $stagingDirectory; StagingBackupPath = $stagingBackupPath; Staging = $stagingResult; ToolResults = @($toolResult) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'USB artefact processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = 'parseusbs failed. See USB summary JSON for details.'
    }
    elseif ($toolResult.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = 'USB artefact processing completed with warning(s). See summary JSON for details.'
    }
    elseif ($toolResult.NoDevicesObserved) {
        $message = 'USB artefact processing completed. No USB device connections were observed in the available artefacts.'
    }

    [pscustomobject]@{ ModuleId = 'usb'; Status = $status; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $summaryPath; Message = $message }
}

function Get-IbisBoobookArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [AllowEmptyString()]
        [string]$Hostname = '',

        [ValidateSet('general', 'exfiltration', 'printing', 'network-bypass', 'identity', 'ot')]
        [string]$CaseProfile = 'general'
    )

    # -in-place puts the results straight into the folder Ibis has already
    # chosen, rather than a timestamped run directory beneath it. Ibis names
    # every output folder itself, and a run directory it did not name would
    # hide the results from the rest of the output layout.
    $arguments = @('-evidence', $SourceRoot, '-output', $OutputDirectory, '-in-place')
    if (-not [string]::IsNullOrWhiteSpace($Hostname)) {
        $arguments += @('-host', $Hostname)
    }
    if (-not [string]::IsNullOrWhiteSpace($CaseProfile)) {
        $arguments += @('-profile', $CaseProfile)
    }

    # Boobook narrates progress on stderr. Ibis redirects the console, so the
    # narration would only ever land in the stderr capture and be read as
    # though every run had complained about something.
    $arguments += '-quiet'
    $arguments
}

function Invoke-IbisBoobookUsbArtifacts {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisUsbToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Boobook'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $outputBackupPath = $null

    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        return [pscustomobject]@{ ModuleId = 'boobook'; Status = 'Skipped'; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $null; Message = 'Evidence source root was not found.' }
    }

    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'boobook'
    if ($null -eq $tool) {
        $toolResult = [pscustomobject]@{ ToolId = 'boobook'; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = 'boobook is not configured.' }
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; Status = 'Failed'; ExitCode = $null; Message = "boobook is missing at: $toolPath" }
        }
        else {
            try {
                # Boobook refuses -in-place into a folder that already holds
                # anything, so that one run can never write over another run's
                # results. Ibis keeps the earlier run instead of deleting it.
                $outputBackupPath = Move-IbisExistingDirectoryToBackup -DirectoryPath $outputDirectory -BackupRoot (Join-Path (Split-Path -Path $outputDirectory -Parent) '_Boobook-Output-Backups')
                if (-not (Test-Path -LiteralPath $outputDirectory)) { New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null }

                $arguments = Get-IbisBoobookArgumentList -SourceRoot $SourceRoot -OutputDirectory $outputDirectory -Hostname $safeHost
                $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList $arguments -WorkingDirectory (Split-Path -Path $toolPath -Parent)

                # The working folder is made after the run, not before it: an
                # empty folder is still a folder, and -in-place counts entries.
                if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }
                $logPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Boobook-Log.txt')
                $errorPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Boobook.stderr.txt')
                $processResult.StandardOutput | Out-File -LiteralPath $logPath -Encoding UTF8
                if ($processResult.ExitCode -ne 0 -or -not [string]::IsNullOrWhiteSpace($processResult.StandardError)) { $processResult.StandardError | Out-File -LiteralPath $errorPath -Encoding UTF8 }

                $reportPath = Join-Path $outputDirectory 'report.html'
                $manifestPath = Join-Path $outputDirectory 'manifest.json'
                $dataDirectory = Join-Path $outputDirectory 'data'
                $dataFileCount = 0
                if (Test-Path -LiteralPath $dataDirectory -PathType Container) {
                    $dataFileCount = @(Get-ChildItem -LiteralPath $dataDirectory -File -ErrorAction SilentlyContinue).Count
                }

                $toolStatus = 'Completed'
                $toolMessage = 'boobook completed.'
                if ($processResult.ExitCode -ne 0) {
                    $toolStatus = 'Failed'
                    $excerpt = Get-IbisToolErrorExcerpt -StandardError $processResult.StandardError
                    $toolMessage = "boobook exited with code $($processResult.ExitCode)."
                    if (-not [string]::IsNullOrWhiteSpace($excerpt)) { $toolMessage = "$toolMessage $excerpt" }
                }
                elseif (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) {
                    $toolStatus = 'Completed With Warnings'
                    $toolMessage = 'boobook reported success but wrote no manifest.'
                }

                $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; OutputBackupPath = $outputBackupPath; ReportPath = $reportPath; ManifestPath = $manifestPath; DataDirectory = $dataDirectory; DataFileCount = $dataFileCount; LogPath = $logPath; StandardErrorPath = $errorPath; Status = $toolStatus; ExitCode = $processResult.ExitCode; CommandLine = $processResult.CommandLine; Message = $toolMessage }
            }
            catch {
                $toolResult = [pscustomobject]@{ ToolId = $tool.id; SourceRoot = $SourceRoot; OutputDirectory = $outputDirectory; OutputBackupPath = $outputBackupPath; Status = 'Failed'; ExitCode = $null; Message = "boobook processing failed: $($_.Exception.Message)" }
            }
        }
    }

    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }
    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Boobook.json')
    $payload = [pscustomobject]@{ ModuleId = 'boobook'; Created = (Get-Date).ToString('s'); SourceRoot = $SourceRoot; ToolsRoot = $ToolsRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; WorkingsDirectory = $workingsDirectory; OutputBackupPath = $outputBackupPath; ToolResults = @($toolResult) }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $status = 'Completed'
    $message = 'Boobook USB artefact processing completed.'
    if ($toolResult.Status -eq 'Failed') {
        $status = 'Failed'
        $message = "boobook failed. See $summaryPath for details."
    }
    elseif ($toolResult.Status -match 'Warnings') {
        $status = 'Completed With Warnings'
        $message = "Boobook completed with warning(s). See $summaryPath for details."
    }

    [pscustomobject]@{ ModuleId = 'boobook'; Status = $status; SourceRoot = $SourceRoot; HostOutputRoot = $hostOutputRoot; OutputDirectory = $outputDirectory; JsonPath = $summaryPath; Message = $message }
}

function Get-IbisIisToolOutputDirectory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [string]$ToolFolder
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    Join-Path (Join-Path $hostOutputRoot 'IIS') $ToolFolder
}

function Get-IbisIisConfigPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    [System.IO.Path]::Combine($SourceRoot, 'Windows\System32\inetsrv\config')
}

function Resolve-IbisIisEvidencePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [AllowEmptyString()]
        [string]$Path,

        # The evidence source root stands for this drive on the original host.
        [string]$SystemDriveLetter = 'C'
    )

    $configured = [string]$Path
    $drive = $SystemDriveLetter.TrimEnd(':', '\') + ':'
    $result = [ordered]@{
        ConfiguredPath = $configured
        ExpandedPath = $null
        EvidencePath = $null
        InEvidence = $false
        Reason = $null
    }

    if ([string]::IsNullOrWhiteSpace($configured)) {
        $result.Reason = 'No path is configured.'
        return [pscustomobject]$result
    }

    # IIS writes these variables into applicationHost.config. They are expanded
    # against the original host, not the analyst machine.
    $expanded = $configured.Trim().Trim('"')
    $expanded = [regex]::Replace($expanded, '%SystemDrive%', $drive, 'IgnoreCase')
    $expanded = [regex]::Replace($expanded, '%(SystemRoot|windir)%', ($drive + '\Windows'), 'IgnoreCase')
    $expanded = [regex]::Replace($expanded, '%ProgramFiles%', ($drive + '\Program Files'), 'IgnoreCase')
    if ($expanded.StartsWith('\\?\')) {
        $expanded = $expanded.Substring(4)
    }
    $expanded = $expanded.Replace('/', '\')
    $result.ExpandedPath = $expanded

    if ($expanded -match '%[^%\\]+%') {
        $result.Reason = "The path uses an environment variable Ibis cannot expand offline: $expanded"
        return [pscustomobject]$result
    }
    if ($expanded.StartsWith('\\')) {
        $result.Reason = "The path is on a network share: $expanded"
        return [pscustomobject]$result
    }

    $driveMatch = [regex]::Match($expanded, '^([A-Za-z]):(\\.*)?$')
    if (-not $driveMatch.Success) {
        $result.Reason = "The path is not an absolute Windows path: $expanded"
        return [pscustomobject]$result
    }

    if (-not $driveMatch.Groups[1].Value.Equals($drive.Substring(0, 1), [System.StringComparison]::OrdinalIgnoreCase)) {
        $result.Reason = "The path is on drive $($driveMatch.Groups[1].Value.ToUpperInvariant()):, not the system drive this evidence holds. Collect that volume to get these files."
        return [pscustomobject]$result
    }

    $relative = $driveMatch.Groups[2].Value.Trim('\')
    $result.EvidencePath = if ($relative) { [System.IO.Path]::Combine($SourceRoot, $relative) } else { $SourceRoot }
    $result.InEvidence = $true
    [pscustomobject]$result
}

function Read-IbisXmlDocument {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath
    )

    # Evidence files are untrusted: no DTD processing and no external entities.
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [System.Xml.XmlReader]::Create($LiteralPath, $settings)
    try {
        $document = New-Object System.Xml.XmlDocument
        $document.XmlResolver = $null
        $document.Load($reader)
    }
    finally {
        $reader.Dispose()
    }

    # XmlDocument is enumerable; the comma stops PowerShell unrolling it.
    , $document
}

function Get-IbisXmlAttributeValue {
    [CmdletBinding()]
    param(
        [AllowNull()]
        [System.Xml.XmlNode]$Node,

        [Parameter(Mandatory = $true)]
        [string]$XPath
    )

    if ($null -eq $Node) {
        return $null
    }

    $selected = $Node.SelectSingleNode($XPath)
    if ($null -eq $selected) {
        return $null
    }

    [string]$selected.Value
}

function Get-IbisIisApplicationHostSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ApplicationHostConfigPath,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot
    )

    $document = Read-IbisXmlDocument -LiteralPath $ApplicationHostConfigPath
    $sitesNode = $document.SelectSingleNode('/configuration/system.applicationHost/sites')
    $logNode = $document.SelectSingleNode('/configuration/system.applicationHost/log')
    $defaultLogRoot = '%SystemDrive%\inetpub\logs\LogFiles'

    $defaultWebLogDirectory = Get-IbisXmlAttributeValue -Node $sitesNode -XPath 'siteDefaults/logFile/@directory'
    if ([string]::IsNullOrWhiteSpace($defaultWebLogDirectory)) { $defaultWebLogDirectory = $defaultLogRoot }
    $defaultWebLogFormat = Get-IbisXmlAttributeValue -Node $sitesNode -XPath 'siteDefaults/logFile/@logFormat'
    if ([string]::IsNullOrWhiteSpace($defaultWebLogFormat)) { $defaultWebLogFormat = 'W3C' }
    $defaultWebLogEnabled = Get-IbisXmlAttributeValue -Node $sitesNode -XPath 'siteDefaults/logFile/@enabled'
    $defaultFtpLogDirectory = Get-IbisXmlAttributeValue -Node $sitesNode -XPath 'siteDefaults/ftpServer/logFile/@directory'
    if ([string]::IsNullOrWhiteSpace($defaultFtpLogDirectory)) { $defaultFtpLogDirectory = $defaultLogRoot }
    $defaultTraceDirectory = Get-IbisXmlAttributeValue -Node $sitesNode -XPath 'siteDefaults/traceFailedRequestsLogging/@directory'
    if ([string]::IsNullOrWhiteSpace($defaultTraceDirectory)) { $defaultTraceDirectory = '%SystemDrive%\inetpub\logs\FailedReqLogFiles' }

    # Central logging puts every site in one W3SVC folder instead of W3SVC<id>.
    $centralLogFileMode = Get-IbisXmlAttributeValue -Node $logNode -XPath '@centralLogFileMode'
    if ([string]::IsNullOrWhiteSpace($centralLogFileMode)) { $centralLogFileMode = 'Site' }
    $centralW3CDirectory = Get-IbisXmlAttributeValue -Node $logNode -XPath 'centralW3CLogFile/@directory'
    if ([string]::IsNullOrWhiteSpace($centralW3CDirectory)) { $centralW3CDirectory = $defaultLogRoot }
    $centralBinaryDirectory = Get-IbisXmlAttributeValue -Node $logNode -XPath 'centralBinaryLogFile/@directory'
    if ([string]::IsNullOrWhiteSpace($centralBinaryDirectory)) { $centralBinaryDirectory = $defaultLogRoot }

    $traceDirectories = @($defaultTraceDirectory)
    $sites = @()
    $siteNodes = @()
    if ($null -ne $sitesNode) {
        $siteNodes = @($sitesNode.SelectNodes('site'))
    }

    foreach ($siteNode in $siteNodes) {
        $siteId = Get-IbisXmlAttributeValue -Node $siteNode -XPath '@id'
        $siteName = Get-IbisXmlAttributeValue -Node $siteNode -XPath '@name'
        $bindings = @($siteNode.SelectNodes('bindings/binding') | ForEach-Object {
            [pscustomobject]@{ Protocol = [string]$_.GetAttribute('protocol'); Information = [string]$_.GetAttribute('bindingInformation') }
        })
        $bindingText = (@($bindings | ForEach-Object { '{0} {1}' -f $_.Protocol, $_.Information }) -join '; ')
        $protocols = @($bindings | ForEach-Object { $_.Protocol.ToLowerInvariant() } | Select-Object -Unique)

        $physicalPaths = @()
        $rootPhysicalPath = $null
        foreach ($applicationNode in @($siteNode.SelectNodes('application'))) {
            $applicationPath = [string]$applicationNode.GetAttribute('path')
            foreach ($directoryNode in @($applicationNode.SelectNodes('virtualDirectory'))) {
                $physicalPath = [string]$directoryNode.GetAttribute('physicalPath')
                if ([string]::IsNullOrWhiteSpace($physicalPath)) { continue }
                if ($applicationPath -eq '/' -and [string]$directoryNode.GetAttribute('path') -eq '/') {
                    $rootPhysicalPath = $physicalPath
                }
                if ($physicalPaths -notcontains $physicalPath) { $physicalPaths += $physicalPath }
            }
        }
        $rootResolution = Resolve-IbisIisEvidencePath -SourceRoot $SourceRoot -Path $rootPhysicalPath
        $physicalResolutions = @($physicalPaths | ForEach-Object { Resolve-IbisIisEvidencePath -SourceRoot $SourceRoot -Path $_ })

        $siteTraceDirectory = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'traceFailedRequestsLogging/@directory'
        if (-not [string]::IsNullOrWhiteSpace($siteTraceDirectory) -and $traceDirectories -notcontains $siteTraceDirectory) {
            $traceDirectories += $siteTraceDirectory
        }

        # A site gets one log service per kind of binding: W3SVC<id> for
        # http/https, FTPSVC<id> for ftp. A site with neither (for example a
        # net.tcp-only site) still gets a W3SVC row so it is not lost.
        $kinds = @()
        if (@($protocols | Where-Object { $_ -ne 'ftp' }).Count -gt 0 -or $protocols.Count -eq 0) { $kinds += 'web' }
        if ($protocols -contains 'ftp') { $kinds += 'ftp' }

        foreach ($kind in $kinds) {
            if ($kind -eq 'ftp') {
                $service = 'FTPSVC' + $siteId
                $logDirectory = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'ftpServer/logFile/@directory'
                if ([string]::IsNullOrWhiteSpace($logDirectory)) { $logDirectory = $defaultFtpLogDirectory }
                $logFormat = 'W3C'
                $logEnabled = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'ftpServer/logFile/@enabled'
                $logMode = 'Site'
                $logFolderName = $service
            }
            else {
                $service = 'W3SVC' + $siteId
                $logDirectory = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'logFile/@directory'
                if ([string]::IsNullOrWhiteSpace($logDirectory)) { $logDirectory = $defaultWebLogDirectory }
                $logFormat = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'logFile/@logFormat'
                if ([string]::IsNullOrWhiteSpace($logFormat)) { $logFormat = $defaultWebLogFormat }
                $logEnabled = Get-IbisXmlAttributeValue -Node $siteNode -XPath 'logFile/@enabled'
                if ([string]::IsNullOrWhiteSpace($logEnabled)) { $logEnabled = $defaultWebLogEnabled }
                $logMode = $centralLogFileMode
                $logFolderName = $service
                if ($centralLogFileMode -eq 'CentralW3C') {
                    $logDirectory = $centralW3CDirectory
                    $logFormat = 'W3C'
                    $logFolderName = 'W3SVC'
                }
                elseif ($centralLogFileMode -eq 'CentralBinary') {
                    $logDirectory = $centralBinaryDirectory
                    $logFormat = 'Binary'
                    $logFolderName = 'W3SVC'
                }
            }

            if ([string]::IsNullOrWhiteSpace($logEnabled)) { $logEnabled = 'true' }
            $logFolder = ($logDirectory.TrimEnd('\') + '\' + $logFolderName)
            $logResolution = Resolve-IbisIisEvidencePath -SourceRoot $SourceRoot -Path $logFolder

            $sites += [pscustomobject]@{
                Service = $service
                SiteId = $siteId
                SiteName = $siteName
                Protocols = ($protocols -join ', ')
                Bindings = $bindingText
                PhysicalPath = $rootPhysicalPath
                PhysicalPathInEvidence = [bool]$rootResolution.InEvidence
                PhysicalPathEvidence = $rootResolution.EvidencePath
                OtherPhysicalPaths = (@($physicalPaths | Where-Object { $_ -ne $rootPhysicalPath }) -join '; ')
                LogEnabled = $logEnabled
                LogFormat = $logFormat
                LogMode = $logMode
                LogFolder = $logFolder
                LogFolderInEvidence = [bool]$logResolution.InEvidence
                LogFolderEvidence = $logResolution.EvidencePath
                LogFolderNote = $logResolution.Reason
                PhysicalPathResolutions = $physicalResolutions
            }
        }
    }

    [pscustomobject]@{
        Path = $ApplicationHostConfigPath
        CentralLogFileMode = $centralLogFileMode
        Sites = @($sites)
        FailedRequestTraceDirectories = @($traceDirectories | ForEach-Object { Resolve-IbisIisEvidencePath -SourceRoot $SourceRoot -Path $_ })
        HasStoredCredentials = ($document.SelectNodes("//@*[local-name()='password' and string-length(.) > 0]").Count -gt 0)
    }
}

function Get-IbisIisConfigArtifact {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [AllowEmptyCollection()]
        [string[]]$WebRootPaths = @(),

        [AllowEmptyCollection()]
        [string[]]$FailedRequestTracePaths = @()
    )

    $rootText = $SourceRoot.TrimEnd('\')
    $artifacts = New-Object System.Collections.Generic.List[object]
    $seen = @{}

    $add = {
        param([System.IO.FileInfo]$File, [string]$Category)
        $key = $File.FullName.ToLowerInvariant()
        if ($seen.ContainsKey($key)) { return }
        $seen[$key] = $true
        $relative = $File.Name
        if ($File.FullName.StartsWith($rootText + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
            $relative = $File.FullName.Substring($rootText.Length + 1)
        }
        $artifacts.Add([pscustomobject]@{
            Category = $Category
            SourcePath = $File.FullName
            RelativePath = $relative
            Length = $File.Length
        })
    }

    $configDirectory = Get-IbisIisConfigPath -SourceRoot $SourceRoot
    if (Test-Path -LiteralPath $configDirectory -PathType Container) {
        foreach ($file in @(Get-ChildItem -LiteralPath $configDirectory -Filter '*.config' -File -Force -ErrorAction SilentlyContinue)) {
            & $add $file 'IISConfig'
        }
    }

    $historyDirectory = [System.IO.Path]::Combine($SourceRoot, 'inetpub\history')
    if (Test-Path -LiteralPath $historyDirectory -PathType Container) {
        foreach ($file in @(Get-ChildItem -LiteralPath $historyDirectory -File -Recurse -Force -ErrorAction SilentlyContinue)) {
            & $add $file 'IISConfigHistory'
        }
    }

    $webRoots = @([System.IO.Path]::Combine($SourceRoot, 'inetpub\wwwroot')) + @($WebRootPaths)
    foreach ($webRoot in @($webRoots | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $webRoot -PathType Container)) { continue }
        foreach ($file in @(Get-ChildItem -LiteralPath $webRoot -Filter 'web.config' -File -Recurse -Force -ErrorAction SilentlyContinue)) {
            & $add $file 'WebConfig'
        }
    }

    $dotNetRoot = [System.IO.Path]::Combine($SourceRoot, 'Windows\Microsoft.NET')
    if (Test-Path -LiteralPath $dotNetRoot -PathType Container) {
        foreach ($frameworkDirectory in @(Get-ChildItem -LiteralPath $dotNetRoot -Directory -Filter 'Framework*' -Force -ErrorAction SilentlyContinue)) {
            foreach ($versionDirectory in @(Get-ChildItem -LiteralPath $frameworkDirectory.FullName -Directory -Filter 'v*' -Force -ErrorAction SilentlyContinue)) {
                foreach ($name in @('web.config', 'machine.config')) {
                    $candidate = [System.IO.Path]::Combine($versionDirectory.FullName, 'Config', $name)
                    if (Test-Path -LiteralPath $candidate -PathType Leaf) {
                        & $add (Get-Item -LiteralPath $candidate -Force) 'DotNetConfig'
                    }
                }
            }
        }
    }

    $traceRoots = @([System.IO.Path]::Combine($SourceRoot, 'inetpub\logs\FailedReqLogFiles')) + @($FailedRequestTracePaths)
    foreach ($traceRoot in @($traceRoots | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $traceRoot -PathType Container)) { continue }
        foreach ($file in @(Get-ChildItem -LiteralPath $traceRoot -File -Recurse -Force -ErrorAction SilentlyContinue)) {
            & $add $file 'FailedRequestTrace'
        }
    }

    $artifacts.ToArray()
}

function Invoke-IbisIisConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisIisToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Config'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $configDirectory = Get-IbisIisConfigPath -SourceRoot $SourceRoot
    $applicationHostPath = [System.IO.Path]::Combine($configDirectory, 'applicationHost.config')

    $warnings = @()
    $summary = $null
    if (Test-Path -LiteralPath $applicationHostPath -PathType Leaf) {
        try {
            $summary = Get-IbisIisApplicationHostSummary -ApplicationHostConfigPath $applicationHostPath -SourceRoot $SourceRoot
        }
        catch {
            $warnings += "applicationHost.config could not be read as XML, so the site table is missing and only default paths were searched: $($_.Exception.Message)"
        }
    }

    $sites = @()
    $webRootPaths = @()
    $tracePaths = @()
    if ($null -ne $summary) {
        $sites = @($summary.Sites)
        foreach ($site in $sites) {
            foreach ($resolution in @($site.PhysicalPathResolutions)) {
                if ($resolution.InEvidence) { $webRootPaths += $resolution.EvidencePath }
            }
        }
        $tracePaths = @($summary.FailedRequestTraceDirectories | Where-Object { $_.InEvidence } | ForEach-Object { $_.EvidencePath })
    }

    $artifacts = @(Get-IbisIisConfigArtifact -SourceRoot $SourceRoot -WebRootPaths $webRootPaths -FailedRequestTracePaths $tracePaths)
    if ($artifacts.Count -eq 0) {
        return [pscustomobject]@{
            ModuleId = 'iis-config'
            Status = 'Skipped'
            SourceDirectory = $configDirectory
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = 'No IIS configuration, config history, web.config, or Failed Request Tracing files were found.'
        }
    }

    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }

    $copied = @()
    $failedCopies = @()
    foreach ($artifact in $artifacts) {
        $destinationPath = [System.IO.Path]::Combine($outputDirectory, $artifact.RelativePath)
        try {
            $destinationParent = Split-Path -Path $destinationPath -Parent
            if (-not (Test-Path -LiteralPath $destinationParent)) { New-Item -ItemType Directory -Path $destinationParent -Force | Out-Null }
            $copiedFile = Copy-IbisEvidenceFile -SourcePath $artifact.SourcePath -DestinationPath $destinationPath
            $copied += [pscustomobject]@{
                Category = $artifact.Category
                SourcePath = $artifact.SourcePath
                DestinationPath = $copiedFile.FullName
                Length = $copiedFile.Length
                Sha256 = (Get-FileHash -LiteralPath $copiedFile.FullName -Algorithm SHA256).Hash
            }
        }
        catch {
            $failedCopies += [pscustomobject]@{
                Category = $artifact.Category
                SourcePath = $artifact.SourcePath
                DestinationPath = $destinationPath
                Message = $_.Exception.Message
            }
        }
    }
    if ($failedCopies.Count -gt 0) {
        $warnings += "$($failedCopies.Count) file(s) could not be copied. See FailedCopies in the summary JSON."
    }

    $sitesCsvPath = $null
    if ($sites.Count -gt 0) {
        $sitesCsvPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'IIS-Sites.csv')
        # Windows PowerShell 5.1 adds a #TYPE line unless told not to;
        # PowerShell 7 never adds it and warns that the switch is obsolete.
        $csvOptions = @{ LiteralPath = $sitesCsvPath; Encoding = 'UTF8' }
        if ($PSVersionTable.PSVersion.Major -lt 6) { $csvOptions['NoTypeInformation'] = $true }
        $sites | Select-Object Service, SiteId, SiteName, Protocols, Bindings, PhysicalPath, PhysicalPathInEvidence, OtherPhysicalPaths, LogEnabled, LogFormat, LogMode, LogFolder, LogFolderInEvidence, LogFolderNote |
            Export-Csv @csvOptions

        foreach ($site in $sites) {
            if (-not $site.LogFolderInEvidence) {
                $warnings += "$($site.Service) ($($site.SiteName)) logs to $($site.LogFolder). $($site.LogFolderNote)"
            }
            foreach ($resolution in @($site.PhysicalPathResolutions | Where-Object { -not $_.InEvidence })) {
                $warnings += "$($site.Service) ($($site.SiteName)) serves content from $($resolution.ConfiguredPath), which is not in this evidence, so web.config files there were not copied. $($resolution.Reason)"
            }
            if ($site.LogMode -eq 'CentralBinary') {
                $warnings += "$($site.Service) ($($site.SiteName)) uses central binary logging (.ibl files), which is not W3C text."
            }
        }
    }
    if ($null -ne $summary -and $summary.HasStoredCredentials) {
        $warnings += 'applicationHost.config holds stored credentials (normally encrypted). Treat the IIS config output as sensitive.'
    }
    $warnings = @($warnings | Select-Object -Unique)

    $categoryCounts = [ordered]@{}
    foreach ($group in @($copied | Group-Object Category)) {
        $categoryCounts[$group.Name] = $group.Count
    }

    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'IIS-Config.json')
    $payload = [pscustomobject]@{
        ModuleId = 'iis-config'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        SourceDirectory = $configDirectory
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        SitesCsvPath = $sitesCsvPath
        CentralLogFileMode = if ($summary) { $summary.CentralLogFileMode } else { $null }
        Sites = @($sites | Select-Object Service, SiteId, SiteName, Protocols, Bindings, PhysicalPath, PhysicalPathInEvidence, PhysicalPathEvidence, OtherPhysicalPaths, LogEnabled, LogFormat, LogMode, LogFolder, LogFolderInEvidence, LogFolderEvidence, LogFolderNote)
        CopiedCountByCategory = $categoryCounts
        CopiedFiles = @($copied)
        FailedCopies = @($failedCopies)
        Warnings = @($warnings)
    }
    $payload | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $categoryText = (@($categoryCounts.Keys | ForEach-Object { '{0} {1}' -f $categoryCounts[$_], $_ }) -join ', ')
    $status = 'Completed'
    $message = "IIS config copy-out completed: $($copied.Count) file(s) copied ($categoryText), $($sites.Count) site log service(s) listed."
    if ($copied.Count -eq 0) {
        $status = 'Failed'
        $message = "IIS files were found, but none could be copied. See the summary JSON for details."
    }
    elseif ($warnings.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = "$message $($warnings.Count) warning(s): $($warnings[0])"
    }

    [pscustomobject]@{
        ModuleId = 'iis-config'
        Status = $status
        SourceDirectory = $configDirectory
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        OutputPath = $sitesCsvPath
        JsonPath = $summaryPath
        Message = $message
    }
}

$script:IbisIisW3CSource = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace IbisIis
{
    // A rotation normally has one contiguous run of request lines per header.
    // Keep ranges, not request bodies. Unexpected ordering forces a site pass.
    public sealed class RequestLines
    {
        private readonly List<long> starts = new List<long>();
        private readonly List<long> ends = new List<long>();
        private bool valid = true;
        public long Count { get; private set; }

        private void Add(long line)
        {
            if (!valid) { return; }
            int last = ends.Count - 1;
            if (last >= 0 && line <= ends[last]) { valid = false; return; }
            if (last >= 0 && line == ends[last] + 1) { ends[last] = line; }
            else {
                if (starts.Count >= 4096) { valid = false; return; }
                starts.Add(line);
                ends.Add(line);
            }
            Count++;
        }

        public bool Contains(long line)
        {
            if (!valid) { return false; }
            int i = starts.BinarySearch(line);
            return i >= 0 || (~i > 0 && line <= ends[~i - 1]);
        }

        // Juntei writes one physical CSV line per IIS request. Decode only
        // the prefix through SourceLine, leaving the large JSON field untouched.
        private static string Field(string row, ref int offset)
        {
            int start = offset;
            if (offset >= row.Length) { throw new InvalidDataException("Short IIS CSV row."); }
            if (row[offset] != '"') {
                int end = row.IndexOf(',', offset);
                if (end < 0) { end = row.Length; }
                offset = end + 1;
                return row.Substring(start, end - start);
            }
            while (++offset < row.Length) {
                if (row[offset] != '"') { continue; }
                if (offset + 1 < row.Length && row[offset + 1] == '"') { offset++; continue; }
                if (offset + 1 < row.Length && row[offset + 1] != ',') { break; }
                string value = row.Substring(start + 1, offset - start - 1);
                offset += 2;
                return value.Replace("\"\"", "\"");
            }
            throw new InvalidDataException("Unsupported quoted IIS source reference.");
        }

        public static Dictionary<string,RequestLines> Read(string path, string root, Func<bool> cancelled)
        {
            var files = new Dictionary<string,RequestLines>(StringComparer.OrdinalIgnoreCase);
            using (var reader = new StreamReader(path, new UTF8Encoding(false, true), true, 65536)) {
                string header = reader.ReadLine() ?? "";
                if (!header.StartsWith("Comp,Timestamp,SourceFile,SourceLine,", StringComparison.Ordinal)) {
                    throw new InvalidDataException("Unrecognised IIS request header.");
                }
                string row, previous = null;
                RequestLines lines = null;
                long rows = 0;
                while ((row = reader.ReadLine()) != null) {
                    if ((rows++ % 4096) == 0 && cancelled()) { throw new OperationCanceledException("Cancelled during IIS coverage check."); }
                    int offset = 0;
                    Field(row, ref offset); // Comp
                    Field(row, ref offset); // Timestamp
                    string source = Field(row, ref offset);
                    long number;
                    if (!long.TryParse(Field(row, ref offset), out number) || number <= 0 || offset > row.Length) {
                        throw new InvalidDataException("Invalid IIS source line.");
                    }
                    if (source != previous) {
                        if (source.Length == 0 || Path.IsPathRooted(source) || source.Contains(":") ||
                            Array.IndexOf(source.Split('/', '\\'), "..") >= 0) {
                            throw new InvalidDataException("Invalid IIS source path.");
                        }
                        string key = Path.GetFullPath(Path.Combine(root, source));
                        if (!files.TryGetValue(key, out lines)) { files.Add(key, lines = new RequestLines()); }
                        previous = source;
                    }
                    lines.Add(number);
                }
            }
            return files;
        }
    }

    public class W3CBadRow
    {
        public long LineNumber;
        public string Reason;
        public string Text;
    }

    public class W3CSegment
    {
        public string Signature;
        public long FieldsLine;
        public long RowCount;
    }

    public class W3CScanResult
    {
        public string Path;
        public bool IsW3C;
        public long LineCount;
        public long DataRowCount;
        public long BadRowCount;
        public bool EndsWithNewline;
        public List<W3CBadRow> BadRows = new List<W3CBadRow>();
        public List<W3CSegment> Segments = new List<W3CSegment>();

        public string[] Signatures
        {
            get
            {
                List<string> list = new List<string>();
                foreach (W3CSegment segment in Segments)
                {
                    if (segment.RowCount > 0 && !list.Contains(segment.Signature)) { list.Add(segment.Signature); }
                }
                return list.ToArray();
            }
        }

        public long RowCountFor(string signature)
        {
            long total = 0;
            foreach (W3CSegment segment in Segments)
            {
                if (segment.Signature == signature) { total += segment.RowCount; }
            }
            return total;
        }

        public bool NeedsRepair
        {
            get { return BadRowCount > 0 || Signatures.Length > 1; }
        }
    }

    // Reads and checks IIS W3C logs byte by byte, so no text is re-encoded.
    // Log Parser 2.2 joins a short row to the next row, pushes extra fields
    // into the last column, keeps the first #Fields set for the whole file,
    // and stops with no output on a cut-off last row. This class finds those
    // rows so Ibis can leave them out of a working copy and report them.
    public static class W3CLog
    {
        public const int MaxLineBytes = 1048576;
        public const string RemovedLine = "#Remark: line removed by Ibis";

        private class Line
        {
            public byte[] Bytes;
            public bool Oversize;
            public bool HadNewline;
        }

        private static IEnumerable<Line> ReadLines(Stream stream)
        {
            MemoryStream current = new MemoryStream();
            bool oversize = false;
            byte[] buffer = new byte[65536];
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                int start = 0;
                for (int i = 0; i < read; i++)
                {
                    if (buffer[i] != (byte)'\n') { continue; }
                    Append(current, buffer, start, i - start, ref oversize);
                    yield return Finish(current, oversize, true);
                    current = new MemoryStream();
                    oversize = false;
                    start = i + 1;
                }
                Append(current, buffer, start, read - start, ref oversize);
            }
            if (current.Length > 0 || oversize)
            {
                yield return Finish(current, oversize, false);
            }
        }

        private static void Append(MemoryStream current, byte[] buffer, int offset, int count, ref bool oversize)
        {
            if (count <= 0) { return; }
            long room = MaxLineBytes - current.Length;
            if (room <= 0) { oversize = true; return; }
            if (count > room) { oversize = true; count = (int)room; }
            current.Write(buffer, offset, count);
        }

        private static Line Finish(MemoryStream current, bool oversize, bool hadNewline)
        {
            byte[] bytes = current.ToArray();
            if (bytes.Length > 0 && bytes[bytes.Length - 1] == (byte)'\r')
            {
                Array.Resize(ref bytes, bytes.Length - 1);
            }
            Line line = new Line();
            line.Bytes = bytes;
            line.Oversize = oversize;
            line.HadNewline = hadNewline;
            return line;
        }

        private static int ContentStart(byte[] bytes, long lineNumber)
        {
            if (lineNumber == 1 && bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) { return 3; }
            return 0;
        }

        private static bool IsBlank(byte[] bytes, int start)
        {
            for (int i = start; i < bytes.Length; i++)
            {
                if (bytes[i] != (byte)' ' && bytes[i] != (byte)'\t') { return false; }
            }
            return true;
        }

        private static string FieldsSignature(byte[] bytes, int start)
        {
            string text = Encoding.UTF8.GetString(bytes, start, bytes.Length - start);
            if (!text.StartsWith("#Fields:", StringComparison.OrdinalIgnoreCase)) { return null; }
            string[] names = text.Substring(8).Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            return string.Join(" ", names);
        }

        private static int CountFields(byte[] bytes, int start)
        {
            int count = 1;
            for (int i = start; i < bytes.Length; i++)
            {
                if (bytes[i] == (byte)' ') { count++; }
            }
            return count;
        }

        private static bool HasNul(byte[] bytes)
        {
            return Array.IndexOf(bytes, (byte)0) >= 0;
        }

        // Returns null for a good row, otherwise the reason it is bad.
        private static string CheckRow(Line line, int start, string signature, int fieldCount)
        {
            if (line.Oversize) { return "line longer than 1 MB"; }
            if (HasNul(line.Bytes)) { return "contains NUL bytes (often a log cut off by a crash or power loss)"; }
            if (signature == null) { return "row before any #Fields directive"; }
            int count = CountFields(line.Bytes, start);
            if (count != fieldCount)
            {
                string reason = count + " fields, expected " + fieldCount;
                if (!line.HadNewline) { reason += " (last line of the file, cut off)"; }
                return reason;
            }
            return null;
        }

        private static string Preview(byte[] bytes)
        {
            int length = Math.Min(bytes.Length, 1000);
            string text = Encoding.UTF8.GetString(bytes, 0, length).Replace("\0", "\\0");
            if (bytes.Length > length) { text += "..."; }
            return text;
        }

        public static W3CScanResult Scan(string path, int maxBadRowsKept)
        {
            return Scan(path, maxBadRowsKept, null, null);
        }

        public static W3CScanResult Scan(string path, int maxBadRowsKept, RequestLines expected, Func<bool> cancelled)
        {
            W3CScanResult result = new W3CScanResult();
            result.Path = path;
            string signature = null;
            int fieldCount = 0;
            W3CSegment segment = null;
            bool sawContent = false;
            long lineNumber = 0;

            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 65536))
            {
                foreach (Line line in ReadLines(stream))
                {
                    lineNumber++;
                    if (cancelled != null && lineNumber % 4096 == 0 && cancelled()) {
                        throw new OperationCanceledException("Cancelled while checking the original IIS log.");
                    }
                    result.EndsWithNewline = line.HadNewline;
                    int start = ContentStart(line.Bytes, lineNumber);
                    if (!line.Oversize && IsBlank(line.Bytes, start)) { continue; }

                    if (!sawContent)
                    {
                        sawContent = true;
                        result.IsW3C = line.Bytes.Length > start && line.Bytes[start] == (byte)'#';
                        if (!result.IsW3C) { break; }
                    }

                    if (!line.Oversize && line.Bytes.Length > start && line.Bytes[start] == (byte)'#')
                    {
                        string fields = FieldsSignature(line.Bytes, start);
                        if (fields != null)
                        {
                            signature = fields;
                            fieldCount = fields.Length == 0 ? 0 : fields.Split(' ').Length;
                            segment = new W3CSegment();
                            segment.Signature = signature;
                            segment.FieldsLine = lineNumber;
                            result.Segments.Add(segment);
                        }
                        continue;
                    }

                    string reason = CheckRow(line, start, signature, fieldCount);
                    if (reason == null)
                    {
                        if (expected != null && !expected.Contains(lineNumber)) { return null; }
                        result.DataRowCount++;
                        segment.RowCount++;
                        continue;
                    }

                    result.BadRowCount++;
                    if (result.BadRows.Count < maxBadRowsKept)
                    {
                        W3CBadRow bad = new W3CBadRow();
                        bad.LineNumber = lineNumber;
                        bad.Reason = reason;
                        bad.Text = Preview(line.Bytes);
                        result.BadRows.Add(bad);
                    }
                }
            }

            result.LineCount = lineNumber;
            return result;
        }

        // Writes a copy that Log Parser can read safely: every line stays on
        // its own line number, so Log Parser's RowNumber still matches the
        // source file. Rows that are bad, or that belong to another #Fields
        // set, become a #Remark line. Returns the number of rows kept.
        public static long WriteFilteredCopy(string sourcePath, string destinationPath, string keepSignature)
        {
            byte[] removed = Encoding.ASCII.GetBytes(RemovedLine);
            byte[] newline = new byte[] { (byte)'\r', (byte)'\n' };
            string signature = null;
            int fieldCount = 0;
            long lineNumber = 0;
            long kept = 0;

            using (FileStream input = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 65536))
            using (FileStream output = new FileStream(destinationPath, FileMode.Create, FileAccess.Write, FileShare.Read, 65536))
            {
                foreach (Line line in ReadLines(input))
                {
                    lineNumber++;
                    int start = ContentStart(line.Bytes, lineNumber);
                    byte[] write = line.Bytes;

                    if (line.Oversize)
                    {
                        write = removed;
                    }
                    else if (IsBlank(line.Bytes, start))
                    {
                        write = line.Bytes;
                    }
                    else if (line.Bytes.Length > start && line.Bytes[start] == (byte)'#')
                    {
                        string fields = FieldsSignature(line.Bytes, start);
                        if (fields != null)
                        {
                            signature = fields;
                            fieldCount = fields.Length == 0 ? 0 : fields.Split(' ').Length;
                            if (signature != keepSignature) { write = removed; }
                        }
                    }
                    else if (signature == keepSignature && CheckRow(line, start, signature, fieldCount) == null)
                    {
                        kept++;
                    }
                    else
                    {
                        write = removed;
                    }

                    output.Write(write, 0, write.Length);
                    output.Write(newline, 0, newline.Length);
                }
            }

            return kept;
        }
    }
}
'@

function Initialize-IbisIisW3CLogType {
    [CmdletBinding()]
    param()

    # Types live for the whole process, so compile once per session.
    if (-not ('IbisIis.W3CLog' -as [type])) {
        Add-Type -TypeDefinition $script:IbisIisW3CSource -Language CSharp
    }
}

function Get-IbisIisW3CLogScan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath,

        [int]$MaxBadRowsKept = 1000
    )

    Initialize-IbisIisW3CLogType
    [IbisIis.W3CLog]::Scan($LiteralPath, $MaxBadRowsKept)
}

function Write-IbisIisW3CFilteredCopy {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePath,

        [Parameter(Mandatory = $true)]
        [string]$DestinationPath,

        [Parameter(Mandatory = $true)]
        [string]$Signature
    )

    Initialize-IbisIisW3CLogType
    $parent = Split-Path -Path $DestinationPath -Parent
    if (-not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
    [IbisIis.W3CLog]::WriteFilteredCopy($SourcePath, $DestinationPath, $Signature)
}

function ConvertTo-IbisWow64VisiblePath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    # Log Parser is 32-bit. On 64-bit Windows a 32-bit process that opens
    # C:\Windows\System32\... is silently sent to SysWOW64, so a live system
    # drive used as the source would show the wrong folder. Sysnative is the
    # alias a 32-bit process uses to reach the real System32. Evidence on any
    # other drive letter is not affected.
    if (-not [Environment]::Is64BitOperatingSystem -or [string]::IsNullOrWhiteSpace($env:SystemRoot)) {
        return $Path
    }

    $system32 = [System.IO.Path]::Combine($env:SystemRoot, 'System32') + '\'
    if ($Path.StartsWith($system32, [System.StringComparison]::OrdinalIgnoreCase)) {
        return [System.IO.Path]::Combine($env:SystemRoot, 'Sysnative') + '\' + $Path.Substring($system32.Length)
    }

    $Path
}

function Get-IbisIisLogLocation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [AllowNull()]
        [object]$ApplicationHostSummary
    )

    $servicePattern = '^(W3SVC|FTPSVC|MSFTPSVC|SMTPSVC|NNTPSVC)\d*$'
    $locations = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $offEvidence = @()
    $siteByService = @{}
    $roots = @(
        [pscustomobject]@{ Path = [System.IO.Path]::Combine($SourceRoot, 'inetpub\logs\LogFiles'); Origin = 'Default IIS log folder' },
        [pscustomobject]@{ Path = [System.IO.Path]::Combine($SourceRoot, 'Windows\System32\LogFiles'); Origin = 'Legacy IIS 6 log folder' }
    )

    $add = {
        param([string]$Path, [string]$Origin, [string]$SiteName)
        if (-not (Test-Path -LiteralPath $Path -PathType Container)) { return }
        $key = $Path.TrimEnd('\').ToLowerInvariant()
        if ($seen.ContainsKey($key)) { return }
        $seen[$key] = $true
        $service = Split-Path -Path $Path.TrimEnd('\') -Leaf
        $locations.Add([pscustomobject]@{ Service = $service; OutputName = $service; Path = $Path.TrimEnd('\'); Origin = $Origin; SiteName = $SiteName })
    }

    if ($null -ne $ApplicationHostSummary) {
        foreach ($site in @($ApplicationHostSummary.Sites)) {
            $siteByService[[string]$site.Service] = [string]$site.SiteName
            if ($site.LogFolderInEvidence) {
                & $add $site.LogFolderEvidence 'applicationHost.config' $site.SiteName
                $roots += [pscustomobject]@{ Path = (Split-Path -Path $site.LogFolderEvidence -Parent); Origin = 'Log folder named in applicationHost.config' }
            }
            else {
                $offEvidence += $site
            }
        }
    }

    # Also list every service folder beside the configured ones, so logs of a
    # site that was later deleted from the config are not missed.
    $rootSeen = @{}
    foreach ($root in $roots) {
        $rootKey = $root.Path.TrimEnd('\').ToLowerInvariant()
        if ($rootSeen.ContainsKey($rootKey)) { continue }
        $rootSeen[$rootKey] = $true
        if (-not (Test-Path -LiteralPath $root.Path -PathType Container)) { continue }
        foreach ($directory in @(Get-ChildItem -LiteralPath $root.Path -Directory -Force -ErrorAction SilentlyContinue | Sort-Object Name)) {
            if ($directory.Name -notmatch $servicePattern) { continue }
            & $add $directory.FullName $root.Origin $siteByService[$directory.Name]
        }
    }

    & $add ([System.IO.Path]::Combine($SourceRoot, 'Windows\System32\LogFiles\HTTPERR')) 'HTTP.sys error log folder' ''

    # Two folders can share a name, for example W3SVC1 in both the IIS 6 and
    # the current folder after an upgrade. Each still needs its own CSV.
    $nameCount = @{}
    foreach ($location in $locations) {
        $nameKey = $location.Service.ToUpperInvariant()
        if ($nameCount.ContainsKey($nameKey)) {
            $nameCount[$nameKey]++
            $location.OutputName = '{0}-{1}' -f $location.Service, $nameCount[$nameKey]
        }
        else {
            $nameCount[$nameKey] = 1
        }
    }

    [pscustomobject]@{
        Locations = $locations.ToArray()
        OffEvidence = @($offEvidence)
    }
}

function Get-IbisLogParserArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [string[]]$InputPaths,

        [switch]$Utf8Input
    )

    # -i:W3C, not -i:IISW3C: IISW3C returns no rows at all for a log with a
    # field it does not know, which includes every FTP log and any site that
    # logs a custom field such as X-Forwarded-For. -oCodepage:65001 keeps
    # non-ASCII text intact in the CSV. -e:-1 keeps going past parse errors.
    $from = (@($InputPaths | ForEach-Object { "'" + $_ + "'" })) -join ', '
    $arguments = @("SELECT * INTO '$OutputPath' FROM $from", '-i:W3C', '-o:CSV', '-oCodepage:65001', '-e:-1')
    if ($Utf8Input) {
        $arguments += '-iCodepage:65001'
    }

    $arguments
}

function Get-IbisLogParserExitCodeMessage {
    [CmdletBinding()]
    param(
        [AllowNull()]
        $ExitCode
    )

    if ($null -eq $ExitCode) {
        return 'Log Parser gave no exit code.'
    }

    $code = [int]$ExitCode
    if ($code -eq 0) { return 'Log Parser completed.' }
    if ($code -eq 1) { return 'Log Parser completed with parse errors (exit code 1).' }
    if ($code -lt 0) {
        # Log Parser returns a COM error code (HRESULT), not a crash code.
        $hex = '0x{0:X8}' -f ([uint32]('0x{0:X8}' -f $code))
        return "Log Parser stopped with error $hex. This is an error report from Log Parser, not a crash."
    }

    "Log Parser exited with code $code."
}

function ConvertFrom-IbisLogParserOutput {
    [CmdletBinding()]
    param(
        [AllowEmptyString()]
        [AllowNull()]
        [string]$Text
    )

    $value = [string]$Text
    $processed = [regex]::Match($value, 'Elements processed:\s*(\d+)')
    $output = [regex]::Match($value, 'Elements output:\s*(\d+)')
    $parseErrors = [regex]::Match($value, '(\d+) parse errors? occurred')
    $errorLines = @($value -split "`r?`n" | Where-Object { $_ -match '^\s*(Error|WARNING):' -or $_ -match '^\s*LogFile ' } | ForEach-Object { $_.Trim() })

    [pscustomobject]@{
        ElementsProcessed = if ($processed.Success) { [long]$processed.Groups[1].Value } else { $null }
        ElementsOutput = if ($output.Success) { [long]$output.Groups[1].Value } else { $null }
        ParseErrorCount = if ($parseErrors.Success) { [long]$parseErrors.Groups[1].Value } else { 0 }
        ErrorText = ($errorLines -join ' ')
    }
}

function New-IbisIisLogParserServicePlan {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Location,

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [Parameter(Mandatory = $true)]
        [string]$WorkingDirectory,

        [AllowEmptyString()]
        [string]$Hostname = '',

        [int]$MaxCommandLength = 30000,

        [int]$MaxInputPathLength = 240,

        [int]$MaxBadRowsKeptPerFile = 1000
    )

    # Checks every log in one service folder, then plans one Log Parser run per
    # #Fields set. Clean files are read where they are. A file with bad rows,
    # more than one #Fields set, or a path Log Parser cannot open gets a fixed
    # copy under _Working (this function writes those copies).
    $files = @(Get-ChildItem -LiteralPath $Location.Path -Filter '*.log' -File -Force -ErrorAction SilentlyContinue | Sort-Object Name)
    $excluded = @()
    $scans = @()
    $badRows = New-Object System.Collections.Generic.List[object]
    $badRowTotal = 0
    $badRowsNotListed = 0

    foreach ($file in $files) {
        if ($file.Length -eq 0) {
            $excluded += [pscustomobject]@{ SourcePath = $file.FullName; Reason = 'Zero-byte file.' }
            continue
        }

        try {
            $scan = Get-IbisIisW3CLogScan -LiteralPath $file.FullName -MaxBadRowsKept $MaxBadRowsKeptPerFile
        }
        catch {
            $excluded += [pscustomobject]@{ SourcePath = $file.FullName; Reason = "Could not be read: $($_.Exception.Message)" }
            continue
        }

        if (-not $scan.IsW3C) {
            $excluded += [pscustomobject]@{ SourcePath = $file.FullName; Reason = 'Not W3C text: the first line does not start with #. IIS native, NCSA and binary logs are not parsed.' }
            continue
        }

        $badRowTotal += $scan.BadRowCount
        $badRowsNotListed += ($scan.BadRowCount - $scan.BadRows.Count)
        foreach ($badRow in $scan.BadRows) {
            $badRows.Add([pscustomobject]@{ SourceFile = $file.FullName; LineNumber = $badRow.LineNumber; Reason = $badRow.Reason; Text = $badRow.Text })
        }

        if ($scan.Signatures.Length -eq 0) {
            $reason = 'No data rows.'
            if ($scan.BadRowCount -gt 0) { $reason = "No usable data rows; $($scan.BadRowCount) bad row(s) listed in the rejected rows file." }
            $excluded += [pscustomobject]@{ SourcePath = $file.FullName; Reason = $reason }
            continue
        }

        $scans += $scan
    }

    $signatures = @()
    foreach ($scan in $scans) {
        foreach ($signature in $scan.Signatures) {
            if ($signatures -notcontains $signature) { $signatures += $signature }
        }
    }

    $utf8Input = ($Location.Service -eq 'HTTPERR') -or (@($scans | Where-Object { (Split-Path -Path $_.Path -Leaf) -like 'u_*' }).Count -gt 0)
    $parts = @()
    for ($index = 0; $index -lt $signatures.Count; $index++) {
        $partNumber = $index + 1
        $signature = $signatures[$index]
        $nameSuffix = if ($partNumber -gt 1) { '-part{0}' -f $partNumber } else { '' }
        $outputPath = Join-Path $OutputDirectory (New-IbisHostPrefixedFileName -Hostname $Hostname -Suffix ('IIS-{0}{1}.csv' -f $Location.OutputName, $nameSuffix))
        $stageDirectory = [System.IO.Path]::Combine($WorkingDirectory, 'stage', $Location.OutputName, ('part{0}' -f $partNumber))
        $members = @($scans | Where-Object { $_.RowCountFor($signature) -gt 0 })

        $inputs = @()
        $staged = @()
        $stagedPaths = @{}
        foreach ($member in $members) {
            $visiblePath = ConvertTo-IbisWow64VisiblePath -Path $member.Path
            $reasons = @()
            if ($member.BadRowCount -gt 0) { $reasons += 'bad rows left out' }
            if ($member.Signatures.Length -gt 1) { $reasons += 'more than one #Fields set' }
            if ($visiblePath.Length -gt $MaxInputPathLength) { $reasons += 'path too long for Log Parser' }
            if ($visiblePath.Contains("'")) { $reasons += 'path contains a single quote' }

            if ($reasons.Count -gt 0) {
                $stagedPath = Join-Path $stageDirectory (Split-Path -Path $member.Path -Leaf)
                $rowsKept = Write-IbisIisW3CFilteredCopy -SourcePath $member.Path -DestinationPath $stagedPath -Signature $signature
                $staged += [pscustomobject]@{ SourcePath = $member.Path; StagedPath = $stagedPath; RowsKept = $rowsKept; Reason = ($reasons -join '; ') }
                $stagedPaths[$member.Path] = $true
                $inputs += $stagedPath
            }
            else {
                $inputs += $visiblePath
            }
        }

        # A long list of files does not fit on one command line. Then every
        # file of this part goes into the stage folder and Log Parser reads it
        # with a wildcard.
        $commandLength = $outputPath.Length + 120
        foreach ($inputPath in $inputs) { $commandLength += $inputPath.Length + 4 }
        if ($commandLength -gt $MaxCommandLength) {
            foreach ($member in $members) {
                if ($stagedPaths.ContainsKey($member.Path)) { continue }
                $stagedPath = Join-Path $stageDirectory (Split-Path -Path $member.Path -Leaf)
                $rowsKept = Write-IbisIisW3CFilteredCopy -SourcePath $member.Path -DestinationPath $stagedPath -Signature $signature
                $staged += [pscustomobject]@{ SourcePath = $member.Path; StagedPath = $stagedPath; RowsKept = $rowsKept; Reason = 'too many files for one command line' }
            }
            $inputs = @(Join-Path $stageDirectory '*.log')
        }

        $expectedRows = 0
        foreach ($member in $members) { $expectedRows += $member.RowCountFor($signature) }

        # Where this #Fields set first appears, so the parts note can say
        # where the logging change happened. Files are in name order, which
        # for u_exYYMMDD names is date order.
        $firstSeenPath = $null
        $firstSeenLine = $null
        foreach ($member in $members) {
            $firstSegment = @($member.Segments | Where-Object { $_.Signature -eq $signature -and $_.RowCount -gt 0 }) | Select-Object -First 1
            if ($firstSegment) {
                $firstSeenPath = $member.Path
                $firstSeenLine = $firstSegment.FieldsLine
                break
            }
        }

        $parts += [pscustomobject]@{
            Part = $partNumber
            Fields = $signature
            FirstSeenPath = $firstSeenPath
            FirstSeenLine = $firstSeenLine
            OutputPath = $outputPath
            SourceFiles = @($members | ForEach-Object { $_.Path })
            InputPaths = @($inputs)
            StagedFiles = @($staged)
            ExpectedRows = $expectedRows
            ArgumentList = @(Get-IbisLogParserArgumentList -OutputPath $outputPath -InputPaths $inputs -Utf8Input:$utf8Input)
        }
    }

    [pscustomobject]@{
        Service = $Location.Service
        OutputName = $Location.OutputName
        SourcePath = $Location.Path
        Origin = $Location.Origin
        SiteName = $Location.SiteName
        LogFileCount = $files.Count
        UsableFileCount = $scans.Count
        ExcludedFiles = @($excluded)
        BadRowCount = $badRowTotal
        BadRowsNotListed = $badRowsNotListed
        BadRows = $badRows.ToArray()
        Utf8Input = [bool]$utf8Input
        Parts = @($parts)
    }
}

function Write-IbisIisLogParserPartsNote {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Plan,

        [AllowEmptyCollection()]
        [object[]]$PartResults = @(),

        [Parameter(Mandatory = $true)]
        [string]$OutputDirectory,

        [AllowEmptyString()]
        [string]$Hostname = ''
    )

    # A -part2 CSV beside the main one is easy to miss or to mistake for a
    # duplicate. This note sits beside them and says what they are.
    $parts = @($Plan.Parts)
    if ($parts.Count -lt 2) {
        return $null
    }

    $title = $Plan.Service
    if (-not [string]::IsNullOrWhiteSpace([string]$Plan.SiteName)) {
        $title = '{0} ({1})' -f $Plan.Service, $Plan.SiteName
    }
    $notePath = Join-Path $OutputDirectory (New-IbisHostPrefixedFileName -Hostname $Hostname -Suffix ('IIS-{0}-Parts-Explained.txt' -f $Plan.OutputName))

    $lines = New-Object System.Collections.Generic.List[string]
    $heading = "IIS log columns changed: $title"
    $lines.Add($heading)
    $lines.Add(('=' * $heading.Length))
    $lines.Add('')
    $lines.Add("Ibis wrote $($parts.Count) CSV files for this service, not one, because the")
    $lines.Add('columns in its IIS logs changed. A CSV can have only one set of column')
    $lines.Add('names, so each set of columns has its own CSV. No rows are duplicated:')
    $lines.Add('each row is in exactly one of the CSV files.')
    $lines.Add('')
    $lines.Add('Why the columns change')
    $lines.Add('- Each IIS log has a "#Fields" line. It names the columns of the rows after it.')
    $lines.Add('- When someone changes which fields IIS logs (in IIS Manager: Logging >')
    $lines.Add('  Select Fields, or in applicationHost.config), IIS writes a new #Fields line,')
    $lines.Add('  and the rows after it have different columns.')
    $lines.Add('- IIS also repeats the #Fields line after a restart. That does not make a new')
    $lines.Add('  part unless the columns are different.')
    $lines.Add('')
    $lines.Add('Why this can matter')
    $lines.Add('- A change of logged fields means the IIS logging settings were changed.')
    $lines.Add('  Check when it happened (see "First seen" below) and who could have done it.')
    $lines.Add('  A field that stops being logged can hide activity.')
    $lines.Add('')
    $lines.Add('Why Ibis does not put everything in one CSV')
    $lines.Add('- Log Parser 2.2 keeps the first set of columns for the whole run. It pushes')
    $lines.Add('  the extra values of later rows into the last column, with no error, so')
    $lines.Add('  those rows would have wrong values.')
    $lines.Add('')
    $lines.Add('The CSV files')

    $firstFields = @(([string]$parts[0].Fields) -split ' ' | Where-Object { $_ })
    foreach ($part in $parts) {
        $result = @($PartResults | Where-Object { $_.Part -eq $part.Part }) | Select-Object -First 1
        $fields = @(([string]$part.Fields) -split ' ' | Where-Object { $_ })
        $lines.Add('')
        $lines.Add(('Part {0}: {1}' -f $part.Part, (Split-Path -Path $part.OutputPath -Leaf)))
        $rowsText = '  Rows: {0} good row(s) in the logs' -f $part.ExpectedRows
        if ($result -and $null -ne $result.RowsOutput) {
            $rowsText = '{0}; Log Parser wrote {1}' -f $rowsText, $result.RowsOutput
        }
        if ($result -and $result.Status -and $result.Status -ne 'Completed') {
            $rowsText = '{0}; status {1}: {2}' -f $rowsText, $result.Status, $result.Message
        }
        $lines.Add($rowsText)
        if ($part.FirstSeenPath) {
            $lines.Add(('  First seen: {0}, line {1}' -f $part.FirstSeenPath, $part.FirstSeenLine))
        }
        $lines.Add(('  Log files: {0}' -f @($part.SourceFiles).Count))
        $lines.Add(('  Columns ({0}): {1}' -f $fields.Count, ($fields -join ' ')))
        if ($part.Part -gt 1) {
            $added = @($fields | Where-Object { $firstFields -notcontains $_ })
            $removed = @($firstFields | Where-Object { $fields -notcontains $_ })
            $addedText = if ($added.Count -gt 0) { $added -join ' ' } else { 'none' }
            $removedText = if ($removed.Count -gt 0) { $removed -join ' ' } else { 'none' }
            $lines.Add(('  Compared with part 1: added {0}; removed {1}' -f $addedText, $removedText))
            if ($added.Count -eq 0 -and $removed.Count -eq 0) {
                $lines.Add('  (Same columns in a different order.)')
            }
        }
    }

    $lines.Add('')
    $lines.Add('How to read them')
    $lines.Add('- To see all activity for this service, read every part. One log file can')
    $lines.Add('  hold rows of more than one part, if the change happened during that day.')
    $lines.Add('- RowNumber is the line number in the original log file, also for rows that')
    $lines.Add('  Ibis read from a fixed copy under _Working.')
    $lines.Add('- IIS log date and time are UTC unless the site uses local time rollover.')
    $lines.Add('- Details for each part are in _Working\' + (New-IbisHostPrefixedFileName -Hostname $Hostname -Suffix 'IIS-LogParser.json') + '.')

    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }
    [System.IO.File]::WriteAllText($notePath, (($lines.ToArray() -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
    $notePath
}

function Get-IbisIisLogDiscovery {
    param([Parameter(Mandatory = $true)][string]$SourceRoot)

    $applicationHostPath = [System.IO.Path]::Combine((Get-IbisIisConfigPath -SourceRoot $SourceRoot), 'applicationHost.config')
    $warnings = @()
    $applicationHost = $null
    if (Test-Path -LiteralPath $applicationHostPath -PathType Leaf) {
        try {
            $applicationHost = Get-IbisIisApplicationHostSummary -ApplicationHostConfigPath $applicationHostPath -SourceRoot $SourceRoot
        }
        catch {
            $warnings += "applicationHost.config could not be read as XML, so only the default log folders were searched: $($_.Exception.Message)"
        }
    }

    $discovery = Get-IbisIisLogLocation -SourceRoot $SourceRoot -ApplicationHostSummary $applicationHost
    foreach ($site in @($discovery.OffEvidence)) {
        $warnings += "$($site.Service) ($($site.SiteName)) logs to $($site.LogFolder). $($site.LogFolderNote)"
    }
    [pscustomobject]@{ Locations = $discovery.Locations; Warnings = $warnings }
}

function Invoke-IbisIisLogParser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST',

        [string]$ProgressPath,

        [int]$ProgressIndex = 0,

        [int]$ProgressTotal = 0
    )

    $moduleName = 'Log Parser (IIS logs to CSV)'
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Get-IbisIisToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'LogParser'
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    $discovery = Get-IbisIisLogDiscovery -SourceRoot $SourceRoot
    $warnings = @($discovery.Warnings)

    $locations = @($discovery.Locations | Where-Object {
        @(Get-ChildItem -LiteralPath $_.Path -Filter '*.log' -File -Force -ErrorAction SilentlyContinue | Where-Object { $_.Length -gt 0 }).Count -gt 0
    })

    if ($locations.Count -eq 0) {
        $message = 'No IIS log files were found (W3SVC, FTPSVC, SMTPSVC or HTTPERR folders with .log files).'
        if ($warnings.Count -gt 0) { $message = "$message $($warnings -join ' ')" }
        return [pscustomobject]@{
            ModuleId = 'iis-logparser'
            Status = 'Skipped'
            SourceDirectory = $SourceRoot
            HostOutputRoot = $hostOutputRoot
            OutputDirectory = $outputDirectory
            JsonPath = $null
            Message = $message
        }
    }

    if (-not (Test-Path -LiteralPath $workingsDirectory)) { New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null }
    $summaryPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'IIS-LogParser.json')

    $toolPath = $null
    $toolMessage = $null
    $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'logparser'
    if ($null -eq $tool) {
        $toolMessage = 'Log Parser is not configured (tools\logparser.json is missing).'
    }
    else {
        $toolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $toolPath -PathType Leaf)) {
            $toolMessage = "Log Parser is missing at: $toolPath. Use Download Missing Tools on the Setup tools tab."
        }
    }

    $serviceResults = @()
    if ($toolMessage) {
        foreach ($location in $locations) {
            $serviceResults += [pscustomobject]@{ Service = $location.Service; SourcePath = $location.Path; Status = 'Failed'; Message = $toolMessage }
        }
    }
    else {
        $serviceIndex = 0
        foreach ($location in $locations) {
            $serviceIndex++
            $label = '{0} ({1} of {2})' -f $location.Service, $serviceIndex, $locations.Count
            if (Test-IbisProcessCancellationRequested) {
                $serviceResults += [pscustomobject]@{ Service = $location.Service; SourcePath = $location.Path; Status = 'Cancelled'; Message = 'Not run: the analyst cancelled the run.' }
                continue
            }

            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'iis-logparser' -ToolName $moduleName -Stage 'IIS service' -Message "${label}: checking log files in $($location.Path)" -Index $ProgressIndex -Total $ProgressTotal -Status 'Info'
            try {
                $plan = New-IbisIisLogParserServicePlan -Location $location -OutputDirectory $outputDirectory -WorkingDirectory $workingsDirectory -Hostname $safeHost
            }
            catch {
                $serviceResults += [pscustomobject]@{ Service = $location.Service; SourcePath = $location.Path; Status = 'Failed'; Message = "Could not check the log files: $($_.Exception.Message)" }
                Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'iis-logparser' -ToolName $moduleName -Stage 'IIS service' -Message "${label}: Failed - could not check the log files." -Index $ProgressIndex -Total $ProgressTotal -Status 'Failed'
                continue
            }

            $rejectedRowsPath = $null
            if ($plan.BadRows.Count -gt 0) {
                $rejectedRowsPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix ('IIS-{0}-RejectedRows.csv' -f $plan.OutputName))
                $csvOptions = @{ LiteralPath = $rejectedRowsPath; Encoding = 'UTF8' }
                if ($PSVersionTable.PSVersion.Major -lt 6) { $csvOptions['NoTypeInformation'] = $true }
                $plan.BadRows | Select-Object SourceFile, LineNumber, Reason, Text | Export-Csv @csvOptions
            }

            $partResults = @()
            foreach ($part in $plan.Parts) {
                if (Test-IbisProcessCancellationRequested) {
                    $partResults += [pscustomobject]@{ Part = $part.Part; OutputPath = $part.OutputPath; Status = 'Cancelled'; Message = 'Not run: the analyst cancelled the run.' }
                    continue
                }

                $processResult = Invoke-IbisProcessCapture -FilePath $toolPath -ArgumentList $part.ArgumentList -WorkingDirectory (Split-Path -Path $toolPath -Parent)
                $stats = ConvertFrom-IbisLogParserOutput -Text ($processResult.StandardOutput + [Environment]::NewLine + $processResult.StandardError)
                $exitMessage = Get-IbisLogParserExitCodeMessage -ExitCode $processResult.ExitCode
                $partStatus = 'Completed'
                $partMessage = '{0} row(s) written.' -f $stats.ElementsOutput
                $savedOutput = @()
                $moved = $null

                if ($processResult.Cancelled) {
                    $partStatus = 'Cancelled'
                    $partMessage = 'Stopped: the analyst cancelled the run.'
                }
                elseif ($processResult.ExitCode -ne 0 -and $processResult.ExitCode -ne 1) {
                    $partStatus = 'Failed'
                    $partMessage = "$exitMessage $($stats.ErrorText)".Trim()
                }
                elseif ($processResult.ExitCode -eq 1) {
                    $partStatus = 'Completed With Warnings'
                    $partMessage = "{0} {1} row(s) written, {2} parse error(s)." -f $exitMessage, $stats.ElementsOutput, $stats.ParseErrorCount
                }
                elseif ($null -eq $stats.ElementsOutput) {
                    $partStatus = 'Completed With Warnings'
                    $partMessage = 'Log Parser completed, but its row count could not be read, so the output was not checked.'
                }
                elseif ($stats.ElementsOutput -ne $part.ExpectedRows) {
                    $partStatus = 'Completed With Warnings'
                    $partMessage = 'Log Parser wrote {0} row(s), but Ibis counted {1} good row(s) in the logs. Check the CSV.' -f $stats.ElementsOutput, $part.ExpectedRows
                }

                if ($partStatus -eq 'Failed' -or $partStatus -eq 'Cancelled') {
                    $savedOutput = @(Save-IbisToolOutputForFailure -WorkingDirectory $workingsDirectory -BaseFileName ([System.IO.Path]::GetFileNameWithoutExtension($part.OutputPath)) -ProcessResult $processResult)
                    # A CSV from a run that stopped is incomplete. Keep it for
                    # review, but not where it reads as a finished result.
                    if (Test-Path -LiteralPath $part.OutputPath -PathType Leaf) {
                        $incompletePath = Join-Path $workingsDirectory ([System.IO.Path]::GetFileNameWithoutExtension($part.OutputPath) + '.incomplete.csv.txt')
                        try {
                            Move-Item -LiteralPath $part.OutputPath -Destination $incompletePath -Force
                            $moved = [pscustomobject]@{ OriginalPath = $part.OutputPath; NewPath = $incompletePath }
                            $partMessage = "$partMessage Partial CSV moved to $incompletePath."
                        }
                        catch {
                            $partMessage = "$partMessage The partial CSV could not be moved: $($_.Exception.Message)"
                        }
                    }
                }

                $partResults += [pscustomobject]@{
                    Part = $part.Part
                    Fields = $part.Fields
                    OutputPath = if ($moved) { $null } else { $part.OutputPath }
                    SourceFiles = $part.SourceFiles
                    StagedFiles = $part.StagedFiles
                    ExpectedRows = $part.ExpectedRows
                    RowsOutput = $stats.ElementsOutput
                    ParseErrorCount = $stats.ParseErrorCount
                    CommandLine = $processResult.CommandLine
                    ExitCode = $processResult.ExitCode
                    SavedToolOutput = $savedOutput
                    MovedOutput = $moved
                    Status = $partStatus
                    Message = $partMessage
                }
            }

            $serviceStatus = 'Completed'
            $partStatuses = @($partResults | ForEach-Object { $_.Status })
            if ($plan.Parts.Count -eq 0) {
                $serviceStatus = 'Skipped'
            }
            elseif (@($partStatuses | Where-Object { $_ -eq 'Failed' -or $_ -eq 'Cancelled' }).Count -eq $partStatuses.Count) {
                $serviceStatus = if ($partStatuses -contains 'Failed') { 'Failed' } else { 'Cancelled' }
            }
            elseif (@($partStatuses | Where-Object { $_ -ne 'Completed' }).Count -gt 0 -or $plan.BadRowCount -gt 0 -or $plan.ExcludedFiles.Count -gt 0) {
                $serviceStatus = 'Completed With Warnings'
            }

            $partsNotePath = $null
            if ($plan.Parts.Count -gt 1) {
                try {
                    $partsNotePath = Write-IbisIisLogParserPartsNote -Plan $plan -PartResults $partResults -OutputDirectory $outputDirectory -Hostname $safeHost
                }
                catch {
                    $warnings += "$($plan.Service): the note that explains the -part CSVs could not be written: $($_.Exception.Message)"
                }
            }

            $rowsWritten = 0
            foreach ($partResult in $partResults) { if ($partResult.RowsOutput) { $rowsWritten += $partResult.RowsOutput } }
            $notes = @('{0} of {1} log file(s) parsed, {2} row(s) written to {3} CSV(s)' -f $plan.UsableFileCount, $plan.LogFileCount, $rowsWritten, @($partResults | Where-Object { $_.OutputPath }).Count)
            if ($plan.Parts.Count -gt 1) {
                $partsText = "the logged columns changed, so there is one CSV per set of columns ($($plan.Parts.Count))"
                if ($partsNotePath) { $partsText = "$partsText; see $partsNotePath" }
                $notes += $partsText
            }
            if ($plan.BadRowCount -gt 0) { $notes += "$($plan.BadRowCount) bad row(s) left out and listed in $rejectedRowsPath" }
            if ($plan.BadRowsNotListed -gt 0) { $notes += "$($plan.BadRowsNotListed) of them not listed (limit 1000 per file)" }
            if ($plan.ExcludedFiles.Count -gt 0) { $notes += "$($plan.ExcludedFiles.Count) file(s) skipped (see ExcludedFiles in the summary JSON)" }
            foreach ($partResult in @($partResults | Where-Object { $_.Status -ne 'Completed' })) { $notes += "part $($partResult.Part): $($partResult.Message)" }
            $serviceMessage = ($notes -join '; ') + '.'

            $serviceResults += [pscustomobject]@{
                Service = $plan.Service
                OutputName = $plan.OutputName
                SiteName = $plan.SiteName
                Origin = $plan.Origin
                SourcePath = $plan.SourcePath
                LogFileCount = $plan.LogFileCount
                UsableFileCount = $plan.UsableFileCount
                Utf8Input = $plan.Utf8Input
                ExcludedFiles = $plan.ExcludedFiles
                BadRowCount = $plan.BadRowCount
                RejectedRowsPath = $rejectedRowsPath
                PartsNotePath = $partsNotePath
                Parts = @($partResults)
                Status = $serviceStatus
                Message = $serviceMessage
            }
            Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'iis-logparser' -ToolName $moduleName -Stage 'IIS service' -Message "${label}: $serviceStatus - $serviceMessage" -Index $ProgressIndex -Total $ProgressTotal -Status $serviceStatus
        }
    }

    $payload = [pscustomobject]@{
        ModuleId = 'iis-logparser'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        ToolPath = $toolPath
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        TimeNote = 'IIS W3C log date and time are UTC unless the site was set to local-time rollover.'
        Services = @($serviceResults)
        Warnings = @($warnings | Select-Object -Unique)
    }
    $payload | ConvertTo-Json -Depth 10 | Out-File -LiteralPath $summaryPath -Encoding UTF8

    $statuses = @($serviceResults | ForEach-Object { $_.Status })
    $failedServices = @($serviceResults | Where-Object { $_.Status -eq 'Failed' } | ForEach-Object { $_.Service })
    $doneServices = @($serviceResults | Where-Object { $_.Status -like 'Completed*' })
    $status = 'Completed'
    if ($toolMessage) {
        $status = 'Failed'
        $message = $toolMessage
    }
    elseif ($doneServices.Count -eq 0) {
        $status = if ($statuses -contains 'Failed') { 'Failed' } elseif ($statuses -contains 'Cancelled') { 'Cancelled' } else { 'Skipped' }
        $message = 'No IIS log service produced a CSV. See the summary JSON for each service.'
    }
    else {
        $message = 'IIS logs parsed for {0} of {1} service(s): {2}.' -f $doneServices.Count, $serviceResults.Count, ((@($doneServices | ForEach-Object { $_.Service })) -join ', ')
        if ($failedServices.Count -gt 0) { $message = "$message Failed: $($failedServices -join ', ')." }
        if (@($statuses | Where-Object { $_ -ne 'Completed' }).Count -gt 0 -or $warnings.Count -gt 0) {
            $status = 'Completed With Warnings'
            $message = "$message See the summary JSON for warnings."
        }
    }

    [pscustomobject]@{
        ModuleId = 'iis-logparser'
        Status = $status
        SourceDirectory = $SourceRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        JsonPath = $summaryPath
        Message = $message
    }
}

function Get-IbisResultTopic {
    param([string]$Category, [string]$Artifact)

    if ($Artifact -eq 'iis') { return 'IIS web activity' }
    if ($Artifact -eq 'auditpol') { return 'Audit policies' }
    if ($Artifact -eq 'app-history') { return 'Application history' }
    switch ($Category) {
        'Accounts' { 'Account usage' }
        'Applications' { 'Installed programs' }
        'BrowserActivity' { 'Browser activity' }
        'Communication' { 'Communication' }
        'ExternalDevices' { 'External devices' }
        'FileAndFolderOpening' { 'File and folder opening' }
        'FileExistence' { 'File system and existence' }
        'FileSystem' { 'File system and existence' }
        'LateralMovement' { 'Lateral movement' }
        'NetworkActivity' { 'Network activity' }
        'Persistence' { 'Startup and persistence' }
        'ProcessExecution' { 'Process execution' }
        'Registry' { 'Registry' }
        'SecurityProducts' { 'Security products' }
        'ShellHistory' { 'Shell history' }
        'SystemInformation' { 'System information' }
        default { if ($Category) { $Category } else { 'Other results' } }
    }
}

function Get-IbisIndexRelativePath {
    param([string]$Root, [string]$Path)

    if (-not $Path -or -not (Test-IbisPathInsideRoot -Path $Path -RootPath $Root)) { return }
    $full = [IO.Path]::GetFullPath($Path).TrimEnd('\')
    if ($full -eq $Root -or -not (Test-Path -LiteralPath $full)) { return }
    $entry = Get-Item -LiteralPath $full -Force
    while ($entry -and $entry.FullName.TrimEnd('\') -ne $Root) {
        if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { return }
        if ($entry -is [IO.FileInfo]) { $entry = $entry.Directory } else { $entry = $entry.Parent }
    }
    if ($entry) { $full.Substring($Root.Length + 1) }
}

function Get-IbisResultsRow {
    param($ModuleResults, $Modules, $SelectedIds, [string]$Root, [string]$Hostname)

    $topics = @{
        'system-summary' = 'System information'
        'velociraptor-results' = 'Collection reports'
        registry = 'Registry'
        amcache = 'File system and existence'
        appcompatcache = 'File system and existence'
        prefetch = 'Process execution'
        'ntfs-metadata' = 'File system and existence'
        srum = 'Network activity'
        'user-artifacts' = 'File and folder opening'
        ual = 'Lateral movement'
        eventlogs = 'Windows Event Logs'
        'duckdb-eventlogs' = 'Windows Event Logs'
        hayabusa = 'Windows Event Logs'
        takajo = 'Windows Event Logs'
        chainsaw = 'Windows Event Logs'
        juntei = 'Collection reports'
        'juntei-timeline' = 'Timeline'
        'juntei-persistence' = 'Startup and persistence'
        'iis-config' = 'IIS web activity'
        'iis-logparser' = 'IIS web activity'
        'iis-juntei' = 'IIS web activity'
        'browser-history' = 'Browser activity'
        'forensic-webhistory' = 'Browser activity'
        usb = 'External devices'
        boobook = 'External devices'
    }
    $seen = @{}
    $makeRow = {
        param($Topic, $Tool, $Computer, $Artifact, $Status, $Path, $Log, $Note)
        [pscustomobject][ordered]@{
            Topic = $Topic; Tool = $Tool; Computer = $Computer; Artifact = $Artifact
            Status = $Status; Result = $Path; Log = $Log; Note = $Note
        }
    }
    foreach ($module in $ModuleResults) {
        $id = $module.ModuleId
        $seen[$id] = $true
        $topic = $topics[$id]
        if (-not $topic) { $topic = 'Other results' }
        $result = $module.Result
        $status = if ($module.ErrorMessage -or -not $result) { 'Failed' } else { $result.Status }
        $done = $status -like 'Completed*'
        $partial = $id -eq 'juntei' -and $status -eq 'Failed' -and $result.Partial -and $result.OutputPath
        $diagnostic = if ($module.FailureSummary) { $module.FailureSummary } else { $result.JsonPath }
        $log = Get-IbisIndexRelativePath $Root $diagnostic
        $path = $null
        $note = ''
        if ($done) {
            $path = Get-IbisIndexRelativePath $Root $result.OutputPath
            if (-not $path) { $path = Get-IbisIndexRelativePath $Root $result.OutputDirectory }
        }
        if ($partial) { $path = Get-IbisIndexRelativePath $Root $result.OutputPath }
        if ($partial -or ($id -in 'juntei','juntei-timeline','juntei-persistence','iis-juntei' -and $done) -or
            ($id -eq 'juntei-timeline' -and $status -eq 'Skipped')) { $note = $result.Message }
        elseif ($status -ne 'Completed') { $note = 'Check the run log and available diagnostics.' }
        & $makeRow $topic $module.ModuleName $Hostname 'Module' $status $path $log $note
        if (-not $done -and -not $partial) { continue }

        if ($id -eq 'juntei' -and $log) {
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
            $parsed = if ($partial) { $summary.StagingPath } else { Join-Path $result.OutputDirectory 'Parsed' }
            foreach ($task in $summary.Report.Tasks) {
                $taskLog = if ($task.Log) { Get-IbisIndexRelativePath $Root (Join-Path $parsed $task.Log) }
                $files = @($task.Files)
                if (-not $files.Count) { $files = @('') }
                foreach ($file in $files) {
                    $category = $task.Category
                    $target = $null
                    $label = $task.Artifact
                    $state = $task.Status
                    $detail = ''
                    if ($file -and $state -eq 'succeeded') {
                        $parts = $file -split '[\\/]'
                        if ($parts.Count -ge 3) { $category = $parts[1] }
                        $label = $parts[-1]
                        $target = Get-IbisIndexRelativePath $Root (Join-Path $parsed $file)
                        if (-not $target) { $state = 'Unavailable' }
                        if ($label -eq 'IIS-SigmaAlerts.csv') { $detail = 'Review source lines and HTTP responses. A match can be a failed attempt.' }
                        if ($task.IisWarning) {
                            if ($target) { $state = 'Completed With Warnings' }
                            $detail = "$($task.IisWarning) $detail".Trim()
                        }
                    }
                    if ($partial) {
                        if ($target) { $state = 'Partial collection' }
                        $detail = "Incomplete collection. $($task.FailureReason) $detail".Trim()
                    }
                    $taskTopic = Get-IbisResultTopic $category $task.Artifact
                    & $makeRow $taskTopic 'Juntei' $task.Comp $label $state $target $taskLog $detail
                }
            }
            continue
        }
        if ($id -eq 'iis-juntei' -and $log) {
            $summary = Get-Content -LiteralPath $result.JsonPath -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($site in $summary.Services) {
                if ($site.CollectionIndex) {
                    & $makeRow $topic 'Juntei IIS' $Hostname $site.Service $site.Status $path $log 'Reused the collection tables. Filter by SourceFile.'
                }
                elseif ($site.Status -like 'Completed*') {
                    foreach ($file in $site.Files) {
                        $target = Get-IbisIndexRelativePath $Root (Join-Path $site.OutputDirectory $file)
                        & $makeRow $topic 'Juntei IIS' $Hostname "$($site.Service) / $file" $site.Status $target $log $site.Message
                    }
                }
                else { & $makeRow $topic 'Juntei IIS' $Hostname $site.Service $site.Status $null $log 'See the service diagnostics.' }
            }
            continue
        }
        if ($id -in 'juntei-timeline','velociraptor-results') { continue }
        foreach ($file in @($module.ChangedFiles | Sort-Object -Unique)) {
            if ($file -notmatch '\.(csv|json|jsonl|txt|tsv|gz)$' -or $file -eq $diagnostic -or $file -eq $result.OutputPath) { continue }
            $target = Get-IbisIndexRelativePath $Root $file
            if (-not $target -or $target -match '(^|\\)(_Working|_Ibis-Failures|_ibis-backup)\\') { continue }
            $fileTopic = $topic
            if ($id -eq 'user-artifacts' -and $target -match 'PSReadLine|ConsoleHost_history') { $fileTopic = 'Shell history' }
            if ($id -eq 'srum' -and $target -match 'AppResource|AppTimeline') { $fileTopic = 'Process execution' }
            if ($id -eq 'registry' -and $target -match 'RR-SOFTWARE-Run') { $fileTopic = 'Startup and persistence' }
            & $makeRow $fileTopic $module.ModuleName $Hostname ([IO.Path]::GetFileName($target)) $status $target $log ''
        }
    }
    foreach ($module in $Modules) {
        if ($seen.ContainsKey($module.id) -or $module.status -ne 'implemented') { continue }
        $state = if ($SelectedIds -contains $module.id) { 'Not run' } else { 'Not selected' }
        $topic = if ($topics[$module.id]) { $topics[$module.id] } else { $module.group }
        & $makeRow $topic $module.name $Hostname 'Module' $state $null $null ''
    }
}

function ConvertTo-IbisIndexLink {
    param([string]$RelativePath, [string]$Label)
    if (-not $RelativePath) { return '' }
    $url = ($RelativePath.Split('\') | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
    '<a href="{0}" title="{1}">{2}</a>' -f $url, [Net.WebUtility]::HtmlEncode($RelativePath), [Net.WebUtility]::HtmlEncode($Label)
}

function Set-IbisIndexFile {
    param([string]$Stage, [string]$Path, [string]$Backup)

    for ($attempt = 0; ; $attempt++) {
        try {
            [IO.File]::Replace($Stage, $Path, $Backup)
            return
        }
        catch [IO.IOException], [UnauthorizedAccessException] {
            if ($attempt -ge 4 -or -not [IO.File]::Exists($Stage) -or [IO.File]::Exists($Backup)) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}

function Write-IbisResultsIndex {
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][object[]]$ModuleResults,
        [object[]]$Modules,
        [string[]]$SelectedIds,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)][string]$HostOutputRoot,
        [string]$Hostname = ''
    )
    $ErrorActionPreference = 'Stop'
    if (-not (Test-Path -LiteralPath $HostOutputRoot -PathType Container)) { return }
    $root = (Get-Item -LiteralPath $HostOutputRoot -Force).FullName.TrimEnd('\')
    if ((Test-IbisPathInsideRoot $root $SourceRoot) -or (Test-IbisPathInsideRoot $SourceRoot $root)) { throw 'Results and evidence overlap.' }
    $ancestor = [IO.DirectoryInfo]::new($root)
    while ($ancestor) {
        if ($ancestor.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Cannot publish through a redirected folder.' }
        $ancestor = $ancestor.Parent
    }
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $rows = @(Get-IbisResultsRow $ModuleResults $Modules $SelectedIds $root $safeHost)
    if (-not @($rows | Where-Object { $_.Result -or $_.Log -or $_.Status -like 'Completed*' }).Count) { return }

    # Name it for Ibis: it indexes every module in the run, not one tool.
    $name = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Ibis-Results'
    $base = Join-Path $root $name
    $marker = '<!-- Ibis results index v1 -->'
    $replacePair = $false
    $warning = ''
    # Claim only matching generated pairs. Never replace an analyst's own Results file.
    if ((Test-Path -LiteralPath "$base.html") -or (Test-Path -LiteralPath "$base.csv")) {
        if (-not (Test-Path -LiteralPath "$base.html" -PathType Leaf) -or
            -not (Test-Path -LiteralPath "$base.csv" -PathType Leaf)) {
            $warning = 'An existing index file has no companion.'
        }
        else {
            try {
                $replacePair = -not @(Get-Item -LiteralPath "$base.html","$base.csv" -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }).Count -and
                    (Get-Content -LiteralPath "$base.html" -TotalCount 1 -Encoding UTF8) -eq $marker -and
                    (Get-Content -LiteralPath "$base.csv" -TotalCount 1 -Encoding UTF8) -eq '"Topic","Tool","Computer","Artifact","Status","Result","Log","Note"'
                if (-not $replacePair) { $warning = 'Existing files were not recognised as an Ibis index.' }
            }
            catch { $warning = 'Could not check the existing index files.' }
        }
        if (-not $replacePair) {
            $base += '-' + [guid]::NewGuid().ToString('N').Substring(0,10)
        }
    }
    $csvName = [IO.Path]::GetFileName("$base.csv")
    $heading = if ($safeHost) { [Net.WebUtility]::HtmlEncode($safeHost) } else { 'Host results' }
    $when = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ss') + ' UTC'
    $order = @{ 'Failed'=0; 'Cancelled'=0; 'Unavailable'=0; 'Completed With Warnings'=1; 'Partial collection'=2; 'Not run'=2; 'Skipped'=4; 'Not selected'=5 }
    $sorted = @($rows | Sort-Object @{ Expression = {
        if ($order.ContainsKey($_.Status)) { $order[$_.Status] }
        elseif ($_.Artifact -like '*SigmaAlerts.csv') { 1 } else { 3 }
    } }, Topic, Computer, Tool, Artifact)
    $html = @(
        $marker
        '<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
        "<title>$heading | Ibis results</title>"
        @'
<style>
*{box-sizing:border-box}body{margin:0;background:#f2f5f7;color:#183144;font:15px/1.5 "Segoe UI",sans-serif}
header{color:white;background:#15344b;border-bottom:5px solid #29ad97}header div,main{max-width:1500px;margin:auto;padding:22px 4%}
h1{font-size:28px;margin:5px 0}header small{letter-spacing:2px;color:#8fe3ce}header a{color:white;float:right}
a{color:#006a77;font-weight:600}p{max-width:100ch}nav{display:flex;gap:12px;flex-wrap:wrap;align-items:center}
input,select{border:1px solid #9eb1bd;border-radius:5px;padding:9px;font:inherit;max-width:100%}input{width:320px}
section{overflow:auto;background:white;border:1px solid #d9e2e7;border-radius:8px;margin-top:15px}
table{border-collapse:collapse;width:100%;min-width:860px}th,td{padding:10px 12px;text-align:left;border-bottom:1px solid #e3ebef;vertical-align:top}
th{background:#e5edf1;font-size:13px}td{overflow-wrap:anywhere;max-width:340px}td small{display:block;color:#526671}
.attention{color:#9e390f;font-weight:600}.ok{color:#126653}.muted{color:#617484}tr:hover{background:#f4faf9}
</style></head><body>
'@
        "<header><div>$(ConvertTo-IbisIndexLink $csvName 'Open CSV')<small>IBIS / PROCESSING RESULTS</small><h1>$heading</h1>$when &middot; $($ModuleResults.Count) modules reported</div></header>"
        if ($rows.Status -contains 'Partial collection') {
            '<p class="attention" style="margin:1em auto">Juntei collection incomplete. Only successful task outputs are linked. Review failed tasks and their logs before drawing conclusions.</p>'
        }
        '<main><p>Review warnings and IIS alerts against the original evidence. Different tools can describe the same record. Only the full Juntei pass contributes to its sorted timeline.</p>'
        '<nav><input id="search" type="search" placeholder="Search tools, files or computers" aria-label="Search results"><select id="topic" aria-label="Topic"><option value="">All topics</option>'
        foreach ($topic in @($rows.Topic | Sort-Object -Unique)) { "<option>$([Net.WebUtility]::HtmlEncode($topic))</option>" }
        '</select><select id="state" aria-label="Status"><option value="">All statuses</option>'
        foreach ($status in @($rows.Status | Sort-Object -Unique)) { "<option>$([Net.WebUtility]::HtmlEncode($status))</option>" }
        "</select><output id=""count"">$($rows.Count) entries</output></nav>"
        '<section><table><thead><tr><th>Topic</th><th>Tool / computer</th><th>Result</th><th>Status</th><th>Details</th></tr></thead><tbody>'
        foreach ($row in $sorted) {
            $style = if ($row.Status -in 'Completed','succeeded') { 'ok' } elseif ($row.Status -in 'Skipped','Not selected') { 'muted' } else { 'attention' }
            $label = if ($row.Artifact -eq 'Module' -and $row.Result) { $row.Result } else { $row.Artifact }
            $link = if ($row.Result) { ConvertTo-IbisIndexLink $row.Result $label } else { [Net.WebUtility]::HtmlEncode($label) }
            '<tr><td>{0}</td><td>{1}<small>{2}</small></td><td>{3}<small>{4}</small></td><td class="{5}">{6}</td><td>{7}</td></tr>' -f
                [Net.WebUtility]::HtmlEncode($row.Topic), [Net.WebUtility]::HtmlEncode($row.Tool), [Net.WebUtility]::HtmlEncode($row.Computer),
                $link, [Net.WebUtility]::HtmlEncode($row.Note), $style, [Net.WebUtility]::HtmlEncode($row.Status), (ConvertTo-IbisIndexLink $row.Log 'Log')
        }
        @'
</tbody></table></section></main>
<script>
const get = id => document.getElementById(id);
const items = Array.from(document.querySelectorAll('tbody tr'));
function filter() {
  const query = get('search').value.trim().toLowerCase();
  let visible = 0;
  for (const row of items) {
    row.hidden = (get('topic').value && row.cells[0].textContent !== get('topic').value)
      || (get('state').value && row.cells[3].textContent !== get('state').value)
      || !row.textContent.toLowerCase().includes(query);
    if (!row.hidden) visible++;
  }
  get('count').textContent = visible + ' of ' + items.length + ' entries';
}
for (const id of ['search','topic','state']) get(id).addEventListener('input',filter);
</script></body></html>
'@
    )
    $token = [guid]::NewGuid().ToString('N')
    $sorted | ForEach-Object {
        foreach ($property in $_.PSObject.Properties) {
            if ($property.Value -match '^\s*[=+@-]') { $property.Value = "'" + $property.Value }
        }
        $_
    } | Export-Csv -LiteralPath "$base-$token.csv.tmp" -Encoding UTF8 -NoTypeInformation
    $csvStage = "$base-$token.csv.tmp"
    $htmlStage = "$base-$token.html.tmp"
    $html | Out-File -LiteralPath $htmlStage -Encoding UTF8
    if ($replacePair) {
        $work = Join-Path $root '_Working'
        if ((Test-Path -LiteralPath $work) -and ((Get-Item -LiteralPath $work -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'Cannot archive the index through a redirected working folder.'
        }
        $archive = Join-Path $work "Index-$token"
        [void][IO.Directory]::CreateDirectory($archive)
        $csvBackup = Join-Path $archive $csvName
        $csvReplaced = $false
        try {
            Set-IbisIndexFile $csvStage "$base.csv" $csvBackup
            $csvReplaced = $true
            Set-IbisIndexFile $htmlStage "$base.html" (Join-Path $archive "$name.html")
        }
        catch [IO.IOException], [UnauthorizedAccessException] {
            # Roll the CSV back, retaining the new one as the staging file.
            if ($csvReplaced) { Set-IbisIndexFile $csvBackup "$base.csv" $csvStage }
            $warning = 'Windows blocked index replacement. Use the new pair for this run.'
            $base += '-' + $token.Substring(0,10)
            $oldLink = ConvertTo-IbisIndexLink $csvName 'Open CSV'
            $newLink = ConvertTo-IbisIndexLink ([IO.Path]::GetFileName("$base.csv")) 'Open CSV'
            $html.Replace($oldLink, $newLink) | Out-File -LiteralPath $htmlStage -Encoding UTF8
            $replacePair = $false
        }
    }
    if (-not $replacePair) {
        [IO.File]::Move($csvStage, "$base.csv")
        [IO.File]::Move($htmlStage, "$base.html")
    }
    [pscustomobject]@{ HtmlPath = "$base.html"; CsvPath = "$base.csv"; Warning = $warning }
}

function Test-IbisJunteiCollectionSource {
    param([string]$SourceRoot)

    # Match auto-parse's discovery depth. Do not follow junctions into other trees.
    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) { return $false }
    $queue = [Collections.Generic.Queue[object]]::new()
    $queue.Enqueue(@{ Path = $SourceRoot; Depth = 0 })
    while ($queue.Count) {
        if (Test-IbisProcessCancellationRequested) { return $false }
        $item = $queue.Dequeue()
        if ((Split-Path -Path $item.Path -Leaf) -eq 'Windows') {
            foreach ($name in 'System32','Prefetch','AppCompat') {
                if (Test-Path -LiteralPath ([IO.Path]::Combine($item.Path, $name)) -PathType Container) { return $true }
            }
        }
        if ($item.Depth -ge 10) { continue }
        foreach ($child in Get-ChildItem -LiteralPath $item.Path -Directory -Force -ErrorAction SilentlyContinue) {
            if ($child.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
            $queue.Enqueue(@{ Path = $child.FullName; Depth = $item.Depth + 1 })
        }
    }
    $false
}

function Assert-IbisJunteiOutput {
    param([string]$SourceRoot, [string]$OutputDirectory, [string]$PublishedDirectory)

    if ((Test-IbisPathInsideRoot -Path $OutputDirectory -RootPath $SourceRoot) -or (Test-IbisPathInsideRoot -Path $SourceRoot -RootPath $OutputDirectory)) {
        throw 'Juntei output and source paths overlap.'
    }
    foreach ($path in @($PublishedDirectory, (Join-Path $OutputDirectory '_Working'))) {
        $ancestor = [IO.DirectoryInfo]::new($path)
        while ($ancestor) {
            if ($ancestor.Exists -and ($ancestor.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                throw "Juntei will not write through a redirected folder at $($ancestor.FullName)."
            }
            $ancestor = $ancestor.Parent
        }
    }
}

function Resolve-IbisJunteiResultPath {
    param([string]$Root, [string]$RelativePath)

    if (-not $RelativePath -or $RelativePath -match '(^[\\/]|:|(^|[\\/])\.\.([\\/]|$))') {
        throw "Invalid Juntei result path '$RelativePath'."
    }
    $path = [IO.Path]::GetFullPath([IO.Path]::Combine($Root, $RelativePath))
    if (-not (Test-IbisPathInsideRoot -RootPath $Root -Path $path)) { throw "Result outside Parsed at $path." }
    $entry = Get-Item -LiteralPath $path -Force -ErrorAction Stop
    if ($entry.PSIsContainer) { throw "Expected a file at $path." }
    while ($entry) {
        if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Redirected Juntei result at $path." }
        if ($entry.FullName -eq $Root) { break }
        if ($entry -is [IO.FileInfo]) { $entry = $entry.Directory } else { $entry = $entry.Parent }
    }
    $path.Substring($Root.Length + 1)
}

function Get-IbisJunteiIisWarning {
    param([string]$Text)

    if ($Text -match '(?im)^\s*Malformed rows skipped:\s*([1-9][\d,]*)\s*$') {
        "Malformed rows skipped: $($Matches[1]). IIS coverage is partial."
    }
}

function Read-IbisJunteiManifest {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Directory, [bool]$Sigma = $true)

    $ErrorActionPreference = 'Stop'
    $root = (Get-Item -LiteralPath $Directory).FullName.TrimEnd('\')
    $json = Resolve-IbisJunteiResultPath $root 'manifest.json'
    $csv = Resolve-IbisJunteiResultPath $root 'manifest.csv'
    $manifest = Get-Content -LiteralPath (Join-Path $root $json) -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($manifest.ManifestVersion -ne 2 -or $manifest.OutputType -ne 'csv' -or -not $manifest.Hosts -or -not $manifest.Tasks) {
        throw 'Expected a version 2 Juntei CSV manifest with hosts and tasks.'
    }
    $rows = @(Import-Csv -LiteralPath (Join-Path $root $csv) -Encoding UTF8)
    if ($rows.Count -ne $manifest.Tasks.Count) { throw 'Juntei task count differs between manifests.' }
    $hostsById = @{}
    $directories = @{}
    foreach ($computer in $manifest.Hosts) {
        if (-not $computer.Comp -or $hostsById.ContainsKey($computer.Comp)) { throw 'Missing or duplicate Juntei computer identity.' }
        # Comp can contain percent escapes while OutputDirectory uses underscores.
        $folder = $computer.OutputDirectory
        if (-not $folder -or $folder -match '[\\/:]|^\.\.?$' -or $directories.ContainsKey($folder)) { throw 'Invalid or duplicate Juntei computer folder.' }
        $directories[$folder] = $true
        $hostsById[$computer.Comp] = $computer
    }
    $tasks = @(foreach ($task in $manifest.Tasks) {
        $row = @($rows | Where-Object { $_.Comp -eq $task.Comp -and $_.Artifact -eq $task.Artifact -and $_.Purpose -eq $task.Purpose })
        if (-not $hostsById.ContainsKey($task.Comp) -or $row.Count -ne 1 -or $row[0].Status -ne $task.Status -or $task.Status -notin 'succeeded','skipped','failed') {
            throw "Invalid or inconsistent task for $($task.Comp) / $($task.Artifact)."
        }
        $files = @()
        if ($task.Status -eq 'succeeded') {
            if ($task.ExitCode -ne 0) { throw "Unexpected exit status for $($task.Artifact)." }
            $paths = if ($task.OutputFiles.Count) { $task.OutputFiles } else { $task.Output }
            if (-not $paths) { throw "Missing output for $($task.Artifact)." }
            foreach ($path in $paths) {
                $file = Resolve-IbisJunteiResultPath $root $path
                if ($file.Split('\')[0] -ne $hostsById[$task.Comp].OutputDirectory) { throw "Wrong computer for $file." }
                $files += $file
            }
            if ($task.Artifact -eq 'iis' -and $Sigma -and $task.Command -notcontains '--sigma') {
                throw 'Juntei did not run the requested IIS Sigma scan.'
            }
        }
        $log = if ($task.Log) { Resolve-IbisJunteiResultPath $root $task.Log }
        if ($log -and $log.Split('\')[0] -ne $hostsById[$task.Comp].OutputDirectory) { throw "Wrong computer for $log." }
        $iisWarning = $null
        if ($task.Artifact -eq 'iis' -and $task.Status -eq 'succeeded' -and $log) {
            $messages = Get-Content -LiteralPath (Join-Path $root $log) -TotalCount 100 -Encoding UTF8
            $iisWarning = Get-IbisJunteiIisWarning -Text ($messages -join [Environment]::NewLine)
        }
        # Keep free-form diagnostic text out of navigation. It can include evidence.
        $failureReason = $null
        if ($task.Status -eq 'failed') {
            $failureReason = if ($log) { 'Parser failed. Review its log.' } else { 'Parser failed. Review the collection summary.' }
            if ($task.Artifact -eq 'windows-search' -and $log) {
                $tail = Get-Content -LiteralPath (Join-Path $root $log) -Encoding UTF8 -Tail 40
                $unsupported = [regex]::Match(($tail -join [Environment]::NewLine), '(?im)^Unsupported newer format \(SQLite,[^)]*\):\s*([1-9]\d*)\s*$')
                if ($unsupported.Success) {
                    $failureReason = "Juntei could not read $($unsupported.Groups[1].Value) Windows Search database(s) in the newer SQLite format."
                }
            }
        }
        [pscustomobject]@{
            Comp = $task.Comp; Artifact = $task.Artifact; Category = $task.Category; FailureReason = $failureReason
            Status = $task.Status; Files = $files; Log = $log; Error = $task.Error; IisWarning = $iisWarning
            Command = if ($task.Artifact -eq 'persistence-hunter') { $task.Command }
        }
    })
    [pscustomobject]@{
        Version = $manifest.JunteiVersion
        Computers = @($manifest.Hosts | Select-Object Comp, Hostname, HostnameSource, EvidenceRoot, OutputDirectory)
        Tasks = $tasks
        Succeeded = @($tasks | Where-Object Status -eq 'succeeded').Count
        Skipped = @($tasks | Where-Object Status -eq 'skipped').Count
        Failed = @($tasks | Where-Object Status -eq 'failed').Count
    }
}

function Write-IbisJunteiCollectionIndex {
    param($Summary, [string]$Path)

    $report = $Summary.Report
    $html = @(
        '<!doctype html><html lang="en"><meta charset="utf-8"><title>Juntei collection</title>'
        '<style>body{font:16px Segoe UI,sans-serif;margin:3%;color:#163449}th,td{padding:.5em;text-align:left;border-bottom:1px solid #ccd}a{color:#065b87}</style>'
        if ($Summary.Partial) {
            '<h1 style="color:#9e390f">Partial Juntei collection</h1>'
            '<p>Some tasks failed. Only successful tables and diagnostic logs are linked. These results were withheld from timeline generation and IIS reuse.</p>'
        }
        else { '<h1>Juntei collection</h1>' }
        "<p>$($report.Succeeded) succeeded, $($report.Skipped) skipped, $($report.Failed) failed. IIS Sigma requested: $($Summary.Sigma). Times in UTC.</p>"
        '<p>Check skipped tasks and parser logs before drawing conclusions. IIS matches may be probes. Review SourceFile and SourceLine against the original request.</p>'
        foreach ($warning in $Summary.Warnings) { "<p>$([Net.WebUtility]::HtmlEncode($warning))</p>" }
        foreach ($computer in $report.Computers) {
            "<h2>$([Net.WebUtility]::HtmlEncode($computer.Comp))</h2>"
            "<p>$([Net.WebUtility]::HtmlEncode("$($computer.Hostname) ($($computer.HostnameSource)) - $($computer.EvidenceRoot)"))</p>"
            '<table><tr><th>Category</th><th>Task</th><th>Status</th><th>Tables and logs</th></tr>'
            foreach ($task in $report.Tasks | Where-Object Comp -eq $computer.Comp | Sort-Object Category,Artifact) {
                $state = if ($task.FailureReason) { $task.FailureReason } elseif ($task.IisWarning) { $task.IisWarning } else { $task.Status }
                '<tr><td>{0}</td><td>{1}</td><td>{2}</td><td>' -f [Net.WebUtility]::HtmlEncode($task.Category), [Net.WebUtility]::HtmlEncode($task.Artifact), [Net.WebUtility]::HtmlEncode($state)
                foreach ($file in @($task.Files) + @($task.Log)) {
                    if (-not $file -or $file -notmatch '\.(csv|txt)$') { continue }
                    $href = ($file.Split('\') | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
                    '<a href="{0}">{1}</a><br>' -f $href, [Net.WebUtility]::HtmlEncode($file.Substring($computer.OutputDirectory.Length + 1))
                }
                '</td></tr>'
            }
            '</table>'
        }
        '</html>'
    )
    $html | Out-File -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop
}

function Publish-IbisJunteiDirectory {
    param([string]$Stage, [string]$Destination)

    # Windows can briefly keep a handle open after the final parser exits.
    # Retry only the move, never the parse or an existing destination.
    for ($attempt = 0; ; $attempt++) {
        if (Test-IbisProcessCancellationRequested) { throw 'Cancelled before publishing Juntei results.' }
        try {
            [IO.Directory]::Move($Stage, $Destination)
            return
        }
        catch [UnauthorizedAccessException], [IO.IOException] {
            if ($attempt -ge 4 -or (Test-Path -LiteralPath $Destination) -or -not (Test-Path -LiteralPath $Stage)) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}

function Invoke-IbisJunteiCollection {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ToolsRoot,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$ToolDefinitions,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)][string]$OutputRoot,
        [string]$Hostname = '',
        [bool]$Sigma = $true,
        [string]$ProgressPath,
        [int]$ProgressIndex = 0,
        [int]$ProgressTotal = 0
    )

    $ErrorActionPreference = 'Stop'
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $output = Join-Path $hostRoot 'Juntei'
    $parsed = Join-Path $output 'Parsed'
    $result = [pscustomobject]@{
        ModuleId = 'juntei'; Status = 'Skipped'; SourceDirectory = $SourceRoot; HostOutputRoot = $hostRoot
        OutputDirectory = $output; OutputPath = $null; JsonPath = $null; Message = ''; Sigma = $Sigma
        Requests = $null; SHA256 = $null; Version = $null; CollectionId = $null
        Partial = $false
    }
    if (-not (Test-IbisJunteiCollectionSource $SourceRoot)) {
        $result.Message = 'No supported Windows directory within depth 10. For a web log export select Juntei (IIS access logs).'
        if (Test-IbisProcessCancellationRequested) { $result.Status = 'Cancelled'; $result.Message = 'Cancelled during discovery.' }
        return $result
    }
    Assert-IbisJunteiOutput $SourceRoot $output $parsed
    $id = [guid]::NewGuid().ToString('N')
    $work = Join-Path $output "_Working\$id"
    [void][IO.Directory]::CreateDirectory($work)
    $stage = Join-Path $work 'Parsed'
    $result.JsonPath = Join-Path $work (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-Collection.json')
    $summary = [pscustomobject]@{
        ModuleId = 'juntei'; Created = (Get-Date).ToString('o'); SourceRoot = $SourceRoot
        HostLabel = $safeHost; OutputDirectory = $output; StagingPath = $stage; PreviousParsed = $null
        Partial = $false; PartialIndex = $null
        ToolPath = $null; SHA256 = $null; Sigma = $Sigma; CommandLine = $null; ExitCode = $null
        Diagnostics = @(); Warnings = @(); Report = $null; Status = 'Failed'; Message = ''
    }
    $progress = @{ ProgressPath = $ProgressPath; ToolId = 'juntei'; ToolName = 'Juntei (full collection)'; Index = $ProgressIndex; Total = $ProgressTotal }
    $processResult = $null
    try {
        if (Test-Path -LiteralPath $parsed) {
            if (-not (Test-Path -LiteralPath (Join-Path $parsed '.ibis-juntei') -PathType Leaf)) {
                throw "Unmanaged directory at $parsed. Select another output folder."
            }
        }
        $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'juntei'
        if (-not $tool) { throw 'Juntei is not configured. Check tools\juntei.json.' }
        $summary.ToolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $summary.ToolPath -PathType Leaf)) {
            throw "Juntei missing at $($summary.ToolPath). Use Download Missing Tools on Setup tools."
        }
        $summary.SHA256 = (Get-FileHash -LiteralPath $summary.ToolPath -Algorithm SHA256).Hash
        $result.SHA256 = $summary.SHA256
        # Move earlier results only once the tool is known to be present, so a
        # missing tool leaves the last good Parsed folder where the analyst expects it.
        if (Test-Path -LiteralPath $parsed) {
            $summary.PreviousParsed = Move-IbisExistingDirectoryToBackup -DirectoryPath $parsed -BackupRoot $work
            Write-IbisProgressEvent @progress -Stage 'Backup' -Message "Moved $parsed to $($summary.PreviousParsed)"
        }
        $arguments = @('auto-parse','-d',$SourceRoot,'-o',$stage,'-K')
        if ($Sigma) { $arguments += '--sigma' }
        $summary.CommandLine = ConvertTo-IbisCommandLine -CommandSpec ([pscustomobject]@{ FilePath = $summary.ToolPath; ArgumentList = $arguments })
        Write-IbisProgressEvent @progress -Stage 'Parsing' -Message "Reading $SourceRoot with Juntei. IIS Sigma enabled=$Sigma. Juntei reports nothing until it ends, so Ibis reports what it has written every 30 seconds."
        $heartbeat = { param($Elapsed) Write-IbisProgressEvent @progress -Stage 'Parsing' -Message (Get-IbisRunningToolMessage -ElapsedSeconds $Elapsed -WatchPath $stage) }
        $processResult = Invoke-IbisProcessCapture -FilePath $summary.ToolPath -ArgumentList $arguments -WorkingDirectory $work -Heartbeat $heartbeat
        $summary.ExitCode = $processResult.ExitCode
        if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) {
            $result.Status = 'Cancelled'
            throw 'Juntei cancelled. Partial output remains under _Working.'
        }
        if ($processResult.ExitCode -ne 0 -and $processResult.ExitCode -ne 1) {
            throw "Juntei ended with $(Format-IbisProcessExitCode $processResult.ExitCode). See _Working."
        }
        if (-not (Test-Path -LiteralPath (Join-Path $stage 'manifest.json'))) {
            throw "Juntei ended with $(Format-IbisProcessExitCode $processResult.ExitCode) without a manifest. Check the installed version and saved diagnostics."
        }
        $report = Read-IbisJunteiManifest -Directory $stage -Sigma $Sigma
        $summary.Report = $report
        $result.Version = $report.Version
        $counts = "$($report.Computers.Count) computer(s), $($report.Succeeded) succeeded, $($report.Skipped) skipped, $($report.Failed) failed."
        foreach ($task in $report.Tasks) {
            if ($task.IisWarning) { $summary.Warnings += "$($task.Comp) - $($task.IisWarning)" }
        }
        if ($report.Computers.Count -gt 1) { $summary.Warnings += 'Multiple computers found. Review each separately before comparing with other Ibis results.' }
        elseif ($safeHost -and $report.Computers[0].Hostname -ne $safeHost) {
            $summary.Warnings += "Discovered computer $($report.Computers[0].Comp) differs from Ibis label $safeHost."
        }
        if ($processResult.ExitCode -ne 0 -or $report.Failed) {
            $names = @($report.Tasks | Where-Object Status -eq 'failed' | ForEach-Object { "$($_.Comp)/$($_.Artifact) - $($_.FailureReason)" })
            if ($report.Failed -gt 0 -and $report.Succeeded -gt 0) {
                if (Test-IbisProcessCancellationRequested) { throw 'Cancelled before indexing partial results.' }
                $summary.Partial = $true
                $index = Join-Path $stage (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-Partial.html')
                try {
                    Write-IbisJunteiCollectionIndex -Summary $summary -Path $index
                    $summary.PartialIndex = $index
                    $result.OutputPath = $index
                    $result.Partial = $true
                }
                catch { $summary.Warnings += "Could not write the partial index. $($_.Exception.Message)" }
            }
            throw "Juntei $(Format-IbisProcessExitCode $processResult.ExitCode). $counts $($names -join ' ') Partial results remain under _Working."
        }
        if (-not $report.Succeeded) {
            $result.Message = "$counts No supported artefacts were parsed."
        }
        else {
            if ($processResult.StandardError) {
                $stderr = Join-Path $work 'Juntei-stderr.txt'
                $processResult.StandardError | Out-File -LiteralPath $stderr -Encoding UTF8
                $summary.Diagnostics += $stderr
                $summary.Warnings += 'Review saved Juntei stderr.'
            }
            $index = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix "Juntei-$($id.Substring(0,12)).html"
            Write-IbisJunteiCollectionIndex -Summary $summary -Path (Join-Path $stage $index)
            $id | Out-File -LiteralPath (Join-Path $stage '.ibis-juntei') -Encoding ASCII
            if (Test-IbisProcessCancellationRequested) { $result.Status = 'Cancelled'; throw 'Cancelled before publishing results.' }
            Publish-IbisJunteiDirectory -Stage $stage -Destination $parsed
            $result.CollectionId = $id
            $result.OutputPath = Join-Path $parsed $index
            $result.Status = if ($summary.Warnings.Count) { 'Completed With Warnings' } else { 'Completed' }
            $result.Message = "$counts $($summary.Warnings -join ' ')".Trim()
            if ($result.Status -eq 'Completed') {
                $iis = @($report.Tasks | Where-Object { $_.Artifact -eq 'iis' -and $_.Status -eq 'succeeded' })
                if ($iis.Count -eq 1 -and (-not $Sigma -or $iis[0].Files -match '\\IIS-SigmaAlerts\.csv$')) {
                    $requests = @($iis[0].Files -match '\\IIS-Requests\.csv$')
                    if ($requests.Count -eq 1) { $result.Requests = Join-Path $parsed $requests[0] }
                }
            }
        }
    }
    catch {
        $result.Status = if ($result.Status -eq 'Cancelled' -or (Test-IbisProcessCancellationRequested)) { 'Cancelled' } else { 'Failed' }
        $result.Message = $_.Exception.Message
        $summary.Diagnostics = @(Save-IbisToolOutputForFailure -WorkingDirectory $work -BaseFileName 'Juntei' -ProcessResult $processResult)
    }
    $summary.Status = $result.Status
    $summary.Message = $result.Message
    $summary | ConvertTo-Json -Depth 9 | Out-File -LiteralPath $result.JsonPath -Encoding UTF8
    $result
}

function Get-IbisPersistenceToolOutputDirectory {
    param([string]$OutputRoot, [string]$Hostname, [string]$ToolFolder)
    Join-Path (Join-Path (Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $Hostname) 'Persistence') $ToolFolder
}

function Get-IbisPersistenceReuse {
    param($Collection, $SourceRoot, $HostRoot, $Hash)
    if ($Collection.ModuleId -ne 'juntei' -or $Collection.CollectionId -notmatch '^[a-f0-9]{32}$' -or $Collection.Status -ne 'Completed' -or
        $Collection.SourceDirectory -ne $SourceRoot -or $Collection.SHA256 -ne $Hash -or
        $Collection.OutputDirectory -ne (Join-Path $HostRoot 'Juntei')) { return }
    $parsed = Join-Path $Collection.OutputDirectory 'Parsed'
    $marker = Get-Content -LiteralPath (Join-Path $parsed '.ibis-juntei') -Raw
    if ($marker.Trim() -ne $Collection.CollectionId) { return }
    $report = Read-IbisJunteiManifest -Directory $parsed -Sigma $Collection.Sigma
    $hunts = @($report.Tasks | Where-Object Artifact -eq 'persistence-hunter')
    if ($report.Failed -or $hunts.Count -ne $report.Computers.Count) { return }
    $tables = foreach ($hunt in $hunts) {
        $cmd = @($hunt.Command)
        if ($hunt.Status -ne 'succeeded' -or $hunt.Files.Count -ne 1 -or
            $hunt.Files[0] -notmatch '\\PersistenceHunter\.csv$' -or
            ($cmd -join ' ') -notmatch ' --min-severity info( |$)' -or
            ($cmd -match '^--(profile|no-timeline|no-logs|check|technique)(=|$)')) { return }
        Join-Path $parsed $hunt.Files[0]
    }
    $tables
}

function Write-IbisPersistenceReport {
    param($Summary, [string]$Path, [string]$Csv, [string]$Coverage)
    $writer = [IO.StreamWriter]::new($Path, $false, [Text.UTF8Encoding]::new($false))
    try {
        $writer.WriteLine(@'
<!doctype html><html lang="en"><meta charset="utf-8"><title>Ibis | Persistence Hunter</title>
<style>
body{font:15px/1.5 "Segoe UI",sans-serif;color:#192e43;background:#f4f7fa;margin:2rem}
h1{margin-bottom:0}a{color:#135b91;margin-right:1em}select,input{padding:6px;margin:4px;font:inherit}
table{width:100%;background:white;border-collapse:collapse}td,th{text-align:left;padding:9px;vertical-align:top;border-bottom:1px solid #dbe2ea}
th{background:#183653;color:white;position:sticky;top:0}td:last-child{overflow-wrap:anywhere;max-width:48vw}
summary{cursor:pointer;color:#125487}pre{white-space:pre-wrap;font:inherit}b{color:#864000}
tr[data-level=HIGH] td:first-child{color:#ac172e;font-weight:bold}tr[data-level=MEDIUM] td:first-child{color:#904500;font-weight:bold}
</style><h1>Juntei Persistence Hunter</h1>
'@)
        $writer.WriteLine([Net.WebUtility]::HtmlEncode($Summary.Message))
        $writer.WriteLine('<p>These are leads. Missing files may reflect collection gaps. Expand a path for evidence and timestamps.</p>')
        $writer.WriteLine((ConvertTo-IbisIndexLink ([IO.Path]::GetFileName($Csv)) 'Findings CSV'))
        if ($Coverage) { $writer.WriteLine((ConvertTo-IbisIndexLink ([IO.Path]::GetFileName($Coverage)) 'Check coverage CSV')) }
        $writer.WriteLine(@'
<p id="counts"></p><input id="query" placeholder="Search all fields" aria-label="Search all fields">
<select id="level" aria-label="Severity"><option value="">All severities</option></select>
<select id="mitre" aria-label="ATT&amp;CK technique"><option value="">All techniques</option></select>
<select id="file" aria-label="File status"><option value="">All files</option><option value="unsigned">Unsigned</option><option value="missing">Missing or unresolved</option></select>
<span id="shown"></span><table><thead><tr><th>Severity<th>Computer<th>ATT&amp;CK<th>Check<th>Path and details</tr></thead><tbody>
'@)
        $levels = @('INFO','LOW','MEDIUM','HIGH')
        Import-Csv -LiteralPath $Csv -Encoding UTF8 | ForEach-Object {
            if ($levels -notcontains $_.Severity -or -not $_.CheckID -or -not $_.Comp) { throw 'Invalid Persistence Hunter record.' }
            if (($Summary.CandidateCount % 200) -eq 0 -and (Test-IbisProcessCancellationRequested)) { throw 'Hunt cancelled.' }
            $Summary.CandidateCount++
            $flags = ''
            if ($_.SignerStatus -in 'unsigned','not_signed','NotSigned') { $flags += 'unsigned ' }
            if ($_.Exists -in 'false','no','0' -or ($_.Exists -notin 'true','yes','1' -and $_.ResolutionStatus -notin 'resolved','found','exists')) { $flags += 'missing' }
            $writer.Write('<tr data-level="' + $_.Severity.ToUpperInvariant() + '" data-file="' + $flags + '">')
            foreach ($field in 'Severity','Comp','MitreID','CheckID') {
                $writer.Write('<td>' + [Net.WebUtility]::HtmlEncode($_.$field) + '</td>')
            }
            $writer.Write('<td><details><summary>' + [Net.WebUtility]::HtmlEncode(("$($_.Path) $($_.Value)").Trim()) + '</summary><pre>')
            foreach ($p in $_.PSObject.Properties) {
                if ($p.Value) { $writer.WriteLine([Net.WebUtility]::HtmlEncode("$($p.Name) = $($p.Value)")) }
            }
            $writer.WriteLine('</pre></details></td></tr>')
        }
        $writer.WriteLine(@'
</tbody></table><script>
const el=id=>document.getElementById(id), rows=Array.from(document.querySelectorAll('tbody tr'));
const counts=new Map(), techniques=new Set();
for(const row of rows){
 const level=row.dataset.level;
 counts.set(level,(counts.get(level)||0)+1);
 techniques.add(row.cells[2].textContent);
}
for(const level of ['HIGH','MEDIUM','LOW','INFO']) el('level').add(new Option(level,level));
el('counts').textContent=['HIGH','MEDIUM','LOW','INFO'].map(k=>k+' '+(counts.get(k)||0)).join('  |  ');
for(const id of [...techniques].sort()) if(id) el('mitre').add(new Option(id,id));
function filter(){
 const q=el('query').value.toLowerCase(), level=el('level').value, id=el('mitre').value;
 let n=0;
 for(const r of rows){
  r.hidden=!!((level&&level!==r.dataset.level)||(id&&id!==r.cells[2].textContent)||!r.dataset.file.includes(el('file').value)||(q&&!r.textContent.toLowerCase().includes(q)));
  if(!r.hidden)n++;
 }
 el('shown').textContent=n+' of '+rows.length;
}
document.addEventListener('input',filter); document.addEventListener('change',filter); filter();
</script></html>
'@)
    } finally { $writer.Dispose() }
}

function Invoke-IbisJunteiPersistence {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$ToolsRoot,
        [Parameter(Mandatory=$true)][AllowEmptyCollection()][object[]]$ToolDefinitions,
        [Parameter(Mandatory=$true)][string]$SourceRoot,
        [Parameter(Mandatory=$true)][string]$OutputRoot,
        [string]$Hostname = '', $CollectionResult,
        [ValidateSet('info','low','medium','high')][string]$Severity = 'medium',
        [string]$ProfilePath, [bool]$Correlation = $true, [bool]$Coverage = $true,
        [string]$ProgressPath, [int]$ProgressIndex, [int]$ProgressTotal
    )
    $ErrorActionPreference = 'Stop'
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $output = Get-IbisPersistenceToolOutputDirectory $OutputRoot $safeHost 'Juntei'
    $parent = Split-Path -Parent $output
    $result = [pscustomobject]@{
        ModuleId='juntei-persistence'; HostOutputRoot=$hostRoot; OutputDirectory=$output
        OutputPath=$null; JsonPath=$null; Status='Skipped'; Message='No Windows evidence found.'
    }
    if (-not (Test-IbisJunteiCollectionSource $SourceRoot)) { return $result }
    Assert-IbisJunteiOutput $SourceRoot $parent $output
    $work = Join-Path $parent ('_Working\' + [guid]::NewGuid().ToString('N'))
    $stage = Join-Path $work 'Report'
    [void][IO.Directory]::CreateDirectory($stage)
    $base = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'PersistenceHunter'
    $result.JsonPath = Join-Path $work "$base.json"
    $csv = Join-Path $stage "$base.csv"
    $html = Join-Path $stage "$base.html"
    $checks = if ($Coverage) { Join-Path $stage "$base-Coverage.csv" }
    $progress = @{ProgressPath=$ProgressPath; ToolId='juntei-persistence'; ToolName='Juntei Persistence Hunter'; Index=$ProgressIndex; Total=$ProgressTotal}
    $summary = [ordered]@{
        ModuleId=$result.ModuleId; SourceRoot=$SourceRoot; OutputDirectory=$output; Created=(Get-Date).ToString('o')
        Severity=$Severity; Profile=$ProfilePath; Correlation=$Correlation; Coverage=$Coverage
        CandidateCount=0; Reused=@(); Warnings=@(); Diagnostics=@()
    }
    $processResult = $null
    try {
        if ((Test-Path -LiteralPath $output) -and -not (Test-Path -LiteralPath (Join-Path $output '.ibis-hunt') -PathType Leaf)) {
            throw "Unmanaged directory at $output. Select another output folder."
        }
        $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'juntei'
        if (-not $tool) { throw 'Juntei is not configured.' }
        $exe = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) { throw "Juntei missing at $exe. Use Download Missing Tools on Setup tools." }
        $summary.SHA256 = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash
        if (-not $Coverage -and $Correlation -and -not $ProfilePath -and $CollectionResult) {
            try { $summary.Reused = @(Get-IbisPersistenceReuse $CollectionResult $SourceRoot $hostRoot $summary.SHA256) }
            catch { $summary.Warnings += "Collection unavailable for reuse. $($_.Exception.Message)" }
        }
        $coverageText = 'Per-check coverage CSV disabled.'
        if ($summary.Reused.Count) {
            Write-IbisProgressEvent @progress -Stage 'Reuse' -Message "Filtering current collection tables for $Severity and above into $csv"
            $rank = @{info=0; low=1; medium=2; high=3}
            foreach ($table in $summary.Reused) {
                $header = Get-Content -LiteralPath $table -Encoding UTF8 -TotalCount 1
                if (-not (Test-Path -LiteralPath $csv)) { Set-Content -LiteralPath $csv -Value $header -Encoding UTF8 }
                Import-Csv -LiteralPath $table -Encoding UTF8 | Where-Object {
                    if (-not $rank.ContainsKey($_.Severity)) { throw 'Unrecognised persistence severity.' }
                    $rank[$_.Severity] -ge $rank[$Severity]
                } | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8 -Append
            }
            $coverageText = 'Reused current collection. Source paths are relative to each collected host. See collection parser logs for coverage.'
        }
        else {
            $arguments = @('persistence-hunter','-d',$SourceRoot,'-o',$csv,'-t','csv','--min-severity',$Severity.ToLowerInvariant(),'-K','-q')
            if ($Coverage) { $arguments += @('--coverage',$checks) }
            if (-not $Correlation) { $arguments += '--no-timeline' }
            if ($ProfilePath) {
                if ($ProfilePath -notmatch '\.ya?ml$' -or -not (Test-Path -LiteralPath $ProfilePath -PathType Leaf)) { throw 'Select an existing YAML profile.' }
                $profile = (Get-Item -LiteralPath $ProfilePath -Force).FullName
                $summary.ProfileSHA256 = (Get-FileHash -LiteralPath $profile -Algorithm SHA256).Hash
                $arguments += @('--profile',$profile)
            }
            $summary.CommandLine = ConvertTo-IbisCommandLine -CommandSpec ([pscustomobject]@{FilePath=$exe; ArgumentList=$arguments})
            Write-IbisProgressEvent @progress -Stage 'Parsing' -Message $summary.CommandLine
            $heartbeat = { param($Elapsed) Write-IbisProgressEvent @progress -Stage 'Parsing' -Message (Get-IbisRunningToolMessage -ElapsedSeconds $Elapsed -WatchPath $stage) }
            $processResult = Invoke-IbisProcessCapture -FilePath $exe -ArgumentList $arguments -WorkingDirectory $work -Heartbeat $heartbeat
            $summary.ExitCode = $processResult.ExitCode
            if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) { throw 'Persistence hunt cancelled.' }
            if ($processResult.ExitCode -ne 0) { throw "Persistence Hunter ended with $(Format-IbisProcessExitCode $processResult.ExitCode). See _Working." }
            $summary.Diagnostics = @(Save-IbisToolOutputForFailure -WorkingDirectory $work -BaseFileName $base -ProcessResult $processResult)
            if ($Coverage) {
                $rows = @(Import-Csv -LiteralPath $checks -Encoding UTF8)
                if (-not $rows.Count -or @($rows | Where-Object { -not $_.CheckID -or -not $_.Status -or -not $_.Comp }).Count) {
                    throw 'Missing or invalid Persistence Hunter coverage.'
                }
                $summary.Checks = @($rows | Group-Object Status | Select-Object Name,Count)
                $coverageText = 'Check coverage across hosts: ' + (($summary.Checks | ForEach-Object { "$($_.Name) $($_.Count)" }) -join ', ') + '.'
                if ($rows.Status -ne 'complete') { $summary.Warnings += 'Coverage is incomplete. Review the coverage CSV.' }
            }
        }
        $header = Get-Content -LiteralPath $csv -TotalCount 1 -Encoding UTF8
        if ($header -notmatch '^Comp,CheckID,' -or $header -notmatch ',Severity,') { throw 'Missing or invalid Persistence Hunter findings header.' }
        $summary.Message = "Minimum severity $Severity. $coverageText $($summary.Warnings -join ' ')".Trim()
        Write-IbisPersistenceReport -Summary $summary -Path $html -Csv $csv -Coverage $checks
        Set-Content -LiteralPath (Join-Path $stage '.ibis-hunt') -Value 'Ibis Persistence Hunter' -Encoding ASCII
        if (Test-IbisProcessCancellationRequested) { throw 'Persistence hunt cancelled.' }
        if (Test-Path -LiteralPath $output) {
            $summary.Backup = Move-IbisExistingDirectoryToBackup -DirectoryPath $output -BackupRoot $work
            Write-IbisProgressEvent @progress -Stage 'Backup' -Message "Moved $output to $($summary.Backup)"
        }
        Publish-IbisJunteiDirectory -Stage $stage -Destination $output
        $result.OutputPath = Join-Path $output "$base.html"
        $result.Status = if ($summary.Warnings.Count) { 'Completed With Warnings' } else { 'Completed' }
        $result.Message = "Candidates: $($summary.CandidateCount). $($summary.Message)"
    }
    catch {
        $result.Status = if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) { 'Cancelled' } else { 'Failed' }
        $result.Message = $_.Exception.Message
        if (-not $summary.Diagnostics.Count) { $summary.Diagnostics = @(Save-IbisToolOutputForFailure -WorkingDirectory $work -BaseFileName $base -ProcessResult $processResult) }
    }
    $summary.Status = $result.Status
    $summary.Message = $result.Message
    $summary | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $result.JsonPath -Encoding UTF8
    $result
}

function Assert-IbisJunteiTimeline {
    param([string]$Path)

    # Read through the trailer before publishing. Some .NET versions tolerate
    # truncated gzip streams, so check the uncompressed size as well.
    $stream = [IO.File]::OpenRead($Path)
    try {
        if ($stream.Length -lt 18) { throw 'Incomplete gzip timeline.' }
        [void]$stream.Seek(-4, [IO.SeekOrigin]::End)
        $trailer = New-Object byte[] 4
        [void]$stream.Read($trailer, 0, 4)
        $stream.Position = 0
        $gzip = [IO.Compression.GZipStream]::new($stream, [IO.Compression.CompressionMode]::Decompress)
        try {
            $block = New-Object byte[] 1048576
            $prefix = 'Timestamp,Comp,Artifact,'
            $header = ''
            $size = [long]0
            while (($read = $gzip.Read($block, 0, $block.Length)) -gt 0) {
                if ($header.Length -lt $prefix.Length) {
                    $header += [Text.Encoding]::ASCII.GetString($block, 0, [Math]::Min($read, $prefix.Length))
                }
                $size += $read
                if (Test-IbisProcessCancellationRequested) { throw 'Cancelled during timeline verification.' }
            }
            if (-not $header.StartsWith($prefix) -or ($size % 4294967296L) -ne [BitConverter]::ToUInt32($trailer, 0)) {
                throw 'Unexpected timeline CSV header or incomplete gzip data.'
            }
        }
        finally { $gzip.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Get-IbisJunteiFreeBytes {
    param([string]$Path)
    try {
        $root = [IO.Path]::GetPathRoot([IO.Path]::GetFullPath($Path))
        [IO.DriveInfo]::new($root).AvailableFreeSpace
    }
    catch { return $null }
}

function Get-IbisJunteiTimelineSpace {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Directory,
        [Parameter(Mandatory = $true)]$Report,
        [Parameter(Mandatory = $true)][string]$ScratchPath
    )
    $seen = @{}
    $bytes = [long]0
    foreach ($task in $Report.Tasks) {
        if ($task.Status -ne 'succeeded') { continue }
        foreach ($file in $task.Files) {
            if ($file -notmatch '\.csv$' -or $file -match '(^|[\\/])IIS-Requests\.csv$' -or $seen.ContainsKey($file)) { continue }
            $seen[$file] = $true
            $bytes += (Get-Item -LiteralPath (Join-Path $Directory $file) -Force -ErrorAction Stop).Length
        }
    }
    # The NTFS trial used at least 7.85 times the table bytes. Allow extra
    # space for the final gzip. Actual usage depends on timestamp density.
    $estimate = 10L * $bytes + 1GB
    $free = Get-IbisJunteiFreeBytes -Path $ScratchPath
    $state = if ($null -eq $free) { 'Unknown' } elseif ($free -lt $estimate) { 'Low' } else { 'Ready' }
    $available = if ($null -eq $free) { 'could not be determined' } else { '{0:N2} GiB' -f ($free / 1GB) }
    $message = 'Timeline sort estimate {0:N2} GiB for {1:N2} GiB of tables. Available space on {2} is {3}. Actual usage can vary.' -f
        ($estimate / 1GB), ($bytes / 1GB), [IO.Path]::GetPathRoot($ScratchPath), $available
    [pscustomobject]@{
        State = $state; ScratchPath = $ScratchPath; TableCount = $seen.Count; TableBytes = $bytes
        EstimateBytes = $estimate; AvailableBytes = $free; Message = $message; Decision = 'Pending'
    }
}

function Invoke-IbisJunteiTimeline {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ToolsRoot,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$ToolDefinitions,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)][string]$OutputRoot,
        [string]$SelectedOutputRoot = $OutputRoot,
        [string]$Hostname = '',
        $CollectionResult,
        [scriptblock]$ConfirmSpace,
        [string]$ProgressPath,
        [int]$ProgressIndex = 0,
        [int]$ProgressTotal = 0
    )
    $ErrorActionPreference = 'Stop'
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $output = Join-Path $hostRoot 'Juntei'
    $parsed = Join-Path $output 'Parsed'
    $result = [pscustomobject]@{
        ModuleId = 'juntei-timeline'; HostOutputRoot = $hostRoot; OutputDirectory = $parsed
        OutputPath = $null; JsonPath = $null; Status = 'Skipped'
        Message = 'No complete Juntei collection from this run. Earlier results were not used.'
    }
    if ($CollectionResult.Status -notin 'Completed','Completed With Warnings' -or
        $CollectionResult.ModuleId -ne 'juntei' -or $CollectionResult.CollectionId -notmatch '^[a-f0-9]{32}$' -or
        $CollectionResult.SourceDirectory -ne $SourceRoot -or $CollectionResult.OutputDirectory -ne $output) {
        return $result
    }

    Assert-IbisJunteiOutput $SourceRoot $output $parsed
    $runId = [guid]::NewGuid().ToString('N')
    $work = Join-Path $output "_Working\$runId"
    [void][IO.Directory]::CreateDirectory($work)
    $name = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-SuperTimeline.csv.gz'
    $stage = Join-Path $work $name
    $final = Join-Path $parsed $name
    $result.JsonPath = Join-Path $work (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-Timeline.json')
    $summary = [pscustomobject]@{
        ModuleId = $result.ModuleId; Created = (Get-Date).ToString('o'); SourceRoot = $SourceRoot
        CollectionId = $CollectionResult.CollectionId; CollectionSummary = $CollectionResult.JsonPath
        OutputPath = $null; StagingPath = $stage; WorkingDirectory = $parsed
        SHA256 = $CollectionResult.SHA256; CommandLine = $null; ExitCode = $null
        Events = $null; Untimed = $null; Diagnostics = @(); Warnings = @(); Status = 'Failed'; Message = ''
        SpaceCheck = $null
    }
    $processResult = $null
    try {
        $marker = Get-Content -LiteralPath (Join-Path $parsed '.ibis-juntei') -Raw
        if ($marker.Trim() -ne $CollectionResult.CollectionId) { throw 'Juntei collection was replaced before sorting.' }
        $report = Read-IbisJunteiManifest -Directory $parsed -Sigma $CollectionResult.Sigma
        if ($report.Failed -or -not $report.Succeeded) { throw 'The collection manifest is incomplete.' }
        # 1.3.0 infers the evidence location from the directory name in the
        # portable manifest. A same-named host folder can also match that name.
        $scratch = $work
        $evidenceName = [IO.Path]::GetFileName($SourceRoot.TrimEnd('\','/'))
        if ($evidenceName -and ($work -split '[\\/]') -contains $evidenceName) {
            if (-not (Test-IbisPathInsideRoot $hostRoot $SelectedOutputRoot) -or
                ($SelectedOutputRoot -split '[\\/]') -contains $evidenceName) {
                throw "Juntei treats the output folder named $evidenceName as evidence. Select its parent as the output root and keep the hostname."
            }
            $scratch = Join-Path $SelectedOutputRoot "_Working\Juntei-$runId"
            Assert-IbisJunteiOutput $SourceRoot $scratch $scratch
            [void][IO.Directory]::CreateDirectory($scratch)
            $stage = Join-Path $scratch $name
            $summary.StagingPath = $stage
        }
        if (Test-Path -LiteralPath $final) { throw "Timeline already exists at $final." }
        $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'juntei'
        if (-not $tool) { throw 'Juntei is not configured.' }
        $exe = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) { throw 'Use Download Missing Tools to install Juntei.' }
        if ((Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash -ne $summary.SHA256) { throw 'Juntei changed after collection parsing. Rerun both modules.' }
        $check = Get-IbisJunteiTimelineSpace -Directory $parsed -Report $report -ScratchPath $scratch
        $summary.SpaceCheck = $check
        $level = if ($check.State -eq 'Ready') { 'Info' } else { 'Warning' }
        Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'juntei-timeline' -ToolName 'Juntei sorted timeline' -Stage 'Disk space' -Message $check.Message -Index $ProgressIndex -Total $ProgressTotal -Status $level
        if ($check.State -eq 'Ready') { $check.Decision = 'Proceed' }
        else {
            $check.Decision = 'Skip'
            if ($ConfirmSpace -and (& $ConfirmSpace $check) -eq $true) {
                $check.Decision = 'Override'
                $summary.Warnings += "Analyst continued after a disk space warning. $($check.Message)"
            }
        }
        if (Test-IbisProcessCancellationRequested) { $check.Decision = 'Cancelled'; throw 'Cancelled before sorting.' }
        if ($check.Decision -eq 'Skip') {
            $summary.Status = 'Skipped'
            $summary.Message = "Timeline skipped after the disk space check. $($check.Message) Parsed tables remain available."
            $result.Status = $summary.Status
            $result.Message = $summary.Message
            $summary | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $result.JsonPath -Encoding UTF8
            return $result
        }
        $arguments = @('super-timeline','-d',$parsed,'-o',$stage,'--sort','--temp-dir',$scratch,'-K')
        $summary.CommandLine = ConvertTo-IbisCommandLine -CommandSpec ([pscustomobject]@{ FilePath = $exe; ArgumentList = $arguments })
        Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'juntei-timeline' -ToolName 'Juntei sorted timeline' -Stage 'Sorting' -Message $summary.CommandLine -Index $ProgressIndex -Total $ProgressTotal
        $heartbeat = { param($Elapsed) Write-IbisProgressEvent -ProgressPath $ProgressPath -ToolId 'juntei-timeline' -ToolName 'Juntei sorted timeline' -Stage 'Sorting' -Message (Get-IbisRunningToolMessage -ElapsedSeconds $Elapsed -WatchPath $scratch -WatchLabel 'of temporary and output files so far') -Index $ProgressIndex -Total $ProgressTotal }
        $processResult = Invoke-IbisProcessCapture -FilePath $exe -ArgumentList $arguments -WorkingDirectory $parsed -Heartbeat $heartbeat
        $summary.ExitCode = $processResult.ExitCode
        if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) { throw 'Timeline sorting cancelled.' }
        if ($processResult.ExitCode -ne 0) { throw "Juntei timeline ended with $(Format-IbisProcessExitCode $processResult.ExitCode)." }
        if ($processResult.StandardOutput -match 'Timeline events:\s*([\d,]+)') { $summary.Events = [long]($Matches[1] -replace ',','') }
        if ($processResult.StandardOutput -match 'Untimed records:\s*([\d,]+)') { $summary.Untimed = [long]($Matches[1] -replace ',','') }
        if ($processResult.StandardError) {
            $stderr = Join-Path $work 'timeline.stderr.txt'
            $processResult.StandardError | Out-File -LiteralPath $stderr -Encoding UTF8
            $summary.Diagnostics += $stderr
            $summary.Warnings += 'Review timeline stderr.'
        }
        if ($CollectionResult.Status -eq 'Completed With Warnings') { $summary.Warnings += 'Review collection warnings and computer identities.' }
        Assert-IbisJunteiTimeline -Path $stage
        if ((Get-Content -LiteralPath (Join-Path $parsed '.ibis-juntei') -Raw).Trim() -ne $summary.CollectionId) { throw 'Collection changed during sorting.' }
        [IO.File]::Move($stage, $final)
        $result.OutputPath = $final
        $summary.OutputPath = $final
        $result.Status = if ($summary.Warnings.Count) { 'Completed With Warnings' } else { 'Completed' }
        $result.Message = 'Sorted UTC timeline from the full pass only. Routine IIS requests and targeted passes excluded.'
        if ($null -ne $summary.Events) { $result.Message += " Events: $($summary.Events)." }
        if ($null -ne $summary.Untimed) { $result.Message += " Untimed records: $($summary.Untimed)." }
        if ($summary.Warnings.Count) { $result.Message += ' ' + ($summary.Warnings -join ' ') }
    }
    catch {
        $result.Status = if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) { 'Cancelled' } else { 'Failed' }
        $result.Message = $_.Exception.Message
        $summary.Diagnostics = @(Save-IbisToolOutputForFailure -WorkingDirectory $work -BaseFileName 'timeline' -ProcessResult $processResult)
    }
    $summary.Status = $result.Status
    $summary.Message = $result.Message
    $summary | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $result.JsonPath -Encoding UTF8
    $result
}

function Get-IbisJunteiIisArgumentList {
    param(
        [Parameter(Mandatory = $true)][string]$Directory,
        [Parameter(Mandatory = $true)][string]$Destination,
        [bool]$Sigma = $true
    )
    $arguments = @('parse-file', 'iis', '-d', $Directory, '-o', $Destination, '-K')
    if ($Sigma) { $arguments += '--sigma' }
    $arguments
}

function Get-IbisJunteiRequestCoverage {
    param([string]$Requests, [string]$SourceRoot)

    Initialize-IbisIisW3CLogType
    [IbisIis.RequestLines]::Read($Requests, $SourceRoot, { Test-IbisProcessCancellationRequested })
}

function Test-IbisJunteiSiteCoverage {
    param($Counts, [string]$Directory)

    if (-not $Counts.Count) { return $false }
    $files = @(Get-ChildItem -LiteralPath $Directory -File -Filter '*.log' -Force -ErrorAction Stop | Where-Object Length -gt 0)
    if (-not $files.Count) { return $false }
    foreach ($file in $files) {
        if (-not $Counts.ContainsKey($file.FullName) -or (Test-IbisProcessCancellationRequested)) { return $false }
        $expected = $Counts[$file.FullName]
        $scan = [IbisIis.W3CLog]::Scan($file.FullName, 0, $expected, { Test-IbisProcessCancellationRequested })
        if (-not $scan -or -not $scan.IsW3C -or $scan.BadRowCount -or $scan.DataRowCount -ne $expected.Count) { return $false }
    }
    $true
}

function Invoke-IbisJunteiIisSite {
    param($Location, $ToolPath, $WorkingDirectory, $SitesDirectory, [bool]$Sigma)

    $ErrorActionPreference = 'Stop'
    $name = $Location.OutputName
    $stage = Join-Path $WorkingDirectory $name
    $final = Join-Path $SitesDirectory $name
    $result = [pscustomobject]@{
        Service = $name
        SiteName = $Location.SiteName
        Version = $null
        RequestCount = $null
        RuleMatches = $null
        SourcePath = $Location.Path
        Status = 'Failed'
        Message = ''
        CommandLine = $null
        ExitCode = $null
        StagingPath = $stage
        OutputDirectory = $null
        Files = @()
        Diagnostics = @()
        Warnings = @()
    }
    $processResult = $null
    try {
        if (Test-IbisProcessCancellationRequested) {
            $result.Status = 'Cancelled'
            throw 'Cancelled before starting this site.'
        }
        # Keep rotations together. Juntei needs original line numbers and field headers.
        $arguments = @(Get-IbisJunteiIisArgumentList -Directory $Location.Path -Destination $stage -Sigma $Sigma)
        $result.CommandLine = ConvertTo-IbisCommandLine -CommandSpec ([pscustomobject]@{ FilePath = $ToolPath; ArgumentList = $arguments })
        $processResult = Invoke-IbisProcessCapture -FilePath $ToolPath -ArgumentList $arguments -WorkingDirectory $WorkingDirectory
        $result.ExitCode = $processResult.ExitCode
        $text = [string]$processResult.StandardOutput
        if ($text -match 'Version:\s*(\d+\.\d+\.\d+)') { $result.Version = $Matches[1] }
        if ($text -match 'Requests:\s*([\d,]+)') { $result.RequestCount = [long]($Matches[1] -replace ',','') }
        if ($Sigma -and $text -match 'Rule matches:\s*([\d,]+)') { $result.RuleMatches = [long]($Matches[1] -replace ',','') }
        $iisWarning = Get-IbisJunteiIisWarning -Text $text
        if ($iisWarning) { $result.Warnings += $iisWarning }
        if ($processResult.Cancelled -or (Test-IbisProcessCancellationRequested)) {
            $result.Status = 'Cancelled'
            throw 'Cancelled during processing. Any partial files remain under _Working.'
        }
        if ($processResult.ExitCode -ne 0) {
            throw "Juntei ended with $(Format-IbisProcessExitCode -ExitCode $processResult.ExitCode). See _Working for diagnostics."
        }

        $tables = @(Get-ChildItem -LiteralPath $stage -File -Filter '*.csv' -Force | Where-Object { $_.Length -gt 0 } | Sort-Object Name)
        if (-not $tables.Count) { throw 'No non-empty CSV was produced. Coverage is unknown.' }
        $requests = @($tables | Where-Object { $_.Name -match 'request' })
        if (-not $requests.Count) {
            $result.Warnings += 'No requests table identified. Check coverage.'
        }
        foreach ($request in $requests) {
            if (@(Get-Content -LiteralPath $request.FullName -TotalCount 2).Count -lt 2) {
                $result.Warnings += "$($request.Name) contains no request rows. Check coverage."
            }
        }
        if ($Sigma -and -not @($tables | Where-Object { $_.Name -match 'alert' }).Count) {
            $result.Warnings += 'No alerts table identified. A zero alert count cannot be confirmed.'
        }
        if (-not [string]::IsNullOrWhiteSpace($processResult.StandardError)) {
            $stderrPath = Join-Path $WorkingDirectory "$name-stderr.txt"
            $processResult.StandardError | Out-File -LiteralPath $stderrPath -Encoding UTF8
            $result.Diagnostics += $stderrPath
            $result.Warnings += 'Juntei wrote to stderr. Review the saved messages.'
        }
        Publish-IbisJunteiDirectory -Stage $stage -Destination $final
        $result.OutputDirectory = $final
        $result.Files = @($tables | ForEach-Object { $_.Name })
        $result.Status = if ($result.Warnings.Count) { 'Completed With Warnings' } else { 'Completed' }
        $result.Message = "$($tables.Count) CSV file(s). $($result.Warnings -join ' ')".Trim()
        if ($null -ne $result.RequestCount) { $result.Message += " Requests: $($result.RequestCount)." }
        if ($null -ne $result.RuleMatches) { $result.Message += " Rule matches: $($result.RuleMatches)." }
    }
    catch {
        if (Test-IbisProcessCancellationRequested) { $result.Status = 'Cancelled' }
        $result.Message = $_.Exception.Message
        $result.Diagnostics = @(Save-IbisToolOutputForFailure -WorkingDirectory $WorkingDirectory -BaseFileName $name -ProcessResult $processResult)
    }
    $result
}

function Write-IbisJunteiIisIndex {
    param($Summary, [string]$Path)

    $scan = if ($Summary.Sigma) { 'Bundled Sigma rules requested' } else { 'Sigma disabled' }
    $html = @(
        '<!doctype html><html lang="en"><meta charset="utf-8"><title>Juntei IIS results</title>'
        '<style>body{font:16px Segoe UI,sans-serif;margin:3%;color:#163449}th,td{padding:.65em;text-align:left;border-bottom:1px solid #ccd}a{color:#065b87}</style>'
        '<h1>Juntei IIS results</h1>'
        "<p>$scan &middot; $($Summary.Created) &middot; $($Summary.Status)</p>"
        '<p>Match SourceFile and SourceLine to the original request. Check the HTTP response and host evidence before concluding that a request succeeded. Request times are UTC.</p>'
        '<p>Counts from different parsers may overlap. See the summary under _Working for command lines and diagnostics.</p>'
        foreach ($warning in $Summary.Warnings) { "<p>$([Net.WebUtility]::HtmlEncode($warning))</p>" }
        '<table><tr><th>Service and site</th><th>Source</th><th>Result</th><th>Tables</th></tr>'
        foreach ($site in $Summary.Services) {
            $label = [Net.WebUtility]::HtmlEncode("$($site.Service) $($site.SiteName)")
            $source = [Net.WebUtility]::HtmlEncode($site.SourcePath)
            $detail = [Net.WebUtility]::HtmlEncode("$($site.Status) - $($site.Message)")
            "<tr><td>$label</td><td>$source</td><td>$detail</td><td>"
            if ($site.CollectionIndex) {
                '<a href="../../../Juntei/Parsed/{0}">Collection tables by computer</a>' -f [Uri]::EscapeDataString($site.CollectionIndex)
            }
            foreach ($file in $site.Files) {
                $href = [Uri]::EscapeDataString($site.Service) + '/' + [Uri]::EscapeDataString($file)
                '<a href="{0}">{1}</a><br>' -f $href, [Net.WebUtility]::HtmlEncode($file)
            }
            '</td></tr>'
        }
        '</table></html>'
    )
    $html | Out-File -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop
}

function Invoke-IbisJunteiIis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ToolsRoot,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$ToolDefinitions,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [Parameter(Mandatory = $true)][string]$OutputRoot,
        [string]$Hostname = '',
        [bool]$Sigma = $true,
        $CollectionResult,
        # The folder the full Juntei collection read. Its request paths are
        # relative to it, and it can sit above SourceRoot.
        [string]$CollectionSourceRoot,
        [string]$ProgressPath,
        [int]$ProgressIndex = 0,
        [int]$ProgressTotal = 0
    )

    $ErrorActionPreference = 'Stop'
    if ([string]::IsNullOrWhiteSpace($CollectionSourceRoot)) { $CollectionSourceRoot = $SourceRoot }
    $safeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $hostRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $output = Get-IbisIisToolOutputDirectory -OutputRoot $OutputRoot -Hostname $safeHost -ToolFolder 'Juntei'
    $result = [pscustomobject]@{
        ModuleId = 'iis-juntei'
        SourceDirectory = $SourceRoot
        HostOutputRoot = $hostRoot
        OutputDirectory = $output
        OutputPath = $null
        JsonPath = $null
        Status = 'Skipped'
        Message = ''
    }
    $discovery = Get-IbisIisLogDiscovery -SourceRoot $SourceRoot
    $warnings = @($discovery.Warnings)
    $locations = @($discovery.Locations | Where-Object { $_.Service -match '^W3SVC\d*$' })
    # A small export may start at the service itself or at its LogFiles parent.
    if (-not (Test-Path -LiteralPath $SourceRoot -PathType Container)) {
        $result.Message = "Source directory is missing at $SourceRoot."
        return $result
    }
    $source = Get-Item -LiteralPath $SourceRoot -Force
    if ($source.Name -match '^W3SVC\d*$') {
        $locations = @([pscustomobject]@{ Service = $source.Name; OutputName = $source.Name; Path = $source.FullName })
    }
    elseif (-not $locations.Count) {
        $locations = @(Get-ChildItem -LiteralPath $SourceRoot -Directory -Force -Filter 'W3SVC*' |
            Where-Object { $_.Name -match '^W3SVC\d*$' } |
            ForEach-Object { [pscustomobject]@{ Service = $_.Name; OutputName = $_.Name; Path = $_.FullName } })
    }
    $eligible = @(foreach ($location in $locations) {
        try {
            if (-not (Test-IbisPathInsideRoot -Path $location.Path -RootPath $SourceRoot)) { throw 'Outside the selected evidence.' }
            $log = Get-ChildItem -LiteralPath $location.Path -File -Filter '*.log' -Force |
                Where-Object { $_.Length -gt 0 } | Select-Object -First 1
            if ($log) { $location }
        }
        catch { $warnings += "$($location.Path) could not be checked. $($_.Exception.Message)" }
    })
    if (-not $eligible.Count) {
        $result.Message = "No non-empty W3SVC web log files found. $($warnings -join ' ')".Trim()
        return $result
    }

    $sites = Join-Path $output 'Sites'
    $work = Join-Path $output '_Working'
    Assert-IbisJunteiOutput $SourceRoot $output $sites
    $run = Join-Path $work ([guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($run)
    $result.JsonPath = Join-Path $run (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-IIS.json')
    $summary = [pscustomobject]@{
        ModuleId = $result.ModuleId
        Created = (Get-Date).ToString('o')
        SourceRoot = $SourceRoot
        OutputDirectory = $output
        EligibleLocations = @($eligible | Select-Object OutputName, SiteName, Path)
        PreviousSites = $null
        ToolPath = $null
        Version = $null
        SHA256 = $null
        Sigma = $Sigma
        Probe = $null
        Services = @()
        Warnings = $warnings
        Status = 'Failed'
        Message = ''
    }
    $progress = @{ ProgressPath = $ProgressPath; ToolId = 'iis-juntei'; ToolName = 'Juntei (IIS access logs)'; Index = $ProgressIndex; Total = $ProgressTotal }
    try {
        if (Test-Path -LiteralPath $sites) {
            if (-not (Test-Path -LiteralPath (Join-Path $sites '.ibis-juntei') -PathType Leaf)) {
                throw "Unmanaged directory at $sites. Select another output folder."
            }
        }
        $tool = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'juntei'
        if (-not $tool) { throw 'Juntei is not configured. Check tools\juntei.json.' }
        $summary.ToolPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $tool
        if (-not (Test-Path -LiteralPath $summary.ToolPath -PathType Leaf)) {
            throw "Juntei missing at $($summary.ToolPath). Use Download Missing Tools on Setup tools."
        }
        $summary.SHA256 = (Get-FileHash -LiteralPath $summary.ToolPath -Algorithm SHA256).Hash
        $probe = Invoke-IbisProcessCapture -FilePath $summary.ToolPath -ArgumentList @('parse-file','iis','--help') -WorkingDirectory $run -TimeoutSeconds 10
        $summary.Probe = [pscustomobject]@{ CommandLine = $probe.CommandLine; ExitCode = $probe.ExitCode }
        $help = "$($probe.StandardOutput) $($probe.StandardError)"
        $summary.Version = [regex]::Match($help, '\b\d+\.\d+\.\d+\b').Value
        if ($probe.Cancelled -or $probe.TimedOut -or $probe.ExitCode -ne 0 -or $help -notmatch '--directory\b' -or ($Sigma -and $help -notmatch '--sigma(?![-\w])')) {
            $summary.Probe | Add-Member NoteProperty Diagnostics @(Save-IbisToolOutputForFailure -WorkingDirectory $run -BaseFileName 'help' -ProcessResult $probe)
            if ($probe.Cancelled) { $result.Status = 'Cancelled'; throw 'Cancelled during Juntei capability check.' }
            throw "Could not verify Juntei IIS options ($(Format-IbisProcessExitCode $probe.ExitCode)). Update Juntei on Setup tools."
        }

        # Move earlier results only once the tool is present and its options are
        # verified, so a missing or outdated tool leaves the last good Sites folder in place.
        if (Test-Path -LiteralPath $sites) {
            $summary.PreviousSites = Move-IbisExistingDirectoryToBackup -DirectoryPath $sites -BackupRoot $run
            Write-IbisProgressEvent @progress -Stage 'Backup' -Message "Moved $sites to $($summary.PreviousSites)"
        }
        [void][IO.Directory]::CreateDirectory($sites)
        $summary.Created | Out-File -LiteralPath (Join-Path $sites '.ibis-juntei') -Encoding ASCII
        $coverage = @{}
        if ($CollectionResult.Status -eq 'Completed' -and $CollectionResult.Requests -and
            $CollectionResult.SourceDirectory -eq $CollectionSourceRoot -and $CollectionResult.HostOutputRoot -eq $hostRoot -and
            $CollectionResult.SHA256 -eq $summary.SHA256 -and $CollectionResult.Sigma -eq $Sigma) {
            try {
                $summary.Version = $CollectionResult.Version
                Write-IbisProgressEvent @progress -Stage 'Coverage' -Message 'Checking which original logs appear in the current Juntei requests table.'
                $coverage = Get-IbisJunteiRequestCoverage -Requests $CollectionResult.Requests -SourceRoot $CollectionSourceRoot
            }
            catch { $summary.Warnings += "Unable to verify collection coverage. $($_.Exception.Message)" }
        }
        foreach ($location in $eligible) {
            $covered = $false
            try { $covered = Test-IbisJunteiSiteCoverage -Counts $coverage -Directory $location.Path }
            catch { $summary.Warnings += "$($location.OutputName) coverage check failed. $($_.Exception.Message)" }
            if ($covered) {
                $site = [pscustomobject]@{
                    Service = $location.OutputName; SiteName = $location.SiteName; SourcePath = $location.Path
                    Status = 'Completed'; Files = @(); CollectionIndex = [IO.Path]::GetFileName($CollectionResult.OutputPath)
                    Message = 'Reused this run''s collection IIS results. Filter the shared requests by SourceFile.'
                }
                $summary.Services += $site
                Write-IbisProgressEvent @progress -Stage 'Coverage' -Message "$($site.Service) $($site.Message)"
                continue
            }
            if ($CollectionResult.Requests) {
                $summary.Warnings += "$($location.OutputName) coverage could not be verified. Use the separate site results and do not add counts from both passes."
            }
            Write-IbisProgressEvent @progress -Stage 'IIS service' -Message "Juntei $($location.OutputName), Sigma=$Sigma, source $($location.Path)"
            $site = Invoke-IbisJunteiIisSite -Location $location -ToolPath $summary.ToolPath -WorkingDirectory $run -SitesDirectory $sites -Sigma $Sigma
            $summary.Services += $site
            if ($site.Version) { $summary.Version = $site.Version }
            Write-IbisProgressEvent @progress -Stage 'IIS service' -Status $site.Status -Message "$($site.Service) $($site.Message) $($site.OutputDirectory)"
            if ($site.Status -eq 'Cancelled') { break }
        }
        $done = @($summary.Services | Where-Object { $_.Status -like 'Completed*' })
        $failed = @($summary.Services | Where-Object { $_.Status -eq 'Failed' } | ForEach-Object { "$($_.Service) $($_.Message)" })
        $result.Status = if ($site.Status -eq 'Cancelled') { 'Cancelled' }
            elseif (-not $done.Count) { 'Failed' }
            elseif ($summary.Warnings.Count -or @($summary.Services | Where-Object { $_.Status -ne 'Completed' }).Count) { 'Completed With Warnings' }
            else { 'Completed' }
        $result.Message = "Juntei IIS completed $($done.Count) of $($eligible.Count) service folders. Sigma requested=$Sigma. $($failed -join ' ')".Trim()
        foreach ($service in $done) {
            foreach ($warning in $service.Warnings) { $result.Message += " $($service.Service) - $warning" }
        }
        $summary.Status = $result.Status
        $index = Join-Path $sites (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Juntei-IIS.html')
        Write-IbisJunteiIisIndex -Summary $summary -Path $index
        $result.OutputPath = $index
    }
    catch {
        if ($result.Status -ne 'Cancelled') { $result.Status = 'Failed' }
        $result.Message = $_.Exception.Message
    }
    $summary.Status = $result.Status
    $summary.Message = $result.Message
    $summary | ConvertTo-Json -Depth 8 | Out-File -LiteralPath $result.JsonPath -Encoding UTF8
    $result
}

function Get-IbisRegexValue {
    [CmdletBinding()]
    param(
        [string[]]$Lines,

        [Parameter(Mandatory = $true)]
        [string]$Pattern,

        [int]$Group = 1,

        [string]$DefaultValue = 'Unknown'
    )

    foreach ($line in $Lines) {
        $match = [regex]::Match($line, $Pattern)
        if ($match.Success -and $match.Groups.Count -gt $Group) {
            $value = $match.Groups[$Group].Value.Trim()
            if (-not [string]::IsNullOrWhiteSpace($value)) {
                return $value
            }
        }
    }

    $DefaultValue
}

function ConvertFrom-IbisSystemSummaryRegRipperOutput {
    [CmdletBinding()]
    param(
        [string[]]$CompNameOutput = @(),

        [string[]]$WinVerOutput = @(),

        [string[]]$IpsOutput = @(),

        [string[]]$ShutdownOutput = @(),

        [string[]]$TimeZoneOutput = @()
    )

    $hostName = Get-IbisRegexValue -Lines $CompNameOutput -Pattern '^ComputerName\s+=\s+(.+)$'
    $productName = Get-IbisRegexValue -Lines $WinVerOutput -Pattern '^ProductName\s+(.+)$'
    $buildNumber = Get-IbisRegexValue -Lines $WinVerOutput -Pattern '^BuildLab\s+.*?(\d{5})' -DefaultValue ''
    $installDate = Get-IbisRegexValue -Lines $WinVerOutput -Pattern '^InstallDate\s+(.+)$'
    $shutdownDate = Get-IbisRegexValue -Lines $ShutdownOutput -Pattern '^LastWrite time:\s*(.+)$'
    $timeZone = Get-IbisRegexValue -Lines $TimeZoneOutput -Pattern 'TimeZoneKeyName->\s*(.+)$'

    $windowsVersion = $productName
    if (-not [string]::IsNullOrWhiteSpace($buildNumber)) {
        $windowsVersion = '{0} (Build: {1})' -f $windowsVersion, $buildNumber
        $buildInt = 0
        if ([int]::TryParse($buildNumber, [ref]$buildInt) -and $buildInt -gt 20000 -and $buildInt -lt 30000) {
            $windowsVersion += ' (Potentially Windows 11 or Server - double check the build number).'
        }
    }

    $ipLines = @()
    $captureIpLines = $false
    foreach ($line in $IpsOutput) {
        if ($line -match '^IPAddress\s+Domain') {
            $captureIpLines = $true
            continue
        }
        if ($captureIpLines -and -not [string]::IsNullOrWhiteSpace($line)) {
            $ipLines += $line.Trim()
        }
    }
    if ($ipLines.Count -eq 0) {
        $ipLines += 'Unknown'
    }

    [pscustomobject]@{
        HostName = $hostName
        OperatingSystem = $windowsVersion
        BuildNumber = $buildNumber
        TimeZone = $timeZone
        InstallDate = $installDate
        LastShutdown = $shutdownDate
        IpAddressSummary = @($ipLines)
    }
}

function Format-IbisSystemSummaryText {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Summary
    )

    $lines = @()
    $lines += '========================================'
    $lines += 'System Information'
    $lines += '========================================'
    $lines += ('Host name: {0}' -f $Summary.HostName)
    $lines += ('Operating system: {0}' -f $Summary.OperatingSystem)
    $lines += ('Time zone: {0}' -f $Summary.TimeZone)
    $lines += ('Install date: {0}' -f $Summary.InstallDate)
    $lines += ('Last shutdown: {0}' -f $Summary.LastShutdown)
    $lines += 'IP Address(es) / Domain(s):'
    foreach ($ipLine in $Summary.IpAddressSummary) {
        $lines += $ipLine
    }
    $lines += '========================================'
    $lines -join [Environment]::NewLine
}

function Invoke-IbisExtractHostName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $systemHive = Get-IbisSystemHivePath -SourceRoot $SourceRoot -HiveName 'SYSTEM'
    $extractedHostName = 'Unknown'
    $status = 'Completed'
    $message = 'Hostname extraction completed.'
    $exitCode = $null
    $standardError = ''
    $commandLine = $null

    try {
        $regRipper = Get-IbisToolDefinitionById -ToolDefinitions $ToolDefinitions -Id 'regripper'
        if ($null -eq $regRipper) {
            throw 'RegRipper is not configured.'
        }

        $ripPath = Get-IbisToolExpectedPath -ToolsRoot $ToolsRoot -ToolDefinition $regRipper
        if (-not (Test-Path -LiteralPath $ripPath -PathType Leaf)) {
            throw "RegRipper is missing at: $ripPath"
        }

        if (-not (Test-Path -LiteralPath $systemHive -PathType Leaf)) {
            $status = 'Skipped'
            $message = 'SYSTEM hive was not found.'
        }
        else {
            $processResult = Invoke-IbisProcessCapture `
                -FilePath $ripPath `
                -ArgumentList @('-r', $systemHive, '-p', 'compname') `
                -WorkingDirectory (Split-Path -Path $ripPath -Parent)

            $exitCode = $processResult.ExitCode
            $standardError = $processResult.StandardError
            $commandLine = $processResult.CommandLine
            $lines = @($processResult.StandardOutput -split "\r?\n")
            $extractedHostName = Get-IbisRegexValue -Lines $lines -Pattern '^ComputerName\s+=\s+(.+)$'

            if ($processResult.ExitCode -ne 0) {
                $status = 'Failed'
                $message = "RegRipper compname exited with code $($processResult.ExitCode)."
            }
            elseif ($extractedHostName -eq 'Unknown') {
                $status = 'Completed With Warnings'
                $message = 'RegRipper ran, but no hostname was found in the compname output.'
            }
            else {
                $message = "Extracted hostname: $extractedHostName"
            }
        }
    }
    catch {
        $status = 'Failed'
        $message = $_.Exception.Message
    }

    $finalHost = $Hostname
    if ($extractedHostName -and $extractedHostName -ne 'Unknown') {
        $finalHost = $extractedHostName
    }
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $finalHost

    [pscustomobject]@{
        ModuleId = 'extract-hostname'
        Status = $status
        HostName = $extractedHostName
        HostOutputRoot = $hostOutputRoot
        SystemHive = $systemHive
        OutputPath = $null
        ExitCode = $exitCode
        CommandLine = $commandLine
        StandardError = $standardError
        Message = $message
    }
}

function Invoke-IbisSystemSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [object[]]$ToolDefinitions,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [string]$Hostname = 'HOST'
    )

    $systemHive = Get-IbisSystemHivePath -SourceRoot $SourceRoot -HiveName 'SYSTEM'
    $softwareHive = Get-IbisSystemHivePath -SourceRoot $SourceRoot -HiveName 'SOFTWARE'

    $initialSafeHost = ConvertTo-IbisSafeFileName -Value $Hostname -DefaultValue ''
    $workingDirectory = Join-Path $OutputRoot '_ibis-system-summary'
    if (-not (Test-Path -LiteralPath $workingDirectory)) {
        New-Item -ItemType Directory -Path $workingDirectory -Force | Out-Null
    }

    $pluginResults = @()
    $pluginOutput = @{}

    $compNameOutputPath = Join-Path $workingDirectory (New-IbisHostPrefixedFileName -Hostname $initialSafeHost -Suffix 'RR-compname.txt')
    try {
        $compNameResult = Invoke-IbisRegRipperPlugin `
            -ToolsRoot $ToolsRoot `
            -ToolDefinitions $ToolDefinitions `
            -HivePath $systemHive `
            -Plugin 'compname' `
            -OutputPath $compNameOutputPath
    }
    catch {
        $compNameResult = [pscustomobject]@{
            Plugin = 'compname'
            HivePath = $systemHive
            OutputPath = $compNameOutputPath
            Status = 'Failed'
            ExitCode = $null
            Message = $_.Exception.Message
        }
    }
    $pluginResults += $compNameResult

    if (Test-Path -LiteralPath $compNameOutputPath -PathType Leaf) {
        $pluginOutput['compname'] = @(Get-Content -LiteralPath $compNameOutputPath)
    }
    else {
        $pluginOutput['compname'] = @()
    }

    $preserveBlankHostname = [string]::IsNullOrWhiteSpace($Hostname)
    $summaryHost = Get-IbisRegexValue -Lines $pluginOutput['compname'] -Pattern '^ComputerName\s+=\s+(.+)$' -DefaultValue $initialSafeHost
    $pathHost = if ($preserveBlankHostname) { '' } else { $summaryHost }
    $safeHost = ConvertTo-IbisSafeFileName -Value $pathHost -DefaultValue ''
    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $OutputRoot -Hostname $safeHost
    $outputDirectory = Join-Path $hostOutputRoot 'System-Summary'
    if (-not (Test-Path -LiteralPath $outputDirectory)) {
        New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
    }
    $workingsDirectory = Join-Path $outputDirectory '_Working'
    if (-not (Test-Path -LiteralPath $workingsDirectory)) {
        New-Item -ItemType Directory -Path $workingsDirectory -Force | Out-Null
    }

    $finalCompNameOutputPath = Join-Path $workingsDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'RR-compname.txt')
    if (Test-Path -LiteralPath $compNameOutputPath -PathType Leaf) {
        Move-Item -LiteralPath $compNameOutputPath -Destination $finalCompNameOutputPath -Force
    }
    $compNameResult.OutputPath = $finalCompNameOutputPath
    if (Test-Path -LiteralPath $finalCompNameOutputPath -PathType Leaf) {
        $pluginOutput['compname'] = @(Get-Content -LiteralPath $finalCompNameOutputPath)
    }

    if (Test-Path -LiteralPath $workingDirectory -PathType Container) {
        $remaining = @(Get-ChildItem -LiteralPath $workingDirectory -Force)
        if ($remaining.Count -eq 0) {
            Remove-Item -LiteralPath $workingDirectory -Force
        }
    }

    $pluginSpecs = @(
        @{ Name = 'ips'; HivePath = $systemHive },
        @{ Name = 'shutdown'; HivePath = $systemHive },
        @{ Name = 'timezone'; HivePath = $systemHive },
        @{ Name = 'winver'; HivePath = $softwareHive }
    )

    foreach ($spec in $pluginSpecs) {
        $outputPath = Join-Path $workingsDirectory (Format-IbisHostPrefixedValue -Hostname $safeHost -Format 'RR-{0}.txt' -ArgumentList @($spec.Name))
        try {
            $result = Invoke-IbisRegRipperPlugin `
                -ToolsRoot $ToolsRoot `
                -ToolDefinitions $ToolDefinitions `
                -HivePath $spec.HivePath `
                -Plugin $spec.Name `
                -OutputPath $outputPath
        }
        catch {
            $result = [pscustomobject]@{
                Plugin = $spec.Name
                HivePath = $spec.HivePath
                OutputPath = $outputPath
                Status = 'Failed'
                ExitCode = $null
                Message = $_.Exception.Message
            }
        }
        $pluginResults += $result

        if (Test-Path -LiteralPath $outputPath -PathType Leaf) {
            $pluginOutput[$spec.Name] = @(Get-Content -LiteralPath $outputPath)
        }
        else {
            $pluginOutput[$spec.Name] = @()
        }
    }

    $summary = ConvertFrom-IbisSystemSummaryRegRipperOutput `
        -CompNameOutput $pluginOutput['compname'] `
        -WinVerOutput $pluginOutput['winver'] `
        -IpsOutput $pluginOutput['ips'] `
        -ShutdownOutput $pluginOutput['shutdown'] `
        -TimeZoneOutput $pluginOutput['timezone']

    $textPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'RR-System-Summary.txt')
    $jsonPath = Join-Path $outputDirectory (New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'System-Summary.json')
    Format-IbisSystemSummaryText -Summary $summary | Out-File -LiteralPath $textPath -Encoding UTF8

    $payload = [pscustomobject]@{
        ModuleId = 'system-summary'
        Created = (Get-Date).ToString('s')
        SourceRoot = $SourceRoot
        ToolsRoot = $ToolsRoot
        HostOutputRoot = $hostOutputRoot
        OutputDirectory = $outputDirectory
        WorkingsDirectory = $workingsDirectory
        SystemHive = $systemHive
        SoftwareHive = $softwareHive
        Summary = $summary
        RegRipperPlugins = $pluginResults
    }
    $payload | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $jsonPath -Encoding UTF8

    $failed = @($pluginResults | Where-Object { $_.Status -eq 'Failed' })
    $skipped = @($pluginResults | Where-Object { $_.Status -eq 'Skipped' })
    $status = 'Completed'
    $message = 'System summary completed with RegRipper.'
    if ($failed.Count -gt 0) {
        $status = 'Failed'
        $message = "$($failed.Count) RegRipper plugin(s) failed."
    }
    elseif ($skipped.Count -gt 0) {
        $status = 'Completed With Warnings'
        $message = "$($skipped.Count) RegRipper plugin(s) skipped because source hives were missing."
    }

    [pscustomobject]@{
        ModuleId = 'system-summary'
        Status = $status
        HostName = $summary.HostName
        HostOutputRoot = $hostOutputRoot
        OutputPath = $textPath
        JsonPath = $jsonPath
        Message = $message
    }
}

function New-IbisRunSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolsRoot,

        [Parameter(Mandatory = $true)]
        [string]$SourceRoot,

        [Parameter(Mandatory = $true)]
        [string]$OutputRoot,

        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Hostname,

        [Parameter(Mandatory = $true)]
        [object[]]$SelectedModules
    )

    [pscustomobject]@{
        Created = (Get-Date).ToString('s')
        ToolsRoot = $ToolsRoot
        SourceRoot = $SourceRoot
        OutputRoot = $OutputRoot
        Hostname = $Hostname
        SelectedModules = @($SelectedModules | ForEach-Object { $_.id })
        Note = 'Initial test summary only. No external DFIR tools were executed.'
    }
}

function Save-IbisRunSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$Summary
    )

    $hostOutputRoot = Get-IbisHostOutputRoot -OutputRoot $Summary.OutputRoot -Hostname $Summary.Hostname
    if (-not (Test-Path -LiteralPath $hostOutputRoot)) {
        New-Item -ItemType Directory -Path $hostOutputRoot | Out-Null
    }

    $safeHost = ConvertTo-IbisSafeFileName -Value $Summary.Hostname -DefaultValue ''
    $fileName = New-IbisHostPrefixedFileName -Hostname $safeHost -Suffix 'Ibis-Initial-Test-Summary.json'
    $path = Join-Path $hostOutputRoot $fileName
    $Summary | ConvertTo-Json -Depth 6 | Out-File -LiteralPath $path -Encoding UTF8
    $path
}

Export-ModuleMember -Function Get-IbisConfig
Export-ModuleMember -Function Save-IbisConfigPathSetting
Export-ModuleMember -Function Get-IbisToolDefinition
Export-ModuleMember -Function Test-IbisToolStatus
Export-ModuleMember -Function Get-IbisToolSetSummary
Export-ModuleMember -Function Get-IbisToolAcquisitionPlan
Export-ModuleMember -Function Format-IbisToolAcquisitionPlan
Export-ModuleMember -Function Write-IbisProgressEvent
Export-ModuleMember -Function Get-IbisToolDefinitionById
Export-ModuleMember -Function Get-IbisModuleGroupName
Export-ModuleMember -Function Split-IbisModuleBlockColumn
Export-ModuleMember -Function Resolve-IbisToolDownloadUrl
Export-ModuleMember -Function Get-IbisToolInstallDirectory
Export-ModuleMember -Function Get-IbisToolExpectedPath
Export-ModuleMember -Function Test-IbisIsAdministrator
Export-ModuleMember -Function Get-IbisDefenderExclusionRecommendation
Export-ModuleMember -Function Get-IbisDefenderExclusionStatus
Export-ModuleMember -Function Get-IbisSetupStepIndicator
Export-ModuleMember -Function Get-IbisModuleDisplay
Export-ModuleMember -Function Get-IbisRunningToolMessage
Export-ModuleMember -Function Format-IbisElapsedTime
Export-ModuleMember -Function Get-IbisToolDownloadReadiness
Export-ModuleMember -Function Add-IbisDefenderExclusion
Export-ModuleMember -Function Remove-IbisDefenderExclusion
Export-ModuleMember -Function Get-IbisSevenZipPath
Export-ModuleMember -Function Expand-IbisArchive
Export-ModuleMember -Function Get-IbisTarPath
Export-ModuleMember -Function Expand-IbisTarArchive
Export-ModuleMember -Function Get-IbisMsiExecArgumentString
Export-ModuleMember -Function Get-IbisMsiExecExitCodeMessage
Export-ModuleMember -Function Expand-IbisMsiPackage
Export-ModuleMember -Function Test-IbisFileHash
Export-ModuleMember -Function Get-IbisToolAssetPattern
Export-ModuleMember -Function Resolve-IbisToolPackageType
Export-ModuleMember -Function Get-IbisLongPathsEnabled
Export-ModuleMember -Function Set-IbisLongPathsEnabled
Export-ModuleMember -Function Get-IbisVisualCppRedistributableStatus
Export-ModuleMember -Function Get-IbisDotNetRuntimeRoot
Export-ModuleMember -Function Get-IbisDotNetSharedRuntimeVersion
Export-ModuleMember -Function Get-IbisDotNetRuntimeStatus
Export-ModuleMember -Function Get-IbisPowerShellReadiness
Export-ModuleMember -Function Get-IbisProjectScriptFile
Export-ModuleMember -Function Unblock-IbisProjectScriptFile
Export-ModuleMember -Function New-IbisToolInstallWorkspace
Export-ModuleMember -Function Remove-IbisEmptyToolWorkspaceDirectory
Export-ModuleMember -Function Get-IbisToolPublishSource
Export-ModuleMember -Function Backup-IbisToolInstallDirectory
Export-ModuleMember -Function Publish-IbisStagedToolInstall
Export-ModuleMember -Function New-IbisToolBackupPath
Export-ModuleMember -Function Clear-IbisToolPreviousInstall
Export-ModuleMember -Function Get-IbisToolInstallAssessment
Export-ModuleMember -Function Test-IbisToolInstallState
Export-ModuleMember -Function Get-IbisExecutableRenameCandidate
Export-ModuleMember -Function Invoke-IbisToolPostInstall
Export-ModuleMember -Function Invoke-IbisInstallTool
Export-ModuleMember -Function Invoke-IbisInstallMissingTools
Export-ModuleMember -Function New-IbisCommandSpec
Export-ModuleMember -Function ConvertTo-IbisCommandLine
Export-ModuleMember -Function Resolve-IbisComparablePath
Export-ModuleMember -Function Test-IbisPathInsideRoot
Export-ModuleMember -Function Test-IbisSourceWriteBoundary
Export-ModuleMember -Function Test-IbisEvidenceRoot
Export-ModuleMember -Function Resolve-IbisEvidenceRoot
Export-ModuleMember -Function Find-IbisVelociraptorResultsPath
Export-ModuleMember -Function Invoke-IbisVelociraptorResultsCopy
Export-ModuleMember -Function ConvertTo-IbisSafeFileName
Export-ModuleMember -Function Get-IbisHostFilePrefix
Export-ModuleMember -Function New-IbisHostPrefixedFileName
Export-ModuleMember -Function Format-IbisHostPrefixedValue
Export-ModuleMember -Function Get-IbisHostOutputRoot
Export-ModuleMember -Function Get-IbisSystemHivePath
Export-ModuleMember -Function Get-IbisWindowsRegistryHiveName
Export-ModuleMember -Function Test-IbisRegistryHiveTransactionState
Export-ModuleMember -Function Copy-IbisEvidenceFile
Export-ModuleMember -Function Copy-IbisRegistryHiveToCache
Export-ModuleMember -Function Find-IbisUsbEventLogCandidate
Export-ModuleMember -Function Copy-IbisParseUsbEvidenceToStaging
Export-ModuleMember -Function Get-IbisJumpListSourceFolder
Export-ModuleMember -Function Get-IbisJlecmdArgumentList
Export-ModuleMember -Function Select-IbisReplayedHiveFile
Export-ModuleMember -Function Update-IbisPreparedHiveFromReplay
Export-ModuleMember -Function Invoke-IbisRegistryHiveTransactionReplay
Export-ModuleMember -Function Get-IbisCachedRegistryHivePreparation
Export-ModuleMember -Function Invoke-IbisPrepareRegistryHiveFile
Export-ModuleMember -Function Invoke-IbisPrepareRegistryHive
Export-ModuleMember -Function Invoke-IbisPrepareRegistryHives
Export-ModuleMember -Function Set-IbisProcessCancellationCheck
Export-ModuleMember -Function Clear-IbisProcessCancellationCheck
Export-ModuleMember -Function Test-IbisProcessCancellationRequested
Export-ModuleMember -Function Stop-IbisProcessTree
Export-ModuleMember -Function Invoke-IbisProcessCapture
Export-ModuleMember -Function Invoke-IbisRegRipperPlugin
Export-ModuleMember -Function Invoke-IbisRegRipperHiveMode
Export-ModuleMember -Function Invoke-IbisHayabusaRuleUpdate
Export-ModuleMember -Function Invoke-IbisWindowsRegistryHives
Export-ModuleMember -Function Get-IbisAmcacheHivePath
Export-ModuleMember -Function Invoke-IbisAmcacheParser
Export-ModuleMember -Function Invoke-IbisAmcache
Export-ModuleMember -Function Invoke-IbisAppCompatCacheParser
Export-ModuleMember -Function Invoke-IbisAppCompatCache
Export-ModuleMember -Function Get-IbisPrefetchPath
Export-ModuleMember -Function Rename-IbisPrefetchOutput
Export-ModuleMember -Function Invoke-IbisPrefetch
Export-ModuleMember -Function Find-IbisNtfsArtifactPath
Export-ModuleMember -Function Test-IbisNtfsSpecialFilePath
Export-ModuleMember -Function Find-IbisUsnJournalPath
Export-ModuleMember -Function Invoke-IbisMftECmdArtifact
Export-ModuleMember -Function Get-IbisMftECmdTimestampedMftOutput
Export-ModuleMember -Function Test-IbisEmptyArtifactFile
Export-ModuleMember -Function Invoke-IbisNtfsMetadata
Export-ModuleMember -Function Get-IbisSrumDatabasePath
Export-ModuleMember -Function Rename-IbisSrumECmdOutput
Export-ModuleMember -Function Invoke-IbisSrum
Export-ModuleMember -Function Get-IbisUserProfile
Export-ModuleMember -Function Invoke-IbisUserDirectoryTool
Export-ModuleMember -Function Rename-IbisUserArtifactToolOutput
Export-ModuleMember -Function Copy-IbisPSReadLineHistory
Export-ModuleMember -Function Invoke-IbisUserArtifacts
Export-ModuleMember -Function Get-IbisEventLogPath
Export-ModuleMember -Function Get-IbisEventLogToolOutputDirectory
Export-ModuleMember -Function Invoke-IbisEvtxECmdEventLogs
Export-ModuleMember -Function Get-IbisEvtxECmdCsvPath
Export-ModuleMember -Function Get-IbisDuckDbEventLogQueryDefinition
Export-ModuleMember -Function ConvertTo-IbisDuckDbSqlLiteral
Export-ModuleMember -Function Expand-IbisDuckDbSqlTemplate
Export-ModuleMember -Function Invoke-IbisDuckDbEventLogSummary
Export-ModuleMember -Function Move-IbisExistingDirectoryToBackup
Export-ModuleMember -Function Get-IbisHayabusaCapability
Export-ModuleMember -Function Format-IbisProcessExitCode
Export-ModuleMember -Function Test-IbisProcessCrashed
Export-ModuleMember -Function Save-IbisToolOutputForFailure
Export-ModuleMember -Function Get-IbisIncompleteHayabusaTimelineName
Export-ModuleMember -Function Move-IbisIncompleteHayabusaTimeline
Export-ModuleMember -Function Get-IbisHayabusaTimelineArgumentList
Export-ModuleMember -Function Invoke-IbisHayabusaEventLogs
Export-ModuleMember -Function Get-IbisHayabusaJsonlPath
Export-ModuleMember -Function Save-IbisTakajoStandardError
Export-ModuleMember -Function Get-IbisModuleFailureDirectory
Export-ModuleMember -Function Write-IbisModuleFailureSummary
Export-ModuleMember -Function Get-IbisToolErrorExcerpt
Export-ModuleMember -Function Invoke-IbisTakajoEventLogs
Export-ModuleMember -Function Rename-IbisToolOutputFiles
Export-ModuleMember -Function Rename-IbisChainsawOutput
Export-ModuleMember -Function Invoke-IbisChainsawEventLogs
Export-ModuleMember -Function Get-IbisUserAccessLogPath
Export-ModuleMember -Function Rename-IbisSumECmdOutput
Export-ModuleMember -Function Invoke-IbisUserAccessLogsSum
Export-ModuleMember -Function Get-IbisBrowserHistoryUsersPath
Export-ModuleMember -Function Get-IbisWebHistoryToolOutputDirectory
Export-ModuleMember -Function Get-IbisUsbToolOutputDirectory
Export-ModuleMember -Function Get-IbisBoobookArgumentList
Export-ModuleMember -Function Invoke-IbisBoobookUsbArtifacts
Export-ModuleMember -Function Invoke-IbisBrowsingHistoryView
Export-ModuleMember -Function Move-IbisForensicWebHistoryOutput
Export-ModuleMember -Function Invoke-IbisForensicWebHistory
Export-ModuleMember -Function Get-IbisParseUsbArgumentList
Export-ModuleMember -Function Move-IbisParseUsbOutput
Export-ModuleMember -Function Invoke-IbisParseUsbArtifacts
Export-ModuleMember -Function Get-IbisIisToolOutputDirectory
Export-ModuleMember -Function Get-IbisIisConfigPath
Export-ModuleMember -Function Resolve-IbisIisEvidencePath
Export-ModuleMember -Function Read-IbisXmlDocument
Export-ModuleMember -Function Get-IbisIisApplicationHostSummary
Export-ModuleMember -Function Get-IbisIisConfigArtifact
Export-ModuleMember -Function Invoke-IbisIisConfig
Export-ModuleMember -Function Initialize-IbisIisW3CLogType
Export-ModuleMember -Function Get-IbisIisW3CLogScan
Export-ModuleMember -Function Write-IbisIisW3CFilteredCopy
Export-ModuleMember -Function ConvertTo-IbisWow64VisiblePath
Export-ModuleMember -Function Get-IbisIisLogLocation
Export-ModuleMember -Function Get-IbisLogParserArgumentList
Export-ModuleMember -Function Get-IbisLogParserExitCodeMessage
Export-ModuleMember -Function ConvertFrom-IbisLogParserOutput
Export-ModuleMember -Function New-IbisIisLogParserServicePlan
Export-ModuleMember -Function Write-IbisIisLogParserPartsNote
Export-ModuleMember -Function Invoke-IbisIisLogParser
Export-ModuleMember -Function Get-IbisJunteiIisArgumentList
Export-ModuleMember -Function Invoke-IbisJunteiIis
Export-ModuleMember -Function Invoke-IbisJunteiCollection
Export-ModuleMember -Function Invoke-IbisJunteiTimeline
Export-ModuleMember -Function Invoke-IbisJunteiPersistence
Export-ModuleMember -Function Get-IbisJunteiTimelineSpace
Export-ModuleMember -Function Read-IbisJunteiManifest
Export-ModuleMember -Function Write-IbisResultsIndex
Export-ModuleMember -Function Get-IbisRegexValue
Export-ModuleMember -Function ConvertFrom-IbisSystemSummaryRegRipperOutput
Export-ModuleMember -Function Format-IbisSystemSummaryText
Export-ModuleMember -Function Invoke-IbisExtractHostName
Export-ModuleMember -Function Invoke-IbisSystemSummary
Export-ModuleMember -Function New-IbisRunSummary
Export-ModuleMember -Function Save-IbisRunSummary


