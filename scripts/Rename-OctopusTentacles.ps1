<#
.SYNOPSIS
    Bulk rename Octopus Deploy deployment targets and/or workers using templates and regex matching.

.DESCRIPTION
    This script renames Tentacles (deployment targets and workers) in Octopus Deploy
    using the REST API. It supports:

    - Dry run mode to preview changes without applying them.
    - Regex matching to filter which machines to rename.
    - Name templates with variables derived from the machine and its environment.
    - A convenience filter to skip machines already prefixed with their environment name.
    - Script emission mode to output the Invoke-RestMethod commands instead of running them.

.PARAMETER OctopusUrl
    The base URL of your Octopus Deploy server (no trailing slash).

.PARAMETER ApiKey
    An Octopus Deploy API key with permission to edit machines/workers.

.PARAMETER SpaceId
    The Space ID to operate in. Defaults to "Spaces-1" (the Default space).

.PARAMETER NameTemplate
    A template string for the new name. Supports these variables:

        #{PreviousName}      - The current display name of the machine.
        #{Environment}       - The name of the first environment (deployment targets only).
        #{EnvironmentIds}    - Comma-separated environment IDs.
        #{Id}                - The machine/worker resource ID (e.g. Machines-42).
        #{Roles}             - Comma-separated target tags / roles.
        #{Thumbprint}        - The Tentacle certificate thumbprint.
        #{Status}            - Health status (Healthy, Unhealthy, etc.).
        #{WorkerPool}        - The name of the first worker pool (workers only).
        #{WorkerPoolIds}     - Comma-separated worker pool IDs.
        #{MachinePolicyId}   - The assigned machine policy ID.
        #{Uri}               - The Tentacle URI.

    Example: "#{Environment}.#{PreviousName}"

.PARAMETER MatchPattern
    An optional regex pattern. Only machines whose current name matches this pattern
    will be considered for renaming.

.PARAMETER SkipAlreadyPrefixed
    When set, skips deployment targets whose name already starts with their
    environment name followed by a dot. Useful for re-running the script without
    double-prefixing. Has no effect on workers (they don't have environments).

.PARAMETER TargetType
    Which resource type to process: "All" (default), "DeploymentTargets", or "Workers".

.PARAMETER DryRun
    When set, displays what would be renamed without making any changes.

.PARAMETER EmitScript
    When set, outputs the full set of Invoke-RestMethod commands that would perform
    the renames, instead of running them. The output is valid PowerShell that can be
    saved to a file and reviewed or run independently.

    Read-only API calls (fetching machines, resolving environment/pool names) are
    still made to compute the correct new names and request bodies. No PUT requests
    are issued.

    Pipe output to a file to capture the commands:
        .\Rename-OctopusTentacles.ps1 -EmitScript ... | Out-File rename-commands.ps1

.EXAMPLE
    # Dry-run: Preview renaming all deployment targets to Environment.PreviousName
    .\Rename-OctopusTentacles.ps1 `
        -OctopusUrl "https://octopus.example.com" `
        -ApiKey "API-XXXXXXXXXXXX" `
        -NameTemplate "#{Environment}.#{PreviousName}" `
        -SkipAlreadyPrefixed `
        -DryRun

.EXAMPLE
    # Rename only targets matching "WEB-\d+" to Production.WEB-01 style names
    .\Rename-OctopusTentacles.ps1 `
        -OctopusUrl "https://octopus.example.com" `
        -ApiKey "API-XXXXXXXXXXXX" `
        -NameTemplate "#{Environment}.#{PreviousName}" `
        -MatchPattern "^WEB-\d+$" `
        -TargetType DeploymentTargets

.EXAMPLE
    # Emit rename commands to a file for review before applying
    .\Rename-OctopusTentacles.ps1 `
        -OctopusUrl "https://octopus.example.com" `
        -ApiKey "API-XXXXXXXXXXXX" `
        -NameTemplate "#{Environment}.#{PreviousName}" `
        -SkipAlreadyPrefixed `
        -EmitScript | Out-File rename-commands.ps1

.EXAMPLE
    # Rename workers to include their pool name
    .\Rename-OctopusTentacles.ps1 `
        -OctopusUrl "https://octopus.example.com" `
        -ApiKey "API-XXXXXXXXXXXX" `
        -NameTemplate "#{WorkerPool}-#{PreviousName}" `
        -TargetType Workers `
        -DryRun
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$OctopusUrl,

    [Parameter(Mandatory)]
    [string]$ApiKey,

    [string]$SpaceId = "Spaces-1",

    [Parameter(Mandatory)]
    [string]$NameTemplate,

    [string]$MatchPattern,

    [switch]$SkipAlreadyPrefixed,

    [ValidateSet("All", "DeploymentTargets", "Workers")]
    [string]$TargetType = "All",

    [switch]$DryRun,

    [switch]$EmitScript
)

# -------------------------------------------------------------------
# Setup
# -------------------------------------------------------------------
$ErrorActionPreference = "Stop"
$headers = @{ "X-Octopus-ApiKey" = $ApiKey }
$baseApi  = "$($OctopusUrl.TrimEnd('/'))/api/$SpaceId"

# Caches so we don't repeatedly look up the same environment or pool name.
$environmentCache = @{}
$workerPoolCache  = @{}

# -------------------------------------------------------------------
# Helper functions
# -------------------------------------------------------------------

function Get-HttpStatusCode {
    # Works across Windows PowerShell 5.1 and PowerShell 7+.
    param($ErrorRecord)
    try { return [int]$ErrorRecord.Exception.Response.StatusCode } catch { }
    return $null
}

function Get-RedirectLocation {
    # Extracts the Location header from a redirect exception, cross-version.
    param($ErrorRecord)
    try {
        # PowerShell 7+ (HttpResponseMessage)
        $loc = $ErrorRecord.Exception.Response.Headers.Location
        if ($loc) { return $loc.ToString() }
    } catch { }
    try {
        # Windows PowerShell 5.1 (WebResponse)
        $loc = $ErrorRecord.Exception.Response.GetResponseHeader('Location')
        if ($loc) { return $loc }
    } catch { }
    return $null
}

function Invoke-OctopusRequest {
    <#
    .SYNOPSIS
        Wraps Invoke-RestMethod to follow redirects explicitly, preserving
        the X-Octopus-ApiKey header across http -> https transitions.
        PowerShell's default redirect handling drops custom headers on
        scheme changes, causing 308 loops or silent 401s.
    #>
    param(
        [string]$Uri,
        [string]$Method      = "Get",
        [string]$Body,
        [string]$ContentType = "application/json"
    )

    $params = @{
        Uri     = $Uri
        Method  = $Method
        Headers = $headers
    }
    if ($Body) {
        $params.Body        = $Body
        $params.ContentType = $ContentType
    }

    $maxRedirects  = 5
    $redirectCount = 0

    while ($true) {
        try {
            return Invoke-RestMethod @params -MaximumRedirection 0
        }
        catch {
            $code = Get-HttpStatusCode -ErrorRecord $_
            $loc  = Get-RedirectLocation -ErrorRecord $_

            if ($code -in @(301, 302, 307, 308) -and $loc) {
                $redirectCount++
                if ($redirectCount -gt $maxRedirects) {
                    throw "Too many redirects for $Method $Uri (last location: $loc)"
                }
                Write-Verbose "Following HTTP $code redirect: $($params.Uri) --> $loc"
                $params.Uri = $loc
                continue
            }

            if ($code) {
                throw "HTTP $code from $Method $Uri`: $_"
            }
            throw
        }
    }
}

function Invoke-ApiPreFlightCheck {
    Write-Host "Pre-flight: checking API connectivity... " -NoNewline -ForegroundColor Cyan

    try {
        $null = Invoke-OctopusRequest -Uri "$baseApi" -Method Get
        Write-Host "OK" -ForegroundColor Green
    }
    catch {
        $code = Get-HttpStatusCode -ErrorRecord $_
        $loc  = Get-RedirectLocation -ErrorRecord $_

        Write-Host "FAILED" -ForegroundColor Red

        if ($code -in @(301, 302, 307, 308)) {
            Write-Host ""
            Write-Host "  The server returned HTTP $code (redirect)." -ForegroundColor Yellow
            if ($loc) {
                $suggestedBase = $loc -replace '/api(/.*)?$', ''
                Write-Host "  Redirect target : $loc" -ForegroundColor Yellow
                Write-Host "  Try -OctopusUrl : $suggestedBase" -ForegroundColor Yellow
            }
            if ($OctopusUrl -match '^http://') {
                Write-Host "  Hint: Your URL uses http:// — the server likely requires https://" -ForegroundColor Yellow
            }
            throw "Pre-flight failed: HTTP $code redirect. Update -OctopusUrl to the canonical HTTPS address and retry."
        }

        if ($code -eq 401) {
            Write-Host "  HTTP 401 Unauthorised — check your -ApiKey." -ForegroundColor Red
            throw "Pre-flight failed: invalid or missing API key."
        }

        Write-Host "  Error: $_" -ForegroundColor Red
        if ($code) { Write-Host "  HTTP Status: $code" -ForegroundColor Red }
        throw "Pre-flight check failed. Verify -OctopusUrl and -ApiKey."
    }
}

function Get-AllPaginated {
    <#
    .SYNOPSIS
        Retrieves all items from a paginated Octopus API endpoint.
    #>
    param([string]$Url)

    $items = [System.Collections.Generic.List[object]]::new()
    $skip  = 0
    $take  = 50

    while ($true) {
        $separator = if ($Url.Contains("?")) { "&" } else { "?" }
        $pagedUrl  = "$Url${separator}skip=$skip&take=$take"
        $response  = Invoke-OctopusRequest -Uri $pagedUrl -Method Get

        foreach ($item in $response.Items) {
            $items.Add($item)
        }

        $skip += $take
        if ($skip -ge $response.TotalResults) { break }
    }

    return $items
}

function Resolve-EnvironmentName {
    <#
    .SYNOPSIS
        Looks up an environment's display name by ID, using a cache.
    #>
    param([string]$EnvironmentId)

    if (-not $EnvironmentId) { return "" }

    if (-not $environmentCache.ContainsKey($EnvironmentId)) {
        try {
            $env = Invoke-OctopusRequest -Uri "$baseApi/environments/$EnvironmentId" -Method Get
            $environmentCache[$EnvironmentId] = $env.Name
        }
        catch {
            Write-Warning "Could not resolve environment '$EnvironmentId': $_"
            $environmentCache[$EnvironmentId] = $EnvironmentId
        }
    }

    return $environmentCache[$EnvironmentId]
}

function Resolve-WorkerPoolName {
    <#
    .SYNOPSIS
        Looks up a worker pool's display name by ID, using a cache.
    #>
    param([string]$PoolId)

    if (-not $PoolId) { return "" }

    if (-not $workerPoolCache.ContainsKey($PoolId)) {
        try {
            $pool = Invoke-OctopusRequest -Uri "$baseApi/workerpools/$PoolId" -Method Get
            $workerPoolCache[$PoolId] = $pool.Name
        }
        catch {
            Write-Warning "Could not resolve worker pool '$PoolId': $_"
            $workerPoolCache[$PoolId] = $PoolId
        }
    }

    return $workerPoolCache[$PoolId]
}

function Build-NewName {
    <#
    .SYNOPSIS
        Expands a name template by replacing #{Variable} tokens with values
        derived from the machine resource.
    #>
    param(
        [object]$Machine,
        [string]$Kind        # "machine" or "worker"
    )

    # Resolve environment name (deployment targets only).
    $envName    = ""
    $envIdsCsv  = ""
    if ($Kind -eq "machine" -and $Machine.EnvironmentIds -and $Machine.EnvironmentIds.Count -gt 0) {
        $envName   = Resolve-EnvironmentName -EnvironmentId $Machine.EnvironmentIds[0]
        $envIdsCsv = $Machine.EnvironmentIds -join ","
    }

    # Resolve worker pool name (workers only).
    $poolName   = ""
    $poolIdsCsv = ""
    if ($Kind -eq "worker" -and $Machine.WorkerPoolIds -and $Machine.WorkerPoolIds.Count -gt 0) {
        $poolName   = Resolve-WorkerPoolName -PoolId $Machine.WorkerPoolIds[0]
        $poolIdsCsv = $Machine.WorkerPoolIds -join ","
    }

    $rolesCsv = if ($Machine.Roles) { $Machine.Roles -join "," } else { "" }
    $uri      = if ($Machine.Uri) { $Machine.Uri } else { "" }

    # Build the replacement map.
    $vars = @{
        "PreviousName"    = $Machine.Name
        "Environment"     = $envName
        "EnvironmentIds"  = $envIdsCsv
        "Id"              = $Machine.Id
        "Roles"           = $rolesCsv
        "Thumbprint"      = $Machine.Thumbprint
        "Status"          = $Machine.HealthStatus
        "WorkerPool"      = $poolName
        "WorkerPoolIds"   = $poolIdsCsv
        "MachinePolicyId" = $Machine.MachinePolicyId
        "Uri"             = $uri
    }

    $result = $NameTemplate
    foreach ($kv in $vars.GetEnumerator()) {
        $result = $result.Replace("#{$($kv.Key)}", $kv.Value)
    }

    return $result
}

function Test-ShouldProcess {
    <#
    .SYNOPSIS
        Decides if a machine should be processed, based on the regex match
        pattern and the SkipAlreadyPrefixed flag.
    #>
    param(
        [object]$Machine,
        [string]$Kind
    )

    # Apply regex match filter.
    if ($MatchPattern -and ($Machine.Name -notmatch $MatchPattern)) {
        return $false
    }

    # Apply the already-prefixed skip (deployment targets only).
    if ($SkipAlreadyPrefixed -and $Kind -eq "machine") {
        if ($Machine.EnvironmentIds -and $Machine.EnvironmentIds.Count -gt 0) {
            $envName = Resolve-EnvironmentName -EnvironmentId $Machine.EnvironmentIds[0]
            if ($Machine.Name -match "^$([regex]::Escape($envName))\.") {
                return $false
            }
        }
    }

    return $true
}

function Rename-Machines {
    <#
    .SYNOPSIS
        Core loop: fetches machines from the given endpoint, filters, computes
        new names, and applies, previews, or emits the rename commands.
    #>
    param(
        [string]$Endpoint,   # "machines" or "workers"
        [string]$Kind        # "machine" or "worker"
    )

    $label = if ($Kind -eq "machine") { "deployment targets" } else { "workers" }
    Write-Host "`n--- Processing $label ($baseApi/$Endpoint) ---" -ForegroundColor Cyan

    $all = Get-AllPaginated -Url "$baseApi/$Endpoint"
    Write-Host "Found $($all.Count) $label total."

    $processed = 0
    $skipped   = 0
    $errors    = 0

    foreach ($m in $all) {

        # Filter check.
        if (-not (Test-ShouldProcess -Machine $m -Kind $Kind)) {
            $skipped++
            continue
        }

        $newName = Build-NewName -Machine $m -Kind $Kind

        # Skip if the name wouldn't actually change.
        if ($newName -eq $m.Name) {
            $skipped++
            continue
        }

        if ($DryRun) {
            Write-Host "[DRY RUN] " -ForegroundColor Yellow -NoNewline
            Write-Host "$($m.Name)  -->  $newName" -ForegroundColor White
            $processed++
            continue
        }

        if ($EmitScript) {
            $oldName = $m.Name
            $m.Name  = $newName
            $uri     = "$baseApi/$Endpoint/$($m.Id)"
            $body    = $m | ConvertTo-Json -Depth 10
            Write-Output "# $oldName --> $newName"
            Write-Output "Invoke-RestMethod ``"
            Write-Output "    -Uri `"$uri`" ``"
            Write-Output "    -Method Put ``"
            Write-Output "    -Headers `$headers ``"
            Write-Output "    -ContentType `"application/json`" ``"
            Write-Output "    -Body @'"
            Write-Output $body
            Write-Output "'@"
            Write-Output ""
            $processed++
            continue
        }

        # Apply the rename.
        $oldName = $m.Name
        try {
            $m.Name = $newName
            $body   = $m | ConvertTo-Json -Depth 10

            $null = Invoke-OctopusRequest `
                -Uri "$baseApi/$Endpoint/$($m.Id)" `
                -Method Put `
                -Body $body

            Write-Host "[RENAMED] " -ForegroundColor Green -NoNewline
            Write-Host "$oldName  -->  $newName" -ForegroundColor White
            $processed++
        }
        catch {
            $code = Get-HttpStatusCode -ErrorRecord $_
            Write-Host "[ERROR]   " -ForegroundColor Red -NoNewline
            $detail = if ($code) { "(HTTP $code) " } else { "" }
            Write-Host "$oldName ($($m.Id)): $detail$_" -ForegroundColor White
            $errors++
        }
    }

    Write-Host "`n$label summary: $processed renamed, $skipped skipped, $errors errors." -ForegroundColor Cyan
}

# -------------------------------------------------------------------
# Main
# -------------------------------------------------------------------

Write-Host "=============================================" -ForegroundColor Cyan
Write-Host " Octopus Deploy Tentacle Renamer"              -ForegroundColor Cyan
Write-Host "=============================================" -ForegroundColor Cyan
Write-Host "Server:      $OctopusUrl"
Write-Host "Space:       $SpaceId"
Write-Host "Template:    $NameTemplate"
Write-Host "Match:       $(if ($MatchPattern) { $MatchPattern } else { '(all)' })"
Write-Host "Skip prefix: $SkipAlreadyPrefixed"
Write-Host "Target type: $TargetType"
Write-Host "Dry run:     $DryRun"
Write-Host "Emit script: $EmitScript"
Write-Host "=============================================" -ForegroundColor Cyan

# Emit preamble: the $headers variable that the emitted commands reference.
if ($EmitScript) {
    Write-Output "# Generated by Rename-OctopusTentacles.ps1"
    Write-Output "# Server:   $OctopusUrl"
    Write-Output "# Space:    $SpaceId"
    Write-Output "# Template: $NameTemplate"
    Write-Output "# Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    Write-Output ""
    Write-Output "`$headers = @{ `"X-Octopus-ApiKey`" = `"$ApiKey`" }"
    Write-Output ""
}

Invoke-ApiPreFlightCheck

if ($TargetType -in @("All", "DeploymentTargets")) {
    Rename-Machines -Endpoint "machines" -Kind "machine"
}

if ($TargetType -in @("All", "Workers")) {
    Rename-Machines -Endpoint "workers" -Kind "worker"
}

Write-Host "`nDone." -ForegroundColor Green
