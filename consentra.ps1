#Requires -Version 7.2
<#
.SYNOPSIS
    Consentra: app consent and permission review for Microsoft Entra ID.

.DESCRIPTION
    Collects delegated permission grants, application permissions, directory roles,
    service principals, app registrations, owners, assignments and (with -Extended)
    sign-in activity and tenant consent settings from Microsoft Graph.

    The script only collects. It writes the raw data into the Consentra report
    template, and the report itself classifies, rates and displays everything.
    This is the same report the web version on https://whennotif.io/tools/consentra
    produces, so both always give the same result.

    All requests are read-only and delegated: the script can never do more than
    the signed-in account.

.PARAMETER Extended
    Also read sign-in activity (app usage, cleanup candidates) and the tenant consent
    settings. Adds the scopes AuditLog.Read.All and Policy.Read.All. Sign-in activity
    also needs the role Reports Reader, Security Reader or Security Administrator.

.PARAMETER OutputPath
    Folder for the report. Default: current folder.

.PARAMETER TemplatePath
    Report template. Default: report-template.html next to this script.

.PARAMETER TemplateUrl
    Used when TemplatePath does not exist.

.PARAMETER RawJson
    Also save the raw data as JSON (for SIEM or to render the report again later).

.PARAMETER TenantId
    Tenant to sign in to. Default: the account's home tenant.

.PARAMETER UseExistingConnection
    Do not call Connect-MgGraph; use the current Microsoft Graph connection.

.EXAMPLE
    ./consentra.ps1 -Extended

.EXAMPLE
    ./consentra.ps1 -Extended -RawJson -OutputPath ./reports
#>
[CmdletBinding()]
param(
    [switch]$Extended,
    [string]$OutputPath = '.',
    [string]$TemplatePath = (Join-Path $PSScriptRoot 'report-template.html'),
    [string]$TemplateUrl = 'https://whennotif.io/tools/consentra/report-template.html',
    [switch]$RawJson,
    [string]$TenantId,
    [switch]$UseExistingConnection
)

$ErrorActionPreference = 'Stop'

$CollectorVersion = '2.2.0'
$BaseScopes = @('Directory.Read.All', 'Application.Read.All')
$ExtendedScopes = @('AuditLog.Read.All', 'Policy.Read.All')
$GraphAppId = '00000003-0000-0000-c000-000000000000'
# Only used to skip owner/assignment lookups for Microsoft apps. Keep in sync with
# src/lib/consentra/data/microsoft-tenants.json of the web version; classification
# itself happens in the report.
$MicrosoftTenants = @(
    'f8cdef31-a31e-4b4a-93e4-5f571e91255a', '72f988bf-86f1-41af-91ab-2d7cd011db47',
    '33e01921-4d64-4f8c-a055-5bdaffd5e33d', '47df5bb7-e6bc-4256-afb0-dd8c8e3c1ce8',
    'cdc5aeea-15c5-4db6-b079-fcadd2505dc2'
)
$SpSelect = 'id,appId,displayName,appOwnerOrganizationId,publisherName,verifiedPublisher,servicePrincipalType,' +
    'servicePrincipalNames,alternativeNames,tags,notes,description,preferredSingleSignOnMode,replyUrls,' +
    'accountEnabled,appRoleAssignmentRequired,signInAudience,keyCredentials,passwordCredentials'
$AppSelect = 'id,appId,displayName,description,notes,createdDateTime,signInAudience,keyCredentials,passwordCredentials,web'
$RetryStatus = @(429, 503, 504)
$MaxRetries = 5

# ── Graph helpers ───────────────────────────────────────────────────────────

function Get-GraphError {
    # Status, code and message of a failed Invoke-MgGraphRequest call.
    param($ErrorRecord)
    $status = 0; $code = ''; $message = $ErrorRecord.Exception.Message; $retryAfter = $null
    $response = $ErrorRecord.Exception.PSObject.Properties['Response']?.Value
    if ($response) {
        try { $status = [int]$response.StatusCode } catch { }
        try { $retryAfter = $response.Headers.RetryAfter.Delta.TotalSeconds } catch { }
    }
    if (-not $status -and $message -match '\b(4\d\d|5\d\d)\b') { $status = [int]$Matches[1] }
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        try {
            $body = $ErrorRecord.ErrorDetails.Message | ConvertFrom-Json -AsHashtable
            if ($body.error) { $code = [string]$body.error.code; $message = [string]$body.error.message }
        } catch { }
    }
    [pscustomobject]@{ Status = $status; Code = $code; Message = $message; RetryAfter = $retryAfter }
}

function Format-Reason {
    param($GraphError, [string]$Hint)
    $text = "HTTP $($GraphError.Status)"
    if ($GraphError.Code) { $text += " $($GraphError.Code)" }
    if ($GraphError.Message) { $text += ': ' + ($GraphError.Message.Substring(0, [Math]::Min(160, $GraphError.Message.Length))) }
    if ($Hint -and $GraphError.Status -in 401, 403) { $text += " · $Hint" }
    $text
}

function Invoke-Graph {
    # One Graph request with retry on throttling. Throws the original error otherwise.
    param([string]$Uri, [string]$Method = 'GET', $Body)
    for ($attempt = 0; ; $attempt++) {
        try {
            $params = @{ Method = $Method; Uri = $Uri; OutputType = 'HashTable'; Headers = @{ ConsistencyLevel = 'eventual' } }
            if ($null -ne $Body) { $params.Body = ($Body | ConvertTo-Json -Depth 10 -Compress); $params.ContentType = 'application/json' }
            return Invoke-MgGraphRequest @params
        } catch {
            $e = Get-GraphError $_
            if ($e.Status -in $RetryStatus -and $attempt -lt $MaxRetries) {
                $wait = if ($e.RetryAfter) { $e.RetryAfter } else { [Math]::Pow(2, $attempt) }
                Start-Sleep -Milliseconds ([int]($wait * 1000) + (Get-Random -Maximum 250))
                continue
            }
            throw
        }
    }
}

function Get-GraphPaged {
    param([string]$Uri, [string]$Activity)
    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        $page = Invoke-Graph -Uri $next
        if ($page.value) { foreach ($v in $page.value) { $items.Add($v) } }
        if ($Activity) { Write-Progress -Activity $Activity -Status "$($items.Count) items" }
        $next = $page['@odata.nextLink']
    }
    , $items.ToArray()
}

function Invoke-GraphBatch {
    # GET many relative URLs through $batch (20 per request). Returns, per URL, the body
    # or an error object with Status/Code/Message. Throttled requests are retried.
    param([string[]]$Urls, [string]$Activity, [string]$Version = 'v1.0')
    $results = [object[]]::new($Urls.Count)
    for ($i = 0; $i -lt $Urls.Count; $i += 20) {
        $pending = @($i..([Math]::Min($i + 19, $Urls.Count - 1)))
        for ($attempt = 0; $pending.Count; $attempt++) {
            $requests = @($pending | ForEach-Object { @{ id = "$_"; method = 'GET'; url = $Urls[$_] } })
            $data = Invoke-Graph -Method POST -Uri "https://graph.microsoft.com/$Version/`$batch" -Body @{ requests = $requests }
            $retry = @(); $wait = 0
            foreach ($r in $data.responses) {
                $idx = [int]$r.id
                if ($r.status -ge 200 -and $r.status -lt 300) { $results[$idx] = $r.body }
                elseif ($r.status -in $RetryStatus -and $attempt -lt $MaxRetries) {
                    $retry += $idx
                    $ra = $r.headers ? ($r.headers['Retry-After'] ?? $r.headers['retry-after']) : $null
                    $wait = [Math]::Max($wait, ($ra ? [double]$ra : [Math]::Pow(2, $attempt)))
                } else {
                    $results[$idx] = [pscustomobject]@{
                        IsError = $true; Status = [int]$r.status
                        Code = [string]$r.body.error.code; Message = [string]$r.body.error.message
                    }
                }
            }
            $pending = $retry
            if ($pending.Count) { Start-Sleep -Milliseconds ([int]($wait * 1000) + 100) }
        }
        if ($Activity) { Write-Progress -Activity $Activity -Status "$([Math]::Min($i + 20, $Urls.Count)) / $($Urls.Count)" -PercentComplete ([Math]::Min(100, ($i + 20) * 100 / [Math]::Max(1, $Urls.Count))) }
    }
    , $results
}

function Test-BatchError { param($Result) $null -eq $Result -or ($Result -is [pscustomobject] -and $Result.PSObject.Properties['IsError']) }

function Get-PerServicePrincipal {
    # One GET per service principal; fills $Out[spId] with the list. Returns coverage.
    param([object[]]$ServicePrincipals, [scriptblock]$Url, [hashtable]$Out, [string]$Activity)
    $results = Invoke-GraphBatch -Urls @($ServicePrincipals | ForEach-Object { & $Url $_.id }) -Activity $Activity
    $failed = 0; $last = $null
    for ($i = 0; $i -lt $ServicePrincipals.Count; $i++) {
        $r = $results[$i]
        if (Test-BatchError $r) { $failed++; if ($r) { $last = $r }; continue }
        $list = [System.Collections.Generic.List[object]]::new()
        if ($r.value) { foreach ($v in $r.value) { $list.Add($v) } }
        if ($r['@odata.nextLink']) {
            try { foreach ($v in (Get-GraphPaged -Uri $r['@odata.nextLink'])) { $list.Add($v) } } catch { $failed++ }
        }
        $Out[$ServicePrincipals[$i].id] = $list.ToArray()
    }
    if (-not $failed) { return @{ state = 'ok' } }
    $reason = "$failed of $($ServicePrincipals.Count) requests failed"
    if ($last) { $reason += " · HTTP $($last.Status) $($last.Code)" }
    @{ state = ($failed -eq $ServicePrincipals.Count ? 'notAvailable' : 'partial'); reason = $reason }
}

# ── Sign-in ─────────────────────────────────────────────────────────────────

if (-not (Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue)) {
    throw 'Microsoft Graph PowerShell is missing. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}
$scopes = $BaseScopes + ($Extended ? $ExtendedScopes : @())
if (-not $UseExistingConnection) {
    $connect = @{ Scopes = $scopes; NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect | Out-Null
}
$context = Get-MgContext
if (-not $context) { throw 'Not connected to Microsoft Graph.' }
$missing = @($scopes | Where-Object { $context.Scopes -notcontains $_ })
if ($missing) { Write-Warning "The connection lacks: $($missing -join ', '). Affected data shows as not available in the report." }

# ── Collect ─────────────────────────────────────────────────────────────────

$coverage = [ordered]@{}

Write-Host 'Loading tenant'
$org = (Invoke-Graph -Uri 'https://graph.microsoft.com/v1.0/organization?$select=id,displayName,verifiedDomains').value
if (-not $org) { throw 'Could not read the tenant (organization).' }
$tenant = $org[0]

Write-Host 'Loading delegated permission grants'
$grants = Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants?$top=999' -Activity 'Delegated permission grants'
$coverage.grants = @{ state = 'ok' }

Write-Host 'Loading service principals'
try {
    # createdDateTime is not documented for service principals; ask for it and fall back without it.
    $servicePrincipals = Get-GraphPaged -Uri "https://graph.microsoft.com/beta/servicePrincipals?`$top=999&`$select=$SpSelect,createdDateTime" -Activity 'Service principals'
} catch {
    if ((Get-GraphError $_).Status -ne 400) { throw }
    $servicePrincipals = Get-GraphPaged -Uri "https://graph.microsoft.com/beta/servicePrincipals?`$top=999&`$select=$SpSelect" -Activity 'Service principals'
}
$coverage.servicePrincipals = @{ state = 'ok' }

Write-Host 'Loading app registrations'
$applications = @()
try {
    $applications = Get-GraphPaged -Uri "https://graph.microsoft.com/beta/applications?`$top=999&`$select=$AppSelect" -Activity 'App registrations'
    $coverage.applications = @{ state = 'ok' }
} catch { $coverage.applications = @{ state = 'notAvailable'; reason = (Format-Reason (Get-GraphError $_)) } }

Write-Host 'Loading users with user consent'
$userIds = @($grants | Where-Object { $_.consentType -eq 'Principal' -and $_.principalId } | ForEach-Object { $_.principalId } | Sort-Object -Unique)
$users = [System.Collections.Generic.List[object]]::new()
try {
    for ($i = 0; $i -lt $userIds.Count; $i += 1000) {
        $chunk = $userIds[$i..([Math]::Min($i + 999, $userIds.Count - 1))]
        $res = Invoke-Graph -Method POST -Uri 'https://graph.microsoft.com/v1.0/directoryObjects/getByIds?$select=id,userPrincipalName,displayName' -Body @{ ids = @($chunk); types = @('user') }
        foreach ($u in $res.value) { $users.Add($u) }
    }
    $coverage.users = @{ state = 'ok' }
} catch { $coverage.users = @{ state = 'notAvailable'; reason = (Format-Reason (Get-GraphError $_)) } }

# Assignments and owners only where they matter: not for Microsoft apps, not for managed identities.
$relevant = @($servicePrincipals | Where-Object { $_.servicePrincipalType -ne 'ManagedIdentity' -and $MicrosoftTenants -notcontains "$($_.appOwnerOrganizationId)".ToLower() })

Write-Host "Loading assignments ($($relevant.Count) apps)"
$assignments = @{}
$coverage.assignments = Get-PerServicePrincipal -ServicePrincipals $relevant -Out $assignments -Activity 'Assignments' `
    -Url { param($id) "/servicePrincipals/$id/appRoleAssignedTo?`$select=id,principalId,principalType,principalDisplayName&`$top=999" }

Write-Host 'Loading owners'
$owners = @{}
$coverage.owners = Get-PerServicePrincipal -ServicePrincipals $relevant -Out $owners -Activity 'Owners' `
    -Url { param($id) "/servicePrincipals/$id/owners?`$select=id,displayName,userPrincipalName&`$top=999" }

# Application permissions: every non-Microsoft service principal, managed identities included.
$holders = @($servicePrincipals | Where-Object { $_.servicePrincipalType -eq 'ManagedIdentity' -or $MicrosoftTenants -notcontains "$($_.appOwnerOrganizationId)".ToLower() })
Write-Host "Loading application permissions ($($holders.Count) identities)"
$appRoleAssignments = @{}
$coverage.appRoleAssignments = Get-PerServicePrincipal -ServicePrincipals $holders -Out $appRoleAssignments -Activity 'Application permissions' `
    -Url { param($id) "/servicePrincipals/$id/appRoleAssignments?`$select=id,appRoleId,resourceId,resourceDisplayName,createdDateTime&`$top=999" }

Write-Host 'Loading permission descriptions'
$resourceIds = @(@($grants | ForEach-Object { $_.resourceId }) + @($appRoleAssignments.Values | ForEach-Object { $_ } | ForEach-Object { $_.resourceId }) | Where-Object { $_ } | Sort-Object -Unique)
$resources = @{}
$resResults = Invoke-GraphBatch -Urls @($resourceIds | ForEach-Object { "/servicePrincipals/$($_)?`$select=id,appId,displayName,appRoles,oauth2PermissionScopes" }) -Activity 'Permission descriptions'
$resFailed = 0
for ($i = 0; $i -lt $resourceIds.Count; $i++) {
    $r = $resResults[$i]
    if (Test-BatchError $r) { $resFailed++; continue }
    $resources[$resourceIds[$i]] = [ordered]@{
        appId = $r.appId; displayName = $r.displayName
        appRoles = @($r.appRoles | Where-Object { $_ } | ForEach-Object { [ordered]@{ id = $_.id; value = $_.value; displayName = $_.displayName } })
        scopes = @($r.oauth2PermissionScopes | Where-Object { $_ } | ForEach-Object { [ordered]@{ id = $_.id; value = $_.value; adminConsentDisplayName = $_.adminConsentDisplayName } })
    }
}
$coverage.resources = if ($resFailed) {
    @{ state = ($resFailed -eq $resourceIds.Count ? 'notAvailable' : 'partial'); reason = "$resFailed of $($resourceIds.Count) APIs not readable" }
} else { @{ state = 'ok' } }

Write-Host 'Loading directory roles of service principals'
$directoryRoles = $null
try {
    $spIds = [System.Collections.Generic.HashSet[string]]::new([string[]]@($servicePrincipals | ForEach-Object { $_.id }))
    $definitions = Get-GraphPaged -Uri 'https://graph.microsoft.com/beta/roleManagement/directory/roleDefinitions?$select=id,displayName,isPrivileged,isBuiltIn'
    # Get-GraphPaged returns the array as one object: assign first, then filter.
    $allAssignments = Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?$select=id,principalId,roleDefinitionId,directoryScopeId&$top=999' -Activity 'Directory roles'
    $roleAssignments = @($allAssignments | Where-Object { $spIds.Contains([string]$_.principalId) })
    $directoryRoles = [ordered]@{ definitions = @($definitions); assignments = $roleAssignments }
    $coverage.directoryRoles = @{ state = 'ok' }
} catch {
    $coverage.directoryRoles = @{ state = 'notAvailable'; reason = (Format-Reason (Get-GraphError $_) 'needs the role Directory Readers or Global Reader') }
}

Write-Host 'Loading agent identity details'
if ($servicePrincipals | Where-Object { $_.servicePrincipalType -eq 'ServiceIdentity' }) {
    try {
        $agents = Get-GraphPaged -Uri 'https://graph.microsoft.com/beta/servicePrincipals/microsoft.graph.agentIdentity?$select=id,agentIdentityBlueprintId,createdByAppId&$top=999'
        $byId = @{}; foreach ($sp in $servicePrincipals) { $byId[$sp.id] = $sp }
        foreach ($a in $agents) {
            if ($byId.ContainsKey($a.id)) {
                $byId[$a.id].agentIdentityBlueprintId = $a.agentIdentityBlueprintId
                $byId[$a.id].createdByAppId = $a.createdByAppId
            }
        }
        $coverage.agents = @{ state = 'ok' }
    } catch {
        $coverage.agents = @{ state = 'notAvailable'; reason = (Format-Reason (Get-GraphError $_) 'Microsoft documents AgentIdentity.Read.All and the role Agent ID Administrator for this; Consentra does not request it') }
    }
} else { $coverage.agents = @{ state = 'ok' } }

$signInActivities = @()
$consentPolicy = $null
if ($Extended) {
    Write-Host 'Loading sign-in activity'
    try {
        $signInActivities = Get-GraphPaged -Uri 'https://graph.microsoft.com/beta/reports/servicePrincipalSignInActivities?$top=999' -Activity 'Sign-in activity'
        $coverage.signInActivity = @{ state = 'ok' }
    } catch {
        $coverage.signInActivity = @{ state = 'notAvailable'; reason = (Format-Reason (Get-GraphError $_) 'needs AuditLog.Read.All and the role Reports Reader, Security Reader or Security Administrator') }
    }

    Write-Host 'Loading tenant consent settings'
    $reasons = @()
    $consentPolicy = [ordered]@{}
    try {
        $auth = Invoke-Graph -Uri 'https://graph.microsoft.com/v1.0/policies/authorizationPolicy?$select=defaultUserRolePermissions'
        $consentPolicy.permissionGrantPoliciesAssigned = @($auth.defaultUserRolePermissions.permissionGrantPoliciesAssigned | Where-Object { $_ })
    } catch { $reasons += 'user consent: ' + (Format-Reason (Get-GraphError $_) 'needs Policy.Read.All') }
    try {
        $wf = Invoke-Graph -Uri 'https://graph.microsoft.com/v1.0/policies/adminConsentRequestPolicy'
        $consentPolicy.adminConsentWorkflowEnabled = $wf.isEnabled
        $consentPolicy.adminConsentReviewers = @($wf.reviewers | Where-Object { $_ }).Count
    } catch { $reasons += 'admin consent workflow: ' + (Format-Reason (Get-GraphError $_) 'needs Policy.Read.All and Global Reader, Cloud Application Administrator or Application Administrator') }
    $graphSp = $servicePrincipals | Where-Object { $_.appId -eq $GraphAppId } | Select-Object -First 1
    if ($graphSp) {
        try {
            $cls = Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($graphSp.id)/delegatedPermissionClassifications"
            $consentPolicy.graphPermissionClassifications = @($cls.value | Where-Object { $_ }).Count
        } catch { $reasons += 'permission classifications: ' + (Format-Reason (Get-GraphError $_)) }
    }
    $coverage.consentPolicy = if (-not $reasons) { @{ state = 'ok' } }
        elseif ($reasons.Count -lt 3) { @{ state = 'partial'; reason = ($reasons -join '; ') } }
        else { @{ state = 'notAvailable'; reason = ($reasons -join '; ') } }
} else {
    $coverage.signInActivity = @{ state = 'notRequested' }
    $coverage.consentPolicy = @{ state = 'notRequested' }
}
Write-Progress -Activity 'Consentra' -Completed

# ── Raw data (schema 1, same as the web collector) ──────────────────────────

$generatedAt = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
$raw = [ordered]@{
    rawSchemaVersion       = 1
    collector              = [ordered]@{ name = 'consentra-ps1'; version = $CollectorVersion }
    generatedAt            = $generatedAt
    tenant                 = [ordered]@{ id = $tenant.id; displayName = $tenant.displayName; verifiedDomains = @($tenant.verifiedDomains) }
    scan                   = [ordered]@{ extended = [bool]$Extended; scopes = @($context.Scopes); executedBy = $context.Account }
    coverage               = $coverage
    servicePrincipals      = @($servicePrincipals)
    applications           = @($applications)
    oauth2PermissionGrants = @($grants)
    users                  = @($users)
    assignments            = $assignments
    owners                 = $owners
    signInActivities       = @($signInActivities)
    consentPolicy          = $consentPolicy
    appRoleAssignments     = $appRoleAssignments
    resources              = $resources
    directoryRoles         = $directoryRoles
}

# Dates come back as DateTime from Invoke-MgGraphRequest; ISO 8601 UTC keeps the report independent of local time.
$json = $raw | ConvertTo-Json -Depth 30 -Compress -EnumsAsStrings

# ── Report ──────────────────────────────────────────────────────────────────

if (Test-Path -LiteralPath $TemplatePath) {
    $template = Get-Content -LiteralPath $TemplatePath -Raw -Encoding utf8
} else {
    Write-Host "Template not found at $TemplatePath, downloading $TemplateUrl"
    $template = (Invoke-WebRequest -Uri $TemplateUrl -UseBasicParsing).Content
}
if (-not $template.Contains('__REPORT_JSON__') -or -not $template.Contains('__CSP_SCRIPT_HASH__')) {
    throw 'The report template is missing a placeholder.'
}
# The report runs under a CSP that only allows its own inline script: hash exactly that text.
$match = [regex]::Match($template, '(?s)<script>(.*?)</script>')
if (-not $match.Success) { throw 'The report template has no inline script.' }
$hash = [Convert]::ToBase64String([System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::UTF8.GetBytes($match.Groups[1].Value)))
# Data sits in <script type="application/json">: no </script>, <!-- or line separators may appear.
$safeJson = [regex]::Replace($json, '[<>&  ]', { param($m) '\u{0:x4}' -f [int][char]$m.Value })
# String.Replace, not -replace: tenant data must never be read as a pattern. Hash first, so data is not scanned.
$html = $template.Replace('__CSP_SCRIPT_HASH__', "'sha256-$hash'").Replace('__REPORT_JSON__', $safeJson)

$domain = (@($tenant.verifiedDomains | Where-Object { $_.isDefault }) + @($tenant.verifiedDomains) | Select-Object -First 1).name
if (-not $domain) { $domain = $tenant.displayName ?? 'tenant' }
$slug = ($domain -replace '[^a-zA-Z0-9.-]+', '-')
$date = $generatedAt.Substring(0, 10)
if (-not (Test-Path -LiteralPath $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath | Out-Null }
$utf8 = [System.Text.UTF8Encoding]::new($false)
$reportFile = Join-Path (Resolve-Path -LiteralPath $OutputPath) "Consentra_${slug}_$date.html"
[System.IO.File]::WriteAllText($reportFile, $html, $utf8)
Write-Host "Report: $reportFile"
if ($RawJson) {
    $rawFile = Join-Path (Resolve-Path -LiteralPath $OutputPath) "Consentra_${slug}_${date}_raw.json"
    [System.IO.File]::WriteAllText($rawFile, $json, $utf8)
    Write-Host "Raw data: $rawFile"
}
$notOk = @($coverage.Keys | Where-Object { $coverage[$_].state -notin 'ok', 'notRequested' })
if ($notOk) { Write-Warning "Not complete: $($notOk -join ', '). See 'Data coverage' in the report." }
Write-Host 'The report contains user names and tenant configuration. Handle it as confidential.'
