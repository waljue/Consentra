#Requires -Version 7.2
<#
.SYNOPSIS
    Runs consentra.ps1 against a fake Microsoft Graph built from tests/fixture-raw.json
    (synthetic data) and checks the raw output and the report file.
    Covers paging, a throttled batch (429), the createdDateTime fallback (400) and a
    missing permission (403 on agent identities).
#>
param([string]$OutputPath = (Join-Path ([IO.Path]::GetTempPath()) 'consentra-test'))
$ErrorActionPreference = 'Stop'
$fixture = Get-Content (Join-Path $PSScriptRoot 'fixture-raw.json') -Raw | ConvertFrom-Json -AsHashtable
$script:batchCalls = 0

function global:Connect-MgGraph { }
function global:Get-MgContext { [pscustomobject]@{ Scopes = @('Directory.Read.All', 'Application.Read.All', 'AuditLog.Read.All', 'Policy.Read.All'); Account = 'tester@fixture.example' } }

function New-GraphError([int]$Status, [string]$Code, [string]$Message) {
    $er = [System.Management.Automation.ErrorRecord]::new([Exception]::new("Response status code does not indicate success: $Status."), 'GraphError', 'NotSpecified', $null)
    $er.ErrorDetails = [System.Management.Automation.ErrorDetails]::new((@{ error = @{ code = $Code; message = $Message } } | ConvertTo-Json -Compress))
    $er
}

function Resolve-Relative([string]$url) {
    # Body for one GET of a $batch request.
    if ($url -match '^/servicePrincipals/([^/?]+)/appRoleAssignedTo') { return @{ value = @($fixture.assignments[$Matches[1]] ?? @()) } }
    if ($url -match '^/servicePrincipals/([^/?]+)/owners') { return @{ value = @($fixture.owners[$Matches[1]] ?? @()) } }
    if ($url -match '^/servicePrincipals/([^/?]+)/appRoleAssignments') { return @{ value = @($fixture.appRoleAssignments[$Matches[1]] ?? @()) } }
    if ($url -match '^/servicePrincipals/([^/?]+)\?\$select=id,appId,displayName,appRoles') {
        $id = $Matches[1]; $res = $fixture.resources[$id]
        $sp = $fixture.servicePrincipals | Where-Object { $_.id -eq $id } | Select-Object -First 1
        return @{ id = $id; appId = $res.appId ?? $sp.appId; displayName = $res.displayName ?? $sp.displayName; appRoles = @($res.appRoles ?? @()); oauth2PermissionScopes = @($res.scopes ?? @()) }
    }
    throw "unexpected batch url $url"
}

function global:Invoke-MgGraphRequest {
    param([string]$Method = 'GET', [string]$Uri, $Body, [string]$ContentType, $OutputType, $Headers)
    switch -Regex ($Uri) {
        '/organization' { return @{ value = @(@{ id = $fixture.tenant.id; displayName = $fixture.tenant.displayName; verifiedDomains = $fixture.tenant.verifiedDomains }) } }
        'oauth2PermissionGrants\?page2' { return @{ value = @($fixture.oauth2PermissionGrants | Select-Object -Skip 3) } }
        'oauth2PermissionGrants' { return @{ value = @($fixture.oauth2PermissionGrants | Select-Object -First 3); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants?page2' } }
        'microsoft\.graph\.agentIdentity' { throw (New-GraphError 403 'Authorization_RequestDenied' 'Insufficient privileges to complete the operation.') }
        '/servicePrincipals\?.*createdDateTime' { throw (New-GraphError 400 'BadRequest' "Could not find a property named 'createdDateTime'") }
        '/servicePrincipals\?' { return @{ value = @($fixture.servicePrincipals) } }
        '/applications\?' { return @{ value = @($fixture.applications) } }
        'getByIds' { return @{ value = @($fixture.users) } }
        'roleDefinitions' { return @{ value = @($fixture.directoryRoles.definitions) } }
        'roleAssignments' { return @{ value = @($fixture.directoryRoles.assignments) + @(@{ id = 'user-role'; principalId = 'u1'; roleDefinitionId = 'd-ga'; directoryScopeId = '/' }) } }
        'servicePrincipalSignInActivities' { return @{ value = @($fixture.signInActivities) } }
        'authorizationPolicy' { return @{ defaultUserRolePermissions = @{ permissionGrantPoliciesAssigned = @($fixture.consentPolicy.permissionGrantPoliciesAssigned) } } }
        'adminConsentRequestPolicy' { return @{ isEnabled = $fixture.consentPolicy.adminConsentWorkflowEnabled; reviewers = @() } }
        'delegatedPermissionClassifications' { return @{ value = @() } }
        '\$batch' {
            $script:batchCalls++
            $req = ($Body | ConvertFrom-Json -AsHashtable).requests
            if ($req.Count -gt 20) { throw 'batch larger than 20' }
            return @{ responses = @($req | ForEach-Object {
                if ($script:batchCalls -eq 1) { @{ id = $_.id; status = 429; headers = @{ 'Retry-After' = '0' } } }
                else { @{ id = $_.id; status = 200; body = (Resolve-Relative $_.url) } }
            }) }
        }
        default { throw "unexpected request $Method $Uri" }
    }
}

try {
    if (Test-Path $OutputPath) { Remove-Item $OutputPath -Recurse -Force }
    & (Join-Path $PSScriptRoot '..' 'consentra.ps1') -Extended -UseExistingConnection -RawJson -OutputPath $OutputPath 6>$null
    $rawFile = Get-ChildItem $OutputPath -Filter '*_raw.json' | Select-Object -First 1
    $htmlFile = Get-ChildItem $OutputPath -Filter '*.html' | Select-Object -First 1
    $raw = Get-Content $rawFile.FullName -Raw | ConvertFrom-Json -AsHashtable
    $html = Get-Content $htmlFile.FullName -Raw

    $checks = [ordered]@{
        'file name has tenant domain and date'  = $htmlFile.Name -match '^Consentra_fixture\.example_\d{4}-\d{2}-\d{2}\.html$'
        'raw schema 1, collector ps1'           = $raw.rawSchemaVersion -eq 1 -and $raw.collector.name -eq 'consentra-ps1'
        'all grants across pages'               = $raw.oauth2PermissionGrants.Count -eq $fixture.oauth2PermissionGrants.Count
        'service principals after 400 fallback' = $raw.servicePrincipals.Count -eq $fixture.servicePrincipals.Count
        'throttled batch retried'               = $raw.coverage.assignments.state -eq 'ok' -and $raw.assignments['sp-veeam'].Count -eq 2
        'no owner lookup for Microsoft apps'    = -not $raw.owners.ContainsKey('sp-graph') -and -not $raw.owners.ContainsKey('sp-mi')
        'app permissions incl. managed identity' = $raw.appRoleAssignments['sp-mi'].Count -eq 1 -and -not $raw.appRoleAssignments.ContainsKey('sp-graph')
        'resource definitions trimmed'          = $raw.resources['sp-graph'].appRoles.Count -eq 3 -and $raw.resources['sp-graph'].scopes[0].adminConsentDisplayName
        'only roles of service principals'      = @($raw.directoryRoles.assignments).Count -eq 2
        'agent 403 recorded, not fatal'         = $raw.coverage.agents.state -eq 'notAvailable' -and $raw.coverage.agents.reason -match 'HTTP 403.*AgentIdentity\.Read\.All'
        'extended sources collected'            = $raw.coverage.signInActivity.state -eq 'ok' -and $raw.coverage.consentPolicy.state -eq 'ok'
        'executed by'                           = $raw.scan.executedBy -eq 'tester@fixture.example'
        'CSP hash set, placeholders gone'       = $html -match "script-src 'sha256-[A-Za-z0-9+/=]{44}'" -and -not $html.Contains('__REPORT_JSON__')
        'no raw < or line separator in data'    = -not ([regex]::Match($html, '(?s)<script id="reportData"[^>]*>(.*?)</script>').Groups[1].Value -match "[<> ]")
        'payload text survives'                 = $raw.servicePrincipals.Where({ $_.id -eq 'sp-xss' })[0].notes.StartsWith('</script><img')
    }
    $failed = @($checks.Keys | Where-Object { -not $checks[$_] })
    $checks.Keys | ForEach-Object { '{0} {1}' -f ($checks[$_] ? 'ok  ' : 'FAIL'), $_ }
    if ($failed) { throw "$($failed.Count) check(s) failed" }
    "All $($checks.Count) checks passed. Report: $($htmlFile.FullName)"
} finally {
    Remove-Item function:global:Invoke-MgGraphRequest, function:global:Get-MgContext, function:global:Connect-MgGraph -ErrorAction SilentlyContinue
}
