<#
.SYNOPSIS
    Master orchestrator, read-only healthcheck verifier, and safe rollback tool
    for the Microsoft Places QR Check-In multi-tenant deployment pipeline.
.DESCRIPTION
    Phase 05 of the deployment pipeline. Runs phases 01-04, the read-only
    Microsoft Graph healthcheck, the PnP.PowerShell uninstall routine, and the
    optional surgical Graph permission revocation each in isolated PowerShell 7
    subprocesses to prevent MSAL assembly conflicts between PnP.PowerShell and
    Microsoft.Graph.Authentication.

    Never prints or writes access tokens, secrets, or credentials.
.EXAMPLE
    pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json
.EXAMPLE
    pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -VerifyOnly
.EXAMPLE
    pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -Uninstall
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath,
    [string]$TenantId,
    [string]$ExpectedAdminUpn,
    [string]$PnPClientId,
    [string]$SiteRelativePath,
    [string]$PackagePath,
    [switch]$RebuildPackage,
    [switch]$AutoInstallModules,
    [switch]$RegisterPnPAppIfMissing,
    [switch]$SkipQrGeneration,
    [switch]$SkipPermissionApproval,
    [switch]$VerifyOnly,
    [switch]$Uninstall,
    [switch]$RemoveSite,
    [switch]$RevokeSharedSpfxPermissions,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'PlacesDeploy.Common.psm1'
Import-Module -Name $commonModulePath -Force -ErrorAction Stop
Assert-PowerShell7

$projectRoot = Get-ProjectRoot
$pwshExe = Get-PwshExecutable

$script:SpfxSolutionId = '9443f634-319b-4144-abc3-e2add5857da2'
$script:CheckInWebPartId = '91e8db6f-8b76-4fd9-a24d-1ea8b8419c2c'
$script:GraphAppId = '00000003-0000-0000-c000-000000000000'
$script:SpfxClientExtAppId = '08e18876-6177-487e-b8b5-cf950c1e598c'
$script:RequiredGraphScopes = @('User.Read', 'Calendars.ReadWrite', 'Place.Read.All')
$script:RevocableGraphScopes = @('Calendars.ReadWrite', 'Place.Read.All')
$script:DefaultPackageRelativePath = 'src/spfx-checkin/sharepoint/solution/places-qr-checkin.sppkg'
$script:DefaultQrOutputRelativePath = 'assets/qr/generated'
$script:DefaultSiteRelativePath = '/sites/CheckIn'
$script:DefaultPageName = 'checkin.aspx'

function Get-ConfigPropertyValue {
    param(
        [AllowNull()]$Object,
        [Parameter(Mandatory)][string]$Name,
        [AllowNull()]$DefaultValue = $null
    )

    if ($null -eq $Object) {
        return $DefaultValue
    }

    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) {
            $val = $Object[$Name]
            if ($null -ne $val) { return $val }
        }
        return $DefaultValue
    }

    $prop = $Object.PSObject.Properties[$Name]
    if ($prop -and $null -ne $prop.Value) {
        return $prop.Value
    }

    return $DefaultValue
}

function Resolve-ProjectPath {
    param(
        [Parameter(Mandatory)][string]$PathValue
    )

    if ([System.IO.Path]::IsPathRooted($PathValue)) {
        return $PathValue
    }

    return (Join-Path -Path $projectRoot -ChildPath $PathValue)
}

function Normalize-RelativeWebPath {
    param(
        [AllowNull()][string]$PathValue,
        [string]$Fallback = '/sites/CheckIn'
    )

    $candidate = if ([string]::IsNullOrWhiteSpace($PathValue)) { $Fallback } else { $PathValue.Trim() }
    if (-not $candidate.StartsWith('/')) {
        $candidate = '/' + $candidate
    }
    $trimmed = $candidate.TrimEnd('/')
    if ([string]::IsNullOrWhiteSpace($trimmed)) {
        return '/'
    }
    return $trimmed
}

function Get-EffectiveConfigPath {
    param(
        [AllowNull()][string]$RequestedConfigPath
    )

    if (-not [string]::IsNullOrWhiteSpace($RequestedConfigPath)) {
        return (Resolve-ProjectPath -PathValue $RequestedConfigPath)
    }

    return (Get-DefaultConfigPath -ProjectRoot $projectRoot)
}

function Get-QrOutputDirectory {
    param(
        [AllowNull()]$Config
    )

    $qrCfg = Get-ConfigPropertyValue -Object $Config -Name 'qrGeneration' -DefaultValue $null
    $configured = [string](Get-ConfigPropertyValue -Object $qrCfg -Name 'outputDirectory' -DefaultValue '')
    if ([string]::IsNullOrWhiteSpace($configured)) {
        $configured = $script:DefaultQrOutputRelativePath
    }

    return (Resolve-ProjectPath -PathValue $configured)
}

function Get-EffectivePackagePath {
    param(
        [AllowNull()][string]$RequestedPackagePath
    )

    $candidate = if ([string]::IsNullOrWhiteSpace($RequestedPackagePath)) {
        $script:DefaultPackageRelativePath
    }
    else {
        $RequestedPackagePath
    }

    return (Resolve-ProjectPath -PathValue $candidate)
}

function New-CheckResult {
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$Category,
        [Parameter(Mandatory)][ValidateSet('PASS', 'FAIL', 'WARN', 'SKIP')][string]$Status,
        [Parameter(Mandatory)][bool]$Required,
        [AllowNull()][string]$Details
    )

    return [ordered]@{
        name     = $Name
        category = $Category
        status   = $Status
        required = $Required
        details  = $Details
    }
}

function Read-QrManifestUrls {
    param(
        [Parameter(Mandatory)][string]$ManifestPath
    )

    $results = New-Object 'System.Collections.Generic.List[object]'
    if (-not (Test-Path -LiteralPath $ManifestPath -PathType Leaf)) {
        return @()
    }

    try {
        $raw = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 -ErrorAction Stop
        $data = $raw | ConvertFrom-Json -ErrorAction Stop

        $items = @()
        if ($data -is [System.Collections.IEnumerable] -and -not ($data -is [string])) {
            $items = @($data)
        }
        else {
            foreach ($collectionKey in @('items', 'places', 'entries', 'qrCodes', 'records')) {
                $candidate = Get-ConfigPropertyValue -Object $data -Name $collectionKey -DefaultValue $null
                if ($null -ne $candidate -and ($candidate -is [System.Collections.IEnumerable]) -and -not ($candidate -is [string])) {
                    $items = @($candidate)
                    break
                }
            }
        }

        $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($item in $items) {
            if ($null -eq $item) { continue }
            $url = $null
            foreach ($urlKey in @('checkInUrl', 'checkinUrl', 'targetUrl', 'url', 'qrUrl')) {
                $val = [string](Get-ConfigPropertyValue -Object $item -Name $urlKey -DefaultValue '')
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $url = $val.Trim()
                    break
                }
            }
            if ([string]::IsNullOrWhiteSpace($url)) { continue }
            if (-not $seen.Add($url)) { continue }

            $label = $null
            foreach ($labelKey in @('displayName', 'placeName', 'name', 'title', 'placeId', 'id')) {
                $val = [string](Get-ConfigPropertyValue -Object $item -Name $labelKey -DefaultValue '')
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $label = $val.Trim()
                    break
                }
            }
            if ([string]::IsNullOrWhiteSpace($label)) {
                $label = 'Place'
            }

            $placeType = [string](Get-ConfigPropertyValue -Object $item -Name 'placeType' -DefaultValue '')
            if ([string]::IsNullOrWhiteSpace($placeType)) {
                $placeType = [string](Get-ConfigPropertyValue -Object $item -Name 'type' -DefaultValue '')
            }

            $results.Add([ordered]@{
                label     = $label
                placeType = $placeType
                url       = $url
            })
        }
    }
    catch {
        Write-Warning "Nao foi possivel interpretar URLs em '$ManifestPath': $($_.Exception.Message)"
    }

    return $results.ToArray()
}

function Write-VerificationTable {
    param(
        [Parameter(Mandatory)][array]$Checks
    )

    Write-Host ''
    Write-Host '================ RESUMO DE VERIFICACAO ================' -ForegroundColor Cyan
    foreach ($chk in $Checks) {
        $statusText = [string]$chk.status
        $color = switch ($statusText) {
            'PASS' { 'Green' }
            'FAIL' { 'Red' }
            'WARN' { 'Yellow' }
            'SKIP' { 'DarkGray' }
            default { 'Gray' }
        }
        $reqTag = if ([bool]$chk.required) { '[OBRIGATORIO]' } else { '[OPCIONAL]   ' }
        $paddedStatus = $statusText.PadRight(4)
        $paddedName = ([string]$chk.name).PadRight(32)
        Write-Host ("[{0}] {1} {2} | {3}" -f $paddedStatus, $reqTag, $paddedName, [string]$chk.details) -ForegroundColor $color
    }
    Write-Host '=======================================================' -ForegroundColor Cyan
}

function Invoke-StepScript {
    param(
        [Parameter(Mandatory)][string]$StepLabel,
        [Parameter(Mandatory)][string]$ScriptFileName,
        [Parameter(Mandatory)][string[]]$Arguments
    )

    $scriptPath = Join-Path -Path $PSScriptRoot -ChildPath $ScriptFileName
    $stepRecord = [ordered]@{
        step            = $StepLabel
        script          = $ScriptFileName
        arguments       = $Arguments
        status          = 'FAIL'
        exitCode        = $null
        durationSeconds = 0
        error           = $null
    }

    if (-not (Test-Path -LiteralPath $scriptPath -PathType Leaf)) {
        $stepRecord.error = "Script nao encontrado: $scriptPath"
        Write-Error "[$StepLabel] $($stepRecord.error)" -ErrorAction Continue
        return [PSCustomObject]$stepRecord
    }

    Write-Host ''
    Write-Host ">>> [$StepLabel] Executando $ScriptFileName em processo pwsh isolado..." -ForegroundColor Cyan
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        & $pwshExe -NoProfile -File $scriptPath @Arguments
        $code = $LASTEXITCODE
        $stopwatch.Stop()
        $stepRecord.exitCode = $code
        $stepRecord.durationSeconds = [math]::Round($stopwatch.Elapsed.TotalSeconds, 2)

        if ($code -eq 0) {
            $stepRecord.status = 'PASS'
            Write-Host "<<< [$StepLabel] Concluido em $($stepRecord.durationSeconds)s (exit 0)." -ForegroundColor Green
        }
        else {
            $stepRecord.status = 'FAIL'
            $stepRecord.error = "$ScriptFileName retornou exit code $code."
            Write-Error "[$StepLabel] Falhou em $($stepRecord.durationSeconds)s (exit $code)." -ErrorAction Continue
        }
    }
    catch {
        $stopwatch.Stop()
        $stepRecord.durationSeconds = [math]::Round($stopwatch.Elapsed.TotalSeconds, 2)
        $stepRecord.status = 'FAIL'
        $stepRecord.exitCode = 1
        $stepRecord.error = $_.Exception.Message
        Write-Error "[$StepLabel] Erro ao executar ${ScriptFileName}: $($stepRecord.error)" -ErrorAction Continue
    }

    return [PSCustomObject]$stepRecord
}

function Invoke-Healthcheck {
    param(
        [Parameter(Mandatory)]$Config,
        [Parameter(Mandatory)][string]$ResolvedPackagePath,
        [Parameter(Mandatory)][string]$ResolvedQrDir,
        [Parameter(Mandatory)][string]$SiteRelPath,
        [Parameter(Mandatory)][string]$PageNameValue,
        [switch]$QrSkipped
    )

    $checks = New-Object 'System.Collections.Generic.List[object]'
    $graphResult = $null
    $testUrls = New-Object 'System.Collections.Generic.List[object]'

    # 1. Local SPFx package check
    if (Test-Path -LiteralPath $ResolvedPackagePath -PathType Leaf) {
        $pkgInfo = Get-Item -LiteralPath $ResolvedPackagePath -ErrorAction Stop
        if ($pkgInfo.Length -gt 0) {
            $checks.Add((New-CheckResult -Name 'Local: Pacote SPFx (.sppkg)' -Category 'Local' -Status 'PASS' -Required $true -Details "$ResolvedPackagePath ($($pkgInfo.Length) bytes)"))
        }
        else {
            $checks.Add((New-CheckResult -Name 'Local: Pacote SPFx (.sppkg)' -Category 'Local' -Status 'FAIL' -Required $true -Details "Arquivo vazio (0 bytes): $ResolvedPackagePath"))
        }
    }
    else {
        $checks.Add((New-CheckResult -Name 'Local: Pacote SPFx (.sppkg)' -Category 'Local' -Status 'FAIL' -Required $true -Details "Arquivo nao encontrado: $ResolvedPackagePath"))
    }

    # 2. Local QR artifacts check
    $manifestPath = Join-Path -Path $ResolvedQrDir -ChildPath 'qr-manifest.json'
    $cardsPath = Join-Path -Path $ResolvedQrDir -ChildPath 'printable-cards.html'

    if ($QrSkipped) {
        $checks.Add((New-CheckResult -Name 'Local: Artefatos QR' -Category 'Local' -Status 'SKIP' -Required $false -Details 'Ignorado via -SkipQrGeneration.'))
    }
    else {
        $missingQr = New-Object 'System.Collections.Generic.List[string]'
        if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) { $missingQr.Add('qr-manifest.json') }
        if (-not (Test-Path -LiteralPath $cardsPath -PathType Leaf)) { $missingQr.Add('printable-cards.html') }

        if ($missingQr.Count -eq 0) {
            $checks.Add((New-CheckResult -Name 'Local: Artefatos QR' -Category 'Local' -Status 'PASS' -Required $false -Details "qr-manifest.json e printable-cards.html encontrados em $ResolvedQrDir"))
        }
        else {
            $checks.Add((New-CheckResult -Name 'Local: Artefatos QR' -Category 'Local' -Status 'WARN' -Required $false -Details "Arquivos ausentes em ${ResolvedQrDir}: $($missingQr.ToArray() -join ', ')"))
        }
    }

    # 3. Remote read-only Microsoft Graph healthcheck in isolated pwsh process
    $spoHostname = [string](Get-ConfigPropertyValue -Object $Config -Name 'spoHostname' -DefaultValue '')
    $tenantIdVal = [string](Get-ConfigPropertyValue -Object $Config -Name 'tenantId' -DefaultValue '')
    $expectedUpnVal = [string](Get-ConfigPropertyValue -Object $Config -Name 'expectedAdminUpn' -DefaultValue '')

    $basePageUrl = if (-not (Test-IsPlaceholderValue -Value $spoHostname)) {
        "https://$spoHostname$SiteRelPath/SitePages/$PageNameValue"
    }
    else {
        $null
    }

    if ((Test-IsPlaceholderValue -Value $tenantIdVal) -or (Test-IsPlaceholderValue -Value $spoHostname)) {
        $checks.Add((New-CheckResult -Name 'Graph: Configuracao tenant/SPO' -Category 'Graph' -Status 'FAIL' -Required $true -Details 'tenantId ou spoHostname ausentes ou com placeholder na configuracao.'))
    }
    else {
        $tempVerifyFile = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-verify-" + [guid]::NewGuid().ToString('N') + '.json')
        try {
            Write-Host ''
            Write-Host '>>> [Verify] Executando healthcheck somente-leitura via Microsoft Graph (processo isolado)...' -ForegroundColor Cyan

            $childEnv = @{
                'PLACES_COMMON_MODULE'   = $commonModulePath
                'PLACES_TENANT_ID'       = $tenantIdVal
                'PLACES_EXPECTED_UPN'    = $expectedUpnVal
                'PLACES_SPO_HOSTNAME'    = $spoHostname
                'PLACES_SITE_REL_PATH'   = $SiteRelPath
                'PLACES_PAGE_NAME'       = $PageNameValue
                'PLACES_WEBPART_ID'      = $script:CheckInWebPartId
                'PLACES_GRAPH_APP_ID'    = $script:GraphAppId
                'PLACES_SPFX_APP_ID'     = $script:SpfxClientExtAppId
                'PLACES_REQUIRED_SCOPES' = ($script:RequiredGraphScopes -join ' ')
                'PLACES_RESULT_FILE'     = $tempVerifyFile
            }

            $verifyChildCommand = @'
Set-StrictMode -Version Latest
Import-Module -Name $env:PLACES_COMMON_MODULE -Force -ErrorAction Stop
Import-SmartModule -Name 'Microsoft.Graph.Authentication'

function Get-HttpStatusCode {
    param($Err)
    if ($null -eq $Err -or $null -eq $Err.Exception) { return $null }
    $ex = $Err.Exception
    if ($ex.PSObject.Properties['ResponseStatusCode'] -and $ex.ResponseStatusCode) {
        return [int]$ex.ResponseStatusCode
    }
    if ($ex.PSObject.Properties['Response'] -and $ex.Response -and $ex.Response.PSObject.Properties['StatusCode']) {
        return [int]$ex.Response.StatusCode
    }
    $msg = [string]$ex.Message
    if ($msg -match '(?i)\b(400|401|403|404|409|429|500|502|503)\b') {
        return [int]$Matches[1]
    }
    return $null
}

$tenantId = $env:PLACES_TENANT_ID
$expectedUpn = $env:PLACES_EXPECTED_UPN
$spoHostname = $env:PLACES_SPO_HOSTNAME
$siteRelPath = $env:PLACES_SITE_REL_PATH
$pageName = $env:PLACES_PAGE_NAME
$webPartId = ($env:PLACES_WEBPART_ID -replace '[{}]', '').Trim()
$graphAppId = $env:PLACES_GRAPH_APP_ID
$spfxAppId = $env:PLACES_SPFX_APP_ID
$requiredScopes = @($env:PLACES_REQUIRED_SCOPES -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
$resultFile = $env:PLACES_RESULT_FILE

$payload = [ordered]@{
    connected       = $false
    actualTenantId  = $null
    actualAccount   = $null
    tenantMatch     = $false
    accountMatch    = $null
    authError       = $null
    site            = [ordered]@{
        ok          = $false
        statusCode  = $null
        id          = $null
        webUrl      = $null
        displayName = $null
        error       = $null
    }
    page            = [ordered]@{
        found               = $false
        id                  = $null
        name                = $null
        title               = $null
        webUrl              = $null
        publishingState     = $null
        isPublished         = $false
        webPartExpandOk     = $false
        webPartFound        = $false
        webPartIdsFound     = @()
        error               = $null
    }
    permissions     = [ordered]@{
        ok                  = $false
        spfxServicePrincipalId = $null
        graphServicePrincipalId = $null
        grantId             = $null
        consentType         = $null
        grantedScopes       = @()
        missingScopes       = $requiredScopes
        error               = $null
    }
}

$connected = $false
try {
    Connect-MgGraph -TenantId $tenantId -Scopes @('Sites.Read.All', 'Directory.Read.All') -ContextScope Process -NoWelcome -ErrorAction Stop
    $connected = $true
    $payload.connected = $true

    $ctx = Get-MgContext
    if (-not $ctx) {
        throw 'Nao foi possivel obter contexto Graph apos autenticacao.'
    }

    $payload.actualTenantId = [string]$ctx.TenantId
    $payload.actualAccount = [string]$ctx.Account
    $payload.tenantMatch = [string]::Equals([string]$ctx.TenantId, $tenantId, [System.StringComparison]::OrdinalIgnoreCase)

    if (-not (Test-IsPlaceholderValue -Value $expectedUpn)) {
        $payload.accountMatch = [string]::Equals([string]$ctx.Account, $expectedUpn, [System.StringComparison]::OrdinalIgnoreCase)
    }

    # 1. Site verification
    try {
        $siteUri = "https://graph.microsoft.com/v1.0/sites/${spoHostname}:${siteRelPath}?`$select=id,webUrl,displayName"
        $siteResp = Invoke-MgGraphRequest -Method GET -Uri $siteUri -OutputType HashTable -ErrorAction Stop
        $payload.site.ok = $true
        $payload.site.statusCode = 200
        $payload.site.id = [string]$siteResp['id']
        $payload.site.webUrl = [string]$siteResp['webUrl']
        $payload.site.displayName = [string]$siteResp['displayName']
    }
    catch {
        $payload.site.statusCode = Get-HttpStatusCode -Err $_
        $payload.site.error = $_.Exception.Message
    }

    # 2. Published page + web part verification
    if ($payload.site.ok -and -not [string]::IsNullOrWhiteSpace($payload.site.id)) {
        try {
            $siteId = $payload.site.id
            $pages = New-Object 'System.Collections.Generic.List[object]'
            $pagesUri = "https://graph.microsoft.com/v1.0/sites/$siteId/pages/microsoft.graph.sitePage?`$select=id,name,title,webUrl,publishingState"
            $fallbackUsed = $false

            try {
                $nextUri = $pagesUri
                $guard = 0
                while ($nextUri -and $guard -lt 20) {
                    $guard++
                    $pageResp = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType HashTable -ErrorAction Stop
                    if ($pageResp -and $pageResp.ContainsKey('value')) {
                        foreach ($row in @($pageResp['value'])) {
                            $pages.Add($row)
                        }
                    }
                    $nextUri = if ($pageResp -and $pageResp.ContainsKey('@odata.nextLink')) { [string]$pageResp['@odata.nextLink'] } else { $null }
                }
            }
            catch {
                $fallbackUsed = $true
                $pages.Clear()
                $nextUri = "https://graph.microsoft.com/v1.0/sites/$siteId/pages/microsoft.graph.sitePage"
                $guard = 0
                while ($nextUri -and $guard -lt 20) {
                    $guard++
                    $pageResp = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType HashTable -ErrorAction Stop
                    if ($pageResp -and $pageResp.ContainsKey('value')) {
                        foreach ($row in @($pageResp['value'])) {
                            $pages.Add($row)
                        }
                    }
                    $nextUri = if ($pageResp -and $pageResp.ContainsKey('@odata.nextLink')) { [string]$pageResp['@odata.nextLink'] } else { $null }
                }
            }

            $matchedPage = $null
            foreach ($p in $pages) {
                $pName = if ($p.ContainsKey('name')) { [string]$p['name'] } else { '' }
                if ([string]::Equals($pName, $pageName, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $matchedPage = $p
                    break
                }
            }

            if (-not $matchedPage) {
                $targetNoExt = [System.IO.Path]::GetFileNameWithoutExtension($pageName)
                foreach ($p in $pages) {
                    $pName = if ($p.ContainsKey('name')) { [string]$p['name'] } else { '' }
                    $pNoExt = [System.IO.Path]::GetFileNameWithoutExtension($pName)
                    if ([string]::Equals($pNoExt, $targetNoExt, [System.StringComparison]::OrdinalIgnoreCase)) {
                        $matchedPage = $p
                        break
                    }
                }
            }

            if ($matchedPage) {
                $payload.page.found = $true
                $payload.page.id = if ($matchedPage.ContainsKey('id')) { [string]$matchedPage['id'] } else { $null }
                $payload.page.name = if ($matchedPage.ContainsKey('name')) { [string]$matchedPage['name'] } else { $null }
                $payload.page.title = if ($matchedPage.ContainsKey('title')) { [string]$matchedPage['title'] } else { $null }
                $payload.page.webUrl = if ($matchedPage.ContainsKey('webUrl')) { [string]$matchedPage['webUrl'] } else { $null }

                $pubState = if ($matchedPage.ContainsKey('publishingState')) { $matchedPage['publishingState'] } else { $null }
                if ($pubState -and $pubState -is [System.Collections.IDictionary] -and $pubState.ContainsKey('level')) {
                    $payload.page.publishingState = [string]$pubState['level']
                    $payload.page.isPublished = [string]::Equals([string]$pubState['level'], 'published', [System.StringComparison]::OrdinalIgnoreCase)
                }

                if (-not [string]::IsNullOrWhiteSpace($payload.page.id)) {
                    try {
                        $expandUri = "https://graph.microsoft.com/v1.0/sites/$siteId/pages/$($payload.page.id)/microsoft.graph.sitePage?`$expand=webParts"
                        $expandedPage = Invoke-MgGraphRequest -Method GET -Uri $expandUri -OutputType HashTable -ErrorAction Stop
                        $payload.page.webPartExpandOk = $true

                        if ([string]::IsNullOrWhiteSpace($payload.page.publishingState) -and $expandedPage.ContainsKey('publishingState') -and $expandedPage['publishingState'] -is [System.Collections.IDictionary]) {
                            $lvl = [string]$expandedPage['publishingState']['level']
                            $payload.page.publishingState = $lvl
                            $payload.page.isPublished = [string]::Equals($lvl, 'published', [System.StringComparison]::OrdinalIgnoreCase)
                        }

                        $foundTypes = New-Object 'System.Collections.Generic.List[string]'
                        if ($expandedPage.ContainsKey('webParts') -and $expandedPage['webParts']) {
                            foreach ($wp in @($expandedPage['webParts'])) {
                                if ($null -eq $wp) { continue }
                                $wpType = ''
                                if ($wp -is [System.Collections.IDictionary] -and $wp.ContainsKey('webPartType')) {
                                    $wpType = ([string]$wp['webPartType'] -replace '[{}]', '').Trim()
                                }
                                if (-not [string]::IsNullOrWhiteSpace($wpType)) {
                                    $foundTypes.Add($wpType)
                                    if ([string]::Equals($wpType, $webPartId, [System.StringComparison]::OrdinalIgnoreCase)) {
                                        $payload.page.webPartFound = $true
                                    }
                                }
                            }
                        }
                        $payload.page.webPartIdsFound = $foundTypes.ToArray()
                    }
                    catch {
                        $payload.page.error = "Expand webParts indisponivel: $($_.Exception.Message)"
                    }
                }
            }
            elseif ($fallbackUsed) {
                $payload.page.error = "Pagina '$pageName' nao encontrada (listagem executada sem `$select)."
            }
            else {
                $payload.page.error = "Pagina '$pageName' nao encontrada no site."
            }
        }
        catch {
            $payload.page.error = $_.Exception.Message
        }
    }

    # 3. Shared SPFx Service Principal delegated Graph permissions verification
    try {
        $spfxSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$spfxAppId'&`$select=id,appId,displayName" -OutputType HashTable -ErrorAction Stop
        $spfxList = @($spfxSpResp['value'])
        if ($spfxList.Count -eq 0) {
            throw "Service Principal compartilhado SPFx ($spfxAppId) nao encontrado."
        }
        $spfxSpId = [string]$spfxList[0]['id']
        $payload.permissions.spfxServicePrincipalId = $spfxSpId

        $graphSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'&`$select=id,appId,displayName" -OutputType HashTable -ErrorAction Stop
        $graphList = @($graphSpResp['value'])
        if ($graphList.Count -eq 0) {
            throw "Service Principal do Microsoft Graph ($graphAppId) nao encontrado."
        }
        $graphSpId = [string]$graphList[0]['id']
        $payload.permissions.graphServicePrincipalId = $graphSpId

        $grantUri = "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=clientId eq '$spfxSpId' and resourceId eq '$graphSpId'"
        $grantResp = Invoke-MgGraphRequest -Method GET -Uri $grantUri -OutputType HashTable -ErrorAction Stop
        $allPrincipals = @($grantResp['value']) | Where-Object { $_['consentType'] -eq 'AllPrincipals' } | Select-Object -First 1

        if (-not $allPrincipals) {
            $payload.permissions.error = 'Nenhum oauth2PermissionGrant AllPrincipals encontrado para o principal SPFx.'
        }
        else {
            $payload.permissions.grantId = [string]$allPrincipals['id']
            $payload.permissions.consentType = [string]$allPrincipals['consentType']
            $granted = @([string]$allPrincipals['scope'] -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            $payload.permissions.grantedScopes = $granted

            $grantedSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($s in $granted) {
                $null = $grantedSet.Add($s)
            }

            $missing = New-Object 'System.Collections.Generic.List[string]'
            foreach ($reqScope in $requiredScopes) {
                if (-not $grantedSet.Contains($reqScope)) {
                    $missing.Add($reqScope)
                }
            }
            $payload.permissions.missingScopes = $missing.ToArray()
            $payload.permissions.ok = ($missing.Count -eq 0)
        }
    }
    catch {
        $payload.permissions.error = $_.Exception.Message
    }
}
catch {
    $payload.authError = $_.Exception.Message
}
finally {
    if ($connected) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
    $clean = Remove-SensitiveFields -InputObject $payload
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($resultFile, ($clean | ConvertTo-Json -Depth 8), $utf8NoBom)
}
'@

            Invoke-IsolatedPwshScript -Command $verifyChildCommand -EnvironmentVariables $childEnv -AllowNonZeroExit

            if (-not (Test-Path -LiteralPath $tempVerifyFile -PathType Leaf)) {
                $checks.Add((New-CheckResult -Name 'Graph: Subprocesso Healthcheck' -Category 'Graph' -Status 'FAIL' -Required $true -Details 'Subprocesso Graph nao gerou arquivo de resultado.'))
            }
            else {
                $graphResult = Get-Content -LiteralPath $tempVerifyFile -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop

                if (-not [bool]$graphResult.connected) {
                    $errDetail = if ($graphResult.authError) { [string]$graphResult.authError } else { 'Falha ao conectar ao Microsoft Graph.' }
                    $checks.Add((New-CheckResult -Name 'Graph: Autenticacao' -Category 'Graph' -Status 'FAIL' -Required $true -Details $errDetail))
                }
                else {
                    if ([bool]$graphResult.tenantMatch) {
                        $checks.Add((New-CheckResult -Name 'Graph: TenantId' -Category 'Graph' -Status 'PASS' -Required $true -Details "Tenant validado: $($graphResult.actualTenantId)"))
                    }
                    else {
                        $checks.Add((New-CheckResult -Name 'Graph: TenantId' -Category 'Graph' -Status 'FAIL' -Required $true -Details "Divergencia de tenant. Atual: $($graphResult.actualTenantId) | Esperado: $tenantIdVal"))
                    }

                    if ($null -ne $graphResult.accountMatch) {
                        if ([bool]$graphResult.accountMatch) {
                            $checks.Add((New-CheckResult -Name 'Graph: Conta Admin' -Category 'Graph' -Status 'PASS' -Required $false -Details "Conta: $($graphResult.actualAccount)"))
                        }
                        else {
                            $checks.Add((New-CheckResult -Name 'Graph: Conta Admin' -Category 'Graph' -Status 'WARN' -Required $false -Details "Conta atual ($($graphResult.actualAccount)) difere de expectedAdminUpn ($expectedUpnVal)."))
                        }
                    }
                    else {
                        $checks.Add((New-CheckResult -Name 'Graph: Conta Admin' -Category 'Graph' -Status 'PASS' -Required $false -Details "Conta: $($graphResult.actualAccount)"))
                    }

                    if ([bool]$graphResult.site.ok) {
                        $checks.Add((New-CheckResult -Name 'Graph: Site SharePoint' -Category 'Graph' -Status 'PASS' -Required $true -Details "$($graphResult.site.webUrl) ($($graphResult.site.displayName))"))
                    }
                    else {
                        $checks.Add((New-CheckResult -Name 'Graph: Site SharePoint' -Category 'Graph' -Status 'FAIL' -Required $true -Details "HTTP $($graphResult.site.statusCode): $($graphResult.site.error)"))
                    }

                    if ([bool]$graphResult.page.found) {
                        if (-not [string]::IsNullOrWhiteSpace([string]$graphResult.page.webUrl)) {
                            $basePageUrl = [string]$graphResult.page.webUrl
                        }
                        if ([bool]$graphResult.page.isPublished) {
                            $checks.Add((New-CheckResult -Name "Graph: Pagina $PageNameValue" -Category 'Graph' -Status 'PASS' -Required $true -Details "Publicada | $($graphResult.page.webUrl)"))
                        }
                        elseif (-not [string]::IsNullOrWhiteSpace([string]$graphResult.page.publishingState)) {
                            $checks.Add((New-CheckResult -Name "Graph: Pagina $PageNameValue" -Category 'Graph' -Status 'FAIL' -Required $true -Details "publishingState='$($graphResult.page.publishingState)' (esperado: published)"))
                        }
                        else {
                            $checks.Add((New-CheckResult -Name "Graph: Pagina $PageNameValue" -Category 'Graph' -Status 'WARN' -Required $false -Details "Pagina encontrada, mas publishingState nao foi retornado."))
                        }

                        if ([bool]$graphResult.page.webPartExpandOk) {
                            if ([bool]$graphResult.page.webPartFound) {
                                $checks.Add((New-CheckResult -Name 'Graph: Web Part Check-In' -Category 'Graph' -Status 'PASS' -Required $true -Details "WebPartId $($script:CheckInWebPartId) confirmado na pagina."))
                            }
                            else {
                                $foundList = @($graphResult.page.webPartIdsFound) -join ', '
                                if ([string]::IsNullOrWhiteSpace($foundList)) { $foundList = 'nenhum' }
                                $checks.Add((New-CheckResult -Name 'Graph: Web Part Check-In' -Category 'Graph' -Status 'FAIL' -Required $true -Details "WebPartId $($script:CheckInWebPartId) nao encontrado. Encontrados: $foundList"))
                            }
                        }
                        else {
                            $wpNote = if ($graphResult.page.error) { [string]$graphResult.page.error } else { 'Expand webParts nao disponivel.' }
                            $checks.Add((New-CheckResult -Name 'Graph: Web Part Check-In' -Category 'Graph' -Status 'WARN' -Required $false -Details $wpNote))
                        }
                    }
                    else {
                        $pageErr = if ($graphResult.page.error) { [string]$graphResult.page.error } else { "Pagina '$PageNameValue' nao encontrada." }
                        $checks.Add((New-CheckResult -Name "Graph: Pagina $PageNameValue" -Category 'Graph' -Status 'FAIL' -Required $true -Details $pageErr))
                        $checks.Add((New-CheckResult -Name 'Graph: Web Part Check-In' -Category 'Graph' -Status 'SKIP' -Required $false -Details 'Ignorado pois a pagina nao foi localizada.'))
                    }

                    if ([bool]$graphResult.permissions.ok) {
                        $checks.Add((New-CheckResult -Name 'Graph: Permissoes SPFx (All)' -Category 'Graph' -Status 'PASS' -Required $true -Details "Escopos obrigatorios presentes: $($script:RequiredGraphScopes -join ', ')"))
                    }
                    else {
                        $missingArr = @($graphResult.permissions.missingScopes)
                        $permDetail = if ($graphResult.permissions.error) {
                            [string]$graphResult.permissions.error
                        }
                        else {
                            "Escopos ausentes em AllPrincipals: $($missingArr -join ', ')"
                        }
                        $checks.Add((New-CheckResult -Name 'Graph: Permissoes SPFx (All)' -Category 'Graph' -Status 'FAIL' -Required $true -Details $permDetail))
                    }
                }
            }
        }
        finally {
            if (Test-Path -LiteralPath $tempVerifyFile -PathType Leaf) {
                Remove-Item -LiteralPath $tempVerifyFile -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # Collect ready-to-test URLs
    if (-not [string]::IsNullOrWhiteSpace($basePageUrl)) {
        $testUrls.Add([ordered]@{
            label     = "Pagina Base ($PageNameValue)"
            placeType = 'page'
            url       = $basePageUrl
        })
    }

    $manifestUrls = Read-QrManifestUrls -ManifestPath $manifestPath
    foreach ($entry in $manifestUrls) {
        $testUrls.Add($entry)
    }

    Write-VerificationTable -Checks $checks.ToArray()

    if ($testUrls.Count -gt 0) {
        Write-Host ''
        Write-Host 'URLs prontas para teste:' -ForegroundColor Cyan
        foreach ($u in $testUrls) {
            $typeSuffix = if (-not [string]::IsNullOrWhiteSpace([string]$u.placeType)) { " [$($u.placeType)]" } else { '' }
            Write-Host ("  - {0}{1}: {2}" -f [string]$u.label, $typeSuffix, [string]$u.url) -ForegroundColor Gray
        }
    }

    $failedRequired = @($checks | Where-Object { [bool]$_.required -and ([string]$_.status -eq 'FAIL') })
    $allPassed = ($failedRequired.Count -eq 0)

    return [ordered]@{
        allChecksPassed = $allPassed
        failedRequired  = $failedRequired.Count
        checks          = $checks.ToArray()
        graphDetails    = $graphResult
        testUrls        = $testUrls.ToArray()
    }
}

$summary = [ordered]@{
    script          = '05-Deploy-AllAndVerify.ps1'
    mode            = $null
    startedAtUtc    = [DateTime]::UtcNow.ToString('o')
    completedAtUtc  = $null
    success         = $false
    allChecksPassed = $null
    configPathUsed  = $null
    steps           = New-Object 'System.Collections.Generic.List[object]'
    verification    = $null
    uninstall       = $null
    warnings        = New-Object 'System.Collections.Generic.List[string]'
    errors          = New-Object 'System.Collections.Generic.List[string]'
}

$exitCode = 0

try {
    # Validate mutually exclusive switches
    if ($VerifyOnly -and $Uninstall) {
        throw 'Nao e possivel combinar -VerifyOnly e -Uninstall na mesma execucao.'
    }
    if (($RemoveSite -or $RevokeSharedSpfxPermissions) -and -not $Uninstall) {
        throw 'Os parametros -RemoveSite e -RevokeSharedSpfxPermissions so podem ser usados em conjunto com -Uninstall.'
    }

    $summary.mode = if ($Uninstall) { 'uninstall' } elseif ($VerifyOnly) { 'verify' } else { 'deploy' }

    $effectiveConfigPath = Get-EffectiveConfigPath -RequestedConfigPath $ConfigPath
    $summary.configPathUsed = $effectiveConfigPath

    $overrides = @{}
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $overrides['tenantId'] = $TenantId }
    if (-not [string]::IsNullOrWhiteSpace($ExpectedAdminUpn)) { $overrides['expectedAdminUpn'] = $ExpectedAdminUpn }
    if (-not [string]::IsNullOrWhiteSpace($PnPClientId)) { $overrides['pnpClientId'] = $PnPClientId }
    if (-not [string]::IsNullOrWhiteSpace($SiteRelativePath)) {
        $overrides['siteRelativePath'] = Normalize-RelativeWebPath -PathValue $SiteRelativePath -Fallback $script:DefaultSiteRelativePath
    }

    $resolvedPackagePath = Get-EffectivePackagePath -RequestedPackagePath $PackagePath

    if ($Uninstall) {
        # ==================== UNINSTALL / ROLLBACK MODE ====================
        $cfg = Read-DeployConfig -ConfigPath $effectiveConfigPath -Overrides $overrides -RequiredFields @('tenantId', 'spoHostname', 'spoAdminUrl', 'pnpClientId')
        $siteRel = Normalize-RelativeWebPath -PathValue ([string](Get-ConfigPropertyValue -Object $cfg -Name 'siteRelativePath' -DefaultValue $script:DefaultSiteRelativePath)) -Fallback $script:DefaultSiteRelativePath
        $pageNameVal = [string](Get-ConfigPropertyValue -Object $cfg -Name 'pageName' -DefaultValue $script:DefaultPageName)
        if ([string]::IsNullOrWhiteSpace($pageNameVal)) { $pageNameVal = $script:DefaultPageName }
        $siteUrl = "https://$($cfg.spoHostname)$siteRel"
        $appCatalogRel = Normalize-RelativeWebPath -PathValue ([string](Get-ConfigPropertyValue -Object $cfg -Name 'appCatalogRelativePath' -DefaultValue '/sites/appcatalog')) -Fallback '/sites/appcatalog'
        $fallbackCatalogUrl = "https://$($cfg.spoHostname)$appCatalogRel"

        Write-Host ''
        Write-Host '================ PLANO DE ROLLBACK (-Uninstall) ================' -ForegroundColor Yellow
        Write-Host "  TenantId    : $($cfg.tenantId)" -ForegroundColor Gray
        Write-Host "  Site        : $siteUrl" -ForegroundColor Gray
        Write-Host "  [1] Remover pagina '$pageNameVal' do site (se existir)." -ForegroundColor Gray
        Write-Host "  [2] Despublicar e remover app SPFx '$($script:SpfxSolutionId)' do Tenant App Catalog (se existir)." -ForegroundColor Gray
        if ($RemoveSite) {
            Write-Host "  [3] REMOVER SITE COMPLETO: $siteUrl (enviado para lixeira/exclusao do SharePoint Admin)." -ForegroundColor Red
        }
        if ($RevokeSharedSpfxPermissions) {
            Write-Host ''
            Write-Host '  [AVISO CRITICO] -RevokeSharedSpfxPermissions foi solicitado!' -ForegroundColor Red
            Write-Host "  O Service Principal 'SharePoint Online Web Client Extensibility' ($($script:SpfxClientExtAppId)) e COMPARTILHADO por TODAS as solucoes SPFx do tenant." -ForegroundColor Red
            Write-Host "  Sera feita remocao cirurgica APENAS de: $($script:RevocableGraphScopes -join ', ')" -ForegroundColor Yellow
            Write-Host '  User.Read e todos os demais escopos existentes serao PRESERVADOS, mas outras solucoes SPFx que dependam desses 2 escopos serao afetadas!' -ForegroundColor Yellow
        }
        Write-Host '================================================================' -ForegroundColor Yellow

        $uninstallReport = [ordered]@{
            siteUrl                      = $siteUrl
            pageName                     = $pageNameVal
            solutionId                   = $script:SpfxSolutionId
            removeSiteRequested          = [bool]$RemoveSite
            revokePermissionsRequested   = [bool]$RevokeSharedSpfxPermissions
            cancelledByUser              = $false
            pnpRollback                  = $null
            graphRevocation              = $null
        }
        $summary.uninstall = $uninstallReport

        if (-not $PSCmdlet.ShouldProcess($siteUrl, 'Executar rollback do Places QR Check-In')) {
            $summary.warnings.Add('Rollback nao executado devido a -WhatIf / confirmacao negativa de ShouldProcess.')
            $summary.success = $true
            $exitCode = 0
        }
        else {
            if (-not $Force) {
                $confirmation = Read-Host "Digite 'CONFIRMAR' para executar o rollback acima"
                if ($confirmation -cne 'CONFIRMAR') {
                    Write-Host '[05 | Uninstall] Operacao cancelada pelo usuario.' -ForegroundColor Yellow
                    $uninstallReport.cancelledByUser = $true
                    $summary.warnings.Add('Rollback cancelado pelo usuario.')
                    $summary.success = $true
                    $exitCode = 0
                }
            }

            if (-not $uninstallReport.cancelledByUser) {
                # Step A: Isolated PnP.PowerShell rollback
                $tempPnpResult = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-uninstall-pnp-" + [guid]::NewGuid().ToString('N') + '.json')
                try {
                    Write-Host ''
                    Write-Host '>>> [Uninstall | PnP] Executando remocao SharePoint em processo pwsh isolado...' -ForegroundColor Yellow

                    $pnpEnv = @{
                        'PLACES_COMMON_MODULE'   = $commonModulePath
                        'PLACES_TENANT_ID'       = [string]$cfg.tenantId
                        'PLACES_PNP_CLIENT_ID'   = [string]$cfg.pnpClientId
                        'PLACES_SPO_ADMIN_URL'   = [string]$cfg.spoAdminUrl
                        'PLACES_SITE_URL'        = $siteUrl
                        'PLACES_PAGE_NAME'       = $pageNameVal
                        'PLACES_SOLUTION_ID'     = $script:SpfxSolutionId
                        'PLACES_FALLBACK_CATALOG'= $fallbackCatalogUrl
                        'PLACES_REMOVE_SITE'     = $(if ($RemoveSite) { '1' } else { '0' })
                        'PLACES_RESULT_FILE'     = $tempPnpResult
                    }

                    $pnpRollbackCommand = @'
Set-StrictMode -Version Latest
Import-Module -Name $env:PLACES_COMMON_MODULE -Force -ErrorAction Stop
Import-SmartModule -Name 'PnP.PowerShell'

$tenantId = $env:PLACES_TENANT_ID
$clientId = $env:PLACES_PNP_CLIENT_ID
$spoAdminUrl = $env:PLACES_SPO_ADMIN_URL
$siteUrl = $env:PLACES_SITE_URL
$pageName = $env:PLACES_PAGE_NAME
$solutionId = $env:PLACES_SOLUTION_ID
$fallbackCatalog = $env:PLACES_FALLBACK_CATALOG
$removeSite = ($env:PLACES_REMOVE_SITE -eq '1')
$resultFile = $env:PLACES_RESULT_FILE

$result = [ordered]@{
    pageRemoved       = $false
    pageStatus        = 'not-attempted'
    appUnpublished    = $false
    appRemoved        = $false
    appStatus         = 'not-attempted'
    appCatalogUrl     = $null
    siteRemoved       = $false
    siteStatus        = 'skipped'
    warnings          = New-Object 'System.Collections.Generic.List[string]'
}

$connected = $false
try {
    # 1. Remove page from target site (ignore if site or page no longer exists)
    try {
        Connect-PnPOnline -Url $siteUrl -Interactive -ClientId $clientId -Tenant $tenantId -ErrorAction Stop
        $connected = $true
        $existingPage = $null
        try {
            $existingPage = Get-PnPPage -Identity $pageName -ErrorAction SilentlyContinue
        }
        catch {
            $existingPage = $null
        }

        if ($existingPage) {
            Remove-PnPPage -Identity $pageName -Force -ErrorAction Stop
            $result.pageRemoved = $true
            $result.pageStatus = 'removed'
            Write-Host "[Uninstall | PnP] Pagina '$pageName' removida." -ForegroundColor Green
        }
        else {
            $result.pageStatus = 'not-found'
            Write-Host "[Uninstall | PnP] Pagina '$pageName' nao encontrada (ja ausente)." -ForegroundColor Gray
        }
    }
    catch {
        $msg = "Nao foi possivel acessar/remover pagina '$pageName' em '$siteUrl': $($_.Exception.Message)"
        $result.pageStatus = 'warning'
        $result.warnings.Add($msg)
        Write-Warning $msg
    }

    if ($connected) {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
        $connected = $false
    }

    # 2. Resolve App Catalog via SPO Admin
    Connect-PnPOnline -Url $spoAdminUrl -Interactive -ClientId $clientId -Tenant $tenantId -ErrorAction Stop
    $connected = $true

    $catalogUrl = $null
    try {
        $catalogUrl = Get-PnPTenantAppCatalogUrl -ErrorAction Stop
    }
    catch {
        $catalogUrl = $null
    }
    if ([string]::IsNullOrWhiteSpace($catalogUrl)) {
        $catalogUrl = $fallbackCatalog
    }
    $result.appCatalogUrl = $catalogUrl

    Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
    $connected = $false

    # 3. Unpublish and remove SPFx package from Tenant App Catalog
    try {
        Connect-PnPOnline -Url $catalogUrl -Interactive -ClientId $clientId -Tenant $tenantId -ErrorAction Stop
        $connected = $true

        $existingApp = $null
        try {
            $existingApp = Get-PnPApp -Identity $solutionId -Scope Tenant -ErrorAction SilentlyContinue
        }
        catch {
            $existingApp = $null
        }

        if ($existingApp) {
            try {
                Unpublish-PnPApp -Identity $solutionId -Scope Tenant -ErrorAction Stop
                $result.appUnpublished = $true
                Write-Host "[Uninstall | PnP] App '$solutionId' despublicado." -ForegroundColor Green
            }
            catch {
                $warnMsg = "Unpublish-PnPApp retornou aviso (pode ja estar despublicado): $($_.Exception.Message)"
                $result.warnings.Add($warnMsg)
                Write-Warning $warnMsg
            }

            Remove-PnPApp -Identity $solutionId -Scope Tenant -ErrorAction Stop
            $result.appRemoved = $true
            $result.appStatus = 'removed'
            Write-Host "[Uninstall | PnP] App '$solutionId' removido do Tenant App Catalog." -ForegroundColor Green
        }
        else {
            $result.appStatus = 'not-found'
            Write-Host "[Uninstall | PnP] App '$solutionId' nao encontrado no App Catalog (ja ausente)." -ForegroundColor Gray
        }
    }
    catch {
        throw "Falha ao remover app '$solutionId' do App Catalog '$catalogUrl': $($_.Exception.Message)"
    }

    if ($connected) {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
        $connected = $false
    }

    # 4. Optionally remove the SharePoint site itself
    if ($removeSite) {
        Connect-PnPOnline -Url $spoAdminUrl -Interactive -ClientId $clientId -Tenant $tenantId -ErrorAction Stop
        $connected = $true

        try {
            $existingSite = Get-PnPTenantSite -Url $siteUrl -ErrorAction SilentlyContinue
            if ($existingSite) {
                Remove-PnPTenantSite -Url $siteUrl -Force -ErrorAction Stop
                $result.siteRemoved = $true
                $result.siteStatus = 'removed'
                Write-Host "[Uninstall | PnP] Site '$siteUrl' removido." -ForegroundColor Green
            }
            else {
                $result.siteStatus = 'not-found'
                Write-Host "[Uninstall | PnP] Site '$siteUrl' nao encontrado (ja ausente)." -ForegroundColor Gray
            }
        }
        catch {
            throw "Falha ao remover site '$siteUrl': $($_.Exception.Message)"
        }
    }
}
finally {
    if ($connected) {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
    }
    $clean = Remove-SensitiveFields -InputObject $result
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($resultFile, ($clean | ConvertTo-Json -Depth 6), $utf8NoBom)
}
'@

                    Invoke-IsolatedPwshScript -Command $pnpRollbackCommand -EnvironmentVariables $pnpEnv

                    if (Test-Path -LiteralPath $tempPnpResult -PathType Leaf) {
                        $uninstallReport.pnpRollback = Get-Content -LiteralPath $tempPnpResult -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
                    }
                }
                finally {
                    if (Test-Path -LiteralPath $tempPnpResult -PathType Leaf) {
                        Remove-Item -LiteralPath $tempPnpResult -Force -ErrorAction SilentlyContinue
                    }
                }

                # Step B: Optional surgical Graph scope revocation in isolated process
                if ($RevokeSharedSpfxPermissions) {
                    $tempRevokeResult = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-revoke-graph-" + [guid]::NewGuid().ToString('N') + '.json')
                    try {
                        Write-Host ''
                        Write-Host '>>> [Uninstall | Graph] Remocao cirurgica de escopos no principal SPFx compartilhado...' -ForegroundColor Yellow

                        $revokeEnv = @{
                            'PLACES_COMMON_MODULE'   = $commonModulePath
                            'PLACES_TENANT_ID'       = [string]$cfg.tenantId
                            'PLACES_GRAPH_APP_ID'    = $script:GraphAppId
                            'PLACES_SPFX_APP_ID'     = $script:SpfxClientExtAppId
                            'PLACES_REVOKE_SCOPES'   = ($script:RevocableGraphScopes -join ' ')
                            'PLACES_RESULT_FILE'     = $tempRevokeResult
                        }

                        $revokeCommand = @'
Set-StrictMode -Version Latest
Import-Module -Name $env:PLACES_COMMON_MODULE -Force -ErrorAction Stop
Import-SmartModule -Name 'Microsoft.Graph.Authentication'

$tenantId = $env:PLACES_TENANT_ID
$graphAppId = $env:PLACES_GRAPH_APP_ID
$spfxAppId = $env:PLACES_SPFX_APP_ID
$revokeScopes = @($env:PLACES_REVOKE_SCOPES -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
$resultFile = $env:PLACES_RESULT_FILE

$revokeSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($rs in $revokeScopes) {
    $null = $revokeSet.Add($rs)
}

$result = [ordered]@{
    sharedPrincipalAppId = $spfxAppId
    impactWarning        = 'O principal SharePoint Online Web Client Extensibility e compartilhado por todas as solucoes SPFx do tenant.'
    action               = 'none'
    grantId              = $null
    previousScopes       = @()
    removedScopes        = @()
    preservedScopes      = @()
    verifiedScopes       = @()
}

$connected = $false
try {
    Connect-MgGraph -TenantId $tenantId -Scopes @('Directory.Read.All', 'DelegatedPermissionGrant.ReadWrite.All') -ContextScope Process -NoWelcome -ErrorAction Stop
    $connected = $true

    $spfxSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$spfxAppId'&`$select=id,appId,displayName" -OutputType HashTable -ErrorAction Stop
    $spfxList = @($spfxSpResp['value'])
    if ($spfxList.Count -eq 0) {
        $result.action = 'spfx-sp-not-found'
    }
    else {
        $spfxSpId = [string]$spfxList[0]['id']
        $graphSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'&`$select=id,appId,displayName" -OutputType HashTable -ErrorAction Stop
        $graphList = @($graphSpResp['value'])
        if ($graphList.Count -eq 0) {
            throw "Service Principal do Microsoft Graph ($graphAppId) nao encontrado."
        }
        $graphSpId = [string]$graphList[0]['id']

        $grantUri = "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=clientId eq '$spfxSpId' and resourceId eq '$graphSpId'"
        $grantResp = Invoke-MgGraphRequest -Method GET -Uri $grantUri -OutputType HashTable -ErrorAction Stop
        $allPrincipals = @($grantResp['value']) | Where-Object { $_['consentType'] -eq 'AllPrincipals' } | Select-Object -First 1

        if (-not $allPrincipals) {
            $result.action = 'grant-not-found'
        }
        else {
            $grantId = [string]$allPrincipals['id']
            $result.grantId = $grantId

            $existingScopes = @([string]$allPrincipals['scope'] -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
            $result.previousScopes = $existingScopes

            $removed = New-Object 'System.Collections.Generic.List[string]'
            $preserved = New-Object 'System.Collections.Generic.List[string]'
            $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

            foreach ($sc in $existingScopes) {
                if (-not $seen.Add($sc)) { continue }
                # Never remove User.Read or unrelated SPFx scopes; only remove revocable target scopes.
                if ($revokeSet.Contains($sc) -and -not [string]::Equals($sc, 'User.Read', [System.StringComparison]::OrdinalIgnoreCase)) {
                    $removed.Add($sc)
                }
                else {
                    $preserved.Add($sc)
                }
            }

            $result.removedScopes = $removed.ToArray()
            $result.preservedScopes = $preserved.ToArray()

            if ($removed.Count -eq 0) {
                $result.action = 'unchanged'
                $result.verifiedScopes = $preserved.ToArray()
                Write-Host '[Uninstall | Graph] Nenhum dos escopos alvo estava presente no grant AllPrincipals.' -ForegroundColor Gray
            }
            elseif ($preserved.Count -eq 0) {
                $result.action = 'skipped-empty-remaining'
                $result.verifiedScopes = $existingScopes
                Write-Warning 'Remocao ignorada porque nao restariam escopos no grant AllPrincipals (evitando exclusao integral do grant compartilhado).'
            }
            else {
                $patchBody = @{ scope = ($preserved.ToArray() -join ' ') } | ConvertTo-Json -Compress
                $null = Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/$grantId" -ContentType 'application/json' -Body $patchBody -OutputType HashTable -ErrorAction Stop

                $verifiedGrant = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/$grantId" -OutputType HashTable -ErrorAction Stop
                $verifiedScopes = @([string]$verifiedGrant['scope'] -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                $result.verifiedScopes = $verifiedScopes
                $result.action = 'patched'
                Write-Host "[Uninstall | Graph] Escopos removidos: $($removed.ToArray() -join ', ') | Preservados: $($verifiedScopes -join ' ')" -ForegroundColor Green
            }
        }
    }
}
finally {
    if ($connected) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
    $clean = Remove-SensitiveFields -InputObject $result
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($resultFile, ($clean | ConvertTo-Json -Depth 6), $utf8NoBom)
}
'@

                        Invoke-IsolatedPwshScript -Command $revokeCommand -EnvironmentVariables $revokeEnv

                        if (Test-Path -LiteralPath $tempRevokeResult -PathType Leaf) {
                            $uninstallReport.graphRevocation = Get-Content -LiteralPath $tempRevokeResult -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
                        }
                    }
                    finally {
                        if (Test-Path -LiteralPath $tempRevokeResult -PathType Leaf) {
                            Remove-Item -LiteralPath $tempRevokeResult -Force -ErrorAction SilentlyContinue
                        }
                    }
                }

                $summary.success = $true
                $exitCode = 0
                Write-Host ''
                Write-Host '[05 | Uninstall] Rollback concluido.' -ForegroundColor Green
            }
        }
    }
    elseif ($VerifyOnly) {
        # ==================== VERIFY-ONLY MODE ====================
        $cfg = Read-DeployConfig -ConfigPath $effectiveConfigPath -Overrides $overrides -AllowPlaceholders
        $siteRel = Normalize-RelativeWebPath -PathValue ([string](Get-ConfigPropertyValue -Object $cfg -Name 'siteRelativePath' -DefaultValue $script:DefaultSiteRelativePath)) -Fallback $script:DefaultSiteRelativePath
        $pageNameVal = [string](Get-ConfigPropertyValue -Object $cfg -Name 'pageName' -DefaultValue $script:DefaultPageName)
        if ([string]::IsNullOrWhiteSpace($pageNameVal)) { $pageNameVal = $script:DefaultPageName }
        $resolvedQrDir = Get-QrOutputDirectory -Config $cfg

        $verifyResult = Invoke-Healthcheck -Config $cfg -ResolvedPackagePath $resolvedPackagePath -ResolvedQrDir $resolvedQrDir -SiteRelPath $siteRel -PageNameValue $pageNameVal -QrSkipped:$SkipQrGeneration
        $summary.verification = $verifyResult
        $summary.allChecksPassed = [bool]$verifyResult.allChecksPassed
        $summary.success = [bool]$verifyResult.allChecksPassed
        $exitCode = if ($summary.allChecksPassed) { 0 } else { 1 }
    }
    else {
        # ==================== FULL DEPLOY + VERIFY MODE ====================
        $cfg = Read-DeployConfig -ConfigPath $effectiveConfigPath -Overrides $overrides -AllowPlaceholders
        $isNonExampleConfig = ((Split-Path -Leaf $effectiveConfigPath) -notmatch '(?i)example\.json$')

        # Stage 1: 01-Test-PrerequisitesAndBootstrap.ps1
        $args01 = New-Object 'System.Collections.Generic.List[string]'
        $args01.Add('-ConfigPath')
        $args01.Add($effectiveConfigPath)
        if (-not [string]::IsNullOrWhiteSpace($TenantId)) {
            $args01.Add('-TenantId'); $args01.Add($TenantId)
        }
        if (-not [string]::IsNullOrWhiteSpace($ExpectedAdminUpn)) {
            $args01.Add('-ExpectedAdminUpn'); $args01.Add($ExpectedAdminUpn)
        }
        if (-not [string]::IsNullOrWhiteSpace($PnPClientId)) {
            $args01.Add('-PnPClientId'); $args01.Add($PnPClientId)
        }
        if ($AutoInstallModules) {
            $args01.Add('-AutoInstallModules')
        }
        if ($RegisterPnPAppIfMissing) {
            $args01.Add('-RegisterPnPAppIfMissing')
            if ($isNonExampleConfig) {
                $args01.Add('-UpdateConfigFile')
            }
            else {
                $warnMsg = "ConfigPath aponta para arquivo de exemplo ($effectiveConfigPath); -UpdateConfigFile nao foi acionado automaticamente."
                $summary.warnings.Add($warnMsg)
                Write-Warning $warnMsg
            }
        }

        if ($PSCmdlet.ShouldProcess('01-Test-PrerequisitesAndBootstrap.ps1', 'Executar etapa 1 (pre-requisitos e bootstrap)')) {
            $step01 = Invoke-StepScript -StepLabel 'Etapa 1/4' -ScriptFileName '01-Test-PrerequisitesAndBootstrap.ps1' -Arguments $args01.ToArray()
            $summary.steps.Add($step01)
            if ($step01.status -ne 'PASS') {
                throw "Pipeline interrompido na Etapa 1 ($($step01.script)): $($step01.error)"
            }
        }
        else {
            $summary.steps.Add([ordered]@{ step = 'Etapa 1/4'; script = '01-Test-PrerequisitesAndBootstrap.ps1'; arguments = $args01.ToArray(); status = 'WHATIF'; exitCode = $null; durationSeconds = 0; error = $null })
        }

        # Reload config after Step 1 in case -UpdateConfigFile persisted discovered values.
        $cfg = Read-DeployConfig -ConfigPath $effectiveConfigPath -Overrides $overrides -AllowPlaceholders

        # Stage 2: 02-Deploy-SPFxPackageAndPermissions.ps1
        $args02 = New-Object 'System.Collections.Generic.List[string]'
        $args02.Add('-ConfigPath')
        $args02.Add($effectiveConfigPath)
        if (-not [string]::IsNullOrWhiteSpace($PackagePath)) {
            $args02.Add('-PackagePath'); $args02.Add($PackagePath)
        }
        if ($RebuildPackage) {
            $args02.Add('-RebuildPackage')
        }
        if ($SkipPermissionApproval) {
            $args02.Add('-SkipPermissionApproval')
        }

        if ($PSCmdlet.ShouldProcess('02-Deploy-SPFxPackageAndPermissions.ps1', 'Executar etapa 2 (deploy SPFx e permissoes Graph)')) {
            $step02 = Invoke-StepScript -StepLabel 'Etapa 2/4' -ScriptFileName '02-Deploy-SPFxPackageAndPermissions.ps1' -Arguments $args02.ToArray()
            $summary.steps.Add($step02)
            if ($step02.status -ne 'PASS') {
                throw "Pipeline interrompido na Etapa 2 ($($step02.script)): $($step02.error)"
            }
        }
        else {
            $summary.steps.Add([ordered]@{ step = 'Etapa 2/4'; script = '02-Deploy-SPFxPackageAndPermissions.ps1'; arguments = $args02.ToArray(); status = 'WHATIF'; exitCode = $null; durationSeconds = 0; error = $null })
        }

        # Stage 3: 03-Provision-CheckInSiteAndPage.ps1
        $args03 = New-Object 'System.Collections.Generic.List[string]'
        $args03.Add('-ConfigPath')
        $args03.Add($effectiveConfigPath)
        $siteRel = Normalize-RelativeWebPath -PathValue ([string](Get-ConfigPropertyValue -Object $cfg -Name 'siteRelativePath' -DefaultValue $script:DefaultSiteRelativePath)) -Fallback $script:DefaultSiteRelativePath
        if (-not [string]::IsNullOrWhiteSpace($SiteRelativePath)) {
            $spoHost = [string](Get-ConfigPropertyValue -Object $cfg -Name 'spoHostname' -DefaultValue '')
            if (-not (Test-IsPlaceholderValue -Value $spoHost)) {
                $args03.Add('-SiteUrl')
                $args03.Add("https://$spoHost$siteRel")
            }
        }

        if ($PSCmdlet.ShouldProcess('03-Provision-CheckInSiteAndPage.ps1', 'Executar etapa 3 (provisionamento do site e pagina checkin)')) {
            $step03 = Invoke-StepScript -StepLabel 'Etapa 3/4' -ScriptFileName '03-Provision-CheckInSiteAndPage.ps1' -Arguments $args03.ToArray()
            $summary.steps.Add($step03)
            if ($step03.status -ne 'PASS') {
                throw "Pipeline interrompido na Etapa 3 ($($step03.script)): $($step03.error)"
            }
        }
        else {
            $summary.steps.Add([ordered]@{ step = 'Etapa 3/4'; script = '03-Provision-CheckInSiteAndPage.ps1'; arguments = $args03.ToArray(); status = 'WHATIF'; exitCode = $null; durationSeconds = 0; error = $null })
        }

        # Stage 4: 04-Export-PlacesQrCodes.ps1 (unless -SkipQrGeneration)
        if ($SkipQrGeneration) {
            Write-Host ''
            Write-Host '>>> [Etapa 4/4] Geracao de QR Codes ignorada (-SkipQrGeneration).' -ForegroundColor DarkGray
            $summary.steps.Add([ordered]@{ step = 'Etapa 4/4'; script = '04-Export-PlacesQrCodes.ps1'; arguments = @(); status = 'SKIP'; exitCode = 0; durationSeconds = 0; error = $null })
        }
        else {
            $args04 = New-Object 'System.Collections.Generic.List[string]'
            $args04.Add('-ConfigPath')
            $args04.Add($effectiveConfigPath)

            if ($PSCmdlet.ShouldProcess('04-Export-PlacesQrCodes.ps1', 'Executar etapa 4 (exportacao de QR codes Microsoft Places)')) {
                $step04 = Invoke-StepScript -StepLabel 'Etapa 4/4' -ScriptFileName '04-Export-PlacesQrCodes.ps1' -Arguments $args04.ToArray()
                $summary.steps.Add($step04)
                if ($step04.status -ne 'PASS') {
                    throw "Pipeline interrompido na Etapa 4 ($($step04.script)): $($step04.error)"
                }
            }
            else {
                $summary.steps.Add([ordered]@{ step = 'Etapa 4/4'; script = '04-Export-PlacesQrCodes.ps1'; arguments = $args04.ToArray(); status = 'WHATIF'; exitCode = $null; durationSeconds = 0; error = $null })
            }
        }

        # Final Post-Deploy Healthcheck (skipped only during -WhatIf)
        if ($WhatIfPreference) {
            Write-Host ''
            Write-Host '[05 | Deploy] Execucao em modo -WhatIf concluida (healthcheck remoto ignorado).' -ForegroundColor Yellow
            $summary.success = $true
            $summary.allChecksPassed = $true
            $exitCode = 0
        }
        else {
            $pageNameVal = [string](Get-ConfigPropertyValue -Object $cfg -Name 'pageName' -DefaultValue $script:DefaultPageName)
            if ([string]::IsNullOrWhiteSpace($pageNameVal)) { $pageNameVal = $script:DefaultPageName }
            $resolvedQrDir = Get-QrOutputDirectory -Config $cfg

            $verifyResult = Invoke-Healthcheck -Config $cfg -ResolvedPackagePath $resolvedPackagePath -ResolvedQrDir $resolvedQrDir -SiteRelPath $siteRel -PageNameValue $pageNameVal -QrSkipped:$SkipQrGeneration
            $summary.verification = $verifyResult
            $summary.allChecksPassed = [bool]$verifyResult.allChecksPassed
            $summary.success = [bool]$verifyResult.allChecksPassed
            $exitCode = if ($summary.allChecksPassed) { 0 } else { 1 }
        }
    }
}
catch {
    $exitCode = 1
    $errMsg = $_.Exception.Message
    $summary.errors.Add($errMsg)
    if ($null -eq $summary.allChecksPassed -and $summary.mode -ne 'uninstall') {
        $summary.allChecksPassed = $false
    }
    Write-Error "[05 | Orchestrator] Erro bloqueante: $errMsg" -ErrorAction Continue
}
finally {
    $summary.completedAtUtc = [DateTime]::UtcNow.ToString('o')
    $logPath = Write-SanitizedDeployLog -FileName 'deploy-05-summary.json' -Data $summary
    Write-Host "[05 | Orchestrator] Resumo sanitizado salvo em: $logPath" -ForegroundColor Gray
}

exit $exitCode
