<#
.SYNOPSIS
    Validates prerequisites, authenticates to Microsoft Graph, discovers tenant
    metadata and Microsoft Places inventory, and optionally bootstraps a
    PnP.PowerShell Entra ID app registration in an isolated PowerShell 7 process.
.DESCRIPTION
    Phase 01 of the multi-tenant deployment pipeline. Never imports
    Microsoft.Graph.Authentication and PnP.PowerShell in the same process.
    Never prints or writes access tokens, secrets, or credentials.
.EXAMPLE
    pwsh -NoProfile -File .\deploy\01-Test-PrerequisitesAndBootstrap.ps1 -AutoInstallModules -RegisterPnPAppIfMissing -UpdateConfigFile
.EXAMPLE
    pwsh -NoProfile -File .\deploy\01-Test-PrerequisitesAndBootstrap.ps1 -ConfigPath .\config\deploy.local.json -TenantId "00000000-0000-0000-0000-000000000000" -ExpectedAdminUpn "admin@contoso.com"
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath,
    [string]$TenantId,
    [string]$ExpectedAdminUpn,
    [string]$PnPClientId,
    [switch]$AutoInstallModules,
    [switch]$RegisterPnPAppIfMissing,
    [switch]$UpdateConfigFile
)

$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 7) {
    throw "Este script requer PowerShell 7.0 ou superior. Versao atual: $($PSVersionTable.PSVersion)."
}

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'PlacesDeploy.Common.psm1'
Import-Module -Name $commonModulePath -Force -ErrorAction Stop

$projectRoot = Get-ProjectRoot
$startedAtUtc = [DateTime]::UtcNow.ToString('o')

$report = [ordered]@{
    script          = '01-Test-PrerequisitesAndBootstrap.ps1'
    startedAtUtc    = $startedAtUtc
    completedAtUtc  = $null
    success         = $false
    configPathUsed  = $null
    configUpdated   = $false
    prerequisites   = [ordered]@{
        powerShellVersion     = [string]$PSVersionTable.PSVersion
        graphModulePath       = $null
        pnpModulePath         = $null
        nodeVersion           = $null
        npmVersion            = $null
    }
    graphContext    = [ordered]@{
        tenantId              = $null
        account               = $null
        tenantValidated       = $false
        adminUpnValidated     = $false
    }
    sharePoint      = [ordered]@{
        spoHostname           = $null
        spoAdminUrl           = $null
        rootSiteId            = $null
    }
    placesInventory = [ordered]@{
        buildings = $null
        floors    = $null
        desks     = $null
        rooms     = $null
    }
    pnpApp          = [ordered]@{
        clientId                 = $null
        existsInEntra            = $false
        displayName              = $null
        isFallbackPublicClient   = $null
        requiredResourceAccessCount = 0
        registeredNow            = $false
        registrationGuidance     = $null
    }
    warnings        = New-Object 'System.Collections.Generic.List[string]'
    errors          = New-Object 'System.Collections.Generic.List[string]'
}

function Get-HttpStatusCodeFromError {
    param($ErrorRecord)
    if ($null -eq $ErrorRecord) { return $null }

    $ex = $ErrorRecord.Exception
    if ($ex -and $ex.PSObject.Properties['ResponseStatusCode'] -and $ex.ResponseStatusCode) {
        return [int]$ex.ResponseStatusCode
    }
    if ($ex -and $ex.PSObject.Properties['Response'] -and $ex.Response -and $ex.Response.PSObject.Properties['StatusCode']) {
        return [int]$ex.Response.StatusCode
    }
    if ($ex) {
        $msg = [string]$ex.Message
        if ($msg -match '(?i)\b(400|401|403|404|409|429|500|502|503)\b') {
            return [int]$Matches[1]
        }
    }
    return $null
}

function Get-PlacesCollection {
    param(
        [Parameter(Mandatory)][string]$PlaceTypeUri,
        [Parameter(Mandatory)][string]$Label
    )

    $entry = [ordered]@{
        label      = $Label
        uri        = $PlaceTypeUri
        ok         = $false
        statusCode = $null
        count      = 0
        items      = @()
        warning    = $null
    }

    try {
        $items = New-Object 'System.Collections.Generic.List[object]'
        $nextUri = $PlaceTypeUri
        $pageCount = 0

        while ($nextUri -and $pageCount -lt 20) {
            $pageCount++
            $resp = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType HashTable -ErrorAction Stop
            if ($resp -and $resp.ContainsKey('value') -and $null -ne $resp['value']) {
                foreach ($row in @($resp['value'])) {
                    if ($null -eq $row) { continue }
                    $items.Add([ordered]@{
                        id          = $row['id']
                        displayName = $row['displayName']
                        parentId    = $row['parentId']
                    })
                }
            }
            $nextUri = if ($resp -and $resp.ContainsKey('@odata.nextLink')) { [string]$resp['@odata.nextLink'] } else { $null }
        }

        $entry.ok = $true
        $entry.statusCode = 200
        $entry.count = $items.Count
        $entry.items = $items.ToArray()
    }
    catch {
        $statusCode = Get-HttpStatusCodeFromError -ErrorRecord $_
        $entry.statusCode = $statusCode
        if ($statusCode -in @(400, 404)) {
            $msg = "Tipo Places '$Label' ainda nao disponivel (HTTP $statusCode). Seguindo sem bloquear."
            $entry.warning = $msg
            $report.warnings.Add($msg)
            Write-Warning $msg
        }
        else {
            $msg = "Falha ao consultar Places '$Label' (HTTP $statusCode): $($_.Exception.Message)"
            $entry.warning = $msg
            $report.warnings.Add($msg)
            Write-Warning $msg
        }
    }

    return $entry
}

$exitCode = 0
$graphConnected = $false

try {
    $overrides = @{}
    if (-not [string]::IsNullOrWhiteSpace($TenantId)) { $overrides['tenantId'] = $TenantId }
    if (-not [string]::IsNullOrWhiteSpace($ExpectedAdminUpn)) { $overrides['expectedAdminUpn'] = $ExpectedAdminUpn }
    if (-not [string]::IsNullOrWhiteSpace($PnPClientId)) { $overrides['pnpClientId'] = $PnPClientId }

    $effectiveConfigPath = if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
        if ([System.IO.Path]::IsPathRooted($ConfigPath)) { $ConfigPath } else { Join-Path -Path $projectRoot -ChildPath $ConfigPath }
    }
    else {
        Get-DefaultConfigPath -ProjectRoot $projectRoot
    }

    $report.configPathUsed = $effectiveConfigPath
    $cfg = Read-DeployConfig -ConfigPath $effectiveConfigPath -Overrides $overrides -AllowPlaceholders

    Write-Host "[01 | Bootstrap] Configuracao carregada: $effectiveConfigPath" -ForegroundColor Cyan

    # Step 2: Detect module paths WITHOUT importing PnP.PowerShell in this process.
    $graphModPath = Resolve-SmartModulePath -Name 'Microsoft.Graph.Authentication'
    $pnpModPath = Resolve-SmartModulePath -Name 'PnP.PowerShell'

    if (-not $pnpModPath -and $AutoInstallModules) {
        if ($PSCmdlet.ShouldProcess('PnP.PowerShell', 'Instalar modulo no escopo CurrentUser em subprocesso isolado')) {
            Write-Host "[01 | Bootstrap] Instalando PnP.PowerShell em subprocesso isolado..." -ForegroundColor Yellow
            $installCmd = @'
if (Get-Command -Name 'Install-PSResource' -ErrorAction SilentlyContinue) {
    try {
        Install-PSResource -Name 'PnP.PowerShell' -Scope CurrentUser -TrustRepository -ErrorAction Stop
    }
    catch {
        Install-Module -Name 'PnP.PowerShell' -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
    }
}
else {
    Install-Module -Name 'PnP.PowerShell' -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
}
'@
            Invoke-IsolatedPwshScript -Command $installCmd
            $pnpModPath = Resolve-SmartModulePath -Name 'PnP.PowerShell'
        }
        else {
            $pnpInstallSkipMsg = 'Instalacao do modulo PnP.PowerShell ignorada devido a -WhatIf.'
            $report.warnings.Add($pnpInstallSkipMsg)
            Write-Warning $pnpInstallSkipMsg
        }
    }

    $report.prerequisites.graphModulePath = $graphModPath
    $report.prerequisites.pnpModulePath = $pnpModPath

    $nodeCmd = Get-Command -Name 'node' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($nodeCmd) {
        $nodeVer = (& $nodeCmd.Source --version 2>$null | Select-Object -First 1)
        $report.prerequisites.nodeVersion = [string]$nodeVer
    }
    $npmCmd = Get-Command -Name 'npm.cmd' -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $npmCmd) {
        $npmCmd = Get-Command -Name 'npm' -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($npmCmd) {
        $npmVer = (& $npmCmd.Source --version 2>$null | Select-Object -First 1)
        $report.prerequisites.npmVersion = [string]$npmVer
    }

    Write-Host "[01 | Bootstrap] Microsoft.Graph.Authentication: $(if ($graphModPath) { $graphModPath } else { 'AUSENTE' })" -ForegroundColor Gray
    Write-Host "[01 | Bootstrap] PnP.PowerShell: $(if ($pnpModPath) { $pnpModPath } else { 'AUSENTE' })" -ForegroundColor Gray
    Write-Host "[01 | Bootstrap] Node: $(if ($report.prerequisites.nodeVersion) { $report.prerequisites.nodeVersion } else { 'nao encontrado (informativo)' }) | npm: $(if ($report.prerequisites.npmVersion) { $report.prerequisites.npmVersion } else { 'nao encontrado (informativo)' })" -ForegroundColor Gray

    if (-not $pnpModPath) {
        $pnpWarn = 'Modulo PnP.PowerShell nao encontrado. Sera necessario para o script 02 e para -RegisterPnPAppIfMissing.'
        $report.warnings.Add($pnpWarn)
        Write-Warning $pnpWarn
    }

    # Step 3: Import Microsoft.Graph.Authentication and connect (Process scope).
    $skipGraphDueToWhatIf = $false
    if (-not $graphModPath -and $AutoInstallModules) {
        if ($PSCmdlet.ShouldProcess('Microsoft.Graph.Authentication', 'Instalar modulo no escopo CurrentUser')) {
            Import-SmartModule -Name 'Microsoft.Graph.Authentication' -AutoInstallModules
        }
        else {
            $graphInstallSkipMsg = 'Instalacao do modulo Microsoft.Graph.Authentication ignorada devido a -WhatIf.'
            $report.warnings.Add($graphInstallSkipMsg)
            Write-Warning $graphInstallSkipMsg
        }
    }

    if (-not (Get-Module -Name 'Microsoft.Graph.Authentication' -ErrorAction SilentlyContinue)) {
        if (Resolve-SmartModulePath -Name 'Microsoft.Graph.Authentication') {
            Import-SmartModule -Name 'Microsoft.Graph.Authentication'
        }
        elseif ($WhatIfPreference) {
            $skipGraphDueToWhatIf = $true
            $whatIfGraphMsg = 'Execucao em modo -WhatIf: modulo Microsoft.Graph.Authentication ausente; etapas de consulta Graph, registro de app e atualizacao de config foram ignoradas.'
            $report.warnings.Add($whatIfGraphMsg)
            Write-Warning $whatIfGraphMsg
        }
        else {
            Import-SmartModule -Name 'Microsoft.Graph.Authentication'
        }
    }

    $actualTenantId = $null
    $actualAccount = $null
    $discoveredHostname = $null
    $derivedAdminUrl = $null
    $effectivePnPClientId = [string]$cfg.pnpClientId
    $pnpAppExists = $false

    if (-not $skipGraphDueToWhatIf) {
        $report.prerequisites.graphModulePath = Resolve-SmartModulePath -Name 'Microsoft.Graph.Authentication'

        $graphScopes = @(
            'User.Read',
            'Organization.Read.All',
            'Directory.Read.All',
            'Place.Read.All',
            'Sites.Read.All'
        )

        $connectParams = @{
            ContextScope = 'Process'
            Scopes       = $graphScopes
            NoWelcome    = $true
            ErrorAction  = 'Stop'
        }

        $configuredTenantId = [string]$cfg.tenantId
        if (-not (Test-IsPlaceholderValue -Value $configuredTenantId)) {
            $connectParams['TenantId'] = $configuredTenantId
        }

        Write-Host "[01 | Bootstrap] Conectando ao Microsoft Graph (escopo de processo)..." -ForegroundColor Yellow
        Connect-MgGraph @connectParams
        $graphConnected = $true

        # Step 4: Validate TenantId and Account.
        $ctx = Get-MgContext
        if (-not $ctx) {
            throw 'Falha ao obter contexto do Microsoft Graph apos autenticacao.'
        }

        $actualTenantId = [string]$ctx.TenantId
        $actualAccount = [string]$ctx.Account
        $report.graphContext.tenantId = $actualTenantId
        $report.graphContext.account = $actualAccount

        if (-not (Test-IsPlaceholderValue -Value $configuredTenantId)) {
            if (-not [string]::Equals($actualTenantId, $configuredTenantId, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "Tenant autenticado ($actualTenantId) diverge do tenantId configurado ($configuredTenantId)."
            }
            $report.graphContext.tenantValidated = $true
        }
        else {
            $report.graphContext.tenantValidated = $true
        }

        $configuredAdminUpn = [string]$cfg.expectedAdminUpn
        if (-not (Test-IsPlaceholderValue -Value $configuredAdminUpn)) {
            if (-not [string]::Equals($actualAccount, $configuredAdminUpn, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "Conta autenticada ($actualAccount) diverge de expectedAdminUpn ($configuredAdminUpn)."
            }
            $report.graphContext.adminUpnValidated = $true
        }

        Write-Host "[01 | Bootstrap] Graph validado | Tenant: $actualTenantId | Conta: $actualAccount" -ForegroundColor Green

        # Step 5: Auto-discover spoHostname and derive spoAdminUrl.
        Write-Host "[01 | Bootstrap] Descobrindo hostname do SharePoint Online..." -ForegroundColor Cyan
        $rootSite = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/sites/root?$select=id,webUrl,siteCollection' -OutputType HashTable -ErrorAction Stop
        if ($rootSite -and $rootSite.ContainsKey('webUrl') -and -not [string]::IsNullOrWhiteSpace([string]$rootSite['webUrl'])) {
            $discoveredHostname = ([uri][string]$rootSite['webUrl']).Host
        }
        elseif ($rootSite -and $rootSite.ContainsKey('siteCollection') -and ($rootSite['siteCollection'] -is [System.Collections.IDictionary]) -and $rootSite['siteCollection'].ContainsKey('hostname')) {
            $discoveredHostname = [string]$rootSite['siteCollection']['hostname']
        }

        if ([string]::IsNullOrWhiteSpace($discoveredHostname)) {
            throw 'Nao foi possivel descobrir spoHostname a partir de /v1.0/sites/root.'
        }

        if ($discoveredHostname -match '^([^.]+)\.sharepoint\.com$') {
            $derivedAdminUrl = "https://$($Matches[1])-admin.sharepoint.com"
        }
        else {
            throw "Hostname SharePoint inesperado descoberto: $discoveredHostname"
        }

        $report.sharePoint.spoHostname = $discoveredHostname
        $report.sharePoint.spoAdminUrl = $derivedAdminUrl
        $report.sharePoint.rootSiteId = if ($rootSite -and $rootSite.ContainsKey('id')) { [string]$rootSite['id'] } else { $null }
        Write-Host "[01 | Bootstrap] SPO descoberto: $discoveredHostname | Admin: $derivedAdminUrl" -ForegroundColor Green

        # Step 6: Microsoft Places inventory.
        Write-Host "[01 | Bootstrap] Consultando inventario Microsoft Places..." -ForegroundColor Cyan
        $report.placesInventory.buildings = Get-PlacesCollection -PlaceTypeUri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.building' -Label 'building'
        $report.placesInventory.floors = Get-PlacesCollection -PlaceTypeUri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.floor' -Label 'floor'
        $report.placesInventory.desks = Get-PlacesCollection -PlaceTypeUri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.desk' -Label 'desk'
        $report.placesInventory.rooms = Get-PlacesCollection -PlaceTypeUri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.room' -Label 'room'

        Write-Host "[01 | Bootstrap] Places -> buildings: $($report.placesInventory.buildings.count), floors: $($report.placesInventory.floors.count), desks: $($report.placesInventory.desks.count), rooms: $($report.placesInventory.rooms.count)" -ForegroundColor Gray

        # Step 7: Check if pnpClientId exists in Entra ID.
        if (-not (Test-IsPlaceholderValue -Value $effectivePnPClientId)) {
            $parsedGuid = [guid]::Empty
            if (-not [guid]::TryParse($effectivePnPClientId, [ref]$parsedGuid)) {
                throw "pnpClientId invalido (nao e GUID): $effectivePnPClientId"
            }

            $safeAppId = $parsedGuid.ToString()
            $appUri = "https://graph.microsoft.com/v1.0/applications?`$filter=appId eq '$safeAppId'&`$select=id,appId,displayName,publicClient,requiredResourceAccess"
            $appResp = Invoke-MgGraphRequest -Method GET -Uri $appUri -OutputType HashTable -ErrorAction Stop
            $apps = @()
            if ($appResp -and $appResp.ContainsKey('value') -and $null -ne $appResp['value']) {
                $apps = @($appResp['value'] | Where-Object { $null -ne $_ })
            }

            $report.pnpApp.clientId = $safeAppId
            if ($apps.Count -gt 0 -and $null -ne $apps[0]) {
                $appObj = $apps[0]
                $pnpAppExists = $true
                $report.pnpApp.existsInEntra = $true
                $report.pnpApp.displayName = if ($appObj.ContainsKey('displayName')) { [string]$appObj['displayName'] } else { $null }
                if ($appObj.ContainsKey('publicClient') -and $appObj['publicClient'] -and $appObj['publicClient'].ContainsKey('isFallbackPublicClient')) {
                    $report.pnpApp.isFallbackPublicClient = [bool]$appObj['publicClient']['isFallbackPublicClient']
                }
                if ($appObj.ContainsKey('requiredResourceAccess') -and $appObj['requiredResourceAccess']) {
                    $report.pnpApp.requiredResourceAccessCount = @($appObj['requiredResourceAccess']).Count
                }
                Write-Host "[01 | Bootstrap] App PnP encontrado no Entra ID: $($report.pnpApp.displayName) ($safeAppId)" -ForegroundColor Green
            }
            else {
                Write-Warning "App PnP ($safeAppId) nao encontrado no Entra ID deste tenant."
            }
        }
        else {
            $effectivePnPClientId = ''
            Write-Warning 'pnpClientId nao informado ou ainda esta com placeholder.'
        }

        # Step 8: Disconnect from Graph BEFORE any PnP subprocess work.
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        $graphConnected = $false
    }

    # Step 9: Optionally register PnP Entra ID app in an isolated pwsh process.
    if (-not $skipGraphDueToWhatIf -and -not $pnpAppExists -and $RegisterPnPAppIfMissing) {
        $appDisplayName = [string]$cfg.pnpAppDisplayName
        if ($PSCmdlet.ShouldProcess($appDisplayName, 'Registrar aplicativo Entra ID para login interativo do PnP.PowerShell')) {
            if (-not (Resolve-SmartModulePath -Name 'PnP.PowerShell')) {
                throw 'Modulo PnP.PowerShell e obrigatorio para -RegisterPnPAppIfMissing. Execute com -AutoInstallModules ou instale o modulo.'
            }

            $tempResultFile = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-pnp-app-" + [guid]::NewGuid().ToString('N') + '.json')
            try {
                Write-Host "[01 | Bootstrap] Registrando aplicativo Entra ID '$appDisplayName' em processo pwsh isolado..." -ForegroundColor Yellow
                $childEnv = @{
                    'PLACES_COMMON_MODULE' = $commonModulePath
                    'PLACES_PNP_APP_NAME'  = $appDisplayName
                    'PLACES_TENANT_ID'     = $actualTenantId
                    'PLACES_RESULT_FILE'   = $tempResultFile
                }

                $childCommand = @'
Import-Module -Name $env:PLACES_COMMON_MODULE -Force -ErrorAction Stop
Import-SmartModule -Name 'PnP.PowerShell'

$cmdInfo = Get-Command -Name 'Register-PnPEntraIDAppForInteractiveLogin' -ErrorAction Stop
$params = @{
    ApplicationName = $env:PLACES_PNP_APP_NAME
    Tenant          = $env:PLACES_TENANT_ID
    ErrorAction     = 'Stop'
}
if ($cmdInfo.Parameters.ContainsKey('Interactive')) {
    $params['Interactive'] = $true
}

$rawResult = Register-PnPEntraIDAppForInteractiveLogin @params
$capturedClientId = $null

if ($rawResult -is [System.Collections.IDictionary]) {
    foreach ($k in @('ClientId', 'AppId', 'AzureAppId', 'ApplicationId')) {
        if ($rawResult.Contains($k) -and -not [string]::IsNullOrWhiteSpace([string]$rawResult[$k])) {
            $capturedClientId = [string]$rawResult[$k]
            break
        }
    }
}
elseif ($null -ne $rawResult) {
    foreach ($propName in @('ClientId', 'AppId', 'AzureAppId', 'ApplicationId')) {
        $prop = $rawResult.PSObject.Properties[$propName]
        if ($prop -and -not [string]::IsNullOrWhiteSpace([string]$prop.Value)) {
            $capturedClientId = [string]$prop.Value
            break
        }
    }
    if (-not $capturedClientId) {
        $asText = ($rawResult | Out-String)
        if ($asText -match '([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})') {
            $capturedClientId = $Matches[1]
        }
    }
}

$payload = [ordered]@{
    clientId       = $capturedClientId
    appDisplayName = $env:PLACES_PNP_APP_NAME
    tenantId       = $env:PLACES_TENANT_ID
}
$utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
[System.IO.File]::WriteAllText($env:PLACES_RESULT_FILE, ($payload | ConvertTo-Json -Depth 4), $utf8NoBom)
'@

                Invoke-IsolatedPwshScript -Command $childCommand -EnvironmentVariables $childEnv

                if (-not (Test-Path -LiteralPath $tempResultFile -PathType Leaf)) {
                    throw 'Subprocesso PnP nao retornou o arquivo de resultado com o ClientId.'
                }

                $regData = Get-Content -LiteralPath $tempResultFile -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
                if (-not [string]::IsNullOrWhiteSpace([string]$regData.clientId)) {
                    $effectivePnPClientId = [string]$regData.clientId
                    $pnpAppExists = $true
                    $report.pnpApp.clientId = $effectivePnPClientId
                    $report.pnpApp.existsInEntra = $true
                    $report.pnpApp.displayName = $appDisplayName
                    $report.pnpApp.registeredNow = $true
                    $report.pnpApp.registrationGuidance = 'Guarde o pnpClientId em config/deploy.local.json (ignorado pelo Git) e confirme que o consentimento de administrador foi concedido no Entra ID.'
                    Write-Host "[01 | Bootstrap] App PnP registrado com sucesso! ClientId: $effectivePnPClientId" -ForegroundColor Green
                    Write-Host "[01 | Bootstrap] Orientacao: $($report.pnpApp.registrationGuidance)" -ForegroundColor Cyan
                }
                else {
                    $warnMsg = 'Register-PnPEntraIDAppForInteractiveLogin concluiu, mas o ClientId nao foi capturado automaticamente. Copie o Application (client) ID exibido no console/Entra ID e preencha pnpClientId.'
                    $report.warnings.Add($warnMsg)
                    $report.pnpApp.registrationGuidance = $warnMsg
                    Write-Warning $warnMsg
                }
            }
            finally {
                if (Test-Path -LiteralPath $tempResultFile -PathType Leaf) {
                    Remove-Item -LiteralPath $tempResultFile -Force -ErrorAction SilentlyContinue
                }
            }
        }
        else {
            $skipRegMsg = 'Registro do aplicativo PnP no Entra ID ignorado devido a -WhatIf.'
            $report.pnpApp.registrationGuidance = $skipRegMsg
            $report.warnings.Add($skipRegMsg)
        }
    }

    # Step 10: Update config file if requested.
    if (-not $skipGraphDueToWhatIf -and $UpdateConfigFile) {
        $targetConfigPath = if (-not [string]::IsNullOrWhiteSpace($ConfigPath)) {
            $effectiveConfigPath
        }
        else {
            Join-Path -Path $projectRoot -ChildPath 'config\deploy.local.json'
        }

        if ($PSCmdlet.ShouldProcess($targetConfigPath, 'Atualizar arquivo de configuracao com dados descobertos')) {
            $updatedMap = [ordered]@{}
            foreach ($prop in $cfg.PSObject.Properties) {
                $updatedMap[[string]$prop.Name] = $prop.Value
            }

            $updatedMap['tenantId'] = $actualTenantId
            $updatedMap['spoHostname'] = $discoveredHostname
            $updatedMap['spoAdminUrl'] = $derivedAdminUrl
            $updatedMap['expectedAdminUpn'] = $actualAccount
            if (-not [string]::IsNullOrWhiteSpace($effectivePnPClientId)) {
                $updatedMap['pnpClientId'] = $effectivePnPClientId
            }

            Save-DeployConfig -Config ([PSCustomObject]$updatedMap) -ConfigPath $targetConfigPath
            $report.configUpdated = $true
            $report.configPathUsed = $targetConfigPath
            Write-Host "[01 | Bootstrap] Configuracao atualizada: $targetConfigPath" -ForegroundColor Green
        }
        else {
            Write-Host "[01 | Bootstrap] [WhatIf] Atualizacao de configuracao ignorada: $targetConfigPath" -ForegroundColor DarkGray
        }
    }

    $report.success = $true
    Write-Host '[01 | Bootstrap] Pre-requisitos e bootstrap concluidos com sucesso.' -ForegroundColor Green
}
catch {
    $exitCode = 1
    $errMsg = $_.Exception.Message
    $report.errors.Add($errMsg)
    Write-Error "[01 | Bootstrap] Erro bloqueante: $errMsg" -ErrorAction Continue
}
finally {
    if ($graphConnected) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
    $report.completedAtUtc = [DateTime]::UtcNow.ToString('o')
    $logPath = Write-SanitizedDeployLog -FileName 'deploy-01-prerequisites.json' -Data $report
    Write-Host "[01 | Bootstrap] Relatorio sanitizado salvo em: $logPath" -ForegroundColor Gray
}

exit $exitCode
