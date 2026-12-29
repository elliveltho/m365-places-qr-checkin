<#
.SYNOPSIS
    Builds (when requested/missing), uploads, and publishes the SPFx package to
    the SharePoint Tenant App Catalog, then approves Microsoft Graph delegated
    API permissions deterministically using an isolated Microsoft.Graph process.
.DESCRIPTION
    Phase 02 of the multi-tenant deployment pipeline. Isolates PnP.PowerShell
    and Microsoft.Graph.Authentication in separate PowerShell 7 processes to
    avoid MSAL assembly conflicts. Never prints or logs access tokens.
.EXAMPLE
    pwsh -NoProfile -File .\deploy\02-Deploy-SPFxPackageAndPermissions.ps1 -ConfigPath .\config\deploy.local.json
.EXAMPLE
    pwsh -NoProfile -File .\deploy\02-Deploy-SPFxPackageAndPermissions.ps1 -RebuildPackage -SkipPermissionApproval
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath,
    [string]$PackagePath = 'src/spfx-checkin/sharepoint/solution/places-qr-checkin.sppkg',
    [switch]$RebuildPackage,
    [switch]$SkipPermissionApproval
)

$ErrorActionPreference = 'Stop'

if ($PSVersionTable.PSVersion.Major -lt 7) {
    throw "Este script requer PowerShell 7.0 ou superior. Versao atual: $($PSVersionTable.PSVersion)."
}

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'PlacesDeploy.Common.psm1'
Import-Module -Name $commonModulePath -Force -ErrorAction Stop

$projectRoot = Get-ProjectRoot
$targetGraphScopes = @('User.Read', 'Calendars.ReadWrite', 'Place.Read.All')
$graphAppId = '00000003-0000-0000-c000-000000000000'
$spfxClientExtAppId = '08e18876-6177-487e-b8b5-cf950c1e598c'

$report = [ordered]@{
    script             = '02-Deploy-SPFxPackageAndPermissions.ps1'
    startedAtUtc       = [DateTime]::UtcNow.ToString('o')
    completedAtUtc     = $null
    success            = $false
    tenantId           = $null
    spoHostname        = $null
    spoAdminUrl        = $null
    package            = [ordered]@{
        path              = $null
        rebuilt           = $false
        exists            = $false
    }
    appCatalog         = [ordered]@{
        url               = $null
        createdNow        = $false
        timeZoneId        = $null
    }
    deployedApp        = [ordered]@{
        appId             = $null
        productId         = $null
        title             = $null
        deployed          = $null
        appCatalogVersion = $null
    }
    servicePrincipal   = [ordered]@{
        enableAttempted   = $false
        enableSucceeded   = $false
        enableNote        = $null
    }
    permissions        = [ordered]@{
        skipped                  = [bool]$SkipPermissionApproval
        targetScopes             = $targetGraphScopes
        pnpRequestsApproved      = @()
        pnpApprovalNote          = $null
        graphDeterministicGrant  = $null
    }
    warnings           = New-Object 'System.Collections.Generic.List[string]'
    errors             = New-Object 'System.Collections.Generic.List[string]'
}

$exitCode = 0
$pnpConnected = $false

try {
    # Step 1: Load and strictly validate configuration.
    $cfg = Read-DeployConfig -ConfigPath $ConfigPath -RequiredFields @('tenantId', 'spoHostname', 'spoAdminUrl', 'pnpClientId')
    $report.tenantId = [string]$cfg.tenantId
    $report.spoHostname = [string]$cfg.spoHostname
    $report.spoAdminUrl = [string]$cfg.spoAdminUrl

    $resolvedPackagePath = if ([System.IO.Path]::IsPathRooted($PackagePath)) {
        $PackagePath
    }
    else {
        Join-Path -Path $projectRoot -ChildPath $PackagePath
    }
    $report.package.path = $resolvedPackagePath

    # Step 2: Optionally rebuild SPFx package if requested or missing.
    if ($RebuildPackage -or -not (Test-Path -LiteralPath $resolvedPackagePath -PathType Leaf)) {
        $spfxProjectDir = Join-Path -Path $projectRoot -ChildPath 'src\spfx-checkin'
        if (-not (Test-Path -LiteralPath $spfxProjectDir -PathType Container)) {
            throw "Diretorio do projeto SPFx nao encontrado: $spfxProjectDir"
        }

        if ($PSCmdlet.ShouldProcess($spfxProjectDir, 'Instalar dependencias npm e gerar pacote SPFx')) {
            $npmExe = 'npm.cmd'
            if (-not (Get-Command -Name $npmExe -ErrorAction SilentlyContinue)) {
                $npmExe = 'npm'
            }
            if (-not (Get-Command -Name $npmExe -ErrorAction SilentlyContinue)) {
                throw 'npm nao encontrado no PATH para compilar o pacote SPFx.'
            }

            Push-Location -LiteralPath $spfxProjectDir
            try {
                $lockFile = Join-Path -Path $spfxProjectDir -ChildPath 'package-lock.json'
                if (Test-Path -LiteralPath $lockFile -PathType Leaf) {
                    Write-Host '[02 | SPFx] Executando npm ci...' -ForegroundColor Cyan
                    & $npmExe ci
                }
                else {
                    Write-Host '[02 | SPFx] package-lock.json ausente; executando npm install...' -ForegroundColor Cyan
                    & $npmExe install
                }
                if ($LASTEXITCODE -ne 0) {
                    throw "Falha ao instalar dependencias npm (exit code $LASTEXITCODE)."
                }

                Write-Host '[02 | SPFx] Executando npm run build...' -ForegroundColor Cyan
                & $npmExe run build
                if ($LASTEXITCODE -ne 0) {
                    throw "Falha ao executar npm run build (exit code $LASTEXITCODE)."
                }
                $report.package.rebuilt = $true
            }
            finally {
                Pop-Location
            }
        }
    }

    if (-not (Test-Path -LiteralPath $resolvedPackagePath -PathType Leaf)) {
        if ($WhatIfPreference) {
            $report.warnings.Add("Pacote SPFx nao existe em '$resolvedPackagePath' (execucao em modo -WhatIf).")
        }
        else {
            throw "Pacote SPFx nao encontrado apos build/verificacao: $resolvedPackagePath"
        }
    }
    else {
        $report.package.exists = $true
    }

    # Step 3: Import PnP.PowerShell ONLY in this process (no Microsoft.Graph import here).
    Import-SmartModule -Name 'PnP.PowerShell'

    # Step 4: Connect to SharePoint Tenant Admin URL.
    Write-Host "[02 | SPFx] Conectando ao SharePoint Admin ($($cfg.spoAdminUrl))..." -ForegroundColor Yellow
    Connect-PnPOnline -Url $cfg.spoAdminUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
    $pnpConnected = $true

    # Step 5: Verify or create Tenant App Catalog.
    $appCatalogUrl = Get-PnPTenantAppCatalogUrl -ErrorAction Stop
    if ([string]::IsNullOrWhiteSpace($appCatalogUrl)) {
        $desiredCatalogUrl = "https://$($cfg.spoHostname)$($cfg.appCatalogRelativePath)"
        $tzId = if ($cfg.timeZoneId) { [int]$cfg.timeZoneId } else { 13 }
        $ownerUpn = [string]$cfg.expectedAdminUpn
        $report.appCatalog.timeZoneId = $tzId

        if (Test-IsPlaceholderValue -Value $ownerUpn) {
            throw 'expectedAdminUpn valido e obrigatorio para criar o Tenant App Catalog automaticamente.'
        }

        if ($PSCmdlet.ShouldProcess($desiredCatalogUrl, "Registrar Tenant App Catalog (Owner: $ownerUpn, TimeZoneId: $tzId)")) {
            Write-Host "[02 | SPFx] Criando Tenant App Catalog em $desiredCatalogUrl..." -ForegroundColor Yellow
            Register-PnPAppCatalogSite -Url $desiredCatalogUrl -Owner $ownerUpn -TimeZoneId $tzId -ErrorAction Stop
            $report.appCatalog.createdNow = $true

            $deadline = [DateTime]::UtcNow.AddSeconds(300)
            $catalogReady = $false
            $currentConnUrl = $cfg.spoAdminUrl
            $polledUrl = $null
            $lastPollError = $null
            while ([DateTime]::UtcNow -lt $deadline) {
                Start-Sleep -Seconds 15
                try {
                    if ([string]::IsNullOrWhiteSpace($polledUrl)) {
                        if ($currentConnUrl -ne $cfg.spoAdminUrl) {
                            Connect-PnPOnline -Url $cfg.spoAdminUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
                            $currentConnUrl = $cfg.spoAdminUrl
                        }
                        $polledUrl = Get-PnPTenantAppCatalogUrl -ErrorAction Stop
                        Write-Host "[02 | SPFx] Aguardando provisionamento do App Catalog (URL='$polledUrl')..." -ForegroundColor Gray
                    }

                    if (-not [string]::IsNullOrWhiteSpace($polledUrl)) {
                        if ($currentConnUrl -ne $polledUrl) {
                            Connect-PnPOnline -Url $polledUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
                            $currentConnUrl = $polledUrl
                        }
                        # BaseTemplate 330 (AppCatalog) funciona em qualquer idioma do tenant (EN: 'Apps for SharePoint', PT: 'Aplicativos para SharePoint').
                        $catalogList = Get-PnPList -ErrorAction Stop | Where-Object { $_.BaseTemplate -eq 330 } | Select-Object -First 1
                        if ($null -ne $catalogList) {
                            $appCatalogUrl = $polledUrl
                            $catalogReady = $true
                            Write-Host "[02 | SPFx] Biblioteca do App Catalog confirmada: '$($catalogList.Title)' (BaseTemplate 330)." -ForegroundColor Green
                            break
                        }
                        $lastPollError = 'Biblioteca com BaseTemplate 330 ainda nao disponivel.'
                        Write-Host "[02 | SPFx] $lastPollError" -ForegroundColor Gray
                    }
                }
                catch {
                    $lastPollError = $_.Exception.Message
                    Write-Host "[02 | SPFx] Ainda provisionando App Catalog: $lastPollError" -ForegroundColor Gray
                }
            }

            if (-not $catalogReady) {
                throw "Tempo limite (300s) excedido aguardando o Tenant App Catalog e a biblioteca AppCatalog ficarem disponiveis. Ultimo status: $lastPollError"
            }
        }
        else {
            $appCatalogUrl = $desiredCatalogUrl
        }
    }

    $report.appCatalog.url = $appCatalogUrl
    Write-Host "[02 | SPFx] App Catalog pronto: $appCatalogUrl" -ForegroundColor Green

    # Step 6 & 7: Connect to App Catalog, upload and publish package idempotently.
    if ($PSCmdlet.ShouldProcess($resolvedPackagePath, "Fazer upload e publicar pacote SPFx no App Catalog ($appCatalogUrl)")) {
        Connect-PnPOnline -Url $appCatalogUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
        $pnpConnected = $true

        Write-Host "[02 | SPFx] Enviando pacote: $resolvedPackagePath" -ForegroundColor Cyan
        $app = Add-PnPApp -Path $resolvedPackagePath -Scope Tenant -Overwrite -ErrorAction Stop
        if ($null -eq $app -or [string]::IsNullOrWhiteSpace([string]$app.Id)) {
            throw 'Add-PnPApp nao retornou o Id (UniqueId) do pacote no Tenant App Catalog.'
        }

        Write-Host "[02 | SPFx] Publicando aplicativo (SkipFeatureDeployment): $($app.Id)" -ForegroundColor Cyan
        Publish-PnPApp -Identity $app.Id -SkipFeatureDeployment -Scope Tenant -ErrorAction Stop

        $appInfo = $app
        try {
            $refreshed = Get-PnPApp -Identity $app.Id -Scope Tenant -ErrorAction Stop
            if ($refreshed) { $appInfo = $refreshed }
        }
        catch {
            # Fallback to Add-PnPApp object.
        }

        $productIdValue = $null
        if ($null -ne $appInfo -and $appInfo.PSObject.Properties['ProductId'] -and -not [string]::IsNullOrWhiteSpace([string]$appInfo.ProductId)) {
            $productIdValue = ([string]$appInfo.ProductId).Trim().Trim('{}')
        }
        elseif ($null -ne $app -and $app.PSObject.Properties['ProductId'] -and -not [string]::IsNullOrWhiteSpace([string]$app.ProductId)) {
            $productIdValue = ([string]$app.ProductId).Trim().Trim('{}')
        }

        $report.deployedApp.appId = [string]$appInfo.Id
        $report.deployedApp.productId = $productIdValue
        $report.deployedApp.title = [string]$appInfo.Title
        $report.deployedApp.deployed = $appInfo.Deployed
        $report.deployedApp.appCatalogVersion = [string]$appInfo.AppCatalogVersion
        if ($appInfo.Deployed -eq $false) {
            $deployWarn = "Aplicativo '$($report.deployedApp.title)' ($($report.deployedApp.appId)) retornou Deployed=False apos Publish-PnPApp."
            $report.warnings.Add($deployWarn)
            Write-Warning $deployWarn
        }
        Write-Host "[02 | SPFx] Aplicativo publicado: $($report.deployedApp.title) | Id: $($report.deployedApp.appId) | ProductId: $($report.deployedApp.productId) | Versao: $($report.deployedApp.appCatalogVersion) | Deployed: $($report.deployedApp.deployed)" -ForegroundColor Green
    }

    # Step 8: Disconnect PnP cleanly before isolated Microsoft Graph step.
    # Separation of concerns: PnP manages SharePoint Online (App Catalog, upload, publish),
    # while the isolated Microsoft Graph subprocess deterministically enables the shared SPFx
    # Service Principal (08e18876-6177-487e-b8b5-cf950c1e598c) and merges oauth2PermissionGrants.
    # This avoids hanging interactive prompts from Enable-PnPTenantServicePrincipal when the
    # PnP Entra app only holds SharePoint scopes.
    $report.servicePrincipal.enableAttempted = $false
    $report.servicePrincipal.enableSucceeded = $false
    $report.servicePrincipal.enableNote = 'Gerenciado deterministicamente pelo subprocesso Microsoft Graph isolado (evita bloqueio interativo de Enable-PnPTenantServicePrincipal em apps PnP sem escopo Graph).'

    Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
    $pnpConnected = $false

    # Step 9: Permission approvals.
    if (-not $SkipPermissionApproval) {
        $report.permissions.pnpRequestsApproved = @()
        $report.permissions.pnpApprovalNote = 'Aprovacao direta executada via Microsoft Graph (oauth2PermissionGrants merge incremental).'

        # Deterministic incremental oauth2PermissionGrants merge via isolated Graph process.
        if ($PSCmdlet.ShouldProcess('SharePoint Online Web Client Extensibility', "Garantir scopes delegados no Microsoft Graph: $($targetGraphScopes -join ', ')")) {
            $tempGraphResult = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-graph-grant-" + [guid]::NewGuid().ToString('N') + '.json')
            try {
                Write-Host '[02 | SPFx] Garantindo permissoes delegadas do SPFx via subprocesso Microsoft Graph isolado...' -ForegroundColor Yellow
                $childEnv = @{
                    'PLACES_COMMON_MODULE' = $commonModulePath
                    'PLACES_TENANT_ID'     = [string]$cfg.tenantId
                    'PLACES_GRAPH_APP_ID'  = $graphAppId
                    'PLACES_SPFX_APP_ID'   = $spfxClientExtAppId
                    'PLACES_TARGET_SCOPES' = ($targetGraphScopes -join ' ')
                    'PLACES_RESULT_FILE'   = $tempGraphResult
                }

                $childCommand = @'
Import-Module -Name $env:PLACES_COMMON_MODULE -Force -ErrorAction Stop
Import-SmartModule -Name 'Microsoft.Graph.Authentication'

$tenantId = $env:PLACES_TENANT_ID
$graphAppId = $env:PLACES_GRAPH_APP_ID
$spfxAppId = $env:PLACES_SPFX_APP_ID
$targetScopes = @($env:PLACES_TARGET_SCOPES -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
$resultFile = $env:PLACES_RESULT_FILE

$connected = $false
try {
    Connect-MgGraph -TenantId $tenantId -Scopes @('Application.ReadWrite.All', 'DelegatedPermissionGrant.ReadWrite.All') -ContextScope Process -NoWelcome -ErrorAction Stop
    $connected = $true

    $graphSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'&`$select=id,appId,displayName" -OutputType HashTable -ErrorAction Stop
    $graphSpList = @()
    if ($graphSpResp -and $graphSpResp.ContainsKey('value') -and $null -ne $graphSpResp['value']) {
        $graphSpList = @($graphSpResp['value'] | Where-Object { $null -ne $_ })
    }
    if ($graphSpList.Count -eq 0) {
        throw "Service Principal do Microsoft Graph ($graphAppId) nao encontrado."
    }
    $graphSpId = [string]$graphSpList[0]['id']

    $spfxSpResp = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$spfxAppId'&`$select=id,appId,displayName,accountEnabled" -OutputType HashTable -ErrorAction Stop
    $spfxSpList = @()
    if ($spfxSpResp -and $spfxSpResp.ContainsKey('value') -and $null -ne $spfxSpResp['value']) {
        $spfxSpList = @($spfxSpResp['value'] | Where-Object { $null -ne $_ })
    }
    $spfxCreated = $false
    $spfxEnabledUpdated = $false
    if ($spfxSpList.Count -eq 0) {
        $createBody = @{ appId = $spfxAppId; accountEnabled = $true } | ConvertTo-Json -Compress
        $spfxSp = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/servicePrincipals' -ContentType 'application/json' -Body $createBody -OutputType HashTable -ErrorAction Stop
        $spfxSpId = [string]$spfxSp['id']
        $spfxCreated = $true
    }
    else {
        $spfxSpId = [string]$spfxSpList[0]['id']
        if ($spfxSpList[0]['accountEnabled'] -eq $false) {
            $enableBody = @{ accountEnabled = $true } | ConvertTo-Json -Compress
            $null = Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$spfxSpId" -ContentType 'application/json' -Body $enableBody -OutputType HashTable -ErrorAction Stop
            $spfxEnabledUpdated = $true
        }
    }

    $grantUri = "https://graph.microsoft.com/v1.0/oauth2PermissionGrants?`$filter=clientId eq '$spfxSpId' and resourceId eq '$graphSpId'"
    $grantResp = Invoke-MgGraphRequest -Method GET -Uri $grantUri -OutputType HashTable -ErrorAction Stop
    $grantValues = @()
    if ($grantResp -and $grantResp.ContainsKey('value') -and $null -ne $grantResp['value']) {
        $grantValues = @($grantResp['value'])
    }
    $allPrincipalsGrant = $grantValues | Where-Object { $null -ne $_ -and $_['consentType'] -eq 'AllPrincipals' } | Select-Object -First 1

    $action = 'unchanged'
    $grantId = $null
    $previousScopes = @()
    $desiredScopes = New-Object 'System.Collections.Generic.List[string]'
    $seenScopes = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    if ($allPrincipalsGrant) {
        $grantId = [string]$allPrincipalsGrant['id']
        $existingRaw = [string]$allPrincipalsGrant['scope']
        $previousScopes = @($existingRaw -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        foreach ($s in $previousScopes) {
            if ($seenScopes.Add($s)) {
                $desiredScopes.Add($s)
            }
        }

        $addedScopes = New-Object 'System.Collections.Generic.List[string]'
        foreach ($t in $targetScopes) {
            if ($seenScopes.Add($t)) {
                $desiredScopes.Add($t)
                $addedScopes.Add($t)
            }
        }

        if ($addedScopes.Count -gt 0) {
            $mergedScope = ($desiredScopes.ToArray() -join ' ')
            $patchBody = @{ scope = $mergedScope } | ConvertTo-Json -Compress
            $null = Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/$grantId" -ContentType 'application/json' -Body $patchBody -OutputType HashTable -ErrorAction Stop
            $action = 'patched'
        }
    }
    else {
        foreach ($t in $targetScopes) {
            if ($seenScopes.Add($t)) {
                $desiredScopes.Add($t)
            }
        }
        $postBody = @{
            clientId    = $spfxSpId
            consentType = 'AllPrincipals'
            resourceId  = $graphSpId
            scope       = ($desiredScopes.ToArray() -join ' ')
        } | ConvertTo-Json -Compress
        $createdGrant = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants' -ContentType 'application/json' -Body $postBody -OutputType HashTable -ErrorAction Stop
        $grantId = [string]$createdGrant['id']
        $action = 'created'
    }

    # Re-read grant to verify deterministic state.
    $verifiedGrant = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/$grantId" -OutputType HashTable -ErrorAction Stop
    $verifiedScopes = @([string]$verifiedGrant['scope'] -split '\s+' | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $missingAfterVerify = @($targetScopes | Where-Object { $verifiedScopes -notcontains $_ })

    if ($missingAfterVerify.Count -gt 0) {
        throw "Verificacao pos-grant falhou; escopos ausentes: $($missingAfterVerify -join ', ')"
    }

    $resultPayload = [ordered]@{
        ok                       = $true
        action                   = $action
        graphServicePrincipalId  = $graphSpId
        spfxServicePrincipalId   = $spfxSpId
        spfxServicePrincipalCreated = $spfxCreated
        spfxServicePrincipalEnabledUpdated = $spfxEnabledUpdated
        grantId                  = $grantId
        consentType              = [string]$verifiedGrant['consentType']
        previousScopes           = $previousScopes
        verifiedScopes           = $verifiedScopes
        missingTargetScopes      = $missingAfterVerify
    }

    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($resultFile, ($resultPayload | ConvertTo-Json -Depth 6), $utf8NoBom)
}
finally {
    if ($connected) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
}
'@

                Invoke-IsolatedPwshScript -Command $childCommand -EnvironmentVariables $childEnv

                if (-not (Test-Path -LiteralPath $tempGraphResult -PathType Leaf)) {
                    throw 'Subprocesso Microsoft Graph nao retornou o arquivo de resultado da concessao.'
                }

                $grantResult = Get-Content -LiteralPath $tempGraphResult -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
                $report.permissions.graphDeterministicGrant = $grantResult
                Write-Host "[02 | SPFx] Grant Graph validado ($($grantResult.action)) | Scopes: $($grantResult.verifiedScopes -join ' ')" -ForegroundColor Green
            }
            finally {
                if (Test-Path -LiteralPath $tempGraphResult -PathType Leaf) {
                    Remove-Item -LiteralPath $tempGraphResult -Force -ErrorAction SilentlyContinue
                }
            }
        }
        else {
            $report.permissions.graphDeterministicGrant = [ordered]@{
                skippedDueToWhatIf = $true
            }
        }
    }

    $report.success = $true
    Write-Host '[02 | SPFx] Deploy SPFx e configuracao de permissoes concluidos com sucesso.' -ForegroundColor Green
}
catch {
    $exitCode = 1
    $errMsg = $_.Exception.Message
    $report.errors.Add($errMsg)
    Write-Error "[02 | SPFx] Erro bloqueante: $errMsg" -ErrorAction Continue
}
finally {
    if ($pnpConnected) {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
    }
    $report.completedAtUtc = [DateTime]::UtcNow.ToString('o')
    $logPath = Write-SanitizedDeployLog -FileName 'deploy-02-spfx-package.json' -Data $report
    Write-Host "[02 | SPFx] Relatorio sanitizado salvo em: $logPath" -ForegroundColor Gray
}

exit $exitCode
