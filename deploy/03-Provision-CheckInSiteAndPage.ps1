<#
.SYNOPSIS
    Provisions the SharePoint Online Communication Site, grants optional read
    access to all internal users, verifies SPFx web part availability, creates
    or updates the modern check-in page, and publishes it.
.DESCRIPTION
    Phase 03 of the multi-tenant deployment pipeline. Imports ONLY
    PnP.PowerShell (never Microsoft.Graph.Authentication in the same process)
    to avoid MSAL assembly conflicts. Never prints or writes tokens or secrets.
.EXAMPLE
    pwsh -NoProfile -File .\deploy\03-Provision-CheckInSiteAndPage.ps1 -ConfigPath .\config\deploy.local.json
.EXAMPLE
    pwsh -NoProfile -File .\deploy\03-Provision-CheckInSiteAndPage.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/CheckIn" -DefaultPlaceId "11111111-1111-4111-8111-111111111111"
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath,
    [string]$SiteUrl,
    [string]$SiteTitle,
    [int]$Lcid = 0,
    [string]$PageName,
    [string]$DefaultPlaceId,
    [Nullable[bool]]$GrantAllInternalUsersRead = $null
)

$ErrorActionPreference = 'Stop'

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'PlacesDeploy.Common.psm1'
Import-Module -Name $commonModulePath -Force -ErrorAction Stop
Assert-PowerShell7

$solutionId = '9443f634-319b-4144-abc3-e2add5857da2'
$webPartId  = '91e8db6f-8b76-4fd9-a24d-1ea8b8419c2c'
$placesPortalUrl = 'https://places.cloud.microsoft'

$report = [ordered]@{
    script             = '03-Provision-CheckInSiteAndPage.ps1'
    startedAtUtc       = [DateTime]::UtcNow.ToString('o')
    completedAtUtc     = $null
    success            = $false
    tenantId           = $null
    spoAdminUrl        = $null
    targetSiteUrl      = $null
    finalPageUrl       = $null
    site               = [ordered]@{
        existedAlready = $false
        createdNow     = $false
        title          = $null
        lcid           = $null
        waitSeconds    = 0
    }
    internalUsersGrant = [ordered]@{
        requested      = $false
        claim          = $null
        visitorGroup   = $null
        alreadyPresent = $false
        grantedNow     = $false
        note           = $null
    }
    component          = [ordered]@{
        solutionId         = $solutionId
        webPartId          = $webPartId
        available          = $false
        installAttempted   = $false
        discoveryCmdlet    = $null
        pollAttempts       = 0
    }
    page               = [ordered]@{
        pageBaseName    = $null
        pageFileName    = $null
        layoutUsed      = $null
        createdNow      = $false
        webPartAction   = $null
        defaultPlaceId  = $null
        published       = $false
    }
    warnings           = New-Object 'System.Collections.Generic.List[string]'
    errors             = New-Object 'System.Collections.Generic.List[string]'
}

function Get-ConfigValue {
    param(
        [Parameter(Mandatory)]$Config,
        [Parameter(Mandatory)][string]$Name,
        $Default = $null
    )
    $prop = $Config.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) {
        return $Default
    }
    return $prop.Value
}

function Find-SpfxPageComponent {
    param(
        [Parameter(Mandatory)][string]$WebPartId,
        [Parameter(Mandatory)][string]$PageFileName
    )

    $normalizedTarget = $WebPartId.Trim().Trim('{}')

    $availCmd = Get-Command -Name 'Get-PnPAvailablePageComponents' -ErrorAction SilentlyContinue
    if ($availCmd) {
        $items = @(Get-PnPAvailablePageComponents -Page $PageFileName -ErrorAction SilentlyContinue)
        $match = $items | Where-Object {
            (([string]$_.Id).Trim().Trim('{}') -ieq $normalizedTarget) -or
            (([string]$_.ComponentId).Trim().Trim('{}') -ieq $normalizedTarget) -or
            ([string]$_.Manifest -match [regex]::Escape($normalizedTarget))
        } | Select-Object -First 1
        return [PSCustomObject]@{
            Found  = ($null -ne $match)
            Cmdlet = 'Get-PnPAvailablePageComponents'
            Item   = $match
        }
    }

    $legacyCmd = Get-Command -Name 'Get-PnPPageComponent' -ErrorAction SilentlyContinue
    if ($legacyCmd -and $legacyCmd.Parameters.ContainsKey('ListAvailable')) {
        $items = @(Get-PnPPageComponent -Page $PageFileName -ListAvailable -ErrorAction SilentlyContinue)
        $match = $items | Where-Object {
            (([string]$_.Id).Trim().Trim('{}') -ieq $normalizedTarget) -or
            (([string]$_.ComponentId).Trim().Trim('{}') -ieq $normalizedTarget) -or
            ([string]$_.Manifest -match [regex]::Escape($normalizedTarget))
        } | Select-Object -First 1
        return [PSCustomObject]@{
            Found  = ($null -ne $match)
            Cmdlet = 'Get-PnPPageComponent -ListAvailable'
            Item   = $match
        }
    }

    throw 'Nenhum cmdlet compativel encontrado para listar componentes disponiveis da pagina (Get-PnPAvailablePageComponents / Get-PnPPageComponent -ListAvailable).'
}

function Test-PropertyValueTrue {
    param($Value, [bool]$Default = $true)
    if ($null -eq $Value) { return $Default }
    if ($Value -is [bool]) { return $Value }
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return $Default }
    return ($text -match '^(?i)(true|1|yes|sim)$')
}

$exitCode = 0
$pnpConnected = $false

try {
    $overrides = @{}
    if (-not [string]::IsNullOrWhiteSpace($SiteTitle)) { $overrides['siteTitle'] = $SiteTitle }
    if (-not [string]::IsNullOrWhiteSpace($PageName)) { $overrides['pageName'] = $PageName }
    if (-not [string]::IsNullOrWhiteSpace($DefaultPlaceId)) { $overrides['defaultPlaceId'] = $DefaultPlaceId }

    $cfg = Read-DeployConfig -ConfigPath $ConfigPath -Overrides $overrides -RequiredFields @('tenantId', 'spoHostname', 'spoAdminUrl', 'pnpClientId')
    $report.tenantId = [string]$cfg.tenantId
    $report.spoAdminUrl = [string]$cfg.spoAdminUrl

    # Resolve targetSiteUrl from override or config.
    if (-not [string]::IsNullOrWhiteSpace($SiteUrl)) {
        $targetSiteUrl = $SiteUrl.Trim().TrimEnd('/')
    }
    else {
        $siteRelPath = [string](Get-ConfigValue -Config $cfg -Name 'siteRelativePath' -Default '/sites/CheckIn')
        if (-not $siteRelPath.StartsWith('/')) { $siteRelPath = "/$siteRelPath" }
        $siteRelPath = $siteRelPath.TrimEnd('/')
        $targetSiteUrl = "https://$($cfg.spoHostname)$siteRelPath"
    }

    $siteUri = [uri]$targetSiteUrl
    if ($siteUri.Scheme -ne 'https') {
        throw "targetSiteUrl precisa usar HTTPS: $targetSiteUrl"
    }

    $effectiveSiteTitle = if (-not [string]::IsNullOrWhiteSpace($SiteTitle)) {
        $SiteTitle.Trim()
    }
    else {
        [string](Get-ConfigValue -Config $cfg -Name 'siteTitle' -Default 'Microsoft Places Check-In')
    }

    $effectiveLcid = if ($Lcid -gt 0) {
        $Lcid
    }
    else {
        $cfgLcid = Get-ConfigValue -Config $cfg -Name 'siteLcid' -Default 1046
        if ([int]$cfgLcid -gt 0) { [int]$cfgLcid } else { 1046 }
    }

    $effectivePageName = if (-not [string]::IsNullOrWhiteSpace($PageName)) {
        $PageName.Trim()
    }
    else {
        [string](Get-ConfigValue -Config $cfg -Name 'pageName' -Default 'checkin.aspx')
    }

    $pageBaseName = ($effectivePageName -replace '\.aspx$', '').Trim()
    if ([string]::IsNullOrWhiteSpace($pageBaseName)) {
        throw "pageName invalido: '$effectivePageName'"
    }
    $pageFileName = "$pageBaseName.aspx"

    $effectiveDefaultPlaceId = if ($PSBoundParameters.ContainsKey('DefaultPlaceId')) {
        [string]$DefaultPlaceId
    }
    else {
        [string](Get-ConfigValue -Config $cfg -Name 'defaultPlaceId' -Default '')
    }
    $effectiveDefaultPlaceId = $effectiveDefaultPlaceId.Trim()
    if (-not [string]::IsNullOrWhiteSpace($effectiveDefaultPlaceId)) {
        $parsedPlaceGuid = [guid]::Empty
        if (-not [guid]::TryParse($effectiveDefaultPlaceId, [ref]$parsedPlaceGuid) -or $parsedPlaceGuid -eq [guid]::Empty) {
            throw "defaultPlaceId invalido (precisa ser UUID valido e nao nulo): '$effectiveDefaultPlaceId'"
        }
        $effectiveDefaultPlaceId = $parsedPlaceGuid.ToString()
    }

    $grantAllInternal = if ($null -ne $GrantAllInternalUsersRead) {
        [bool]$GrantAllInternalUsersRead
    }
    else {
        Test-PropertyValueTrue -Value (Get-ConfigValue -Config $cfg -Name 'grantAllInternalUsersRead' -Default $true) -Default $true
    }

    $report.targetSiteUrl = $targetSiteUrl
    $report.site.title = $effectiveSiteTitle
    $report.site.lcid = $effectiveLcid
    $report.page.pageBaseName = $pageBaseName
    $report.page.pageFileName = $pageFileName
    $report.page.defaultPlaceId = $effectiveDefaultPlaceId
    $report.internalUsersGrant.requested = $grantAllInternal

    Write-Host "[03 | Site & Page] Alvo: $targetSiteUrl | Pagina: $pageFileName | LCID: $effectiveLcid" -ForegroundColor Cyan

    if ($WhatIfPreference) {
        $whatIfClaim = "c:0-.f|rolemanager|spo-grid-all-users/$($cfg.tenantId)"
        Write-Host "[03 | Site & Page] [WhatIf] Conexao interativa ao SharePoint Admin Center ($($cfg.spoAdminUrl)) e ao site ($targetSiteUrl) ignorada." -ForegroundColor Yellow
        [void]$PSCmdlet.ShouldProcess($targetSiteUrl, "Garantir Communication Site '$effectiveSiteTitle' (LCID $effectiveLcid)")
        if ($grantAllInternal) {
            [void]$PSCmdlet.ShouldProcess($targetSiteUrl, "Conceder leitura para usuarios internos ($whatIfClaim)")
        }
        [void]$PSCmdlet.ShouldProcess($pageFileName, "Garantir pagina moderna '$effectiveSiteTitle' (preferencia SingleWebPartAppPage, fallback Article)")
        [void]$PSCmdlet.ShouldProcess($webPartId, "Verificar disponibilidade do componente SPFx (solucao $solutionId) e adicionar/atualizar propriedades via -PropertiesJson")
        [void]$PSCmdlet.ShouldProcess($pageFileName, "Publicar pagina '$effectiveSiteTitle' (Set-PnPPage -Title -Publish)")
        $report.page.webPartAction = 'whatif-skipped'
        $report.finalPageUrl = "$targetSiteUrl/SitePages/$pageFileName"
        $report.warnings.Add('Execucao em modo -WhatIf: nenhuma conexao ou alteracao no SharePoint Online foi realizada.')
        $report.success = $true
        return
    }

    # Import ONLY PnP.PowerShell in this process.
    Import-SmartModule -Name 'PnP.PowerShell'

    Write-Host "[03 | Site & Page] Conectando ao SharePoint Admin Center: $($cfg.spoAdminUrl)" -ForegroundColor Yellow
    Connect-PnPOnline -Url $cfg.spoAdminUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
    $pnpConnected = $true

    # Step 6: Ensure Communication Site exists (and is not in recycle bin).
    $existingSite = Get-PnPTenantSite -Identity $targetSiteUrl -ErrorAction SilentlyContinue
    if ($null -ne $existingSite) {
        $report.site.existedAlready = $true
        Write-Host "[03 | Site & Page] Site ja existe: $targetSiteUrl" -ForegroundColor Green
    }
    else {
        $deletedSite = Get-PnPTenantDeletedSite -Identity $targetSiteUrl -ErrorAction SilentlyContinue
        if ($null -ne $deletedSite) {
            throw "O site '$targetSiteUrl' encontra-se na lixeira de sites do SharePoint. Restaure-o ou remova-o definitivamente (Remove-PnPTenantDeletedSite) antes de executar este script novamente."
        }

        if ($PSCmdlet.ShouldProcess($targetSiteUrl, "Criar Communication Site '$effectiveSiteTitle' (LCID $effectiveLcid)")) {
            Write-Host "[03 | Site & Page] Criando Communication Site: $targetSiteUrl..." -ForegroundColor Yellow
            $newSiteParams = @{
                Type        = 'CommunicationSite'
                Title       = $effectiveSiteTitle
                Url         = $targetSiteUrl
                Lcid        = $effectiveLcid
                ErrorAction = 'Stop'
            }
            $newSiteCmd = Get-Command -Name 'New-PnPSite' -ErrorAction Stop
            if ($newSiteCmd.Parameters.ContainsKey('Wait')) {
                $newSiteParams['Wait'] = $true
            }
            New-PnPSite @newSiteParams | Out-Null
            $report.site.createdNow = $true

            # Poll until site is visible in tenant sites (up to 180s).
            $maxWaitSec = 180
            $elapsedSec = 0
            $intervalSec = 10
            $siteReady = $false
            while ($elapsedSec -le $maxWaitSec) {
                $checkSite = Get-PnPTenantSite -Identity $targetSiteUrl -ErrorAction SilentlyContinue
                if ($null -ne $checkSite) {
                    $siteReady = $true
                    break
                }
                Write-Host "[03 | Site & Page] Aguardando provisionamento do site... (${elapsedSec}s/${maxWaitSec}s)" -ForegroundColor Gray
                Start-Sleep -Seconds $intervalSec
                $elapsedSec += $intervalSec
            }
            $report.site.waitSeconds = $elapsedSec

            if (-not $siteReady) {
                throw "Tempo esgotado (${maxWaitSec}s) aguardando disponibilidade do site '$targetSiteUrl'."
            }
            Write-Host "[03 | Site & Page] Site provisionado com sucesso: $targetSiteUrl" -ForegroundColor Green
        }
        else {
            Write-Host "[03 | Site & Page] WhatIf ativo: etapas de conexao ao site, permissoes e pagina serao simuladas/puladas." -ForegroundColor Yellow
            $report.success = $true
            $report.finalPageUrl = "$targetSiteUrl/SitePages/$pageFileName"
            return
        }
    }

    # Step 7: Connect to target site.
    Write-Host "[03 | Site & Page] Conectando ao site: $targetSiteUrl" -ForegroundColor Yellow
    Connect-PnPOnline -Url $targetSiteUrl -Interactive -ClientId $cfg.pnpClientId -Tenant $cfg.tenantId -ErrorAction Stop
    $pnpConnected = $true

    # Step 8: Optionally grant Read access to "Everyone except external users".
    if ($grantAllInternal) {
        $claim = "c:0-.f|rolemanager|spo-grid-all-users/$($cfg.tenantId)"
        $report.internalUsersGrant.claim = $claim

        if ($PSCmdlet.ShouldProcess($targetSiteUrl, "Conceder leitura para usuarios internos ($claim)")) {
            try {
                $visitorGroup = Get-PnPGroup -AssociatedVisitorGroup -ErrorAction Stop
                $report.internalUsersGrant.visitorGroup = [string]$visitorGroup.Title

                $existingMembers = @(Get-PnPGroupMember -Group $visitorGroup.Id -ErrorAction SilentlyContinue)
                $alreadyMember = $existingMembers | Where-Object {
                    ([string]$_.LoginName -ieq $claim) -or
                    ([string]$_.LoginName -match '(?i)spo-grid-all-users')
                } | Select-Object -First 1

                if ($null -ne $alreadyMember) {
                    $report.internalUsersGrant.alreadyPresent = $true
                    $report.internalUsersGrant.note = "Grupo '$($visitorGroup.Title)' ja inclui o claim de usuarios internos."
                    Write-Host "[03 | Site & Page] Leitura interna ja configurada em '$($visitorGroup.Title)'." -ForegroundColor Green
                }
                else {
                    Add-PnPGroupMember -Group $visitorGroup.Id -LoginName $claim -ErrorAction Stop | Out-Null
                    $report.internalUsersGrant.grantedNow = $true
                    $report.internalUsersGrant.note = "Claim adicionado ao grupo '$($visitorGroup.Title)'."
                    Write-Host "[03 | Site & Page] Leitura interna concedida em '$($visitorGroup.Title)'." -ForegroundColor Green
                }
            }
            catch {
                $grantWarn = "Nao foi possivel adicionar automaticamente o claim 'Everyone except external users' ($claim): $($_.Exception.Message). Verifique o grupo de visitantes manualmente se necessario."
                $report.internalUsersGrant.note = $grantWarn
                $report.warnings.Add($grantWarn)
                Write-Warning $grantWarn
            }
        }
    }
    else {
        $report.internalUsersGrant.note = 'Desabilitado por configuracao ou parametro (-GrantAllInternalUsersRead:$false).'
    }

    # Step 9: Ensure modern page exists before querying Get-PnPAvailablePageComponents (PnP 3.4.1 requires -Page).
    $page = Get-PnPPage -Identity $pageFileName -ErrorAction SilentlyContinue
    if ($null -eq $page) {
        if ($PSCmdlet.ShouldProcess($pageFileName, "Criar pagina moderna '$effectiveSiteTitle'")) {
            $addPageCmd = Get-Command -Name 'Add-PnPPage' -ErrorAction Stop
            $supportsTitleOnAdd = $addPageCmd.Parameters.ContainsKey('Title')

            $created = $false
            try {
                $primaryParams = @{
                    Name        = $pageBaseName
                    LayoutType  = 'SingleWebPartAppPage'
                    ErrorAction = 'Stop'
                }
                if ($supportsTitleOnAdd) {
                    $primaryParams['Title'] = $effectiveSiteTitle
                }
                Add-PnPPage @primaryParams | Out-Null
                $report.page.layoutUsed = 'SingleWebPartAppPage'
                $created = $true
            }
            catch {
                $fallbackWarn = "Layout SingleWebPartAppPage falhou ($($_.Exception.Message)). Aplicando fallback Article/NoImage."
                $report.warnings.Add($fallbackWarn)
                Write-Warning $fallbackWarn
            }

            if (-not $created) {
                $fallbackParams = @{
                    Name             = $pageBaseName
                    LayoutType       = 'Article'
                    HeaderLayoutType = 'NoImage'
                    CommentsEnabled  = $false
                    ErrorAction      = 'Stop'
                }
                if ($supportsTitleOnAdd) {
                    $fallbackParams['Title'] = $effectiveSiteTitle
                }
                Add-PnPPage @fallbackParams | Out-Null
                $report.page.layoutUsed = 'Article'
            }

            $report.page.createdNow = $true
            $page = Get-PnPPage -Identity $pageFileName -ErrorAction Stop
            Write-Host "[03 | Site & Page] Pagina criada ($($report.page.layoutUsed)): $pageFileName" -ForegroundColor Green
        }
        else {
            Write-Host "[03 | Site & Page] WhatIf ativo: criacao e publicacao da pagina '$pageFileName' ignoradas." -ForegroundColor Yellow
            $report.success = $true
            $report.finalPageUrl = "$targetSiteUrl/SitePages/$pageFileName"
            return
        }
    }
    else {
        $report.page.layoutUsed = [string]$page.LayoutType
        Write-Host "[03 | Site & Page] Pagina existente encontrada: $pageFileName (Layout: $($report.page.layoutUsed))" -ForegroundColor Green
    }

    # Step 10: Wait for SPFx component availability (polling up to 180s).
    $maxCompWaitSec = 180
    $compIntervalSec = 10
    $compElapsedSec = 0
    $compFound = $false
    $matchedComponent = $null

    while ($compElapsedSec -le $maxCompWaitSec) {
        $report.component.pollAttempts++
        $check = Find-SpfxPageComponent -WebPartId $webPartId -PageFileName $pageFileName
        $report.component.discoveryCmdlet = $check.Cmdlet

        if ($check.Found) {
            $compFound = $true
            $matchedComponent = $check.Item
            $report.component.available = $true
            Write-Host "[03 | Site & Page] Componente SPFx disponivel ($webPartId | Nome: '$($matchedComponent.Name)') via $($check.Cmdlet)." -ForegroundColor Green
            break
        }

        if ($report.component.pollAttempts -eq 1 -and -not $report.component.installAttempted) {
            $report.component.installAttempted = $true
            try {
                $tenantApp = @(Get-PnPApp -Scope Tenant -ErrorAction SilentlyContinue) | Where-Object {
                    ([string]$_.Title -ieq 'places-qr-checkin-client-side-solution') -or
                    (([string]$_.ProductId).Trim().Trim('{}') -ieq $solutionId)
                } | Select-Object -First 1
                $installTargetId = if ($tenantApp -and $tenantApp.Id) { [string]$tenantApp.Id } else { $solutionId }
                if ($PSCmdlet.ShouldProcess($installTargetId, "Instalar app SPFx no site '$targetSiteUrl'")) {
                    Write-Host "[03 | Site & Page] Componente nao listado na 1a tentativa; tentando Install-PnPApp ($installTargetId)..." -ForegroundColor Yellow
                    Install-PnPApp -Identity $installTargetId -Scope Tenant -ErrorAction SilentlyContinue | Out-Null
                }
            }
            catch {
                $installWarn = "Install-PnPApp retornou aviso: $($_.Exception.Message)"
                $report.warnings.Add($installWarn)
                Write-Warning $installWarn
            }
        }

        if ($compElapsedSec -ge $maxCompWaitSec) {
            break
        }

        Write-Host "[03 | Site & Page] Aguardando disponibilidade da web part SPFx... (${compElapsedSec}s/${maxCompWaitSec}s)" -ForegroundColor Gray
        Start-Sleep -Seconds $compIntervalSec
        $compElapsedSec += $compIntervalSec
    }

    if (-not $compFound) {
        throw "Componente SPFx '$webPartId' (solucao '$solutionId') nao ficou disponivel na pagina '$pageFileName' apos ${maxCompWaitSec}s. Verifique se o pacote foi publicado e implantado no App Catalog (script 02)."
    }

    # Step 11: Add or update web part on the page and publish.
    $page = Get-PnPPage -Identity $pageFileName -ErrorAction Stop
    $normalizedWpId = $webPartId.Trim().Trim('{}')
    $existingWp = @($page.Controls) | Where-Object {
        $ctrl = $_
        $wpIdVal = if ($ctrl.PSObject.Properties['WebPartId']) { [string]$ctrl.WebPartId } else { '' }
        $ctrlIdVal = if ($ctrl.PSObject.Properties['ControlId']) { [string]$ctrl.ControlId } else { '' }
        $compIdVal = if ($ctrl.PSObject.Properties['ClientSideComponentId']) { [string]$ctrl.ClientSideComponentId } else { '' }
        ($wpIdVal.Trim().Trim('{}') -ieq $normalizedWpId) -or
        ($ctrlIdVal.Trim().Trim('{}') -ieq $normalizedWpId) -or
        ($compIdVal.Trim().Trim('{}') -ieq $normalizedWpId)
    } | Select-Object -First 1

    $propsTable = @{
        defaultPlaceId  = $effectiveDefaultPlaceId
        placesPortalUrl = $placesPortalUrl
    }
    $propsJson = $propsTable | ConvertTo-Json -Compress

    if ($null -eq $existingWp) {
        if ($PSCmdlet.ShouldProcess($pageFileName, "Adicionar web part SPFx ($webPartId)")) {
            $addWpCmd = Get-Command -Name 'Add-PnPPageWebPart' -ErrorAction Stop
            # Prefer exact Name/Component object returned by SharePoint to avoid brace formatting issues.
            $componentSelector = if ($matchedComponent -and -not [string]::IsNullOrWhiteSpace([string]$matchedComponent.Name)) {
                [string]$matchedComponent.Name
            }
            else {
                $webPartId
            }
            $wpParams = @{
                Page        = $pageFileName
                Component   = $componentSelector
                ErrorAction = 'Stop'
            }

            if ($addWpCmd.Parameters.ContainsKey('WebPartProperties')) {
                $wpParams['WebPartProperties'] = $propsTable
            }
            elseif ($addWpCmd.Parameters.ContainsKey('PropertiesJson')) {
                $wpParams['PropertiesJson'] = $propsJson
            }

            try {
                Add-PnPPageWebPart @wpParams | Out-Null
            }
            catch {
                # Fallback in case PropertyBagPipeBind expects JSON string instead of hashtable.
                if ($wpParams.ContainsKey('WebPartProperties')) {
                    $wpParams['WebPartProperties'] = $propsJson
                    Add-PnPPageWebPart @wpParams | Out-Null
                }
                else {
                    throw
                }
            }

            $report.page.webPartAction = 'added'
            Write-Host "[03 | Site & Page] Web part SPFx adicionada a pagina '$pageFileName'." -ForegroundColor Green
        }
    }
    else {
        # Merge existing PropertiesJson so other SPFx properties are preserved during idempotent re-runs.
        $mergedProps = [ordered]@{}
        $existingPropsRaw = if ($existingWp.PSObject.Properties['PropertiesJson']) { [string]$existingWp.PropertiesJson } else { '' }
        if (-not [string]::IsNullOrWhiteSpace($existingPropsRaw)) {
            try {
                $parsedExisting = $existingPropsRaw | ConvertFrom-Json -ErrorAction Stop
                if ($parsedExisting -is [pscustomobject]) {
                    foreach ($p in $parsedExisting.PSObject.Properties) {
                        $mergedProps[[string]$p.Name] = $p.Value
                    }
                }
            }
            catch {
                $parseWarn = "Nao foi possivel interpretar PropertiesJson existente da web part; gravando propriedades canonicas."
                $report.warnings.Add($parseWarn)
                Write-Warning $parseWarn
            }
        }

        $currentDefaultPlaceId = if ($mergedProps.Contains('defaultPlaceId')) { [string]$mergedProps['defaultPlaceId'] } else { '' }
        $currentPortalUrl = if ($mergedProps.Contains('placesPortalUrl')) { [string]$mergedProps['placesPortalUrl'] } else { '' }

        $needsUpdate = $false
        if (-not [string]::IsNullOrWhiteSpace($effectiveDefaultPlaceId) -and ($currentDefaultPlaceId -ine $effectiveDefaultPlaceId)) {
            $mergedProps['defaultPlaceId'] = $effectiveDefaultPlaceId
            $needsUpdate = $true
        }
        elseif (-not $mergedProps.Contains('defaultPlaceId') -and -not [string]::IsNullOrWhiteSpace($effectiveDefaultPlaceId)) {
            $mergedProps['defaultPlaceId'] = $effectiveDefaultPlaceId
            $needsUpdate = $true
        }

        if ($currentPortalUrl -ine $placesPortalUrl) {
            $mergedProps['placesPortalUrl'] = $placesPortalUrl
            $needsUpdate = $true
        }

        $wpIdentity = if ($existingWp.PSObject.Properties['InstanceId'] -and -not [string]::IsNullOrWhiteSpace([string]$existingWp.InstanceId)) {
            [string]$existingWp.InstanceId
        }
        elseif ($existingWp.PSObject.Properties['Title'] -and -not [string]::IsNullOrWhiteSpace([string]$existingWp.Title)) {
            [string]$existingWp.Title
        }
        else {
            throw "Web part existente ($webPartId) na pagina '$pageFileName' nao possui InstanceId nem Title para atualizacao."
        }

        if ($needsUpdate) {
            $mergedPropsJson = $mergedProps | ConvertTo-Json -Compress -Depth 10
            if ($PSCmdlet.ShouldProcess($pageFileName, "Atualizar propriedades da web part existente ($wpIdentity)")) {
                # PnP.PowerShell 3.4.1 Set-PnPPageWebPart supports: -Page, -Identity, -PropertiesJson, -Title (internal only), -Connection.
                # It does NOT support -WebPartProperties or -Publish; publishing happens below via Set-PnPPage -Publish.
                $setWpCmd = Get-Command -Name 'Set-PnPPageWebPart' -ErrorAction Stop
                $setParams = @{
                    Page        = $pageFileName
                    Identity    = $wpIdentity
                    ErrorAction = 'Stop'
                }
                if ($setWpCmd.Parameters.ContainsKey('PropertiesJson')) {
                    $setParams['PropertiesJson'] = $mergedPropsJson
                }
                elseif ($setWpCmd.Parameters.ContainsKey('WebPartProperties')) {
                    $setParams['WebPartProperties'] = $mergedProps
                }
                else {
                    throw 'Set-PnPPageWebPart nao expoe parametro PropertiesJson nem WebPartProperties nesta versao do PnP.PowerShell.'
                }
                Set-PnPPageWebPart @setParams | Out-Null
                $report.page.webPartAction = 'updated'
                $updatedPlaceDesc = if ($mergedProps.Contains('defaultPlaceId')) { [string]$mergedProps['defaultPlaceId'] } else { '' }
                Write-Host "[03 | Site & Page] Propriedades da web part atualizadas (defaultPlaceId='$updatedPlaceDesc', placesPortalUrl='$placesPortalUrl')." -ForegroundColor Green
            }
        }
        else {
            $report.page.webPartAction = 'kept-existing'
            Write-Host "[03 | Site & Page] Web part ja presente na pagina com propriedades atualizadas; mantendo configuracao existente." -ForegroundColor Green
        }
    }

    if ($PSCmdlet.ShouldProcess($pageFileName, "Publicar pagina '$effectiveSiteTitle'")) {
        try {
            Set-PnPPage -Identity $pageFileName -Title $effectiveSiteTitle -Publish -ErrorAction Stop | Out-Null
        }
        catch {
            $titleWarn = "Set-PnPPage com -Title falhou ($($_.Exception.Message)); publicando pagina sem alterar titulo."
            $report.warnings.Add($titleWarn)
            Write-Warning $titleWarn
            Set-PnPPage -Identity $pageFileName -Publish -ErrorAction Stop | Out-Null
        }
        $report.page.published = $true
        Write-Host "[03 | Site & Page] Pagina publicada com sucesso." -ForegroundColor Green
    }

    $finalPageUrl = "$targetSiteUrl/SitePages/$pageFileName"
    $report.finalPageUrl = $finalPageUrl
    $report.success = $true

    Write-Host "[03 | Site & Page] URL final de check-in: $finalPageUrl" -ForegroundColor Cyan
}
catch {
    $exitCode = 1
    $errMsg = $_.Exception.Message
    $report.errors.Add($errMsg)
    Write-Error "[03 | Site & Page] Erro bloqueante: $errMsg" -ErrorAction Continue
}
finally {
    if ($pnpConnected) {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue | Out-Null
    }
    $report.completedAtUtc = [DateTime]::UtcNow.ToString('o')
    $logPath = Write-SanitizedDeployLog -FileName 'deploy-03-site-and-page.json' -Data $report
    Write-Host "[03 | Site & Page] Relatorio sanitizado salvo em: $logPath" -ForegroundColor Gray
}

exit $exitCode
