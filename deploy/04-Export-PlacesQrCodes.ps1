<#
.SYNOPSIS
    Exports Microsoft Places locations (buildings, floors, desks, rooms) and/or static
    places from configuration, then generates PNG/SVG QR Codes, a manifest, and
    printable A4 cards using tools/generate-qr-codes.mjs.
.DESCRIPTION
    Phase 04 of the multi-tenant deployment pipeline. Imports ONLY
    Microsoft.Graph.Authentication (never PnP.PowerShell in the same process)
    to avoid MSAL assembly conflicts. Generated QR Codes contain only the
    SharePoint page URL and ?placeId=<UUID> (no tokens, secrets, or PII).
.EXAMPLE
    pwsh -NoProfile -File .\deploy\04-Export-PlacesQrCodes.ps1 -ConfigPath .\config\deploy.local.json
.EXAMPLE
    pwsh -NoProfile -File .\deploy\04-Export-PlacesQrCodes.ps1 -StaticOnly -OutputDirectory .\assets\qr\custom
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath,
    [string]$OutputDirectory,
    [switch]$StaticOnly
)

$ErrorActionPreference = 'Stop'

$commonModulePath = Join-Path -Path $PSScriptRoot -ChildPath 'PlacesDeploy.Common.psm1'
Import-Module -Name $commonModulePath -Force -ErrorAction Stop
Assert-PowerShell7

$projectRoot = Get-ProjectRoot

$report = [ordered]@{
    script          = '04-Export-PlacesQrCodes.ps1'
    startedAtUtc    = [DateTime]::UtcNow.ToString('o')
    completedAtUtc  = $null
    success         = $false
    staticOnly      = [bool]$StaticOnly
    targetPage      = $null
    outputDirectory = $null
    graphDiscovery  = [ordered]@{
        attempted = $false
        buildings = 0
        floors    = 0
        sections  = 0
        desks     = 0
        rooms     = 0
    }
    counts          = [ordered]@{
        discoveredIncluded = 0
        staticIncluded     = 0
        totalExported      = 0
        pngGenerated       = 0
        svgGenerated       = 0
    }
    artifacts       = [ordered]@{
        manifestPath       = $null
        printableCardsPath = $null
    }
    warnings        = New-Object 'System.Collections.Generic.List[string]'
    errors          = New-Object 'System.Collections.Generic.List[string]'
}

function Get-ConfigValue {
    param(
        [Parameter(Mandatory)]$Config,
        [Parameter(Mandatory)][string]$Name,
        $Default = $null
    )
    if ($null -eq $Config) { return $Default }
    $prop = $Config.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) {
        return $Default
    }
    return $prop.Value
}

function Test-BooleanConfig {
    param($Value, [bool]$Default = $true)
    if ($null -eq $Value) { return $Default }
    if ($Value -is [bool]) { return $Value }
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return $Default }
    return ($text -match '^(?i)(true|1|yes|sim)$')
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
    $msg = [string]$ex.Message
    if ($msg -match '(?i)\b(400|401|403|404|409|429|500|502|503)\b') {
        return [int]$Matches[1]
    }
    return $null
}

function Get-GraphPlacesPaged {
    param(
        [Parameter(Mandatory)][string]$Uri,
        [Parameter(Mandatory)][string]$Label
    )

    $items = New-Object 'System.Collections.Generic.List[hashtable]'
    $nextUri = $Uri
    $pageCount = 0

    try {
        while ($nextUri -and $pageCount -lt 50) {
            $pageCount++
            $resp = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType HashTable -ErrorAction Stop
            if ($resp -and $resp.ContainsKey('value')) {
                foreach ($row in @($resp['value'])) {
                    if ($row -is [System.Collections.IDictionary]) {
                        $copy = @{}
                        foreach ($k in $row.Keys) { $copy[[string]$k] = $row[$k] }
                        $items.Add($copy)
                    }
                }
            }
            $nextUri = if ($resp -and $resp.ContainsKey('@odata.nextLink') -and -not [string]::IsNullOrWhiteSpace([string]$resp['@odata.nextLink'])) {
                [string]$resp['@odata.nextLink']
            }
            else {
                $null
            }
        }
    }
    catch {
        $statusCode = Get-HttpStatusCodeFromError -ErrorRecord $_
        if ($statusCode -in @(400, 404)) {
            $msg = "Tipo Microsoft Places '$Label' indisponivel ou sem registros (HTTP $statusCode). Continuando."
            $report.warnings.Add($msg)
            Write-Warning $msg
        }
        else {
            $msg = "Falha ao consultar Microsoft Places '$Label' (HTTP $statusCode): $($_.Exception.Message)"
            $report.warnings.Add($msg)
            Write-Warning $msg
        }
    }

    return ,$items.ToArray()
}

function Format-PlaceAddress {
    param($AddressObj)
    if ($null -eq $AddressObj -or -not ($AddressObj -is [System.Collections.IDictionary])) {
        return ''
    }

    $parts = New-Object 'System.Collections.Generic.List[string]'
    foreach ($field in @('street', 'city', 'state', 'postalCode', 'countryOrRegion')) {
        if ($AddressObj.ContainsKey($field) -and -not [string]::IsNullOrWhiteSpace([string]$AddressObj[$field])) {
            $parts.Add(([string]$AddressObj[$field]).Trim())
        }
    }
    return ($parts.ToArray() -join ', ')
}

function New-SafeSlug {
    param(
        [string]$DisplayName,
        [Parameter(Mandatory)][string]$PlaceId
    )

    $source = if ([string]::IsNullOrWhiteSpace($DisplayName)) { 'place' } else { $DisplayName.Trim() }
    $normalized = $source.Normalize([System.Text.NormalizationForm]::FormD)
    $sb = New-Object 'System.Text.StringBuilder'
    foreach ($ch in $normalized.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }

    $ascii = $sb.ToString().ToLowerInvariant()
    $slug = ($ascii -replace '[^a-z0-9]+', '-').Trim('-')
    if ($slug.Length -gt 48) {
        $slug = $slug.Substring(0, 48).TrimEnd('-')
    }
    if ([string]::IsNullOrWhiteSpace($slug)) {
        $slug = 'place'
    }

    $prefix = ($PlaceId -replace '-', '').Substring(0, 8).ToLowerInvariant()
    return "$slug-$prefix"
}

function Resolve-PlaceHierarchy {
    param(
        [Parameter(Mandatory)][hashtable]$Item,
        [Parameter(Mandatory)][string]$ItemType,
        [Parameter(Mandatory)][hashtable]$BuildingById,
        [Parameter(Mandatory)][hashtable]$FloorById,
        [Parameter(Mandatory)][hashtable]$SectionById
    )

    $buildingId = ''
    $buildingName = ''
    $floorName = ''
    $sectionName = ''
    $addressText = Format-PlaceAddress -AddressObj $Item['address']

    $currentId = if ($Item.ContainsKey('id')) { ([string]$Item['id']).ToLowerInvariant() } else { '' }
    $parentId = if ($Item.ContainsKey('parentId') -and $Item['parentId']) { ([string]$Item['parentId']).ToLowerInvariant() } else { '' }

    if ($ItemType -eq 'building') {
        $buildingId = $currentId
        $buildingName = [string]$Item['displayName']
    }
    elseif ($ItemType -eq 'floor') {
        $floorName = [string]$Item['displayName']
        if ($parentId -and $BuildingById.ContainsKey($parentId)) {
            $b = $BuildingById[$parentId]
            $buildingId = [string]$b['id']
            $buildingName = [string]$b['displayName']
            if ([string]::IsNullOrWhiteSpace($addressText)) {
                $addressText = Format-PlaceAddress -AddressObj $b['address']
            }
        }
    }
    elseif ($ItemType -eq 'section') {
        $sectionName = [string]$Item['displayName']
        $visited = New-Object 'System.Collections.Generic.HashSet[string]'
        $cursor = $parentId
        while ($cursor -and $visited.Add($cursor)) {
            if ($FloorById.ContainsKey($cursor)) {
                $f = $FloorById[$cursor]
                if ([string]::IsNullOrWhiteSpace($floorName)) { $floorName = [string]$f['displayName'] }
                $cursor = if ($f.ContainsKey('parentId') -and $f['parentId']) { ([string]$f['parentId']).ToLowerInvariant() } else { '' }
            }
            elseif ($BuildingById.ContainsKey($cursor)) {
                $b = $BuildingById[$cursor]
                $buildingId = [string]$b['id']
                $buildingName = [string]$b['displayName']
                if ([string]::IsNullOrWhiteSpace($addressText)) {
                    $addressText = Format-PlaceAddress -AddressObj $b['address']
                }
                break
            }
            else {
                break
            }
        }
    }
    elseif ($ItemType -in @('desk', 'room')) {
        $visited = New-Object 'System.Collections.Generic.HashSet[string]'
        $cursor = $parentId
        while ($cursor -and $visited.Add($cursor)) {
            if ($SectionById.ContainsKey($cursor)) {
                $s = $SectionById[$cursor]
                if ([string]::IsNullOrWhiteSpace($sectionName)) { $sectionName = [string]$s['displayName'] }
                $cursor = if ($s.ContainsKey('parentId') -and $s['parentId']) { ([string]$s['parentId']).ToLowerInvariant() } else { '' }
            }
            elseif ($FloorById.ContainsKey($cursor)) {
                $f = $FloorById[$cursor]
                if ([string]::IsNullOrWhiteSpace($floorName)) { $floorName = [string]$f['displayName'] }
                $cursor = if ($f.ContainsKey('parentId') -and $f['parentId']) { ([string]$f['parentId']).ToLowerInvariant() } else { '' }
            }
            elseif ($BuildingById.ContainsKey($cursor)) {
                $b = $BuildingById[$cursor]
                $buildingId = [string]$b['id']
                $buildingName = [string]$b['displayName']
                if ([string]::IsNullOrWhiteSpace($addressText)) {
                    $addressText = Format-PlaceAddress -AddressObj $b['address']
                }
                break
            }
            else {
                break
            }
        }
        if ([string]::IsNullOrWhiteSpace($buildingName) -and $Item.ContainsKey('building') -and ($Item['building'] -is [string]) -and -not [string]::IsNullOrWhiteSpace($Item['building'])) {
            $buildingName = $Item['building'].Trim()
        }
    }

    return [ordered]@{
        buildingPlaceId = $buildingId
        buildingName    = $buildingName
        floorName       = $floorName
        sectionName     = $sectionName
        addressText     = $addressText
    }
}

$exitCode = 0
$graphConnected = $false
$tempInputJson = $null

try {
    $cfg = Read-DeployConfig -ConfigPath $ConfigPath -RequiredFields @('spoHostname')

    $siteRelPath = [string](Get-ConfigValue -Config $cfg -Name 'siteRelativePath' -Default '/sites/CheckIn')
    if (-not $siteRelPath.StartsWith('/')) { $siteRelPath = "/$siteRelPath" }
    $siteRelPath = $siteRelPath.TrimEnd('/')

    $pageName = [string](Get-ConfigValue -Config $cfg -Name 'pageName' -Default 'checkin.aspx')
    $pageBaseName = ($pageName -replace '\.aspx$', '').Trim()
    if ([string]::IsNullOrWhiteSpace($pageBaseName)) { $pageBaseName = 'checkin' }
    $pageFileName = "$pageBaseName.aspx"

    $targetPage = "https://$($cfg.spoHostname)$siteRelPath/SitePages/$pageFileName"
    $report.targetPage = $targetPage

    $qrCfg = Get-ConfigValue -Config $cfg -Name 'qrGeneration' -Default $null
    $autoDiscover = Test-BooleanConfig -Value (Get-ConfigValue -Config $qrCfg -Name 'autoDiscoverFromGraph' -Default $true) -Default $true
    $includeBuildings = Test-BooleanConfig -Value (Get-ConfigValue -Config $qrCfg -Name 'includeBuildings' -Default $true) -Default $true
    $includeFloors = Test-BooleanConfig -Value (Get-ConfigValue -Config $qrCfg -Name 'includeFloors' -Default $true) -Default $true
    $includeDesks = Test-BooleanConfig -Value (Get-ConfigValue -Config $qrCfg -Name 'includeDesks' -Default $true) -Default $true
    $includeRooms = Test-BooleanConfig -Value (Get-ConfigValue -Config $qrCfg -Name 'includeRooms' -Default $true) -Default $true

    $resolvedOutDir = if (-not [string]::IsNullOrWhiteSpace($OutputDirectory)) {
        if ([System.IO.Path]::IsPathRooted($OutputDirectory)) { $OutputDirectory } else { Join-Path -Path $projectRoot -ChildPath $OutputDirectory }
    }
    else {
        $cfgOutDir = [string](Get-ConfigValue -Config $qrCfg -Name 'outputDirectory' -Default 'assets/qr/generated')
        if ([System.IO.Path]::IsPathRooted($cfgOutDir)) { $cfgOutDir } else { Join-Path -Path $projectRoot -ChildPath $cfgOutDir }
    }
    $report.outputDirectory = $resolvedOutDir

    $seenPlaceIds = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $exportItems = New-Object 'System.Collections.Generic.List[object]'

    if ($WhatIfPreference) {
        $plannedGraph = New-Object 'System.Collections.Generic.List[string]'
        if (-not $StaticOnly -and $autoDiscover) {
            if ($includeBuildings) { $plannedGraph.Add('building (/v1.0/places/microsoft.graph.building)') }
            if ($includeFloors)    { $plannedGraph.Add('floor (/v1.0/places/microsoft.graph.floor)') }
            if ($includeDesks)     { $plannedGraph.Add('desk (/v1.0/places/microsoft.graph.desk)') }
            if ($includeRooms)     { $plannedGraph.Add('room (/v1.0/places/microsoft.graph.room)') }
        }

        $previewSeen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $previewStaticCount = 0
        foreach ($sp in @(Get-ConfigValue -Config $qrCfg -Name 'staticPlaces' -Default @())) {
            if ($null -eq $sp) { continue }
            $rawId = [string](Get-ConfigValue -Config $sp -Name 'placeId' -Default '')
            $parsedGuid = [guid]::Empty
            if ([guid]::TryParse($rawId, [ref]$parsedGuid) -and $parsedGuid -ne [guid]::Empty) {
                if ($previewSeen.Add($parsedGuid.ToString().ToLowerInvariant())) {
                    $previewStaticCount++
                }
            }
        }

        $graphDesc = if ($plannedGraph.Count -gt 0) { $plannedGraph.ToArray() -join ', ' } else { 'desabilitada (-StaticOnly ou autoDiscoverFromGraph=false)' }
        Write-Host "[04 | QR Export] [WhatIf] Pagina alvo: $targetPage" -ForegroundColor Yellow
        Write-Host "[04 | QR Export] [WhatIf] Diretorio de saida: $resolvedOutDir" -ForegroundColor Yellow
        Write-Host "[04 | QR Export] [WhatIf] Descoberta Microsoft Graph (nao conectada): $graphDesc" -ForegroundColor Yellow
        Write-Host "[04 | QR Export] [WhatIf] staticPlaces validos previstos: $previewStaticCount" -ForegroundColor Yellow
        Write-Host '[04 | QR Export] [WhatIf] Nenhum arquivo PNG/SVG, manifesto ou cartaz HTML sera gravado.' -ForegroundColor Yellow

        $report.counts.staticIncluded = $previewStaticCount
        $report.warnings.Add('Execucao em modo -WhatIf: conexao ao Microsoft Graph e gravacao de arquivos QR/manifesto ignoradas.')
        $report.success = $true
        return
    }

    # Step 3: Auto-discover from Microsoft Graph if enabled and not -StaticOnly.
    if (-not $StaticOnly -and $autoDiscover) {
        $report.graphDiscovery.attempted = $true
        Import-SmartModule -Name 'Microsoft.Graph.Authentication'

        $connectParams = @{
            ContextScope = 'Process'
            Scopes       = @('Place.Read.All')
            NoWelcome    = $true
            ErrorAction  = 'Stop'
        }
        $tenantIdVal = [string](Get-ConfigValue -Config $cfg -Name 'tenantId' -Default '')
        if (-not (Test-IsPlaceholderValue -Value $tenantIdVal)) {
            $connectParams['TenantId'] = $tenantIdVal
        }

        Write-Host '[04 | QR Export] Conectando ao Microsoft Graph (Place.Read.All)...' -ForegroundColor Yellow
        Connect-MgGraph @connectParams
        $graphConnected = $true

        $buildings = Get-GraphPlacesPaged -Uri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.building' -Label 'building'
        $floors    = Get-GraphPlacesPaged -Uri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.floor' -Label 'floor'
        $sections  = Get-GraphPlacesPaged -Uri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.section' -Label 'section'
        $desks     = Get-GraphPlacesPaged -Uri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.desk' -Label 'desk'
        $rooms     = Get-GraphPlacesPaged -Uri 'https://graph.microsoft.com/v1.0/places/microsoft.graph.room' -Label 'room'

        $report.graphDiscovery.buildings = $buildings.Count
        $report.graphDiscovery.floors = $floors.Count
        $report.graphDiscovery.sections = $sections.Count
        $report.graphDiscovery.desks = $desks.Count
        $report.graphDiscovery.rooms = $rooms.Count

        Write-Host "[04 | QR Export] Places encontrados -> buildings: $($buildings.Count), floors: $($floors.Count), sections: $($sections.Count), desks: $($desks.Count), rooms: $($rooms.Count)" -ForegroundColor Gray

        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        $graphConnected = $false

        $buildingById = @{}
        $floorById = @{}
        $sectionById = @{}

        foreach ($b in $buildings) {
            if ($b.ContainsKey('id') -and $b['id']) { $buildingById[([string]$b['id']).ToLowerInvariant()] = $b }
        }
        foreach ($f in $floors) {
            if ($f.ContainsKey('id') -and $f['id']) { $floorById[([string]$f['id']).ToLowerInvariant()] = $f }
        }
        foreach ($s in $sections) {
            if ($s.ContainsKey('id') -and $s['id']) { $sectionById[([string]$s['id']).ToLowerInvariant()] = $s }
        }

        $candidateGroups = @(
            @{ Enabled = $includeBuildings; Type = 'building'; Items = $buildings },
            @{ Enabled = $includeFloors;    Type = 'floor';    Items = $floors },
            @{ Enabled = $includeDesks;     Type = 'desk';     Items = $desks },
            @{ Enabled = $includeRooms;     Type = 'room';     Items = $rooms }
        )

        foreach ($group in $candidateGroups) {
            if (-not $group.Enabled) { continue }
            foreach ($row in $group.Items) {
                $rawId = if ($row.ContainsKey('id')) { ([string]$row['id']).Trim() } else { '' }
                $parsedGuid = [guid]::Empty
                if (-not [guid]::TryParse($rawId, [ref]$parsedGuid) -or $parsedGuid -eq [guid]::Empty) {
                    continue
                }
                $canonicalId = $parsedGuid.ToString().ToLowerInvariant()
                if (-not $seenPlaceIds.Add($canonicalId)) {
                    continue
                }

                $displayName = if ($row.ContainsKey('displayName') -and $row['displayName']) {
                    ([string]$row['displayName']).Trim()
                }
                else {
                    "$($group.Type) $canonicalId"
                }

                $meta = Resolve-PlaceHierarchy -Item $row -ItemType $group.Type -BuildingById $buildingById -FloorById $floorById -SectionById $sectionById
                $exportItems.Add([ordered]@{
                    slug            = New-SafeSlug -DisplayName $displayName -PlaceId $canonicalId
                    placeType       = $group.Type
                    displayName     = $displayName
                    placeId         = $canonicalId
                    buildingPlaceId = $meta.buildingPlaceId
                    buildingName    = $meta.buildingName
                    floorName       = $meta.floorName
                    sectionName     = $meta.sectionName
                    addressText     = $meta.addressText
                })
                $report.counts.discoveredIncluded++
            }
        }
    }

    # Step 4: Merge staticPlaces from config (deduplicating by placeId).
    $staticPlaces = @(Get-ConfigValue -Config $qrCfg -Name 'staticPlaces' -Default @())
    foreach ($sp in $staticPlaces) {
        if ($null -eq $sp) { continue }
        $rawId = [string](Get-ConfigValue -Config $sp -Name 'placeId' -Default '')
        $parsedGuid = [guid]::Empty
        if (-not [guid]::TryParse($rawId, [ref]$parsedGuid) -or $parsedGuid -eq [guid]::Empty) {
            $warn = "Entrada staticPlaces ignorada por placeId invalido: '$rawId'"
            $report.warnings.Add($warn)
            Write-Warning $warn
            continue
        }
        $canonicalId = $parsedGuid.ToString().ToLowerInvariant()
        if (-not $seenPlaceIds.Add($canonicalId)) {
            continue
        }

        $displayName = [string](Get-ConfigValue -Config $sp -Name 'displayName' -Default $canonicalId)
        $placeType = ([string](Get-ConfigValue -Config $sp -Name 'placeType' -Default 'building')).Trim().ToLowerInvariant()
        $slug = [string](Get-ConfigValue -Config $sp -Name 'slug' -Default '')
        if ([string]::IsNullOrWhiteSpace($slug)) {
            $slug = New-SafeSlug -DisplayName $displayName -PlaceId $canonicalId
        }

        $exportItems.Add([ordered]@{
            slug            = $slug
            placeType       = $placeType
            displayName     = $displayName
            placeId         = $canonicalId
            buildingPlaceId = [string](Get-ConfigValue -Config $sp -Name 'buildingPlaceId' -Default '')
            buildingName    = [string](Get-ConfigValue -Config $sp -Name 'buildingName' -Default '')
            floorName       = [string](Get-ConfigValue -Config $sp -Name 'floorName' -Default '')
            sectionName     = [string](Get-ConfigValue -Config $sp -Name 'sectionName' -Default '')
            addressText     = [string](Get-ConfigValue -Config $sp -Name 'addressText' -Default '')
        })
        $report.counts.staticIncluded++
    }

    $report.counts.totalExported = $exportItems.Count

    # Step 5: Warn clearly if zero places were found.
    if ($exportItems.Count -eq 0) {
        $emptyMsg = 'Nenhum local encontrado para geracao de QR Codes. Configure locais no Microsoft Places ou adicione entradas em qrGeneration.staticPlaces no arquivo de configuracao.'
        $report.warnings.Add($emptyMsg)
        Write-Warning "[04 | QR Export] $emptyMsg"
        $report.success = $true
        return
    }

    # Step 6: Write temporary input JSON and invoke Node QR generator.
    $nodeCmd = Get-Command -Name 'node' -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $nodeCmd) {
        throw 'Node.js nao encontrado no PATH. Instale Node.js 18+ para executar tools/generate-qr-codes.mjs.'
    }

    $generatorScript = Join-Path -Path $projectRoot -ChildPath 'tools\generate-qr-codes.mjs'
    if (-not (Test-Path -LiteralPath $generatorScript -PathType Leaf)) {
        throw "Script gerador de QR Codes nao encontrado: $generatorScript"
    }

    if (-not $PSCmdlet.ShouldProcess($resolvedOutDir, "Gerar QR Codes PNG/SVG, manifesto e cartazes A4 para $($exportItems.Count) local(is)")) {
        $report.warnings.Add('Geracao de QR Codes ignorada por confirmacao/ShouldProcess.')
        $report.success = $true
        return
    }

    $tempInputJson = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-qr-input-" + [guid]::NewGuid().ToString('N') + '.json')
    $payload = [ordered]@{
        targetPage = $targetPage
        outDir     = $resolvedOutDir
        items      = $exportItems.ToArray()
    }
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($tempInputJson, ($payload | ConvertTo-Json -Depth 6), $utf8NoBom)

    Write-Host "[04 | QR Export] Gerando QR Codes para $($exportItems.Count) local(is) em: $resolvedOutDir" -ForegroundColor Cyan
    & $nodeCmd.Source $generatorScript '--input-json' $tempInputJson '--target-page' $targetPage '--out-dir' $resolvedOutDir
    if ($LASTEXITCODE -ne 0) {
        throw "tools/generate-qr-codes.mjs falhou com codigo de saida $LASTEXITCODE."
    }

    $manifestPath = Join-Path -Path $resolvedOutDir -ChildPath 'qr-manifest.json'
    $cardsPath = Join-Path -Path $resolvedOutDir -ChildPath 'printable-cards.html'
    $pngCount = @(Get-ChildItem -LiteralPath $resolvedOutDir -Filter '*.png' -File -ErrorAction SilentlyContinue).Count
    $svgCount = @(Get-ChildItem -LiteralPath $resolvedOutDir -Filter '*.svg' -File -ErrorAction SilentlyContinue).Count

    $report.counts.pngGenerated = $pngCount
    $report.counts.svgGenerated = $svgCount
    $report.artifacts.manifestPath = if (Test-Path -LiteralPath $manifestPath -PathType Leaf) { $manifestPath } else { $null }
    $report.artifacts.printableCardsPath = if (Test-Path -LiteralPath $cardsPath -PathType Leaf) { $cardsPath } else { $null }
    $report.success = $true

    Write-Host "[04 | QR Export] Concluido | PNG: $pngCount | SVG: $svgCount" -ForegroundColor Green
    Write-Host "[04 | QR Export] Manifesto: $manifestPath" -ForegroundColor Gray
    Write-Host "[04 | QR Export] Cartazes A4: $cardsPath" -ForegroundColor Gray
}
catch {
    $exitCode = 1
    $errMsg = $_.Exception.Message
    $report.errors.Add($errMsg)
    Write-Error "[04 | QR Export] Erro bloqueante: $errMsg" -ErrorAction Continue
}
finally {
    if ($graphConnected) {
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    }
    if ($tempInputJson -and (Test-Path -LiteralPath $tempInputJson -PathType Leaf)) {
        Remove-Item -LiteralPath $tempInputJson -Force -ErrorAction SilentlyContinue
    }
    $report.completedAtUtc = [DateTime]::UtcNow.ToString('o')
    $logPath = Write-SanitizedDeployLog -FileName 'deploy-04-qrcodes.json' -Data $report
    Write-Host "[04 | QR Export] Relatorio sanitizado salvo em: $logPath" -ForegroundColor Gray
}

exit $exitCode
