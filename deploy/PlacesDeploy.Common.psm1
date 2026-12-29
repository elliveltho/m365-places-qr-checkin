<#
.SYNOPSIS
    Shared helper module for Microsoft Places QR Check-In deployment scripts.
.DESCRIPTION
    Provides module resolution across OneDrive-redirected profile paths,
    configuration loading/validation/saving, recursive secret sanitization,
    sanitized JSON logging, and isolated PowerShell 7 subprocess execution
    to avoid MSAL assembly conflicts between PnP.PowerShell and
    Microsoft.Graph.Authentication.
#>

Set-StrictMode -Version Latest

$script:SensitiveKeyPattern = '(?i)(access_?token|refresh_?token|id_?token|authorization|client_?secret|password|bearer|credential)'
$script:PlaceholderPatterns = @(
    '^00000000-0000-0000-0000-000000000000$',
    '(?i)^https?://contoso(-admin)?\.sharepoint\.com/?$',
    '(?i)^contoso(-admin)?\.sharepoint\.com$',
    '(?i)^contoso\.onmicrosoft\.com$',
    '(?i)@contoso\.com$',
    '(?i)@contoso\.onmicrosoft\.com$'
)

function Assert-PowerShell7 {
    [CmdletBinding()]
    param()
    if ($PSVersionTable.PSVersion.Major -lt 7) {
        throw "Este script requer PowerShell 7.0 ou superior. Versao atual: $($PSVersionTable.PSVersion)."
    }
}

function Get-ProjectRoot {
    [CmdletBinding()]
    [OutputType([string])]
    param()
    return (Split-Path -Parent $PSScriptRoot)
}

function Get-PwshExecutable {
    [CmdletBinding()]
    [OutputType([string])]
    param()

    try {
        $currentProc = Get-Process -Id $PID -ErrorAction SilentlyContinue
        if ($currentProc -and $currentProc.Path) {
            $leaf = Split-Path -Leaf $currentProc.Path
            if ($leaf -match '^(?i)pwsh(\.exe)?$') {
                return $currentProc.Path
            }
        }
    }
    catch {
        # Fallback to PATH lookup below.
    }

    $cmd = Get-Command -Name 'pwsh' -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd -and $cmd.Source) {
        return $cmd.Source
    }

    throw 'Executavel pwsh (PowerShell 7+) nao encontrado no processo atual nem no PATH.'
}

function Get-CandidateModuleRoots {
    [CmdletBinding()]
    [OutputType([string[]])]
    param()

    $candidates = New-Object 'System.Collections.Generic.List[string]'

    if ($env:PSModulePath) {
        $sep = [System.IO.Path]::PathSeparator
        foreach ($entry in ($env:PSModulePath -split [regex]::Escape([string]$sep))) {
            if (-not [string]::IsNullOrWhiteSpace($entry)) {
                $candidates.Add($entry.Trim().Trim('"'))
            }
        }
    }

    $myDocs = [Environment]::GetFolderPath('MyDocuments')
    if (-not [string]::IsNullOrWhiteSpace($myDocs)) {
        $candidates.Add((Join-Path -Path $myDocs -ChildPath 'PowerShell\Modules'))
    }

    if (-not [string]::IsNullOrWhiteSpace($HOME)) {
        $candidates.Add((Join-Path -Path $HOME -ChildPath 'Documents\PowerShell\Modules'))
        $candidates.Add((Join-Path -Path $HOME -ChildPath 'Documentos\PowerShell\Modules'))
    }

    if (-not [string]::IsNullOrWhiteSpace($env:OneDrive)) {
        $candidates.Add((Join-Path -Path $env:OneDrive -ChildPath 'Documents\PowerShell\Modules'))
        $candidates.Add((Join-Path -Path $env:OneDrive -ChildPath 'Documentos\PowerShell\Modules'))
    }

    if (-not [string]::IsNullOrWhiteSpace($env:OneDriveCommercial)) {
        $candidates.Add((Join-Path -Path $env:OneDriveCommercial -ChildPath 'Documents\PowerShell\Modules'))
        $candidates.Add((Join-Path -Path $env:OneDriveCommercial -ChildPath 'Documentos\PowerShell\Modules'))
    }

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $result = New-Object 'System.Collections.Generic.List[string]'
    foreach ($path in $candidates) {
        if ([string]::IsNullOrWhiteSpace($path)) { continue }
        $normalized = $path.Trim().Trim('"').TrimEnd('\', '/')
        if ([string]::IsNullOrWhiteSpace($normalized)) { continue }
        if ($seen.Add($normalized) -and (Test-Path -LiteralPath $normalized -PathType Container)) {
            $result.Add($normalized)
        }
    }

    return $result.ToArray()
}

function ConvertTo-ComparableVersion {
    [CmdletBinding()]
    param([string]$VersionText)

    if ([string]::IsNullOrWhiteSpace($VersionText)) {
        return [PSCustomObject]@{
            Version      = [version]'0.0.0.0'
            IsPrerelease = $true
        }
    }

    $isPre = $false
    $core = $VersionText.Trim()
    if ($core -match '^(\d+\.\d+(?:\.\d+){0,2})(-.+)$') {
        $core = $Matches[1]
        $isPre = $true
    }
    elseif ($core -notmatch '^\d+\.\d+(?:\.\d+){0,2}$') {
        return $null
    }

    try {
        $parsed = [version]$core
        return [PSCustomObject]@{
            Version      = $parsed
            IsPrerelease = $isPre
        }
    }
    catch {
        return $null
    }
}

function Resolve-SmartModulePath {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Name
    )

    $roots = @(Get-CandidateModuleRoots)
    $found = New-Object 'System.Collections.Generic.List[object]'

    foreach ($root in $roots) {
        $moduleDir = Join-Path -Path $root -ChildPath $Name
        if (-not (Test-Path -LiteralPath $moduleDir -PathType Container)) {
            continue
        }

        $manifestName = "$Name.psd1"

        $versionDirs = @(Get-ChildItem -LiteralPath $moduleDir -Directory -ErrorAction SilentlyContinue)
        foreach ($vDir in $versionDirs) {
            $candidateManifest = Join-Path -Path $vDir.FullName -ChildPath $manifestName
            if (-not (Test-Path -LiteralPath $candidateManifest -PathType Leaf)) {
                continue
            }

            $verInfo = ConvertTo-ComparableVersion -VersionText $vDir.Name
            if ($null -eq $verInfo) {
                continue
            }

            $found.Add([PSCustomObject]@{
                Path         = $candidateManifest
                Version      = $verInfo.Version
                IsPrerelease = $verInfo.IsPrerelease
            })
        }

        $flatManifest = Join-Path -Path $moduleDir -ChildPath $manifestName
        if (Test-Path -LiteralPath $flatManifest -PathType Leaf) {
            $flatVersionText = '0.0.0.0'
            try {
                $rawManifest = Get-Content -LiteralPath $flatManifest -Raw -ErrorAction Stop
                if ($rawManifest -match "(?m)^\s*ModuleVersion\s*=\s*['""]([^'""]+)['""]") {
                    $flatVersionText = $Matches[1]
                }
            }
            catch {
                $flatVersionText = '0.0.0.0'
            }

            $verInfo = ConvertTo-ComparableVersion -VersionText $flatVersionText
            if ($null -ne $verInfo) {
                $found.Add([PSCustomObject]@{
                    Path         = $flatManifest
                    Version      = $verInfo.Version
                    IsPrerelease = $verInfo.IsPrerelease
                })
            }
        }
    }

    if ($found.Count -eq 0) {
        return $null
    }

    $best = $found |
        Sort-Object -Property @(
            @{ Expression = { $_.Version }; Descending = $true },
            @{ Expression = { -not $_.IsPrerelease }; Descending = $true }
        ) |
        Select-Object -First 1

    return [string]$best.Path
}

function Import-SmartModule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$Name,

        [switch]$AutoInstallModules,

        [switch]$PassThru
    )

    $alreadyLoaded = Get-Module -Name $Name -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($alreadyLoaded) {
        if ($PassThru) { return $alreadyLoaded }
        return
    }

    $manifestPath = Resolve-SmartModulePath -Name $Name

    if (-not $manifestPath -and $AutoInstallModules) {
        Write-Host "[Module] '$Name' nao encontrado. Instalando no escopo CurrentUser..." -ForegroundColor Yellow
        $installPsResource = Get-Command -Name 'Install-PSResource' -ErrorAction SilentlyContinue
        if ($installPsResource) {
            try {
                Install-PSResource -Name $Name -Scope CurrentUser -TrustRepository -ErrorAction Stop
            }
            catch {
                Write-Warning "Install-PSResource falhou para '$Name' ($($_.Exception.Message)). Tentando Install-Module..."
                Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            }
        }
        else {
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        }

        $manifestPath = Resolve-SmartModulePath -Name $Name
    }

    if (-not $manifestPath) {
        throw "Modulo '$Name' nao encontrado no PSModulePath nem nas pastas padrao/OneDrive. Execute novamente com -AutoInstallModules ou instale manualmente."
    }

    Import-Module -Name $manifestPath -Global -ErrorAction Stop

    if ($PassThru) {
        return (Get-Module -Name $Name -ErrorAction SilentlyContinue | Select-Object -First 1)
    }
}

function Get-DefaultConfigPath {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [string]$ProjectRoot
    )

    if ([string]::IsNullOrWhiteSpace($ProjectRoot)) {
        $ProjectRoot = Get-ProjectRoot
    }

    $localPath = Join-Path -Path $ProjectRoot -ChildPath 'config\deploy.local.json'
    if (Test-Path -LiteralPath $localPath -PathType Leaf) {
        return $localPath
    }

    return (Join-Path -Path $ProjectRoot -ChildPath 'config\deploy.example.json')
}

function Test-IsPlaceholderValue {
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $true
    }

    $trimmed = $Value.Trim()
    foreach ($pattern in $script:PlaceholderPatterns) {
        if ($trimmed -match $pattern) {
            return $true
        }
    }

    return $false
}

function ConvertTo-OrderedMap {
    [CmdletBinding()]
    param([AllowNull()]$InputObject)

    if ($null -eq $InputObject) {
        return $null
    }

    if ($InputObject -is [System.Collections.IDictionary]) {
        $ordered = [ordered]@{}
        foreach ($key in $InputObject.Keys) {
            $ordered[[string]$key] = ConvertTo-OrderedMap -InputObject $InputObject[$key]
        }
        return $ordered
    }

    if (($InputObject -is [System.Collections.IEnumerable]) -and -not ($InputObject -is [string])) {
        $list = New-Object 'System.Collections.Generic.List[object]'
        foreach ($item in $InputObject) {
            $list.Add((ConvertTo-OrderedMap -InputObject $item))
        }
        return ,$list.ToArray()
    }

    if ($InputObject -is [pscustomobject]) {
        $ordered = [ordered]@{}
        foreach ($prop in $InputObject.PSObject.Properties) {
            $ordered[[string]$prop.Name] = ConvertTo-OrderedMap -InputObject $prop.Value
        }
        return $ordered
    }

    return $InputObject
}

function Get-SpoAdminUrlFromHostname {
    [CmdletBinding()]
    [OutputType([string])]
    param([string]$SpoHostname)

    if ([string]::IsNullOrWhiteSpace($SpoHostname)) {
        return $null
    }

    $clean = $SpoHostname.Trim() -replace '^https?://', '' -replace '/.*$', ''
    if ($clean -match '^([^.]+)-admin\.sharepoint\.com$') {
        return "https://$clean"
    }
    if ($clean -match '^([^.]+)\.sharepoint\.com$') {
        return "https://$($Matches[1])-admin.sharepoint.com"
    }

    return $null
}

function Read-DeployConfig {
    [CmdletBinding()]
    param(
        [string]$ConfigPath,

        [hashtable]$Overrides,

        [switch]$AllowPlaceholders,

        [string[]]$RequiredFields = @('tenantId', 'spoHostname', 'spoAdminUrl', 'pnpClientId')
    )

    $projectRoot = Get-ProjectRoot
    if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
        $ConfigPath = Get-DefaultConfigPath -ProjectRoot $projectRoot
    }
    elseif (-not [System.IO.Path]::IsPathRooted($ConfigPath)) {
        $ConfigPath = Join-Path -Path $projectRoot -ChildPath $ConfigPath
    }

    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        throw "Arquivo de configuracao nao encontrado: $ConfigPath"
    }

    $rawJson = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 -ErrorAction Stop
    $parsed = $rawJson | ConvertFrom-Json -ErrorAction Stop
    $map = ConvertTo-OrderedMap -InputObject $parsed
    if ($null -eq $map -or -not ($map -is [System.Collections.IDictionary])) {
        throw "Conteudo JSON invalido em: $ConfigPath"
    }

    if ($Overrides) {
        foreach ($key in $Overrides.Keys) {
            $val = $Overrides[$key]
            if ($null -ne $val) {
                $strVal = [string]$val
                if (-not [string]::IsNullOrWhiteSpace($strVal)) {
                    $map[[string]$key] = $strVal.Trim()
                }
            }
        }
    }

    # Normalize spoHostname (strip scheme/trailing slash if user passed URL).
    if ($map.Contains('spoHostname') -and -not [string]::IsNullOrWhiteSpace([string]$map['spoHostname'])) {
        $map['spoHostname'] = ([string]$map['spoHostname']).Trim() -replace '^https?://', '' -replace '/.*$', ''
    }

    # Auto-derive spoAdminUrl from spoHostname when missing or empty.
    $currentAdminUrl = if ($map.Contains('spoAdminUrl')) { [string]$map['spoAdminUrl'] } else { '' }
    $currentHostname = if ($map.Contains('spoHostname')) { [string]$map['spoHostname'] } else { '' }
    if (([string]::IsNullOrWhiteSpace($currentAdminUrl) -or (Test-IsPlaceholderValue -Value $currentAdminUrl)) -and
        -not [string]::IsNullOrWhiteSpace($currentHostname) -and
        -not (Test-IsPlaceholderValue -Value $currentHostname)) {
        $derived = Get-SpoAdminUrlFromHostname -SpoHostname $currentHostname
        if ($derived) {
            $map['spoAdminUrl'] = $derived
        }
    }

    # Ensure sensible non-tenant-specific defaults for optional properties.
    if (-not $map.Contains('pnpAppDisplayName') -or [string]::IsNullOrWhiteSpace([string]$map['pnpAppDisplayName'])) {
        $map['pnpAppDisplayName'] = 'Places QR Check-In PnP Automation'
    }
    if (-not $map.Contains('appCatalogRelativePath') -or [string]::IsNullOrWhiteSpace([string]$map['appCatalogRelativePath'])) {
        $map['appCatalogRelativePath'] = '/sites/appcatalog'
    }
    else {
        $rel = ([string]$map['appCatalogRelativePath']).Trim()
        if (-not $rel.StartsWith('/')) { $rel = "/$rel" }
        $map['appCatalogRelativePath'] = $rel.TrimEnd('/')
    }
    if (-not $map.Contains('timeZoneId') -or $null -eq $map['timeZoneId'] -or [string]::IsNullOrWhiteSpace([string]$map['timeZoneId'])) {
        $map['timeZoneId'] = 13
    }

    if (-not $AllowPlaceholders) {
        $invalidFields = New-Object 'System.Collections.Generic.List[string]'
        foreach ($field in $RequiredFields) {
            $fieldVal = if ($map.Contains($field)) { [string]$map[$field] } else { '' }
            if (Test-IsPlaceholderValue -Value $fieldVal) {
                $invalidFields.Add($field)
            }
        }
        if ($invalidFields.Count -gt 0) {
            $joined = ($invalidFields.ToArray() -join ', ')
            throw "Configuracao invalida ou com placeholders em '$ConfigPath'. Preencha os campos obrigatorios: $joined"
        }
    }

    return [PSCustomObject]$map
}

function Remove-SensitiveFields {
    [CmdletBinding()]
    param(
        [Parameter(ValueFromPipeline)]
        [AllowNull()]
        $InputObject,

        [int]$Depth = 0
    )

    process {
        if ($null -eq $InputObject -or $Depth -gt 20) {
            return $null
        }

        if ($InputObject -is [string]) {
            $sanitized = $InputObject -replace '(?i)(Bearer\s+)[A-Za-z0-9\-._~+/]+=*', '$1[REDACTED]'
            $sanitized = $sanitized -creplace 'eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{5,}', '[REDACTED_JWT]'
            return $sanitized
        }

        if ($InputObject -is [ValueType]) {
            return $InputObject
        }

        if ($InputObject -is [System.Collections.IDictionary]) {
            $sanitized = [ordered]@{}
            foreach ($key in $InputObject.Keys) {
                $keyStr = [string]$key
                if ($keyStr -match $script:SensitiveKeyPattern) {
                    continue
                }
                $sanitized[$keyStr] = Remove-SensitiveFields -InputObject $InputObject[$key] -Depth ($Depth + 1)
            }
            return $sanitized
        }

        if ($InputObject -is [System.Collections.IEnumerable]) {
            $items = New-Object 'System.Collections.Generic.List[object]'
            foreach ($item in $InputObject) {
                $items.Add((Remove-SensitiveFields -InputObject $item -Depth ($Depth + 1)))
            }
            return ,$items.ToArray()
        }

        if ($InputObject -is [psobject]) {
            $sanitized = [ordered]@{}
            foreach ($prop in $InputObject.PSObject.Properties) {
                $propName = [string]$prop.Name
                if ($propName -match $script:SensitiveKeyPattern) {
                    continue
                }
                $sanitized[$propName] = Remove-SensitiveFields -InputObject $prop.Value -Depth ($Depth + 1)
            }
            return $sanitized
        }

        return [string]$InputObject
    }
}

function Save-DeployConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $Config,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ConfigPath
    )

    $projectRoot = Get-ProjectRoot
    if (-not [System.IO.Path]::IsPathRooted($ConfigPath)) {
        $ConfigPath = Join-Path -Path $projectRoot -ChildPath $ConfigPath
    }

    $parentDir = Split-Path -Parent $ConfigPath
    if ($parentDir -and -not (Test-Path -LiteralPath $parentDir -PathType Container)) {
        New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
    }

    $clean = Remove-SensitiveFields -InputObject $Config
    $json = $clean | ConvertTo-Json -Depth 10
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($ConfigPath, $json + [Environment]::NewLine, $utf8NoBom)
}

function Write-SanitizedDeployLog {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$FileName,

        [Parameter(Mandatory)]
        $Data,

        [string]$LogsDirectory
    )

    if ([string]::IsNullOrWhiteSpace($LogsDirectory)) {
        $LogsDirectory = Join-Path -Path (Get-ProjectRoot) -ChildPath 'logs'
    }

    if (-not (Test-Path -LiteralPath $LogsDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $LogsDirectory -Force | Out-Null
    }

    $fullPath = Join-Path -Path $LogsDirectory -ChildPath $FileName
    $sanitized = Remove-SensitiveFields -InputObject $Data
    $json = $sanitized | ConvertTo-Json -Depth 12
    $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
    [System.IO.File]::WriteAllText($fullPath, $json + [Environment]::NewLine, $utf8NoBom)

    return $fullPath
}

function Invoke-IsolatedPwshScript {
    [CmdletBinding(DefaultParameterSetName = 'Command')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Command')]
        [ValidateNotNullOrEmpty()]
        [string]$Command,

        [Parameter(Mandatory, ParameterSetName = 'File')]
        [ValidateNotNullOrEmpty()]
        [string]$File,

        [string[]]$Arguments = @(),

        [hashtable]$EnvironmentVariables,

        [switch]$AllowNonZeroExit,

        [switch]$PassThruOutput
    )

    $pwshExe = Get-PwshExecutable
    $tempScriptPath = $null
    $previousEnv = @{}

    try {
        if ($EnvironmentVariables) {
            foreach ($envKey in $EnvironmentVariables.Keys) {
                $envName = [string]$envKey
                $previousEnv[$envName] = [Environment]::GetEnvironmentVariable($envName, 'Process')
                $envVal = $EnvironmentVariables[$envKey]
                if ($null -eq $envVal) {
                    [Environment]::SetEnvironmentVariable($envName, $null, 'Process')
                }
                else {
                    [Environment]::SetEnvironmentVariable($envName, [string]$envVal, 'Process')
                }
            }
        }

        $cliArgs = New-Object 'System.Collections.Generic.List[string]'
        $cliArgs.Add('-NoProfile')

        if ($PSCmdlet.ParameterSetName -eq 'File') {
            if (-not (Test-Path -LiteralPath $File -PathType Leaf)) {
                throw "Script para execucao isolada nao encontrado: $File"
            }
            $resolvedFile = (Get-Item -LiteralPath $File -ErrorAction Stop).FullName
            $cliArgs.Add('-File')
            $cliArgs.Add($resolvedFile)
            if ($Arguments) {
                foreach ($arg in $Arguments) {
                    if ($null -ne $arg) {
                        $cliArgs.Add([string]$arg)
                    }
                }
            }
        }
        else {
            $wrappedCommand = "`$ErrorActionPreference = 'Stop'`n" + $Command
            $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($wrappedCommand))
            # Windows CreateProcess command-line limit is ~32,767 chars; spill to temp file if large.
            if ($encoded.Length -lt 24000) {
                $cliArgs.Add('-EncodedCommand')
                $cliArgs.Add($encoded)
            }
            else {
                $tempScriptPath = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("places-deploy-" + [guid]::NewGuid().ToString('N') + '.ps1')
                $utf8NoBom = New-Object 'System.Text.UTF8Encoding' ($false)
                [System.IO.File]::WriteAllText($tempScriptPath, $wrappedCommand, $utf8NoBom)
                $cliArgs.Add('-File')
                $cliArgs.Add($tempScriptPath)
            }
        }

        $cliArgsArray = $cliArgs.ToArray()
        $output = $null
        $global:LASTEXITCODE = 0
        if ($PassThruOutput) {
            $output = & $pwshExe @cliArgsArray
        }
        else {
            & $pwshExe @cliArgsArray | Out-Host
        }

        $exitCode = $LASTEXITCODE
        if (-not $AllowNonZeroExit -and $exitCode -ne 0) {
            throw "Subprocesso pwsh isolado falhou com codigo de saida $exitCode."
        }

        if ($PassThruOutput) {
            return $output
        }
    }
    finally {
        if ($previousEnv.Count -gt 0) {
            foreach ($envKey in $previousEnv.Keys) {
                [Environment]::SetEnvironmentVariable([string]$envKey, $previousEnv[$envKey], 'Process')
            }
        }
        if ($tempScriptPath -and (Test-Path -LiteralPath $tempScriptPath -PathType Leaf)) {
            Remove-Item -LiteralPath $tempScriptPath -Force -ErrorAction SilentlyContinue
        }
    }
}

Export-ModuleMember -Function @(
    'Assert-PowerShell7',
    'Get-ProjectRoot',
    'Get-PwshExecutable',
    'Resolve-SmartModulePath',
    'Import-SmartModule',
    'Get-DefaultConfigPath',
    'Test-IsPlaceholderValue',
    'Read-DeployConfig',
    'Save-DeployConfig',
    'Remove-SensitiveFields',
    'Write-SanitizedDeployLog',
    'Invoke-IsolatedPwshScript'
)
