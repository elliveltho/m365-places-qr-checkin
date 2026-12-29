# Guia de Implantação Multi-Tenant — Microsoft Places QR Check-In

Este guia detalha o passo a passo para implantar, verificar e reverter a solução em qualquer tenant Microsoft 365 usando os scripts em `deploy/`.

---

## 1. Pré-Requisitos

### Ferramentas Locais
- **PowerShell 7.0+** (`pwsh`). Windows PowerShell 5.1 não é suportado pelos scripts de deploy.
- **Node.js** `>=22.14.0 <23.0.0 || >=24.0.0 <25.0.0 || >=26.0.0 <27.0.0` (necessário apenas se você for recompilar o pacote `.sppkg` ou gerar QR Codes).
- Módulos PowerShell (instaláveis automaticamente com `-AutoInstallModules`):
  - `PnP.PowerShell` (testado com `3.4.1`)
  - `Microsoft.Graph.Authentication`

> **Conflito MSAL prevenido automaticamente:** `PnP.PowerShell` e `Microsoft.Graph.Authentication` nunca são carregados no mesmo processo `pwsh`. Os scripts usam `Invoke-IsolatedPwshScript` e resolvem automaticamente módulos mesmo em pastas redirecionadas pelo OneDrive (`Documents` / `Documentos`).

### Permissões no Tenant Microsoft 365
- Conta administrativa com permissão para:
  - Criar/gerenciar App Registration no Entra ID (caso use `-RegisterPnPAppIfMissing`).
  - Gerenciar **SharePoint Online Tenant App Catalog** e criar Communication Sites (**SharePoint Administrator** ou **Global Administrator**).
  - Conceder consentimento de administrador em `oauth2PermissionGrants` no principal `SharePoint Online Web Client Extensibility` (`08e18876-6177-487e-b8b5-cf950c1e598c`).
- Hierarquia do **Microsoft Places** previamente configurada no tenant (prédios, andares e, opcionalmente, mesas/salas reserváveis com caixa de correio).

---

## 2. Configuração (`config/deploy.local.json`)

Copie o modelo de exemplo (o arquivo `*.local.json` já é ignorado pelo Git):

```powershell
Copy-Item .\config\deploy.example.json .\config\deploy.local.json
```

Campos de `config/deploy.example.json`:

```json
{
  "tenantId": "00000000-0000-0000-0000-000000000000",
  "expectedAdminUpn": "admin@contoso.onmicrosoft.com",
  "spoHostname": "contoso.sharepoint.com",
  "spoAdminUrl": "https://contoso-admin.sharepoint.com",
  "pnpClientId": "00000000-0000-0000-0000-000000000000",
  "pnpAppDisplayName": "PnP-Places-QRCheckIn-Admin",
  "appCatalogRelativePath": "/sites/appcatalog",
  "siteRelativePath": "/sites/CheckIn",
  "siteTitle": "Microsoft Places Check-In",
  "siteLcid": 1046,
  "timeZoneId": 13,
  "pageName": "checkin.aspx",
  "grantAllInternalUsersRead": true,
  "defaultPlaceId": "",
  "qrGeneration": {
    "autoDiscoverFromGraph": true,
    "includeBuildings": true,
    "includeFloors": true,
    "includeDesks": true,
    "includeRooms": true,
    "outputDirectory": "assets/qr/generated",
    "staticPlaces": []
  }
}
```

| Campo | Descrição |
| --- | --- |
| `tenantId` | GUID do tenant Entra ID (substituir o placeholder). |
| `expectedAdminUpn` | UPN esperado da conta administradora para guarda contra login no tenant errado. |
| `spoHostname` | Hostname do SharePoint Online (ex.: `contoso.sharepoint.com`). |
| `spoAdminUrl` | URL do Admin Center (ex.: `https://contoso-admin.sharepoint.com`). Derivada automaticamente se omitida. |
| `pnpClientId` | Client ID do App Registration do `PnP.PowerShell` v3. Pode ser criado e salvo automaticamente pelo script `01` com `-RegisterPnPAppIfMissing -UpdateConfigFile`. |
| `appCatalogRelativePath` | Caminho relativo do Tenant App Catalog (padrão `/sites/appcatalog`). |
| `siteRelativePath` | Caminho relativo do Communication Site onde ficará a página de check-in (padrão `/sites/CheckIn`). |
| `siteLcid` / `timeZoneId` | Idioma (`1046` = pt-BR, `1033` = en-US) e fuso horário SharePoint (`13` = Brasília). |
| `pageName` | Nome da página moderna `SingleWebPartAppPage` (padrão `checkin.aspx`). |
| `grantAllInternalUsersRead` | Concede leitura (`Read`) ao grupo de todos os usuários internos no site de check-in. |
| `defaultPlaceId` | UUID opcional gravado na propriedade da Web Part caso a URL seja aberta sem `?placeId=`. |
| `qrGeneration` | Controla descoberta automática via Graph, filtros (`includeBuildings`, `includeFloors`, `includeDesks`, `includeRooms`), diretório de saída (`assets/qr/generated`) e lista `staticPlaces`. |

---

## 3. Opção A — Deploy Completo em 1 Comando (`05`)

```powershell
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -AutoInstallModules `
  -RegisterPnPAppIfMissing
```

Parâmetros úteis do orquestrador `05-Deploy-AllAndVerify.ps1`:
- `-WhatIf`: suportado de forma uniforme nos **5 scripts (`01`–`05`)** via `[CmdletBinding(SupportsShouldProcess)]`, permitindo simular todas as etapas sem alterar o tenant.
- `-RebuildPackage`: recompila `places-qr-checkin.sppkg` antes da etapa `02`.
- `-SkipPermissionApproval`: pula o merge incremental de `oauth2PermissionGrants` na etapa `02`.
- `-SkipQrGeneration`: pula a etapa `04`.
- `-VerifyOnly`: executa apenas verificação somente leitura.
- `-Uninstall` (com `-RemoveSite`, `-SkipRecycleBin` e `-RevokeSharedSpfxPermissions` opcionais): inicia reversão segura (detalhada na Seção 7).

---

## 4. Opção B — Execução Etapa por Etapa (`01` → `04`)

### Etapa 01 — Pré-requisitos, Inventário e App Entra ID para PnP v3

O `PnP.PowerShell` v3 exige um **App Registration próprio** no Entra ID (não existe mais app multi-tenant global padrão). O script `01` valida o ambiente, consulta metadados do tenant/Places e pode criar automaticamente o app PnP em processo isolado:

```powershell
pwsh -NoProfile -File .\deploy\01-Test-PrerequisitesAndBootstrap.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -AutoInstallModules `
  -RegisterPnPAppIfMissing `
  -UpdateConfigFile
```

> **Separação PnP vs Graph:** ao criar manualmente o App Registration para PnP, atribua apenas permissões delegadas do SharePoint Online (ex.: `AllSites.FullControl`). Não misture escopos Graph no mesmo app para evitar prompts interativos inesperados.

### Etapa 02 — Tenant App Catalog, Upload `.sppkg` e Permissões Incrementais

```powershell
pwsh -NoProfile -File .\deploy\02-Deploy-SPFxPackageAndPermissions.ps1 `
  -ConfigPath .\config\deploy.local.json
```

O que acontece nesta etapa:
1. **PnP isolado:** verifica se o Tenant App Catalog existe e está pronto validando **`BaseTemplate -eq 330`** (agnóstico ao idioma — em inglês o título é `"Apps for SharePoint"`, em português `"Aplicativos para SharePoint"`, nunca `"AppCatalog"` fixo).
   - **Tempo real de propagação:** se o App Catalog for recém-criado via `Register-PnPAppCatalogSite`, o provisionamento inicial pode levar **2 a 5 minutos**.
2. Faz upload e publicação tenant-wide do pacote `src/spfx-checkin/sharepoint/solution/places-qr-checkin.sppkg` (`skipFeatureDeployment: true`).
3. **Microsoft Graph isolado:** garante `accountEnabled = true` no principal `08e18876-6177-487e-b8b5-cf950c1e598c` (`SharePoint Online Web Client Extensibility`) e executa **merge incremental** em `oauth2PermissionGrants` (`AllPrincipals`) para `User.Read`, `Calendars.ReadWrite` e `Place.Read.All` — **preservando todos os escopos já concedidos** a outras soluções SPFx no tenant.

> **Por que não usamos `Enable-PnPTenantServicePrincipal`?** Quando o app PnP possui apenas escopos SharePoint (`AllSites.FullControl`) sem escopos Graph, `Enable-PnPTenantServicePrincipal` pode travar aguardando prompt interativo. O subprocesso Graph isolado torna a operação 100% determinística.

### Etapa 03 — Communication Site e Página `SingleWebPartAppPage`

```powershell
pwsh -NoProfile -File .\deploy\03-Provision-CheckInSiteAndPage.ps1 `
  -ConfigPath .\config\deploy.local.json
```

O que acontece nesta etapa (somente `PnP.PowerShell`):
1. Cria (ou reutiliza de forma idempotente) o Communication Site em `https://contoso.sharepoint.com/sites/CheckIn`.
2. Quando `grantAllInternalUsersRead` for `true`, concede leitura ao grupo de usuários internos.
3. Resolve o app pelo **Item ID** do App Catalog (não apenas `ProductId`) e garante a instalação no site.
4. Cria a página moderna (`checkin.aspx`), aguarda o registro do componente SPFx (`91e8db6f-8b76-4fd9-a24d-1ea8b8419c2c`, normalizando chaves `{...}` retornadas pelo `PnP.PowerShell 3.4.1`), aplica a Web Part em layout `SingleWebPartAppPage` e publica a página.
5. **Tempo observado em tenant real:** em reexecução idempotente, o provisionamento e a publicação são concluídos em **~21 segundos**.

### Etapa 04 — Exportação de QR Codes e Cartazes A4

```powershell
pwsh -NoProfile -File .\deploy\04-Export-PlacesQrCodes.ps1 `
  -ConfigPath .\config\deploy.local.json
```

Para gerar apenas com `staticPlaces` (sem consultar o Graph):

```powershell
pwsh -NoProfile -File .\deploy\04-Export-PlacesQrCodes.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -StaticOnly `
  -OutputDirectory .\assets\qr\custom
```

O script invoca `tools/generate-qr-codes.mjs`, que gera:
- Imagens `<slug>.png` e `<slug>.svg`
- `qr-manifest.json`
- `printable-cards.html` (layout pronto para impressão em A4)

> **UTF-8 com BOM:** caso você edite manualmente um JSON de entrada no Windows PowerShell 5.1, o gerador Node remove automaticamente o caractere `\uFEFF` antes de executar `JSON.parse`.

---

## 5. Verificação Read-Only (`-VerifyOnly`)

Após a implantação, execute o healthcheck somente leitura:

```powershell
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -VerifyOnly
```

> **Matriz de validação em tenant real:**
> - **Validados ao vivo:** etapas `01`, `02`, `03` (incluindo reexecução idempotente), `04` (com `includeRooms: true`), guardrails CLI/`-WhatIf` (6/6), **`05 -VerifyOnly`** (positivo `exit 0` via `sitePagesList` e negativo `exit 1` pós-rollback), **`05 -Uninstall -Force`** (removendo página, app do site e item do App Catalog por `UniqueId`) e re-deploy ponta a ponta via `05 -SkipQrGeneration -Force`.
> - **Validados apenas via AST / testes unitários / `-WhatIf`:** flags opcionais `-RemoveSite`, `-SkipRecycleBin` e `-RevokeSharedSpfxPermissions` do `-Uninstall`.
> - Em execução ao vivo, tanto a descoberta Graph da etapa `04` quanto o `-VerifyOnly` da etapa `05` exigem sessão interativa concluída no navegador ou no Web Account Manager (WAM) do Windows.

---

## 6. Validação Manual de Ponta a Ponta

1. Abra a URL gerada em um navegador desktop ou celular autenticado:
   `https://contoso.sharepoint.com/sites/CheckIn/SitePages/checkin.aspx?placeId=11111111-1111-4111-8111-111111111111`
2. Confirme que o botão de check-in é exibido (sem disparo automático).
3. Clique no botão e valide a confirmação após a re-leitura no Microsoft Graph.
4. Repita com um `placeId` de mesa reservável (com reserva ativa para o mesmo usuário) para validar o fluxo `checkInClaim`.

---

## 7. Reversão Segura (`-Uninstall`)

Para remover a instalação do site e do App Catalog sem afetar outras soluções SPFx do tenant:

```powershell
# Remove a página/app do site (preserva site e escopos compartilhados)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -Uninstall

# Opcional: remover também o site de check-in (enviando para a lixeira do SharePoint Admin)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -Uninstall `
  -RemoveSite

# Opcional: remover o site permanentemente (pula a lixeira; exige -Uninstall e -RemoveSite)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -Uninstall `
  -RemoveSite `
  -SkipRecycleBin

# Opcional (uso cuidadoso): revogar cirurgicamente apenas Calendars.ReadWrite e Place.Read.All
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -Uninstall `
  -RevokeSharedSpfxPermissions
```

> **Resolução de `UniqueId` no App Catalog:** durante o `-Uninstall`, o script `05` localiza o pacote por `Id` (`UniqueId`), `ProductId` e `Title`, executa `Uninstall-PnPApp` no site antes da remoção do catálogo e passa `$existingApp.Id` (com `-Force` dinâmico conforme suporte da versão do `PnP.PowerShell`) para `Unpublish-PnPApp` e `Remove-PnPApp`. Isso evita falhas quando o `Id` interno do App Catalog difere do `ProductId` declarado no manifesto `.sppkg`.
>
> **Atenção:** `User.Read` e quaisquer outros escopos pré-existentes no principal `08e18876-6177-487e-b8b5-cf950c1e598c` **nunca** são revogados automaticamente, pois podem estar em uso por outras Web Parts SPFx no tenant.

---

## 8. Alternativa Nativa: Workplace Check-In por Wi-Fi

Se o seu objetivo for exclusivamente **presença automática no prédio** (sem QR Code físico em cada mesa ou sala) e com forte sinal de presença física, avalie a política nativa do Microsoft Teams / Microsoft Places baseada em redes Wi-Fi corporativas (**`CsTeamsWorkLocationDetectionPolicy`**):

| Critério | QR Check-In (esta solução SPFx) | Workplace Check-In por Wi-Fi (`CsTeamsWorkLocationDetectionPolicy`) |
| --- | --- | --- |
| **Gatilho** | Leitura de QR Code + clique explícito do usuário | Detecção automática de rede Wi-Fi corporativa no cliente Teams |
| **Granularidade** | Prédio, andar e **mesa/sala específica (`checkInClaim`)** | Prédio / escritório |
| **Prova física** | Moderada (URL HTTPS pública com `?placeId=`) | Alta (presença real no BSSID/sub-rede corporativa) |
| **Infraestrutura / mapeamento** | Apenas impressão de cartazes A4 | Mapeamento contínuo de BSSIDs/APs e política Teams |
| **Licenciamento** | Places Core para prédio/andar; `MCOCAP` para mesa reservável | Requer verificação de elegibilidade do recurso no Microsoft Places / Teams |

As duas abordagens podem coexistir: use Wi-Fi para presença automática no prédio e QR Codes nas mesas reserváveis para confirmar o `checkInClaim` e evitar *AutoRelease*.
