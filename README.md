# Microsoft Places QR Check-In (SPFx)

[![Gitleaks Secret Scan](https://github.com/elliveltho/m365-places-qr-checkin/actions/workflows/gitleaks.yml/badge.svg)](https://github.com/elliveltho/m365-places-qr-checkin/actions/workflows/gitleaks.yml)
![SPFx 1.24.2](https://img.shields.io/badge/SPFx-1.24.2-0078D4?logo=microsoftsharepoint&logoColor=white)
![PowerShell 7+](https://img.shields.io/badge/PowerShell-7%2B-5391FE?logo=powershell&logoColor=white)
![Microsoft Graph v1.0](https://img.shields.io/badge/Microsoft%20Graph-v1.0-0078D4?logo=microsoft&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-2ea44f)

Solução open-source, multi-tenant e baseada em **SharePoint Framework (SPFx)** para check-in híbrido no **Microsoft Places** via QR Code. Um único pacote `.sppkg` e uma única página moderna (`SingleWebPartAppPage`) atendem tanto a **presença no escritório (prédio ou andar)** quanto ao **check-in de estações de trabalho reserváveis (mesas e salas)**, usando exclusivamente endpoints delegados do **Microsoft Graph v1.0**.

> **Zero infraestrutura dedicada:** não exige Azure Functions, bancos de dados externos, segredos de aplicativo ou webhooks. Todo o processamento ocorre no navegador do usuário autenticado no SharePoint Online / Microsoft Teams.

---

## Comparativo dos Modos de Check-In

| Aspecto | Modo Escritório (Prédio / Andar) | Modo Estação de Trabalho (Mesa / Sala) |
| --- | --- | --- |
| **Tipos de `placeId` suportados** | `building`, `floor` (e mesas `dropInPlaceMode` como fallback de presença) | `desk`, `room` com `reservablePlaceMode` e caixa de correio configurada |
| **Objetivo** | Registrar que o colaborador está presencialmente no prédio hoje | Confirmar presença em uma reserva ativa (`checkInClaim`) e evitar *AutoRelease* |
| **Endpoint Graph de escrita** | `POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation` | `POST /places/{deskPlaceId}/checkIns` (+ atualização opcional do `WorkLocation`) |
| **Correlação exigida** | Resoluções de hierarquia (`floor` → `building`) até o `buildingPlaceId` | Evento ativo no `calendarView` correlacionado via **`iCalUId`** (nunca `event.id`) |
| **Licenciamento Microsoft** | **Microsoft Places Core — Custo zero adicional** | **Microsoft Teams Shared Space (`MCOCAP`)** ou regra transitória **Teams Premium** (veja [docs/LICENSING-MATRIX.md](docs/LICENSING-MATRIX.md)) |
| **Privacidade em conflito** | Consulta apenas o próprio usuário (`/me`) | Cenário C (mesa ocupada por terceiro) usa apenas `availabilityView`, **zero PII** |

---

## Arquitetura em Alto Nível

```mermaid
flowchart LR
    QR["QR Code impresso\n(URL + ?placeId=UUID)"] --> Mobile["Celular / Navegador\n(SharePoint Online / Teams)"]
    Mobile --> SPFx["Web Part SPFx 1.24.2\nOfficeCheckInWebPart\n(id: 91e8db6f-...)"]
    SPFx -->|"MSGraphClientV3\n(Allowlist: 8 endpoints v1.0)"| Graph["Microsoft Graph v1.0"]
    Graph --> Places["Microsoft Places\n(Prédios, Andares, Mesas, Salas)"]
    Graph --> WorkLoc["Work Hours & Locations\n(setCurrentLocation)"]
    Graph --> Cal["Calendário / Schedule\n(calendarView & getSchedule)"]
    Graph --> Claims["Check-In Claims\n(/places/{id}/checkIns)"]
```

Para os diagramas de sequência detalhados, allowlist fechada de endpoints e controles de segurança/privacidade, consulte [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

---

## Quick Start (Deploy em 1 Comando)

1. Copie o arquivo de exemplo e preencha os dados do seu tenant (este arquivo já está no `.gitignore` e nunca deve ser versionado):

```powershell
Copy-Item .\config\deploy.example.json .\config\deploy.local.json
```

2. Edite `config/deploy.local.json` com `tenantId`, `expectedAdminUpn`, `spoHostname` e `spoAdminUrl` (o campo `pnpClientId` pode ser preenchido automaticamente pelo bootstrap).

3. Execute o orquestrador ponta a ponta em **PowerShell 7+**:

```powershell
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 `
  -ConfigPath .\config\deploy.local.json `
  -AutoInstallModules `
  -RegisterPnPAppIfMissing
```

4. Para apenas verificar o ambiente (somente leitura) ou reverter com segurança:

```powershell
# Simulação segura sem alterar o tenant (-WhatIf disponível em todos os scripts 01–05)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -WhatIf

# Healthcheck read-only
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -VerifyOnly

# Reversão segura (mantém escopos compartilhados de outras soluções SPFx)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -Uninstall

# Reversão removendo também o site permanentemente (-SkipRecycleBin exige -Uninstall -RemoveSite)
pwsh -NoProfile -File .\deploy\05-Deploy-AllAndVerify.ps1 -ConfigPath .\config\deploy.local.json -Uninstall -RemoveSite -SkipRecycleBin
```

> **Dica (WAM no Windows):** janelas de autenticação interativa (`Connect-MgGraph` / `Connect-PnPOnline`) podem abrir atrás do terminal. Verifique a barra de tarefas se parecer aguardando.

Guia completo multi-tenant: [docs/DEPLOYMENT-GUIDE.md](docs/DEPLOYMENT-GUIDE.md).

---

## Pipeline de Implantação (5 Scripts `.ps1`)

Todos os scripts vivem em `deploy/` e importam o módulo compartilhado `deploy/PlacesDeploy.Common.psm1`. `PnP.PowerShell` e `Microsoft.Graph.Authentication` **nunca** são carregados no mesmo processo `pwsh` para evitar conflitos de assemblies MSAL.

| Script | Responsabilidade | Módulos isolados |
| --- | --- | --- |
| [`deploy/01-Test-PrerequisitesAndBootstrap.ps1`](deploy/01-Test-PrerequisitesAndBootstrap.ps1) | Valida pré-requisitos, descobre metadados do tenant e inventário do Places, e faz bootstrap opcional do App Registration PnP no Entra ID | Microsoft Graph + subprocesso isolado |
| [`deploy/02-Deploy-SPFxPackageAndPermissions.ps1`](deploy/02-Deploy-SPFxPackageAndPermissions.ps1) | Valida/provisiona o Tenant App Catalog (`BaseTemplate -eq 330`), envia/publica `places-qr-checkin.sppkg` e aplica merge incremental em `oauth2PermissionGrants` | PnP (SPO) + subprocesso Graph isolado |
| [`deploy/03-Provision-CheckInSiteAndPage.ps1`](deploy/03-Provision-CheckInSiteAndPage.ps1) | Cria/valida o Communication Site, concede leitura opcional aos usuários internos, instala o app e publica a página `SingleWebPartAppPage` | Somente `PnP.PowerShell` |
| [`deploy/04-Export-PlacesQrCodes.ps1`](deploy/04-Export-PlacesQrCodes.ps1) | Descobre prédios/andares/mesas/salas (`includeRooms: true`) via Graph (ou usa `staticPlaces`), suporta `-WhatIf` e gera PNG/SVG, manifesto e cartazes A4 via `tools/generate-qr-codes.mjs` | Somente `Microsoft.Graph.Authentication` |
| [`deploy/05-Deploy-AllAndVerify.ps1`](deploy/05-Deploy-AllAndVerify.ps1) | Orquestrador mestre: executa `01` → `04` em subprocessos isolados, oferece `-WhatIf`, `-VerifyOnly` (read-only) e `-Uninstall` (com `-RemoveSite` / `-SkipRecycleBin`) | Subprocessos `pwsh` isolados |
| [`deploy/PlacesDeploy.Common.psm1`](deploy/PlacesDeploy.Common.psm1) | Módulo auxiliar: resolução de módulos em pastas OneDrive (`Documents` / `Documentos`), validação/gravação de config, sanitização recursiva de logs (incluindo JWT `eyJ...`) e `Invoke-IsolatedPwshScript` com `| Out-Host` | Sem dependência de rede |

---

## Estrutura do Repositório

```text
.
├── assets/qr/examples/           # Exemplos públicos fictícios (Contoso HQ): PNG, SVG, manifesto e A4 HTML
├── config/
│   └── deploy.example.json       # Modelo de configuração multi-tenant (sem dados reais)
├── deploy/
│   ├── 01-Test-PrerequisitesAndBootstrap.ps1
│   ├── 02-Deploy-SPFxPackageAndPermissions.ps1
│   ├── 03-Provision-CheckInSiteAndPage.ps1
│   ├── 04-Export-PlacesQrCodes.ps1
│   ├── 05-Deploy-AllAndVerify.ps1
│   └── PlacesDeploy.Common.psm1
├── docs/
│   ├── ARCHITECTURE.md           # Sequências Mermaid, allowlist Graph, privacidade e segurança
│   ├── DEPLOYMENT-GUIDE.md       # Passo a passo multi-tenant, tempos reais e rollback
│   ├── LICENSING-MATRIX.md       # Places Core vs MCOCAP vs Teams Premium
│   └── TROUBLESHOOTING.md        # Erros reais de implantação, WAM e HTTP 403/404
├── src/spfx-checkin/             # Projeto SPFx 1.24.2 (Heft 1.3.2, ESLint 9, TypeScript 5.8, Jest)
│   ├── config/package-solution.json
│   └── src/webparts/officeCheckIn/
│       ├── OfficeCheckInWebPart.ts
│       ├── OfficeCheckInWebPart.manifest.json
│       └── services/
│           ├── PlacesHybridGraphService.ts
│           └── PlacesHybridGraphService.test.ts
├── tools/
│   └── generate-qr-codes.mjs     # Gerador PNG/SVG + manifesto + cartazes A4 (remove BOM UTF-8)
├── CONTRIBUTING.md
├── LICENSE                       # MIT
├── SECURITY.md
└── README.md
```

---

## QR Codes & Cartazes A4 Imprimíveis

Cada QR Code contém **exclusivamente** a URL HTTPS da página SharePoint acrescida do parâmetro público `?placeId=<UUID>`. **Zero tokens, zero credenciais e zero PII.**

Exemplos prontos para visualização e impressão em [`assets/qr/examples/`](assets/qr/examples/):

- Cartazes A4 prontos para impressão: [`assets/qr/examples/printable-cards.html`](assets/qr/examples/printable-cards.html)
- Manifesto de exemplo: [`assets/qr/examples/qr-manifest.json`](assets/qr/examples/qr-manifest.json)
- **4 exemplos públicos** (`Contoso HQ`) em [`assets/qr/examples/`](assets/qr/examples/): prédio (`contoso-hq-building.png/.svg`), andar (`contoso-hq-floor-2.png/.svg`), mesa (`contoso-hq-desk-2a-01.png/.svg`) e sala reservável (`contoso-hq-room-2b.png/.svg`, badge `SALA RESERVÁVEL / MEETING ROOM`).

Para gerar seus próprios exemplos localmente ou a partir de um JSON customizado:

```powershell
# Regerar exemplos fictícios
node .\tools\generate-qr-codes.mjs --examples

# Gerar usando dados estáticos configurados em deploy.local.json
pwsh -NoProfile -File .\deploy\04-Export-PlacesQrCodes.ps1 -ConfigPath .\config\deploy.local.json -StaticOnly
```

---

## Compilação da Solução SPFx

Pré-requisitos de build (conforme `src/spfx-checkin/package.json`):
- **Node.js**: `>=22.14.0 <23.0.0 || >=24.0.0 <25.0.0 || >=26.0.0 <27.0.0`
- **npm** (com dependências instaladas em `src/spfx-checkin`)

```powershell
Set-Location .\src\spfx-checkin
npm install
npm run build
```

O comando `npm run build` executa:

```text
heft test --clean --production && heft package-solution --production
```

Identificadores públicos da solução:

| Identificador | GUID |
| --- | --- |
| Solution ID (`places-qr-checkin.sppkg`) | `9443f634-319b-4144-abc3-e2add5857da2` |
| Feature ID | `16bec98d-d1e3-4954-b816-5237bfaaadb9` |
| Web Part ID (`OfficeCheckInWebPart`) | `91e8db6f-8b76-4fd9-a24d-1ea8b8419c2c` |

---

## Qualidade, Testes e Status de Validação

- **Testes unitários (Jest):** `38/38` aprovados em [`PlacesHybridGraphService.test.ts`](src/spfx-checkin/src/webparts/officeCheckIn/services/PlacesHybridGraphService.test.ts) (incluindo salas `#microsoft.graph.room`, `isAllDay`, `YYYY-MM-DD`, frações de segundo de 7 dígitos, `iCalUId` com `+/=`, HTTP `429`/`503` com `Retry-After` e ciclos por alias).
- **Build SPFx 1.24.2:** `0` erros e `0` warnings, gerando `places-qr-checkin.sppkg` (`31.876 bytes`).
- **Scripts PowerShell:** exatamente `5` scripts `.ps1` (`01`–`05`, todos com suporte a `-WhatIf` via `[CmdletBinding(SupportsShouldProcess)]`) + `1` módulo `.psm1`, todos com `0` erros de sintaxe AST.
- **Segurança:** allowlist fechada de 8 endpoints Graph v1.0, zero auto-check-in, bloqueio contra duplo clique concorrente (`_fetchInFlight` / `_submitting`), validação HTTPS sem credenciais embutidas, escape XSS com `escape` (`@microsoft/sp-lodash-subset`), sanitização recursiva de logs (incluindo redação de JWT `eyJ...`) e proteção contra sobrescrita de permissões em `oauth2PermissionGrants`.
- **Status honesto de validação:**
  - **Validados ao vivo em tenant real:** ciclo completo de implantação, verificação, reversão e re-implantação — `01` (bootstrap com `building`, `floor`, `desk`, `room`), `02` (App Catalog `BaseTemplate -eq 330`, upload/publicação do `.sppkg` `31.875 bytes` e merge incremental em `oauth2PermissionGrants`), `03` (Communication Site, leitura para usuários internos, página `SingleWebPartAppPage` e reexecução idempotente sem duplicação em ~33s), `04` (descoberta incluindo `room` com `includeRooms: true` + QR codes e cartazes A4), guardrails de CLI/`-WhatIf` (6/6), **`05 -VerifyOnly`** (confirmando `SingleWebPartAppPage` e `WebPartId` via `sitePagesList` — `exit 0`), **`05 -Uninstall -Force`** (removendo página, desinstalando do site e removendo do App Catalog por `UniqueId` — `exit 0` + prova negativa `-VerifyOnly` `exit 1`) e **re-implantação completa** via `05 -SkipQrGeneration -Force` (`exit 0`, ~2m14s).
  - **Não executados destrutivamente ao vivo (validados via AST/unit/`-WhatIf`):** flags opcionais `-RemoveSite`, `-SkipRecycleBin` e `-RevokeSharedSpfxPermissions` do `-Uninstall`.

---

## Documentação

- [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) — Arquitetura, diagramas Mermaid, allowlist Graph, `id !== iCalUId` e privacidade LGPD/GDPR.
- [docs/DEPLOYMENT-GUIDE.md](docs/DEPLOYMENT-GUIDE.md) — Implantação multi-tenant passo a passo, tempos de propagação, verificação e rollback.
- [docs/LICENSING-MATRIX.md](docs/LICENSING-MATRIX.md) — Matriz de licenciamento (Places Core vs `MCOCAP` vs Teams Premium).
- [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) — Soluções para lições reais de implantação, WAM, App Catalog e erros HTTP 403/404.
- [SECURITY.md](SECURITY.md) — Política de segurança, escopos delegados e divulgação responsável.
- [CONTRIBUTING.md](CONTRIBUTING.md) — Padrões de código, checklist de sanitização e fluxo de PR.
- [LICENSE](LICENSE) — Licença MIT.

---

## Autor e Portfólio

Mantido por **Elliveltho Barbosa** — [github.com/elliveltho](https://github.com/elliveltho)

- **[m365-toolkit](https://github.com/elliveltho/m365-toolkit)** — Toolkit PowerShell 7 read-only para auditoria e governança Microsoft 365 (MS-102)
- **[certifica-studio](https://github.com/elliveltho/certifica-studio)** — Engenharia de conteúdo educacional e laboratórios práticos para certificações Microsoft (MS-102, MD-102)
- **[infraestrutura-ia](https://github.com/elliveltho/infraestrutura-ia)** — Arquitetura de referência Zero Trust para operação de IA local multi-agente
