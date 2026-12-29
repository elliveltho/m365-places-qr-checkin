# Changelog

Todas as mudanças relevantes deste projeto são documentadas neste arquivo seguindo [Semantic Versioning](https://semver.org/lang/pt-BR/).

## [1.0.1] - 2026-12-29

### Adicionado
- **Suporte completo a salas reserváveis (`#microsoft.graph.room`) ponta a ponta:**
  - Fallback para a propriedade raiz `emailAddress` em `PlacesHybridGraphService.ts` (salas Graph não expõem `mailboxDetails.emailAddress` como mesas).
  - Descoberta controlada por `includeRooms` (padrão `true`) nos scripts `01-Test-PrerequisitesAndBootstrap.ps1` e `04-Export-PlacesQrCodes.ps1` (e em `config/deploy.example.json`).
  - Interface dedicada com badge localizado (`badgeRoom`, PT-BR e EN-US) em `OfficeCheckInWebPart.ts`.
  - Badge `SALA RESERVÁVEL / MEETING ROOM` no template `printable-cards.html` e exemplo público `contoso-hq-room-2b.png/.svg` em `assets/qr/examples/`.
- **Guardrails de execução e rollback nos scripts PowerShell:**
  - `[CmdletBinding(SupportsShouldProcess)]` (`-WhatIf`) em `04-Export-PlacesQrCodes.ps1`, uniformizando o suporte a `-WhatIf` nos 5 scripts (`01`–`05`).
  - Switch `-SkipRecycleBin` (restrito ao uso conjunto com `-Uninstall -RemoveSite`) em `05-Deploy-AllAndVerify.ps1`.
- **Resiliência HTTP e sanitização reforçada:**
  - Helpers `isThrottlingOrUnavailableError` e `getFriendlyGraphErrorMessage` para tratar respostas HTTP `429`/`503` com leitura de `Retry-After` (sem retry automático em operações `POST`).
  - Redação recursiva de tokens JWT brutos (`eyJ...`) em `Remove-SensitiveFields` (`deploy/PlacesDeploy.Common.psm1`).
- **Suíte expandida de testes unitários:** **38 testes Jest** aprovados (incluindo salas `#microsoft.graph.room`, eventos `isAllDay`, datas `YYYY-MM-DD`, frações de segundo de 7 dígitos, `iCalUId` com caracteres `+/=`, erros `429`/`503` com `Retry-After` e ciclos por alias na hierarquia).

### Corrigido
- **`deploy/02-Deploy-SPFxPackageAndPermissions.ps1`:** eliminados 3 casos de *array unrolling* (`= if (...) { @(...) }`) no subprocesso Microsoft Graph isolado (`$graphSpList`, `$spfxSpList`, `$grantValues`), que causavam `Cannot index into a null array` quando a consulta retornava exatamente 1 objeto.
- **`deploy/PlacesDeploy.Common.psm1` e `deploy/05-Deploy-AllAndVerify.ps1`:** redirecionamento `| Out-Host` em subprocessos `pwsh` isolados, impedindo que avisos do WAM poluam o *return pipeline* (evitando retorno `Object[]` inesperado em `$verifyResult.allChecksPassed`).
- **`deploy/05-Deploy-AllAndVerify.ps1` (`-Uninstall`):** correspondência resiliente no App Catalog por `Id` (`UniqueId`), `ProductId` e `Title`; execução de `Uninstall-PnPApp` no site antes da remoção do catálogo; passagem dinâmica de `-Force` e uso consistente de `$existingApp.Id` em `Unpublish-PnPApp` e `Remove-PnPApp`.
- **`deploy/05-Deploy-AllAndVerify.ps1` (`-VerifyOnly`):** fallback multi-etapas para localizar páginas `SingleWebPartAppPage` (`/pages` sem cast → `canvasLayout` → busca direta na biblioteca `Site Pages` por `displayName` localizado como `Site Pages`, `Páginas do Site`, `Páginas del sitio`, `Pages du site`, etc., com consulta explícita a `/items/{id}/fields` e `/versions`).
- **`PlacesHybridGraphService.ts`:** parse seguro de datas `YYYY-MM-DD` e timestamps com frações de segundo de 7 dígitos, avaliação correta de eventos `isAllDay` em fuso local e proteção contra ciclos por alias em `_populateAncestors`.
- **`OfficeCheckInWebPart.ts`:** bloqueio estrito contra duplo clique concorrente (`_fetchInFlight` / `_submitting`), limpeza de estado em erro de URL e validação HTTPS sem credenciais embutidas.
- **Pacote SPFx recompilado:** `src/spfx-checkin/sharepoint/solution/places-qr-checkin.sppkg` atualizado (`31.876 bytes`, `0` erros e `0` warnings).

## [1.0.0] - 2026-12-29

### Adicionado
- **Web Part SPFx `1.24.2` híbrida (`OfficeCheckInWebPart`):**
  - **Modo Escritório (Prédio / Andar — custo zero adicional):** validação autoritativa do local no Microsoft Graph v1.0 e atualização de `Work Location` via `setCurrentLocation` com releitura obrigatória de confirmação.
  - **Modo Estação de Trabalho (Mesa / Sala reservável):** suporte aos Cenários A (pronto para check-in com `iCalUId`), B (sem reserva / livre), C (ocupada por terceiro sem exposição de PII), D (check-in já confirmado), reserva futura hoje, aceitação pendente e mesas `dropInPlaceMode`.
  - Interface mobile-first bilíngue automática (PT-BR / EN-US), acessível (`aria-live="polite"`, `role="status"`), escape XSS em todos os valores dinâmicos e zero auto-check-in.
  - Pacote pré-compilado incluído em `src/spfx-checkin/sharepoint/solution/places-qr-checkin.sppkg` (`29.799 bytes`).
- **Motor Microsoft Graph (`PlacesHybridGraphService.ts`):**
  - Allowlist fechada de 8 endpoints delegados v1.0 (`User.Read`, `Calendars.ReadWrite`, `Place.Read.All`).
  - Releitura com tolerância a propagação eventual (sem repetir `POST`).
  - **26 testes unitários Jest** cobrindo todos os fluxos, validações de UUID, URLs e privacidade.
- **Suíte de 5 scripts PowerShell 7+ multi-tenant (`deploy/`):**
  - `PlacesDeploy.Common.psm1`: resolução automática de módulos (incluindo pastas OneDrive `Documents`/`Documentos`), sanitização recursiva de logs e execução isolada de subprocessos (prevenindo conflitos MSAL entre PnP e Graph).
  - `01-Test-PrerequisitesAndBootstrap.ps1`: verificação de pré-requisitos, autodescoberta do SharePoint Online e Microsoft Places, e bootstrap opcional do App Registration PnP v3.
  - `02-Deploy-SPFxPackageAndPermissions.ps1`: provisionamento/validação idempotente do Tenant App Catalog (`BaseTemplate -eq 330`), upload/publicação do `.sppkg` (`SkipFeatureDeployment`) e *merge incremental* seguro em `oauth2PermissionGrants` (`AllPrincipals`) no principal compartilhado `08e18876-6177-487e-b8b5-cf950c1e598c`.
  - `03-Provision-CheckInSiteAndPage.ps1`: criação idempotente do Communication Site, leitura opcional para usuários internos, detecção normalizada de GUIDs com `{}` no `PnP.PowerShell 3.4.1` e publicação de `SingleWebPartAppPage`.
  - `04-Export-PlacesQrCodes.ps1`: descoberta automática de prédios, andares e mesas via Graph (ou `staticPlaces`) e geração de QR Codes + cartazes A4.
  - `05-Deploy-AllAndVerify.ps1`: orquestrador único ponta a ponta com `-VerifyOnly` (read-only) e `-Uninstall` (rollback seguro).
- **Gerador de QR Codes e Cartazes A4 (`tools/generate-qr-codes.mjs`):**
  - Exporta `.png` (600px, ECC `M`), `.svg`, `qr-manifest.json` e `printable-cards.html` (layout A4 pronto para impressão), removendo automaticamente UTF-8 BOM gerado pelo Windows PowerShell 5.1.
  - Exemplos públicos sanitizados (`Contoso HQ`) em `assets/qr/examples/`.
- **Documentação completa para replicação e uso open-source:**
  - `README.md`, `docs/ARCHITECTURE.md`, `docs/DEPLOYMENT-GUIDE.md`, `docs/LICENSING-MATRIX.md`, `docs/TROUBLESHOOTING.md`, `SECURITY.md`, `CONTRIBUTING.md` e `LICENSE` (MIT).

### Segurança
- Zero tokens, zero segredos e zero PII em QR Codes, logs ou arquivos rastreados no Git.
- Separação estrita entre `config/deploy.example.json` (versionado) e `config/deploy.local.json` (ignorado).
- Auditoria final confirmando **0 vazamentos** em 100% dos arquivos publicáveis e no interior do `.sppkg`.
