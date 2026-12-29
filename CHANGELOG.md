# Changelog

Todas as mudanças relevantes deste projeto são documentadas neste arquivo seguindo [Semantic Versioning](https://semver.org/lang/pt-BR/).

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
