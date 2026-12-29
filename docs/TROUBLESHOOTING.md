# Troubleshooting — Microsoft Places QR Check-In

Este guia reúne as **lições reais validadas em implantação**, além dos erros HTTP 403/404 e problemas de autenticação mais comuns no SharePoint Framework e Microsoft Graph.

---

## 1. Lições Reais Validadas em Implantação

### 1.1 Array unrolling no PowerShell ao consultar Graph (`01`)
- **Sintoma:** `GET /v1.0/applications?$filter=...` retorna exatamente 1 aplicativo, mas `$apps[0]` retorna `$null` ou falha ao acessar propriedades.
- **Causa raiz:** no PowerShell, expressões como `$var = if ($cond) { @($resp['value']) }` sofrem *array unrolling* quando o retorno tem apenas 1 elemento, convertendo o array em uma `Hashtable` escalar. Indexar `[0]` em uma `Hashtable` procura a chave literal `0`.
- **Solução aplicada em `deploy/01-Test-PrerequisitesAndBootstrap.ps1`:** inicializar `$apps = @()` fora do bloco `if` e validar chaves antes de indexar.

### 1.2 Título localizado da biblioteca do Tenant App Catalog (`02`)
- **Sintoma:** script `02` acusa que o App Catalog não existe ou não consegue localizar a lista `"AppCatalog"` após `Register-PnPAppCatalogSite`.
- **Causa raiz:** o título interno da biblioteca **não** é fixo `"AppCatalog"`. Em tenants em inglês é `"Apps for SharePoint"`; em português é `"Aplicativos para SharePoint"`. Além disso, o provisionamento inicial do App Catalog leva de **2 a 5 minutos**.
- **Solução aplicada em `deploy/02-Deploy-SPFxPackageAndPermissions.ps1`:** validar a disponibilidade da biblioteca por **`BaseTemplate -eq 330`** (totalmente agnóstico a idioma) e aguardar propagação com polling.

### 1.3 Travamento de `Enable-PnPTenantServicePrincipal` e separação PnP vs Graph (`02`)
- **Sintoma:** a etapa de aprovação de permissões trava indefinidamente aguardando um prompt interativo que pode não aparecer.
- **Causa raiz:** quando o App Registration do `PnP.PowerShell` possui apenas escopos SharePoint (`AllSites.FullControl`) sem escopos Microsoft Graph, `Enable-PnPTenantServicePrincipal` pode bloquear tentando obter consentimento interativo.
- **Solução aplicada em `deploy/02-Deploy-SPFxPackageAndPermissions.ps1`:**
  - `PnP.PowerShell` executa **somente** operações SharePoint (App Catalog, upload e publicação do `.sppkg`).
  - Um subprocesso **Microsoft Graph isolado** garante `accountEnabled = true` e executa *merge incremental* em `oauth2PermissionGrants` (`AllPrincipals`) no principal `08e18876-6177-487e-b8b5-cf950c1e598c`, **preservando todos os escopos pré-existentes** de outras soluções SPFx no tenant.

### 1.4 GUIDs entre chaves `{...}` e particularidades do `PnP.PowerShell 3.4.1` (`03`)
- **Sintomas:**
  - Web Part SPFx não é encontrada mesmo após o app ser instalado no site.
  - `Get-PnPAvailablePageComponents` falha pedindo parâmetro obrigatório `-Page`.
  - `Add-PnPPage` rejeita o parâmetro `-Title`.
  - `Install-PnPApp` falha ao receber `ProductId` em vez do `Item ID` do App Catalog.
- **Causa raiz:** no `PnP.PowerShell 3.4.1`, `Get-PnPAvailablePageComponents -Page` retorna o `Id` de Web Parts customizadas envolvido em chaves (ex.: `{91E8DB6F-8B76-4FD9-A24D-1EA8B8419C2C}`). Além disso, a página precisa ser criada antes do polling de componentes.
- **Solução aplicada em `deploy/03-Provision-CheckInSiteAndPage.ps1`:** criar a página primeiro, remover chaves `{}` e comparar case-insensitive, omitir `-Title` em `Add-PnPPage` e resolver o `Item ID` no App Catalog antes de chamar `Install-PnPApp`. Em reexecução idempotente, a etapa `03` conclui em **~21 segundos**.

### 1.5 UTF-8 com BOM salvo pelo Windows PowerShell 5.1 (`tools/generate-qr-codes.mjs`)
- **Sintoma:** `node tools/generate-qr-codes.mjs --input-json ...` falha com `SyntaxError: Unexpected token` na primeira linha.
- **Causa raiz:** `Out-File` / `Set-Content -Encoding UTF8` no Windows PowerShell 5.1 grava o arquivo com **BOM (`\uFEFF`)**, quebrando `JSON.parse` no Node.js.
- **Solução aplicada em `tools/generate-qr-codes.mjs`:** o gerador remove automaticamente `\uFEFF` antes de fazer parse do JSON.

### 1.6 Conflito de assemblies MSAL e módulos em pastas redirecionadas pelo OneDrive
- **Sintomas:**
  - `Could not load file or assembly 'Microsoft.Identity.Client...'` ou falha de autenticação ao usar PnP e Graph juntos.
  - `Import-Module` não encontra `PnP.PowerShell` ou `Microsoft.Graph.Authentication` mesmo após instalados.
- **Causa raiz:** versões diferentes do MSAL entram em conflito no mesmo processo `pwsh`, e a sincronização de Pastas Conhecidas do OneDrive move `PowerShell\Modules` para caminhos como `OneDrive\Documents` ou `OneDrive\Documentos`.
- **Solução aplicada em `deploy/PlacesDeploy.Common.psm1`:**
  - `Invoke-IsolatedPwshScript` mantém PnP e Microsoft Graph em processos `pwsh` estritamente separados.
  - `Resolve-SmartModulePath` varre automaticamente `$env:PSModulePath`, `MyDocuments`, `Documents`, `Documentos`, `$env:OneDrive` e `$env:OneDriveCommercial`.

### 1.7 Janela de autenticação WAM / navegador escondida no Windows
- **Sintoma:** `Connect-MgGraph` ou `Connect-PnPOnline` parece travado no terminal.
- **Causa raiz:** em terminais embutidos do Windows (VS Code, Windows Terminal ou subprocessos), o prompt do **Web Account Manager (WAM)** ou do navegador frequentemente abre **atrás de outras janelas**.
- **Solução:** verifique sempre o ícone piscando na barra de tarefas ou use `Alt+Tab` para concluir o login.
- **Nota de verificação:** em execução ao vivo, as etapas `04` (descoberta Graph automática) e `05 -VerifyOnly` requerem sessão interativa WAM/browser concluída para executar as leituras no Microsoft Graph.

### 1.8 Poluição do *return pipeline* por avisos WAM em subprocessos `pwsh` (`Common` / `05`)
- **Sintoma:** ao invocar um subprocesso `pwsh` isolado para retornar JSON estruturado, o chamador recebe um `Object[]` em vez do objeto esperado (por exemplo, quebrando a avaliação booleana de `$verifyResult.allChecksPassed`).
- **Causa raiz:** avisos de autenticação do WAM ou saída informativa gravada no *stdout* do subprocesso acabam misturados ao *return pipeline* da função PowerShell.
- **Solução aplicada em `deploy/PlacesDeploy.Common.psm1` e `deploy/05-Deploy-AllAndVerify.ps1`:** redirecionar a execução do subprocesso com **`| Out-Host`**, garantindo que apenas o resultado estruturado (lido do arquivo temporário/saída controlada) retorne no pipeline.

### 1.9 `/v1.0/sites/{siteId}/pages` omitindo páginas `SingleWebPartAppPage` e `/lists` ocultando `SitePages` (`05 -VerifyOnly`)
- **Sintoma:** o healthcheck `-VerifyOnly` retorna falso negativo indicando que `checkin.aspx` não existe, mesmo com a página publicada e acessível no navegador.
- **Causa raiz:** no Microsoft Graph v1.0, `GET /v1.0/sites/{siteId}/pages` pode omitir páginas do tipo **`SingleWebPartAppPage`**, e `GET /v1.0/sites/{siteId}/lists` oculta a biblioteca de sistema `SitePages`.
- **Solução aplicada em `deploy/05-Deploy-AllAndVerify.ps1`:** estratégia de fallback multi-etapas: (1) consulta `/pages` sem cast de tipo; (2) inspeção de `canvasLayout`; e (3) busca direta na biblioteca por `displayName` localizado (`Site Pages`, `Páginas do Site`, `Páginas del sitio`, `Pages du site`, etc.), seguida de leitura explícita em `/items/{id}/fields` e `/versions`.

### 1.10 Falha em `Get-PnPApp -Identity $solutionId` durante rollback (`05 -Uninstall`)
- **Sintoma:** o rollback via `-Uninstall` não encontra ou falha ao despublicar/remover o pacote `.sppkg` usando o `ProductId` do manifesto.
- **Causa raiz:** no Tenant App Catalog, o campo **`Id` (`UniqueId`)** do item frequentemente difere do `ProductId` declarado em `package-solution.json`.
- **Solução aplicada em `deploy/05-Deploy-AllAndVerify.ps1`:** realizar correspondência no App Catalog por `Id` (`UniqueId`), `ProductId` e `Title`; executar `Uninstall-PnPApp` no site antes da remoção do catálogo; passar `-Force` dinamicamente (conforme parâmetros disponíveis na versão do `PnP.PowerShell`) e utilizar `$existingApp.Id` em `Unpublish-PnPApp` e `Remove-PnPApp`.

### 1.11 Salas `#microsoft.graph.room` sem `mailboxDetails`
- **Sintoma:** ao escanear o QR Code de uma sala reservável (`#microsoft.graph.room`), a resolução de agenda falha ou acusa ausência de caixa de correio, mesmo com a sala configurada no Exchange Online.
- **Causa raiz:** diferentemente de mesas (`#microsoft.graph.desk`), que retornam `mailboxDetails.emailAddress`, objetos `#microsoft.graph.room` no Microsoft Graph v1.0 expõem **`emailAddress` diretamente na raiz**.
- **Solução aplicada em `PlacesHybridGraphService.ts`:** fallback explícito de `mailboxDetails.emailAddress` para `emailAddress` na raiz do objeto retornado por `GET /places/{placeId}`, acompanhado de suporte a `includeRooms` nos scripts `01` e `04` e badge dedicado (`badgeRoom`) na UI e nos cartazes A4.

---

## 2. Erros HTTP Comuns no SPFx / Microsoft Graph

| Código | Onde ocorre | Causa provável | Como resolver |
| --- | --- | --- | --- |
| **HTTP 403** | `GET /places/{id}`, `GET /me/calendarView`, `POST /checkIns` | Escopos delegados não concedidos em `oauth2PermissionGrants` no principal `08e18876-6177-487e-b8b5-cf950c1e598c`, ou política de Conditional Access / consentimento pendente | Rode a etapa `02` novamente (sem `-SkipPermissionApproval`) e confirme `User.Read`, `Calendars.ReadWrite` e `Place.Read.All` em `AllPrincipals`. Peça ao usuário para recarregar a página após a concessão. |
| **HTTP 403 (Licença / MTSS)** | `POST /places/{deskPlaceId}/checkIns` | Falta de licença `MCOCAP` (`Microsoft Teams Shared Space`, `295a8eb0-f78d-45c7-8b5b-1eed5ed02dff`) para o espaço reservável | Consulte [docs/LICENSING-MATRIX.md](LICENSING-MATRIX.md). O modo escritório (prédio/andar) segue funcionando sem custo extra. |
| **HTTP 404** | `GET /places/{placeId}` | `placeId` inexistente, excluído no Places ou UUID de exemplo (`11111111-...`) usado em tenant real | Valide o UUID real da unidade via etapa `04` ou consulta Graph `/v1.0/places/microsoft.graph.building`. |
| **HTTP 404** | `GET /places/{deskPlaceId}/checkIns/{iCalUId}` | Comportamento **normal** no Cenário A (reserva ainda sem check-in) **ou** uso acidental de `event.id` em vez de `iCalUId` | Se for antes do clique de check-in, é esperado. Em chamadas customizadas, garanta que o segmento final seja sempre `iCalUId`. |
| **HTTP 400** | `POST /places/{deskPlaceId}/checkIns` | Janela de reserva fora do horário permitido ou `calendarEventId` diferente do `iCalUId` da reserva | Confirme o horário UTC/local da reserva e que a sala/mesa aceitou o convite (`accepted`). |
| **HTTP 429 / 503** | Qualquer endpoint Graph v1.0 | *Throttling* temporário ou indisponibilidade transitória do serviço Microsoft Graph | A Web Part detecta via `isThrottlingOrUnavailableError`, respeita o cabeçalho `Retry-After` na mensagem amigável (`getFriendlyGraphErrorMessage`) e **não faz retry automático em `POST`**. Aguarde o intervalo indicado e tente novamente. |
| **Cenário `pendingResourceAccept`** | Tela da Web Part | O usuário reservou a mesa, mas a caixa de recurso ainda não retornou `accepted` | Aguarde o processamento automático do Exchange Online e clique em **Atualizar**. |

---

## 3. Problemas de Build SPFx

- **Versão incorreta do Node.js:** o `package.json` exige Node `22.x` (`>=22.14.0`), `24.x` ou `26.x`. Verifique com `node -v`.
- **Erro de cache / build antigo:** execute `npm run clean` seguido de `npm run build` dentro de `src/spfx-checkin/`.
- **Web Part não atualiza no SharePoint após novo upload:** incremente `solution.version` em `src/spfx-checkin/config/package-solution.json` antes de empacotar e republique com a etapa `02`.

---

## 4. Verificação Rápida de Logs Sanitizados

Os scripts gravam relatórios JSON sanitizados em `logs/` (ignorado pelo Git). Ao compartilhar um log em uma issue:
1. Confirme que não há `tenantId`, UPNs reais, domínios privados ou GUIDs de locais do seu tenant.
2. Os campos sensíveis (`access_token`, `refresh_token`, `id_token`, `authorization`, `client_secret`, `password`, `credential`) e tokens JWT brutos (`eyJ...`) são automaticamente removidos/mascarados por `Remove-SensitiveFields` / `Write-SanitizedDeployLog`, mas **sempre revise manualmente antes de publicar**.
