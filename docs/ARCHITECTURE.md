# Arquitetura Técnica — Microsoft Places QR Check-In

Este documento descreve o desenho arquitetural, os fluxos de execução, a superfície mínima de API no Microsoft Graph e os controles de segurança e privacidade da Web Part SPFx `OfficeCheckInWebPart`.

---

## 1. Visão Geral dos Componentes

- **Cliente SPFx (`src/spfx-checkin/`):** Web Part `OfficeCheckInWebPart` (`91e8db6f-8b76-4fd9-a24d-1ea8b8419c2c`) construída em **SPFx 1.24.2** com **TypeScript 5.8** e **Heft 1.3.2**.
- **Serviço Graph (`PlacesHybridGraphService.ts`):** encapsula todas as chamadas ao Microsoft Graph v1.0 usando `MSGraphClientV3` (autenticação delegada gerenciada pelo SharePoint Online / Microsoft Teams).
- **Automação de Deploy (`deploy/`):** 5 scripts PowerShell 7+ orquestrando bootstrap, publicação do pacote `.sppkg`, permissões incrementais, provisionamento do Communication Site / página `SingleWebPartAppPage` e exportação de QR Codes.
- **Gerador de QR Codes (`tools/generate-qr-codes.mjs`):** gera arquivos `PNG`, `SVG`, `qr-manifest.json` e cartazes `printable-cards.html` (A4) contendo apenas a URL HTTPS e `?placeId=<UUID>`.

### Precedência de Resolução do `placeId`

Na abertura da página, `extractPlaceIdFromSearch` lê os parâmetros da query string (case-insensitive) na seguinte ordem:

1. `placeId`
2. `predio`
3. `mesa`
4. `local`
5. Fallback: propriedade `defaultPlaceId` configurada no Painel de Propriedades da Web Part.

Todo identificador é validado por regex UUID estrita, **rejeitando o UUID nulo** (`00000000-0000-0000-0000-000000000000`). Para `floor`, `desk` e `room`, a Web Part percorre `parentId` em `_populateAncestors` até no máximo **4 níveis** (com proteção contra ciclos por alias de ID) para identificar `sectionName`, `floorName`, `buildingPlaceId`, `buildingName` e endereço.

### Diferença de E-mail entre Mesas (`#microsoft.graph.desk`) e Salas (`#microsoft.graph.room`)

Na resposta de `GET /places/{placeId}` do Microsoft Graph v1.0:

- **Mesas (`#microsoft.graph.desk`):** o endereço de recurso geralmente é exposto em `mailboxDetails.emailAddress`.
- **Salas reserváveis (`#microsoft.graph.room`):** o Graph expõe **`emailAddress` diretamente na raiz do objeto**, sem `mailboxDetails`.

Por isso, `PlacesHybridGraphService` resolve o e-mail da estação com fallback explícito (`mailboxDetails.emailAddress` → `emailAddress` na raiz), e a UI apresenta badge específico (`badgeRoom`, PT-BR / EN-US) quando o local é uma sala reservável.

---

## 2. Diagramas de Sequência

### 2.1 Fluxo Escritório (Prédio / Andar — Custo Zero)

Quando o `placeId` resolve para `#microsoft.graph.building` ou `#microsoft.graph.floor` (ou uma mesa configurada como `#microsoft.graph.dropInPlaceMode`), a Web Part opera em modo de localização de trabalho (`workLocation`).

```mermaid
sequenceDiagram
    actor User as Colaborador
    participant UI as OfficeCheckInWebPart
    participant Svc as PlacesHybridGraphService
    participant Graph as Microsoft Graph v1.0

    User->>UI: Abre URL do QR Code (?placeId=UUID)
    UI->>Svc: getMe()
    Svc->>Graph: GET /me
    Graph-->>Svc: Perfil básico (id, displayName, UPN)

    UI->>Svc: resolvePlaceContext(placeId)
    Svc->>Graph: GET /places/{placeId}
    Graph-->>Svc: building ou floor (+ parentId até building)

    UI->>Svc: evaluateWorkLocationState(buildingPlaceId)
    Svc->>Graph: GET /me/settings/workHoursAndLocations/occurrencesView(...)
    Graph-->>Svc: Ocorrências do dia local

    alt Já está registrado no prédio hoje
        UI-->>User: Exibe confirmação (sem reenviar POST)
    else Pronto para check-in
        UI-->>User: Exibe botão explícito "Fazer check-in no escritório"
        User->>UI: Clica no botão (zero auto-check-in)
        UI->>Svc: submitWorkLocationCheckIn(buildingPlaceId)
        Svc->>Graph: POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation
        Graph-->>Svc: HTTP 2xx
        Svc->>Graph: GET /me/settings/workHoursAndLocations/occurrencesView(...)
        Note over Svc,Graph: Re-leitura imediata (retry único após 1500ms se ainda não propagado)
        Graph-->>Svc: Confirmação office + buildingPlaceId
        UI-->>User: Check-in confirmado
    end
```

### 2.2 Fluxo Estação de Trabalho (Mesa / Sala Reservável + `checkInClaim`)

Quando o `placeId` resolve para `#microsoft.graph.desk` ou `#microsoft.graph.room` com caixa de correio configurada e modo reservável (`#microsoft.graph.reservablePlaceMode` ou vazio), a Web Part avalia os cenários **A, B, C, D**, além de `upcomingToday` e `pendingResourceAccept`.

```mermaid
sequenceDiagram
    actor User as Colaborador
    participant UI as OfficeCheckInWebPart
    participant Svc as PlacesHybridGraphService
    participant Graph as Microsoft Graph v1.0

    User->>UI: Abre URL do QR Code (?placeId=UUID)
    UI->>Svc: resolvePlaceContext(placeId)
    Svc->>Graph: GET /places/{deskPlaceId}
    Graph-->>Svc: desk (mailboxDetails.emailAddress) ou room (emailAddress na raiz) + parentId

    UI->>Svc: evaluateDeskState(place)
    Svc->>Graph: GET /me/calendarView (Prefer: outlook.timezone="UTC")
    Graph-->>Svc: Eventos do dia (id, iCalUId, attendees, location/locations)

    alt Reserva ativa encontrada (Cenário A ou D)
        Note over Svc: Correlaciona via iCalUId (nunca event.id)
        Svc->>Graph: GET /places/{deskPlaceId}/checkIns/{iCalUId}
        alt Já possui claim (Cenário D)
            Graph-->>Svc: checkInClaim existente
            UI-->>User: Exibe "Check-in já realizado"
        else 404 Not Found (Cenário A)
            Graph-->>Svc: HTTP 404
            UI-->>User: Exibe botão explícito "Confirmar check-in na mesa"
            User->>UI: Clica no botão (opcional: atualizar WorkLocation)
            UI->>Svc: submitDeskCheckIn(place, iCalUId, alsoSetOfficeLocation)
            Svc->>Graph: POST /places/{deskPlaceId}/checkIns { calendarEventId: iCalUId, checkInMethod: "manual" }
            Graph-->>Svc: HTTP 2xx
            Svc->>Graph: GET /places/{deskPlaceId}/checkIns/{iCalUId}
            Note over Svc,Graph: Re-leitura confirmatória (retry único após 1500ms)
            opt alsoSetOfficeLocation = true e buildingPlaceId conhecido
                Svc->>Graph: POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation
            end
            UI-->>User: Check-in confirmado
        end
    else Sem reserva ativa no momento
        Svc->>Graph: POST /me/calendar/getSchedule (apenas availabilityView, janela 30 min)
        Graph-->>Svc: availabilityView ("0" = livre, outro = ocupado)
        alt Livre (Cenário B)
            UI-->>User: Informa mesa livre sem reserva e orienta reservar no Places
        else Ocupada por terceiro (Cenário C)
            UI-->>User: Informa mesa ocupada (ZERO exibição de PII)
        end
    end
```

---

## 3. Allowlist Fechada — 8 Endpoints Microsoft Graph v1.0

O serviço `PlacesHybridGraphService` **não** possui helper HTTP genérico e restringe toda a comunicação a exatamente 8 endpoints `v1.0`:

| # | Método | Endpoint Microsoft Graph v1.0 | Finalidade | Escopo Delegado |
| --- | --- | --- | --- | --- |
| 1 | `GET` | `/me` | Obter `id`, `displayName`, `userPrincipalName` e `mail` do usuário conectado | `User.Read` |
| 2 | `GET` | `/places/{placeId}` | Resolver tipo do local (`building`, `floor`, `desk`, `room`), `mode`, `mailboxDetails.emailAddress` (ou `emailAddress` raiz em salas) e hierarquia (`parentId`) | `Place.Read.All` |
| 3 | `GET` | `/me/settings/workHoursAndLocations/occurrencesView(startDateTime='...',endDateTime='...')` | Consultar a localização de trabalho atual do usuário no dia local | `User.Read` / `Calendars.ReadWrite`* |
| 4 | `POST` | `/me/settings/workHoursAndLocations/occurrences/setCurrentLocation` | Gravar `workLocationType: 'office'`, `placeId` do prédio e `updateScope: 'currentDay'` | `Calendars.ReadWrite`* |
| 5 | `GET` | `/me/calendarView` | Listar reservas do usuário no dia (header `Prefer: outlook.timezone="UTC"`, `$top=50`) | `Calendars.ReadWrite` |
| 6 | `POST` | `/me/calendar/getSchedule` | Verificar apenas disponibilidade (`availabilityView`) em janela de 30 minutos quando o usuário não tem reserva ativa | `Calendars.ReadWrite` |
| 7 | `GET` | `/places/{deskPlaceId}/checkIns/{iCalUId}` | Verificar existência de `checkInClaim` antes e depois da gravação (idempotência e confirmação) | `Place.Read.All` |
| 8 | `POST` | `/places/{deskPlaceId}/checkIns` | Registrar `checkInClaim` com `calendarEventId: iCalUId` e `checkInMethod: 'manual'` | `Calendars.ReadWrite` / `Place.Read.All` |

> \* Os escopos delegados declarados em `src/spfx-checkin/config/package-solution.json` são exclusivamente **`User.Read`**, **`Calendars.ReadWrite`** e **`Place.Read.All`**. Nenhum escopo `*All` de escrita ou de leitura de diretórios/usuários (`User.Read.All`, `Calendars.ReadWrite.Shared`, `Directory.ReadWrite.All`) é solicitado pela Web Part.

---

## 4. Distinção Crítica: `event.id !== event.iCalUId`

Na API de `checkInClaim` do Microsoft Graph (`/places/{deskPlaceId}/checkIns`), o campo **`calendarEventId`** **exige o `iCalUId`** do evento de calendário, e **não** o `id` interno da mailbox do usuário.

Para evitar erros silenciosos ou HTTP 404/400 na gravação e leitura do claim:

- `matchDeskReservation` valida explicitamente que `event.id` e `event.iCalUId` existam e sejam **estritamente diferentes** (`iCalUId !== eventId`), ignorando qualquer evento inconsistente.
- O objeto `IDeskBookingSummary` mantém `eventId` e `iCalUId` em campos separados.
- Tanto `GET /places/{deskPlaceId}/checkIns/{encodeURIComponent(iCalUId)}` quanto `POST /places/{deskPlaceId}/checkIns` (`{ calendarEventId: iCalUId }`) utilizam **exclusivamente `iCalUId`**.

---

## 5. Privacidade (LGPD / GDPR) no `getSchedule` (Cenário C)

Quando um colaborador escaneia uma mesa sem ter reserva própria ativa no horário, a Web Part precisa distinguir se a mesa está livre (**Cenário B**) ou ocupada por outra pessoa (**Cenário C**):

- A chamada `POST /me/calendar/getSchedule` solicita uma janela curta de **30 minutos** com `availabilityViewInterval: 30`.
- O código lê **unicamente** a string numérica `availabilityView` (`'0'` = livre; diferente de `'0'` = ocupada).
- **Nenhum dado de `scheduleItems`**, assunto, organizador, e-mail, nome ou horário detalhado de terceiros é lido, armazenado em estado ou exibido na interface.
- Isso garante conformidade com princípios de minimização de dados (LGPD / GDPR), evitando exposição de informações pessoais de colegas que reservaram a mesa.

---

## 6. Governança do Principal Compartilhado SPFx

Todas as Web Parts SPFx de um tenant SharePoint Online compartilham **um único Enterprise Application / Service Principal**:

- **Nome:** `SharePoint Online Web Client Extensibility`
- **App ID (público e universal Microsoft):** `08e18876-6177-487e-b8b5-cf950c1e598c`
- **Microsoft Graph App ID (público e universal Microsoft):** `00000003-0000-0000-c000-000000000000`

Por ser compartilhado por **todas** as soluções SPFx do tenant:

- **Na implantação (`02-Deploy-SPFxPackageAndPermissions.ps1`):** os escopos `User.Read`, `Calendars.ReadWrite` e `Place.Read.All` são adicionados via **merge incremental** no `oauth2PermissionGrants` (`consentType: AllPrincipals`). **Escopos pré-existentes de outras soluções SPFx são integralmente preservados.**
- **Na reversão (`05-Deploy-AllAndVerify.ps1 -Uninstall`):** os escopos **não** são removidos por padrão. A revogação só ocorre se o administrador passar `-RevokeSharedSpfxPermissions` explicitamente, e ainda assim é cirúrgica (`Calendars.ReadWrite` e `Place.Read.All`, mantendo `User.Read` e todos os demais escopos do tenant intactos).

---

## 7. Controles de Segurança, Resiliência e Sanitização

- **Escape contra XSS:** todo dado dinâmico retornado pelo Microsoft Graph (`displayName`, `addressText`, `subject`, `userPrincipalName`, mensagens de erro) é renderizado com `escape()` de `@microsoft/sp-lodash-subset`.
- **Zero auto-check-in e bloqueio de duplo clique concorrente:** carregar a página a partir de um QR Code **nunca** dispara `POST` de escrita automaticamente. Toda ação mutável exige clique explícito e é protegida por travas de estado (`_fetchInFlight` / `_submitting`) contra cliques simultâneos ou requisições duplicadas.
- **Validação estrita de URL e limpeza de estado:** `OfficeCheckInWebPart.ts` valida URLs externas como **HTTPS sem credenciais embutidas** (prevenção de Open Redirect e vazamento) e limpa o estado exibido quando parâmetros de URL falham na validação.
- **Parse defensivo de datas e eventos:** `PlacesHybridGraphService.ts` trata datas `YYYY-MM-DD`, timestamps com **frações de segundo de 7 dígitos** (padrão .NET/Graph) e eventos `isAllDay` avaliados no fuso local do colaborador.
- **Tratamento de Throttling (`429`) e Indisponibilidade (`503`):** os helpers `isThrottlingOrUnavailableError` e `getFriendlyGraphErrorMessage` detectam HTTP `429`/`503` e extraem o cabeçalho `Retry-After` para exibir orientação amigável ao usuário — **sem executar retry automático em operações `POST`**, preservando a segurança transacional.
- **Re-leitura de confirmação:** após `setCurrentLocation` e `POST /checkIns`, o serviço executa uma consulta `GET` autoritativa (com 1 retry após `1500 ms`) antes de exibir confirmação.
- **Prevenção de Open Redirect:** o link opcional para o portal do Microsoft Places possui default seguro `https://places.cloud.microsoft`.
- **Idempotência de deploy e sanitização de logs:** `Remove-SensitiveFields` em `deploy/PlacesDeploy.Common.psm1` remove recursivamente chaves sensíveis (`access_token`, `refresh_token`, `id_token`, `authorization`, `client_secret`, `password`, `credential`) e **mascara tokens JWT brutos (`eyJ...`)** antes de gravar qualquer arquivo JSON em `logs/`.

---

## 8. Transparência sobre Prova Física do QR Code

Um QR Code estático impresso contendo `https://contoso.sharepoint.com/sites/CheckIn/SitePages/checkin.aspx?placeId=<UUID>` **não constitui prova criptográfica de presença física**:

- Como o QR Code é público e sem segredos, um usuário autenticado que conheça ou fotografe a URL pode abri-la remotamente e clicar para realizar o check-in.
- Essa escolha privilegia simplicidade, custo zero de infraestrutura, ausência de segredos rotativos e facilidade de impressão em cartazes A4.
- Caso sua organização exija garantia antifraude de presença física no prédio, combine ou substitua o fluxo de presença por sinais nativos gerenciados pela Microsoft, como o **Workplace Check-in por Wi-Fi** (`CsTeamsWorkLocationDetectionPolicy`), descrito em [docs/DEPLOYMENT-GUIDE.md](DEPLOYMENT-GUIDE.md#alternativa-nativa-workplace-check-in-por-wi-fi).
