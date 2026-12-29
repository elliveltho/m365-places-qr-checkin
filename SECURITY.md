# Política de Segurança

A segurança dos dados, das identidades e dos tenants Microsoft 365 é prioridade neste projeto.

---

## 1. Divulgação Responsável de Vulnerabilidades

Se você identificar uma vulnerabilidade de segurança neste repositório (por exemplo: XSS, vazamento de credenciais/PII, desvio de allowlist Graph ou falha na sanitização de logs):

1. **Não** abra uma issue pública com detalhes exploráveis, tokens, payloads reais ou nomes de tenants afetados.
2. Utilize o canal privado **GitHub Security Advisories** (*Report a vulnerability*) do repositório para enviar a descrição técnica, passos mínimos de reprodução e impacto estimado.
3. Removeremos ou corrigiremos vulnerabilidades confirmadas em uma release corrigida assim que possível, mantendo o relator informado.

---

## 2. Escopos Delegados Exigidos

A solução `places-qr-checkin.sppkg` solicita exclusivamente **3 escopos delegados** no Microsoft Graph v1.0 (declarados em `src/spfx-checkin/config/package-solution.json`):

| Escopo | Justificativa |
| --- | --- |
| `User.Read` | Ler perfil básico do usuário conectado (`/me`) e consultar a localização de trabalho |
| `Calendars.ReadWrite` | Ler reservas próprias (`/me/calendarView`), checar disponibilidade livre/ocupado (`/me/calendar/getSchedule` sem PII) e registrar presença (`setCurrentLocation` / `checkIns`) |
| `Place.Read.All` | Resolver prédio, andar, mesa e sala (`/places/{id}`) e consultar claims existentes |

A Web Part **não** utiliza permissões de aplicativo (`Application permissions`), segredos de cliente (`client_secret`), certificados nem escopos globais de escrita em usuários/grupos/diretório.

---

## 3. Allowlist Fechada Microsoft Graph v1.0

Toda comunicação da Web Part está restrita aos 8 endpoints listados em [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md#3-allowlist-fechada--8-endpoints-microsoft-graph-v10):

1. `GET /me`
2. `GET /places/{placeId}`
3. `GET /me/settings/workHoursAndLocations/occurrencesView(...)`
4. `POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation`
5. `GET /me/calendarView`
6. `POST /me/calendar/getSchedule` (lê somente `availabilityView`, nunca `scheduleItems`)
7. `GET /places/{deskPlaceId}/checkIns/{iCalUId}`
8. `POST /places/{deskPlaceId}/checkIns`

---

## 4. Aviso sobre o Principal Compartilhado SPFx

O principal `SharePoint Online Web Client Extensibility` (`08e18876-6177-487e-b8b5-cf950c1e598c`) é **compartilhado por todas as Web Parts SPFx do tenant**:

- Os escopos concedidos via `oauth2PermissionGrants` (`AllPrincipals`) ficam disponíveis para qualquer outra solução SPFx instalada no mesmo tenant.
- Avalie essa característica na sua governança interna de SharePoint/Entra ID antes de aprovar `Calendars.ReadWrite` e `Place.Read.All`.
- O script de deploy `02` realiza **merge incremental** (nunca apaga escopos de terceiros).
- O script `05 -Uninstall` **não** revoga permissões automaticamente; a revogação cirúrgica exige a flag explícita `-RevokeSharedSpfxPermissions`.

---

## 5. Práticas Proibidas neste Repositório

- **Zero segredos:** nunca versione `client_secret`, certificados (`.pfx`, `.pem`, `.key`), tokens JWT, headers `Authorization`, `.env` ou `*.authrecord*.json`.
- **Zero PII ou dados sensíveis em QR Codes:** QR Codes contêm exclusivamente `https://<host>/sites/<site>/SitePages/<page>.aspx?placeId=<UUID>`.
- **Zero commit de dados reais de tenant:** nunca faça commit de `config/deploy.local.json`, `.local-workspace/`, `assets/qr/generated/` ou `logs/` (todos bloqueados no `.gitignore`).
- **Zero auto-check-in:** nenhuma chamada mutável no Graph pode ser executada sem clique explícito do usuário.
- **Zero HTML não escapado:** toda string vinda do Graph ou da URL deve passar por `escape()` (`@microsoft/sp-lodash-subset`).
