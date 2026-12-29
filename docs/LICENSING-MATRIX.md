# Matriz de Licenciamento — Microsoft Places QR Check-In

O custo de licenciamento depende **exclusivamente** do modo de check-in que a sua organização deseja habilitar. Os dois fluxos coexistem na mesma Web Part SPFx e podem ser ativados de forma independente conforme os SKUs disponíveis no tenant.

---

## 1. Visão Geral por Funcionalidade

| Funcionalidade | Endpoint Graph v1.0 | Licença / SKU Microsoft | Custo Adicional |
| --- | --- | --- | --- |
| **Check-in de escritório (prédio ou andar)** | `POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation` | **Microsoft Places Core** (incluído nos planos Microsoft 365 / Office 365 elegíveis) | **Custo zero adicional** |
| **Consulta da localização do dia** | `GET /me/settings/workHoursAndLocations/occurrencesView(...)` | **Microsoft Places Core** | **Custo zero adicional** |
| **Desk drop-in (`dropInPlaceMode`)** | Atualiza apenas presença no prédio via `setCurrentLocation` | **Microsoft Places Core** | **Custo zero adicional** |
| **Check-in de mesa/sala reservável (`checkInClaim`)** | `POST /places/{deskPlaceId}/checkIns` | **Microsoft Teams Shared Space (`MCOCAP`)** — `295a8eb0-f78d-45c7-8b5b-1eed5ed02dff` | Sim (por espaço reservável) |
| **Política de `AutoRelease` de mesa** | Governada pelo Exchange/Places sobre reservas sem `checkInClaim` | **Microsoft Teams Shared Space (`MCOCAP`)** | Sim (por espaço reservável) |
| **Regra transitória (pré-01/04/2026)** | `POST /places/{deskPlaceId}/checkIns` | **Microsoft Teams Premium** — `36a0f3b3-adb5-49ea-bf66-762134cf063a` | Conforme regra de transição Microsoft |

---

## 2. Detalhamento dos SKUs Relevantes

### 2.1 Microsoft Places Core (Custo Zero Extra)
- **Cenários cobertos:** QR Codes colados na recepção do prédio (`building`), entrada de andar (`floor`) ou áreas livres sem reserva (`dropInPlaceMode`).
- **Comportamento na Web Part:** grava `workLocationType: 'office'`, `placeId: <buildingPlaceId>` e `updateScope: 'currentDay'` no perfil do usuário.
- **Resultado:** presença refletida imediatamente no Microsoft Teams e no Microsoft Places, sem exigir licença de sala/espaço compartilhado.

### 2.2 Microsoft Teams Shared Space (`MCOCAP`)
- **SKU Part Number:** `MCOCAP`
- **SKU ID (GUID público Microsoft):** `295a8eb0-f78d-45c7-8b5b-1eed5ed02dff`
- **Modelo de alocação:** **1:3 Single Space** (1 licença `MCOCAP` cobre espaços elegíveis conforme a regra de alocação Single Space vigente da Microsoft — valide sempre o termo atualizado com seu parceiro CSP/EA).
- **Cenários cobertos:**
  - Registro formal de `checkInClaim` em mesas e salas reserváveis (`POST /places/{deskPlaceId}/checkIns`).
  - Consulta de claim existente (`GET /places/{deskPlaceId}/checkIns/{iCalUId}`).
  - Prevenção de cancelamento automático (**`AutoRelease`**) quando o usuário faz check-in no prazo configurado.

### 2.3 Microsoft Teams Premium (Regra Transitória)
- **SKU Part Number:** `Microsoft_Teams_Premium`
- **SKU ID (GUID público Microsoft):** `36a0f3b3-adb5-49ea-bf66-762134cf063a`
- **Regra transitória pré-01/04/2026:** ambientes que utilizavam `Microsoft_Teams_Premium` para cobrir recursos de check-in de espaços do Microsoft Places devem revisar a transição para o modelo **`MCOCAP`** (`Microsoft Teams Shared Space`) conforme o roadmap oficial de licenciamento da Microsoft após `01/04/2026`.

---

## 3. Como Verificar os SKUs no Seu Tenant

Execute em **PowerShell 7+** com `Microsoft.Graph.Authentication` (em sessão separada do PnP):

```powershell
Connect-MgGraph -Scopes 'Organization.Read.All'
$skus = (Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/subscribedSkus').value
$skus | Where-Object {
    $_.skuId -in @(
        '295a8eb0-f78d-45c7-8b5b-1eed5ed02dff', # MCOCAP
        '36a0f3b3-adb5-49ea-bf66-762134cf063a'  # Microsoft_Teams_Premium
    )
} | Select-Object skuPartNumber, skuId, consumedUnits, @{ N = 'Enabled'; E = { $_.prepaidUnits.enabled } }
```

---

## 4. Comportamento da Web Part Quando a Licença Não Está Presente

A função `isLicensingError` em [`PlacesHybridGraphService.ts`](../src/spfx-checkin/src/webparts/officeCheckIn/services/PlacesHybridGraphService.ts) identifica mensagens e códigos relacionados a licença/entitlement (`MTSS`, `Teams Shared Space`, `license`, `entitlement`, `sku`). Quando o `POST /places/{id}/checkIns` é bloqueado por falta de licença:

- A Web Part exibe uma mensagem clara orientando o usuário/administrador sobre a ausência de licenciamento para check-in de estação de trabalho.
- O check-in de **escritório (prédio/andar)** continua funcionando normalmente sem custo adicional.

> **Aviso:** valores comerciais, elegibilidade de planos e regras de alocação (incluindo a transição pré/pós-`01/04/2026`) podem ser alterados pela Microsoft. Confirme sempre a documentação oficial vigente do **Microsoft Places** e do **Product Terms** antes de dimensionar compras.
