# Guia de Contribuição

Obrigado por contribuir com o **Microsoft Places QR Check-In (SPFx)**! Este guia define os padrões técnicos, as regras de automação e o checklist obrigatório de sanitização antes de abrir um Pull Request.

---

## 1. Fluxo de Contribuição

1. Faça um fork e crie uma branch descritiva a partir de `main` (ex.: `feat/floor-filter`, `fix/bom-handling`, `docs/licensing-update`).
2. Mantenha mudanças focadas e pequenas — evite alterar arquivos fora do escopo da sua tarefa.
3. Execute as validações locais (build SPFx, testes Jest e parse AST dos scripts PowerShell).
4. Complete o **Checklist de Sanitização** abaixo antes de fazer push.
5. Abra um Pull Request descrevendo o problema, a solução e como foi testado.

---

## 2. Padrões TypeScript / SPFx / ESLint / Jest

O projeto SPFx fica em `src/spfx-checkin/` (SPFx `1.24.2`, TypeScript `~5.8.0`, ESLint `9.37.0`, Heft `1.3.2`).

```powershell
Set-Location .\src\spfx-checkin
npm install
npm run build
```

Diretrizes obrigatórias:
- **Node.js:** utilize Node `>=22.14.0 <23.0.0`, `>=24.0.0 <25.0.0` ou `>=26.0.0 <27.0.0`.
- **Zero erros e zero warnings** no `npm run build` (`heft test --clean --production && heft package-solution --production`).
- **Allowlist Graph:** não adicione novos endpoints ao `PlacesHybridGraphService.ts` sem justificar em `docs/ARCHITECTURE.md` e `SECURITY.md`.
- **Preservar `id !== iCalUId`:** toda lógica de `checkInClaim` deve usar exclusivamente `iCalUId`.
- **Privacidade:** nunca leia nem exiba `scheduleItems` de terceiros no `getSchedule`.
- **XSS e consentimento:** mantenha `escape()` em toda saída dinâmica e nunca introduza auto-check-in.
- **Testes unitários:** adicione ou atualize testes em `PlacesHybridGraphService.test.ts` cobrindo o novo comportamento.

---

## 3. Regras para Scripts PowerShell 7+

- Todos os scripts devem exigir **PowerShell 7.0+** (`Assert-PowerShell7`).
- **Limite de scripts:** mantenha a arquitetura enxuta em exatamente **5 scripts `.ps1`** (`01`–`05`) + `1` módulo compartilhado (`deploy/PlacesDeploy.Common.psm1`). Novas rotinas auxiliares devem entrar em funções exportadas no `.psm1`, não em novos scripts soltos.
- **Isolamento MSAL:** nunca importe `PnP.PowerShell` e `Microsoft.Graph.Authentication` no mesmo processo `pwsh`. Use `Invoke-IsolatedPwshScript`.
- **Idempotência e segurança:** preserve o merge incremental em `oauth2PermissionGrants`, use `BaseTemplate -eq 330` para localizar o Tenant App Catalog (agnóstico a idioma) e grave logs somente via `Write-SanitizedDeployLog`.
- **Validação AST obrigatória** antes do PR:

```powershell
Get-ChildItem .\deploy -Include *.ps1,*.psm1 -Recurse | ForEach-Object {
    $tokens = $null; $errors = $null
    [System.Management.Automation.Language.Parser]::ParseFile($_.FullName, [ref]$tokens, [ref]$errors) | Out-Null
    if ($errors.Count -gt 0) {
        throw "Erros AST em $($_.FullName): $($errors.Message -join '; ')"
    }
    Write-Host "OK: $($_.Name)"
}
```

---

## 4. Checklist Obrigatório de Sanitização (Antes do PR)

Todo conteúdo deste repositório é **100% público**. Antes de abrir um PR, confirme:

- [ ] **Nenhum arquivo privado staged:** `config/deploy.local.json`, `.local-workspace/`, `assets/qr/generated/` e `logs/` não aparecem no `git status`.
- [ ] **Apenas exemplos fictícios:** use exclusivamente `contoso.onmicrosoft.com`, `contoso.sharepoint.com`, `admin@contoso.onmicrosoft.com` e GUIDs dummy (`00000000-...`, `11111111-...`, `22222222-...`, `33333333-...`).
- [ ] **GUIDs públicos permitidos:** apenas identificadores universais da Microsoft (`00000003-...`, `08e18876-...`, `295a8eb0-...`, `36a0f3b3-...`) e desta solução open-source (`9443f634-...`, `16bec98d-...`, `91e8db6f-...`).
- [ ] **Zero segredos ou tokens:** sem `client_secret`, certificados, strings JWT ou cabeçalhos de autorização.
- [ ] **Zero nomes, e-mails, domínios ou IDs reais** de ambientes de laboratório ou clientes em código, comentários, testes, exemplos ou documentação.
- [ ] **Exemplos de QR Code regeneráveis:** se alterar `tools/generate-qr-codes.mjs`, confirme que `node .\tools\generate-qr-codes.mjs --examples` gera apenas dados fictícios da `Contoso HQ`.
