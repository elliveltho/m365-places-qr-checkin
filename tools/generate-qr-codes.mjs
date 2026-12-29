// Multi-tenant QR Code generator for Microsoft Places QR Check-In.
// Generates PNG, SVG, qr-manifest.json, and print-ready A4 printable-cards.html.
// Each QR Code contains ONLY the SharePoint HTTPS page URL + ?placeId=<UUID>.
// Zero tokens, zero secrets, zero credentials, zero personal data (PII).

import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const projectRoot = path.resolve(__dirname, '..');

const UUID_REGEX = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const ZERO_UUID = '00000000-0000-0000-0000-000000000000';
const SLUG_REGEX = /^[a-z0-9][a-z0-9-]*$/;

const EXAMPLE_PAYLOAD = {
  targetPage: 'https://contoso.sharepoint.com/sites/CheckIn/SitePages/checkin.aspx',
  outDir: path.join(projectRoot, 'assets', 'qr', 'examples'),
  items: [
    {
      slug: 'contoso-hq-building',
      placeType: 'building',
      displayName: 'Contoso HQ',
      placeId: '11111111-1111-4111-8111-111111111111',
      buildingPlaceId: '11111111-1111-4111-8111-111111111111',
      buildingName: 'Contoso HQ',
      floorName: '',
      sectionName: '',
      addressText: '100 Main Street, Redmond, WA'
    },
    {
      slug: 'contoso-hq-floor-2',
      placeType: 'floor',
      displayName: 'Andar 2 - Colaboração',
      placeId: '22222222-2222-4222-8222-222222222222',
      buildingPlaceId: '11111111-1111-4111-8111-111111111111',
      buildingName: 'Contoso HQ',
      floorName: 'Andar 2',
      sectionName: '',
      addressText: '100 Main Street, Redmond, WA'
    },
    {
      slug: 'contoso-hq-desk-2a-01',
      placeType: 'desk',
      displayName: 'Mesa 2A-01',
      placeId: '33333333-3333-4333-8333-333333333333',
      buildingPlaceId: '11111111-1111-4111-8111-111111111111',
      buildingName: 'Contoso HQ',
      floorName: 'Andar 2',
      sectionName: 'Ala A',
      addressText: '100 Main Street, Redmond, WA'
    },
    {
      slug: 'contoso-hq-room-2b',
      placeType: 'room',
      displayName: 'Sala 2B - Inovação',
      placeId: '44444444-4444-4444-8444-444444444444',
      buildingPlaceId: '11111111-1111-4111-8111-111111111111',
      buildingName: 'Contoso HQ',
      floorName: 'Andar 2',
      sectionName: 'Ala B',
      addressText: '100 Main Street, Redmond, WA'
    }
  ]
};

function parseArgs(argv) {
  const opts = {
    inputJson: null,
    targetPage: null,
    outDir: null,
    examples: false
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--examples') {
      opts.examples = true;
    } else if (arg === '--input-json' && argv[i + 1]) {
      opts.inputJson = argv[++i];
    } else if (arg === '--target-page' && argv[i + 1]) {
      opts.targetPage = argv[++i];
    } else if (arg === '--out-dir' && argv[i + 1]) {
      opts.outDir = argv[++i];
    } else if (arg === '--help' || arg === '-h') {
      console.log('Uso: node tools/generate-qr-codes.mjs [--input-json <path>] [--target-page <https://...>] [--out-dir <path>] [--examples]');
      process.exit(0);
    } else {
      throw new Error(`Argumento inválido ou sem valor: ${arg}`);
    }
  }

  return opts;
}

function escapeHtml(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function sanitizeSlug(rawSlug, displayName, placeId, usedSlugs) {
  let candidate = String(rawSlug ?? '').trim().toLowerCase();
  if (!SLUG_REGEX.test(candidate)) {
    const base = String(displayName ?? 'place')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 48)
      .replace(/-+$/, '') || 'place';
    const prefix = placeId.replace(/-/g, '').slice(0, 8).toLowerCase();
    candidate = `${base}-${prefix}`;
  }

  if (!SLUG_REGEX.test(candidate)) {
    candidate = `place-${placeId.replace(/-/g, '').slice(0, 8).toLowerCase()}`;
  }

  let unique = candidate;
  let counter = 2;
  while (usedSlugs.has(unique)) {
    unique = `${candidate}-${counter}`;
    counter += 1;
  }
  usedSlugs.add(unique);
  return unique;
}

function validateTargetPage(rawUrl) {
  if (!rawUrl || typeof rawUrl !== 'string') {
    throw new Error('targetPage obrigatório (URL HTTPS válida da página de check-in).');
  }
  const parsed = new URL(rawUrl.trim());
  if (parsed.protocol !== 'https:') {
    throw new Error(`targetPage deve usar HTTPS: ${rawUrl}`);
  }
  if (parsed.username || parsed.password) {
    throw new Error('targetPage não pode conter credenciais na URL.');
  }
  if (parsed.search || parsed.hash) {
    throw new Error('targetPage não deve conter query string ou fragmento pré-existente.');
  }
  return `${parsed.origin}${parsed.pathname}`;
}

function buildAndValidateQrUrl(targetPage, placeId) {
  if (!UUID_REGEX.test(placeId) || placeId.toLowerCase() === ZERO_UUID) {
    throw new Error(`placeId inválido ou nulo (zero UUID não permitido): ${placeId}`);
  }
  const normalizedId = placeId.toLowerCase();
  const baseUrl = new URL(targetPage);
  const finalUrl = `${targetPage}?placeId=${normalizedId}`;
  const check = new URL(finalUrl);

  const paramKeys = Array.from(check.searchParams.keys());
  if (
    check.protocol !== 'https:' ||
    check.origin !== baseUrl.origin ||
    check.pathname !== baseUrl.pathname ||
    check.hash !== '' ||
    paramKeys.length !== 1 ||
    paramKeys[0] !== 'placeId' ||
    check.searchParams.get('placeId') !== normalizedId
  ) {
    throw new Error(`URL construída fora da política de segurança: ${finalUrl}`);
  }

  return finalUrl;
}

function findCachedQrCodeModule() {
  const require = createRequire(import.meta.url);
  try {
    return require('qrcode');
  } catch {
    // Fallback to npm npx cache check below.
  }

  const localAppData = process.env.LOCALAPPDATA;
  if (localAppData) {
    const npxCacheDir = path.join(localAppData, 'npm-cache', '_npx');
    if (fs.existsSync(npxCacheDir)) {
      for (const entry of fs.readdirSync(npxCacheDir, { withFileTypes: true })) {
        if (!entry.isDirectory()) continue;
        const pkgPath = path.join(npxCacheDir, entry.name, 'node_modules', 'qrcode');
        if (fs.existsSync(path.join(pkgPath, 'package.json'))) {
          try {
            return require(pkgPath);
          } catch {
            // Continue searching cache entries.
          }
        }
      }
    }
  }

  return null;
}

function runQrCli(args) {
  const isWin = process.platform === 'win32';
  const comspec = process.env.ComSpec || 'cmd.exe';
  if (isWin) {
    execFileSync(comspec, ['/d', '/s', '/c', 'npx.cmd', '--yes', 'qrcode', ...args], {
      stdio: ['ignore', 'inherit', 'inherit'],
      timeout: 60000
    });
  } else {
    execFileSync('npx', ['--yes', 'qrcode', ...args], {
      stdio: ['ignore', 'inherit', 'inherit'],
      timeout: 60000
    });
  }
}

async function renderQrFiles(qrLib, url, pngPath, svgPath) {
  if (qrLib) {
    await qrLib.toFile(pngPath, url, {
      width: 600,
      errorCorrectionLevel: 'M'
    });
    const svgContent = await qrLib.toString(url, {
      type: 'svg',
      errorCorrectionLevel: 'M'
    });
    fs.writeFileSync(svgPath, svgContent, 'utf8');
    return;
  }

  runQrCli(['-w', '600', '-e', 'M', '-o', pngPath, url]);
  runQrCli(['-t', 'svg', '-e', 'M', '-o', svgPath, url]);
}

function getInlineSvg(svgContent) {
  const stripped = String(svgContent ?? '')
    .replace(/<\?xml[\s\S]*?\?>/gi, '')
    .replace(/<!--[\s\S]*?-->/g, '')
    .trim();
  if (!stripped.startsWith('<svg') || !stripped.endsWith('</svg>')) {
    throw new Error('Conteúdo SVG inválido para embutir em printable-cards.html.');
  }
  return stripped;
}

function getBadgeMeta(placeType) {
  switch (String(placeType ?? '').toLowerCase()) {
    case 'building':
      return {
        label: 'ESCRITÓRIO / PRÉDIO (Custo Zero)',
        cssClass: 'badge-building',
        actionHint: 'Confirma presença no prédio inteiro sem necessidade de reserva de mesa.'
      };
    case 'floor':
      return {
        label: 'ANDAR (Custo Zero)',
        cssClass: 'badge-floor',
        actionHint: 'Registra sua presença neste andar no Microsoft Places.'
      };
    case 'desk':
      return {
        label: 'ESTAÇÃO DE TRABALHO (Mesa)',
        cssClass: 'badge-desk',
        actionHint: 'Realiza o check-in da sua estação de trabalho/mesa reservada.'
      };
    case 'room':
      return {
        label: 'SALA RESERVÁVEL / MEETING ROOM',
        cssClass: 'badge-room',
        actionHint: 'Realiza o check-in da sala de reunião reservada no Microsoft Places.'
      };
    default:
      return {
        label: 'LOCAL (Microsoft Places)',
        cssClass: 'badge-other',
        actionHint: 'Registra sua presença neste local no Microsoft Places.'
      };
  }
}

function buildPrintableCardsHtml(targetPage, cards) {
  const generatedIso = new Date().toISOString();
  const cardBlocks = cards.map((card) => {
    const badge = getBadgeMeta(card.placeType);
    const metaRows = [];
    if (card.buildingName) {
      metaRows.push(`<div><strong>Prédio:</strong> ${escapeHtml(card.buildingName)}</div>`);
    }
    if (card.floorName) {
      metaRows.push(`<div><strong>Andar:</strong> ${escapeHtml(card.floorName)}</div>`);
    }
    if (card.sectionName) {
      metaRows.push(`<div><strong>Setor/Ala:</strong> ${escapeHtml(card.sectionName)}</div>`);
    }
    if (card.addressText) {
      metaRows.push(`<div><strong>Endereço:</strong> ${escapeHtml(card.addressText)}</div>`);
    }

    return `
      <article class="card">
        <header class="card-header">
          <span class="badge ${badge.cssClass}">${escapeHtml(badge.label)}</span>
          <h2 class="card-title">${escapeHtml(card.displayName)}</h2>
        </header>

        <div class="qr-wrapper" role="img" aria-label="QR Code para ${escapeHtml(card.displayName)}">
          ${card.inlineSvg}
        </div>

        <p class="hint">${escapeHtml(badge.actionHint)}</p>

        <ol class="steps">
          <li>Aponte a câmera do celular para o QR Code.</li>
          <li>Abra o link seguro do SharePoint e faça login na sua conta corporativa.</li>
          <li>Confirme o check-in na página exibida.</li>
        </ol>

        ${metaRows.length > 0 ? `<div class="meta">${metaRows.join('\n          ')}</div>` : ''}

        <footer class="card-footer">
          <div class="url-label">ID: <code>${escapeHtml(card.placeId)}</code></div>
          <div class="url-text">${escapeHtml(card.url)}</div>
        </footer>
      </article>`;
  }).join('\n');

  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Cartazes de Check-In — Microsoft Places</title>
  <style>
    :root {
      --bg: #f3f5f9;
      --surface: #ffffff;
      --border: #d7dee8;
      --text: #16202a;
      --muted: #52606d;
      --primary: #0f6cbd;
      --building-bg: #e6f4ea;
      --building-fg: #137333;
      --floor-bg: #e8f0fe;
      --floor-fg: #1967d2;
      --desk-bg: #fef7e0;
      --desk-fg: #b06000;
      --room-bg: #f3e8fd;
      --room-fg: #6b21a8;
      --other-bg: #edeff2;
      --other-fg: #3e4c59;
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      padding: 24px;
      font-family: "Segoe UI", system-ui, -apple-system, Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
    }

    .toolbar {
      max-width: 960px;
      margin: 0 auto 20px auto;
      padding: 16px 20px;
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }

    .toolbar h1 {
      margin: 0;
      font-size: 18px;
      font-weight: 700;
    }

    .toolbar p {
      margin: 4px 0 0 0;
      font-size: 12px;
      color: var(--muted);
    }

    .print-btn {
      appearance: none;
      border: none;
      border-radius: 8px;
      background: var(--primary);
      color: #ffffff;
      font-size: 14px;
      font-weight: 600;
      padding: 10px 18px;
      cursor: pointer;
    }

    .print-btn:hover {
      background: #115ea3;
    }

    .grid {
      max-width: 960px;
      margin: 0 auto;
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(360px, 1fr));
      gap: 20px;
    }

    .card {
      background: var(--surface);
      border: 1.5px solid var(--border);
      border-radius: 16px;
      padding: 24px;
      display: flex;
      flex-direction: column;
      align-items: center;
      text-align: center;
      break-inside: avoid;
      page-break-inside: avoid;
    }

    .card-header {
      width: 100%;
      margin-bottom: 14px;
    }

    .badge {
      display: inline-block;
      padding: 5px 12px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 700;
      letter-spacing: 0.04em;
      text-transform: uppercase;
    }

    .badge-building { background: var(--building-bg); color: var(--building-fg); }
    .badge-floor    { background: var(--floor-bg); color: var(--floor-fg); }
    .badge-desk     { background: var(--desk-bg); color: var(--desk-fg); }
    .badge-room     { background: var(--room-bg); color: var(--room-fg); }
    .badge-other    { background: var(--other-bg); color: var(--other-fg); }

    .card-title {
      margin: 10px 0 0 0;
      font-size: 22px;
      line-height: 1.25;
      font-weight: 700;
      word-break: break-word;
    }

    .qr-wrapper {
      width: 230px;
      height: 230px;
      padding: 12px;
      border: 1px solid var(--border);
      border-radius: 12px;
      background: #ffffff;
      display: flex;
      align-items: center;
      justify-content: center;
      margin: 8px 0 14px 0;
    }

    .qr-wrapper svg {
      width: 100%;
      height: 100%;
      display: block;
    }

    .hint {
      margin: 0 0 10px 0;
      font-size: 13px;
      color: var(--text);
      font-weight: 500;
      max-width: 320px;
    }

    .steps {
      margin: 0 0 14px 0;
      padding-left: 18px;
      text-align: left;
      font-size: 12px;
      color: var(--muted);
      line-height: 1.45;
      max-width: 320px;
    }

    .meta {
      width: 100%;
      border-top: 1px solid var(--border);
      padding-top: 10px;
      margin-bottom: 10px;
      text-align: left;
      font-size: 12px;
      color: var(--text);
      line-height: 1.5;
    }

    .card-footer {
      width: 100%;
      border-top: 1px dashed var(--border);
      padding-top: 8px;
      font-size: 10px;
      color: var(--muted);
      word-break: break-all;
    }

    .url-label {
      margin-bottom: 2px;
    }

    code {
      font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
      font-size: 10px;
    }

    @page {
      size: A4;
      margin: 12mm;
    }

    @media print {
      body {
        padding: 0;
        background: #ffffff;
      }

      .no-print {
        display: none !important;
      }

      .grid {
        max-width: none;
        grid-template-columns: repeat(2, 1fr);
        gap: 12mm;
      }

      .card {
        border: 1.2pt solid #9aa5b1;
        border-radius: 10px;
        padding: 16px;
        box-shadow: none;
      }
    }
  </style>
</head>
<body>
  <section class="toolbar no-print">
    <div>
      <h1>Cartazes de Check-In — Microsoft Places</h1>
      <p>Destino: ${escapeHtml(targetPage)} &middot; Locais: ${cards.length} &middot; Gerado em ${escapeHtml(generatedIso)}</p>
    </div>
    <button type="button" class="print-btn" onclick="window.print()">Imprimir cartazes</button>
  </section>

  <main class="grid">
${cardBlocks}
  </main>
</body>
</html>
`;
}

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  let payload;

  if (opts.examples) {
    payload = structuredClone(EXAMPLE_PAYLOAD);
  } else if (opts.inputJson) {
    const resolvedInput = path.resolve(opts.inputJson);
    if (!fs.existsSync(resolvedInput)) {
      throw new Error(`Arquivo JSON de entrada não encontrado: ${resolvedInput}`);
    }
    payload = JSON.parse(fs.readFileSync(resolvedInput, 'utf8').replace(/^\uFEFF/, ''));
  } else {
    throw new Error('Informe --input-json <path> ou --examples.');
  }

  const targetPage = validateTargetPage(opts.targetPage || payload.targetPage);
  const rawOutDir = opts.outDir || payload.outDir;
  if (!rawOutDir || typeof rawOutDir !== 'string') {
    throw new Error('outDir obrigatório (via --out-dir ou campo outDir no JSON).');
  }
  const outDir = path.resolve(rawOutDir);
  const items = Array.isArray(payload.items) ? payload.items : [];

  if (items.length === 0) {
    throw new Error('Nenhum item informado em payload.items para geração de QR Codes.');
  }

  fs.mkdirSync(outDir, { recursive: true });
  const qrLib = findCachedQrCodeModule();

  const usedSlugs = new Set();
  const seenPlaceIds = new Set();
  const manifestItems = [];
  const cardItems = [];

  for (const rawItem of items) {
    const placeId = String(rawItem?.placeId ?? '').trim().toLowerCase();
    const url = buildAndValidateQrUrl(targetPage, placeId);
    if (seenPlaceIds.has(placeId)) {
      continue;
    }
    seenPlaceIds.add(placeId);

    const displayName = String(rawItem?.displayName ?? placeId).trim() || placeId;
    const placeType = String(rawItem?.placeType ?? 'building').trim().toLowerCase();
    const slug = sanitizeSlug(rawItem?.slug, displayName, placeId, usedSlugs);

    const pngPath = path.join(outDir, `${slug}.png`);
    const svgPath = path.join(outDir, `${slug}.svg`);

    await renderQrFiles(qrLib, url, pngPath, svgPath);

    const pngBytes = fs.statSync(pngPath).size;
    const svgBytes = fs.statSync(svgPath).size;
    if (pngBytes === 0 || svgBytes === 0) {
      throw new Error(`Arquivo QR vazio gerado para ${slug}`);
    }

    const svgRaw = fs.readFileSync(svgPath, 'utf8');
    const inlineSvg = getInlineSvg(svgRaw);

    const buildingPlaceId = String(rawItem?.buildingPlaceId ?? '').trim().toLowerCase();
    const buildingName = String(rawItem?.buildingName ?? '').trim();
    const floorName = String(rawItem?.floorName ?? '').trim();
    const sectionName = String(rawItem?.sectionName ?? '').trim();
    const addressText = String(rawItem?.addressText ?? '').trim();

    manifestItems.push({
      slug,
      placeType,
      displayName,
      placeId,
      buildingPlaceId,
      buildingName,
      floorName,
      sectionName,
      addressText,
      url,
      files: {
        png: `${slug}.png`,
        pngBytes,
        svg: `${slug}.svg`,
        svgBytes
      }
    });

    cardItems.push({
      slug,
      placeType,
      displayName,
      placeId,
      buildingName,
      floorName,
      sectionName,
      addressText,
      url,
      inlineSvg
    });
  }

  const parsedTarget = new URL(targetPage);
  const manifest = {
    generatedAtUtc: new Date().toISOString(),
    spoHostname: parsedTarget.hostname,
    targetPage,
    securityNotes: [
      'Cada QR Code contém exclusivamente a URL HTTPS da página SharePoint + parâmetro público ?placeId=<UUID>.',
      'Zero tokens, zero credenciais, zero segredos e zero dados pessoais (PII) no QR Code.',
      'O placeId deve sempre ser validado autoritativamente no Microsoft Graph pela web part SPFx.'
    ],
    items: manifestItems
  };

  const manifestPath = path.join(outDir, 'qr-manifest.json');
  fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2) + '\n', 'utf8');

  const cardsHtml = buildPrintableCardsHtml(targetPage, cardItems);
  const cardsPath = path.join(outDir, 'printable-cards.html');
  fs.writeFileSync(cardsPath, cardsHtml, 'utf8');

  console.log(`[QR] Renderer: ${qrLib ? 'qrcode (module/cache)' : 'npx qrcode'}`);
  console.log(`[QR] Diretório: ${outDir}`);
  console.log(`[QR] Total de locais gerados: ${manifestItems.length}`);
  console.log(`[QR] Manifesto: ${manifestPath}`);
  console.log(`[QR] Cartazes A4: ${cardsPath}`);
}

main().catch((err) => {
  console.error(`[QR] Erro: ${err.message}`);
  process.exit(1);
});
