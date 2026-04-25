import fs from 'fs';
import path from 'path';
import ExcelJS from 'exceljs';
import { chromium } from 'playwright';

const STORAGE_DIR = process.env.STORAGE_DIR
  ? path.resolve(process.env.STORAGE_DIR)
  : path.resolve(process.cwd(), 'storage');
const EXPORTS_DIR = path.join(STORAGE_DIR, 'exports');
const DIAGNOSTICS_DIR = path.join(STORAGE_DIR, 'diagnostics');
const STATE_FILE = path.join(STORAGE_DIR, 'jobs.json');

const DEFAULT_HEADERS = ['ID', 'Tipo', 'Autor', 'Cliente', 'Valor', 'Status', 'Visualizar'];

function ensureStorage() {
  fs.mkdirSync(EXPORTS_DIR, { recursive: true });
  fs.mkdirSync(DIAGNOSTICS_DIR, { recursive: true });
  if (!fs.existsSync(STATE_FILE)) {
    fs.writeFileSync(STATE_FILE, JSON.stringify({ jobs: [] }, null, 2));
  }
}

function loadState() {
  ensureStorage();
  try {
    return JSON.parse(fs.readFileSync(STATE_FILE, 'utf8'));
  } catch {
    return { jobs: [] };
  }
}

function saveState(state) {
  ensureStorage();
  fs.writeFileSync(STATE_FILE, JSON.stringify(state, null, 2));
}

export function listJobs() {
  return loadState().jobs.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
}

export function getJob(jobId) {
  return listJobs().find((job) => job.id === jobId) || null;
}

function patchJob(jobId, patch) {
  const state = loadState();
  const idx = state.jobs.findIndex((job) => job.id === jobId);
  if (idx === -1) return null;
  state.jobs[idx] = { ...state.jobs[idx], ...patch, updatedAt: new Date().toISOString() };
  saveState(state);
  return state.jobs[idx];
}

function appendJobLog(jobId, message) {
  const state = loadState();
  const idx = state.jobs.findIndex((job) => job.id === jobId);
  if (idx === -1) return null;
  const logs = Array.isArray(state.jobs[idx].logs) ? state.jobs[idx].logs : [];
  logs.push({ at: new Date().toISOString(), message });
  state.jobs[idx] = { ...state.jobs[idx], logs, message, updatedAt: new Date().toISOString() };
  saveState(state);
  return state.jobs[idx];
}

function createJob(payload) {
  const state = loadState();
  const id = cryptoRandomId();
  const job = {
    id,
    status: 'queued',
    message: 'Execucao criada e aguardando worker.',
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    input: {
      loginUrl: payload.loginUrl,
      proposalsUrl: payload.proposalsUrl,
      username: payload.username,
      dateFrom: payload.dateFrom,
      dateTo: payload.dateTo,
      statusFilter: payload.statusFilter,
      requestedBy: payload.requestedBy || '',
    },
    summary: null,
    warnings: [],
    logs: [],
    downloadPath: null,
    csvPath: null,
    filePath: null,
    csvFilePath: null,
    diagnosticPath: null,
    durationSeconds: null,
  };
  state.jobs.push(job);
  saveState(state);
  return job;
}

function cryptoRandomId() {
  return 'job_' + Math.random().toString(36).slice(2) + Date.now().toString(36);
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function nowBrDate() {
  return new Intl.DateTimeFormat('pt-BR', {
    timeZone: 'America/Sao_Paulo',
    dateStyle: 'short',
    timeStyle: 'medium',
  }).format(new Date());
}

function normalizeText(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function normalizeKey(value) {
  return normalizeText(value)
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
}

function parseMoneyBr(value) {
  const raw = String(value || '').replace(/[^\d,.-]/g, '').trim();
  if (!raw) return 0;
  const normalized = raw.includes(',') ? raw.replace(/\./g, '').replace(',', '.') : raw;
  const num = Number(normalized);
  return Number.isFinite(num) ? num : 0;
}

function mapHeaderName(header, index) {
  const key = normalizeKey(header);
  if (key === 'ID' || key.includes('PROPOSTA')) return 'ID';
  if (key.includes('TIPO') || key.includes('PRODUTO')) return 'Tipo';
  if (key.includes('AUTOR') || key.includes('VENDEDOR') || key.includes('RESPONSAVEL')) return 'Autor';
  if (key.includes('CLIENTE') || key.includes('NOME')) return 'Cliente';
  if (key.includes('VALOR') || key.includes('TOTAL')) return 'Valor';
  if (key.includes('STATUS') || key.includes('SITUACAO')) return 'Status';
  if (key.includes('VISUALIZAR') || key.includes('ACAO')) return 'Visualizar';
  return DEFAULT_HEADERS[index] || `Coluna ${index + 1}`;
}

function normalizeRows(headers, rows) {
  const mappedHeaders = headers.map(mapHeaderName);
  return rows
    .map((cells) => {
      const record = {};
      const width = Math.max(mappedHeaders.length, cells.length);
      for (let idx = 0; idx < width; idx += 1) {
        const header = mappedHeaders[idx] || `Coluna ${idx + 1}`;
        record[header] = String(cells[idx] ?? '').trim();
      }
      return record;
    })
    .filter((row) => Object.values(row).some(Boolean));
}

function buildSummary(records) {
  const totalValue = records.reduce((sum, row) => sum + parseMoneyBr(row.Valor), 0);
  const statusCounts = {};
  const authorCounts = {};
  const clientValue = {};

  for (const row of records) {
    const status = row.Status || 'Sem status';
    const author = row.Autor || 'Sem autor';
    const client = row.Cliente || 'Sem cliente';
    statusCounts[status] = (statusCounts[status] || 0) + 1;
    authorCounts[author] = (authorCounts[author] || 0) + 1;
    clientValue[client] = (clientValue[client] || 0) + parseMoneyBr(row.Valor);
  }

  const topAuthors = Object.entries(authorCounts)
    .map(([name, count]) => ({ name, count }))
    .sort((a, b) => b.count - a.count)
    .slice(0, 5);

  const topClients = Object.entries(clientValue)
    .map(([name, totalValue]) => ({ name, totalValue }))
    .sort((a, b) => b.totalValue - a.totalValue)
    .slice(0, 5);

  return {
    rows: records.length,
    totalValue: Number(totalValue.toFixed(2)),
    uniqueAuthors: new Set(records.map((r) => r.Autor).filter(Boolean)).size,
    uniqueClients: new Set(records.map((r) => r.Cliente).filter(Boolean)).size,
    statusCounts,
    topAuthors,
    topClients,
  };
}

async function createWorkbook(jobId, records, summary) {
  ensureStorage();
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Fluxia V8 Worker';
  workbook.created = new Date();
  workbook.modified = new Date();

  const wsSummary = workbook.addWorksheet('Resumo Executivo');
  wsSummary.columns = [
    { header: 'Indicador', key: 'indicator', width: 30 },
    { header: 'Valor', key: 'value', width: 30 },
  ];
  wsSummary.addRows([
    { indicator: 'Gerado em', value: nowBrDate() },
    { indicator: 'Total de propostas', value: summary.rows },
    { indicator: 'Valor total', value: summary.totalValue },
    { indicator: 'Ticket medio', value: summary.rows ? Number((summary.totalValue / summary.rows).toFixed(2)) : 0 },
    { indicator: 'Paginas visitadas', value: summary.pagesVisited || 0 },
    { indicator: 'Autores unicos', value: summary.uniqueAuthors },
    { indicator: 'Clientes unicos', value: summary.uniqueClients },
  ]);
  wsSummary.addRow({ indicator: '', value: '' });
  wsSummary.addRow({ indicator: 'Distribuicao por status', value: '' });
  Object.entries(summary.statusCounts).forEach(([label, count]) => wsSummary.addRow({ indicator: label, value: count }));
  wsSummary.addRow({ indicator: '', value: '' });
  wsSummary.addRow({ indicator: 'Top 5 autores por volume', value: '' });
  summary.topAuthors.forEach((item) => wsSummary.addRow({ indicator: item.name, value: item.count }));
  wsSummary.addRow({ indicator: '', value: '' });
  wsSummary.addRow({ indicator: 'Top 5 clientes por valor', value: '' });
  summary.topClients.forEach((item) => wsSummary.addRow({ indicator: item.name, value: item.totalValue }));
  wsSummary.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  wsSummary.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF004A99' } };
  wsSummary.getColumn(2).numFmt = '#,##0.00';

  const headers = records.length ? Object.keys(records[0]) : DEFAULT_HEADERS;
  const wsData = workbook.addWorksheet('Propostas');
  wsData.columns = headers.map((header) => ({ header, key: header, width: header === 'Cliente' ? 30 : 18 }));
  records.forEach((record) => wsData.addRow(record));
  wsData.views = [{ state: 'frozen', ySplit: 1 }];
  const headerRow = wsData.getRow(1);
  headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  headerRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF004A99' } };
  wsData.autoFilter = {
    from: 'A1',
    to: String.fromCharCode(64 + Math.min(headers.length, 26)) + '1',
  };

  const xlsxPath = path.join(EXPORTS_DIR, `${jobId}.xlsx`);
  const csvPath = path.join(EXPORTS_DIR, `${jobId}.csv`);
  await workbook.xlsx.writeFile(xlsxPath);

  const csvHeader = headers.join(';');
  const csvLines = records.map((record) => headers
    .map((header) => `"${String(record[header] || '').replace(/"/g, '""')}"`)
    .join(';'));
  fs.writeFileSync(csvPath, `\uFEFF${[csvHeader, ...csvLines].join('\n')}`, 'utf8');

  return { xlsxPath, csvPath };
}

async function firstVisible(page, selectors, timeout = 7000) {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    const frames = page.frames();
    for (const frame of frames) {
      for (const selector of selectors) {
        try {
          const locator = frame.locator(selector).first();
          if ((await locator.count()) && (await locator.isVisible().catch(() => false))) {
            return { locator, selector };
          }
        } catch {
          // Try next selector/frame.
        }
      }
    }
    await sleep(250);
  }
  return null;
}

async function clickFirst(page, selectors, timeout = 7000) {
  const found = await firstVisible(page, selectors, timeout);
  if (!found) return false;
  await found.locator.click({ timeout: 4000 }).catch(async () => {
    await found.locator.scrollIntoViewIfNeeded().catch(() => {});
    await found.locator.click({ force: true, timeout: 4000 });
  });
  return found.selector;
}

async function openRealLogin(page, jobId) {
  appendJobLog(jobId, 'Verificando se existe etapa inicial antes do formulario de login.');
  const clicked = await clickFirst(page, [
    'button:has-text("Entrar na minha conta")',
    'a:has-text("Entrar na minha conta")',
    'text="Entrar na minha conta"',
    'button:has-text("Entrar")',
    'a:has-text("Entrar")',
  ], 10000);
  if (clicked) {
    appendJobLog(jobId, `Clique inicial de login realizado via ${clicked}.`);
    await page.waitForLoadState('networkidle').catch(() => {});
    await sleep(3000);
  }
}

async function fillSmart(page, kind, value, extraSelectors, jobId) {
  const defaults = kind === 'email'
    ? [
        'input[type="email"]',
        'input[name="email"]',
        'input[name="username"]',
        'input[id*="email" i]',
        'input[placeholder*="mail" i]',
        'input[autocomplete="username"]',
        'input:not([type="password"])',
      ]
    : [
        'input[type="password"]',
        'input[name="password"]',
        'input[id*="password" i]',
        'input[autocomplete="current-password"]',
      ];
  const selectors = [...(extraSelectors || []), ...defaults];
  const found = await firstVisible(page, selectors, 12000);
  if (!found) {
    throw new Error(`Campo nao encontrado: ${kind}. Ajuste os seletores avancados no painel.`);
  }
  await found.locator.fill('');
  await found.locator.fill(String(value || ''));
  appendJobLog(jobId, `Campo ${kind} preenchido via ${found.selector}.`);
}

async function waitAfterLogin(page, jobId) {
  appendJobLog(jobId, 'Aguardando autenticacao e carregamento interno do V8.');
  for (let i = 0; i < 36; i += 1) {
    const url = page.url();
    if (!/signin|login/i.test(url)) {
      appendJobLog(jobId, `Login saiu da tela inicial: ${url}`);
      return;
    }
    const internalMarker = await firstVisible(page, [
      'text="Dashboard"',
      'text="Credito CLT"',
      'text="Credito Consignado"',
      'text="Crédito CLT"',
      'text="Minhas propostas"',
      'a[href*="minhas-propostas"]',
    ], 600);
    if (internalMarker) {
      appendJobLog(jobId, 'Menu interno do V8 detectado apos login.');
      return;
    }
    await sleep(1000);
  }
  appendJobLog(jobId, 'Tempo de autenticacao esgotado; seguindo para URL de propostas para confirmar sessao.');
}

function formatDateBr(isoDate) {
  const parts = String(isoDate || '').split('-');
  if (parts.length !== 3) return String(isoDate || '');
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

async function tryApplyFilters(page, payload, warnings, jobId) {
  const brFrom = formatDateBr(payload.dateFrom);
  const brTo = formatDateBr(payload.dateTo);

  async function fillVisibleDateInputs() {
    const inputs = page.locator('input[type="date"], input[placeholder*="dd/mm" i], input[placeholder*="data" i]');
    const count = await inputs.count().catch(() => 0);
    if (count < 2) return false;
    const first = inputs.nth(0);
    const second = inputs.nth(1);
    await first.fill(brFrom).catch(async () => first.evaluate((el, val) => {
      el.value = val;
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
    }, brFrom));
    await second.fill(brTo).catch(async () => second.evaluate((el, val) => {
      el.value = val;
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
    }, brTo));
    return true;
  }

  let filled = await fillVisibleDateInputs();
  if (!filled) {
    await clickFirst(page, [
      'button[aria-haspopup="dialog"]',
      'button:has-text("2026")',
      'button:has-text("2025")',
      'button:has-text("Periodo")',
      'button:has-text("Período")',
      'button:has-text("Data")',
    ], 4000).catch(() => false);
    await sleep(800);
    filled = await fillVisibleDateInputs();
  }

  if (filled) {
    appendJobLog(jobId, `Periodo preenchido: ${brFrom} ate ${brTo}.`);
  } else {
    warnings.push('Nao foi possivel localizar dois campos de data visiveis. A coleta prosseguiu com o filtro ja carregado no V8.');
  }

  const clicked = await clickFirst(page, [
    'button:has-text("Aplicar Filtro")',
    'button:has-text("Aplicar filtro")',
    'button:has-text("Filtrar")',
    'button:has-text("Buscar")',
    'button:has-text("Pesquisar")',
    'button:has-text("Atualizar")',
  ], 5000).catch(() => false);

  if (clicked) {
    appendJobLog(jobId, `Filtro aplicado via ${clicked}.`);
    await page.waitForLoadState('networkidle').catch(() => {});
    await sleep(2000);
  }
}

async function extractBestGrid(page) {
  return page.evaluate((defaultHeaders) => {
    function clean(value) {
      return String(value || '').replace(/\s+/g, ' ').trim();
    }
    function norm(value) {
      return clean(value)
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toUpperCase()
        .replace(/[^A-Z0-9]+/g, ' ')
        .trim();
    }
    function text(el) {
      return clean(el?.innerText || el?.textContent || '');
    }
    function cellsFrom(row) {
      return [...row.querySelectorAll('th,td,[role="columnheader"],[role="cell"],[role="gridcell"]')]
        .map(text)
        .filter((cell) => cell !== '');
    }
    function splitHeaderAndRows(rawRows) {
      const rows = rawRows.filter((row) => row.some(Boolean));
      if (!rows.length) return { headers: defaultHeaders, rows: [] };
      const first = rows[0].map(norm).join(' ');
      const looksLikeHeader = ['ID', 'TIPO', 'AUTOR', 'CLIENTE', 'VALOR', 'STATUS']
        .filter((token) => first.includes(token)).length >= 3;
      return looksLikeHeader
        ? { headers: rows[0], rows: rows.slice(1) }
        : { headers: defaultHeaders, rows };
    }
    function scoreCandidate(candidate) {
      const headerText = norm(candidate.headers.join(' '));
      const allText = norm([candidate.headers.join(' '), ...candidate.rows.map((row) => row.join(' '))].join(' '));
      let score = 0;
      for (const token of ['ID', 'TIPO', 'AUTOR', 'CLIENTE', 'VALOR', 'STATUS']) {
        if (headerText.includes(token)) score += 4;
        else if (allText.includes(token)) score += 1;
      }
      score += Math.min(candidate.rows.length, 10);
      if (/DOM SEG TER QUA QUI SEX SAB|JANEIRO|FEVEREIRO|MARCO|ABRIL|MAIO|JUNHO/.test(allText)) score -= 12;
      if (candidate.rows.length === 0) score -= 8;
      if (candidate.headers.length < 4) score -= 4;
      return score;
    }

    const candidates = [];
    for (const table of document.querySelectorAll('table')) {
      const headCells = [...table.querySelectorAll('thead th, thead td')].map(text).filter(Boolean);
      const bodyRows = [...table.querySelectorAll('tbody tr')].map(cellsFrom).filter((row) => row.length);
      const allRows = [...table.querySelectorAll('tr')].map(cellsFrom).filter((row) => row.length);
      if (headCells.length && bodyRows.length) {
        candidates.push({ source: 'table-thead', headers: headCells, rows: bodyRows });
      } else if (allRows.length) {
        candidates.push({ source: 'table-rows', ...splitHeaderAndRows(allRows) });
      }
    }

    for (const root of document.querySelectorAll('[role="table"],[role="grid"],[role="treegrid"]')) {
      const rawRows = [...root.querySelectorAll('[role="row"]')].map(cellsFrom).filter((row) => row.length);
      if (rawRows.length) {
        candidates.push({ source: root.getAttribute('role') || 'aria-grid', ...splitHeaderAndRows(rawRows) });
      }
    }

    const ranked = candidates
      .map((candidate) => ({ ...candidate, score: scoreCandidate(candidate) }))
      .sort((a, b) => b.score - a.score);

    const best = ranked[0] || null;
    if (!best || best.score < 8) {
      return {
        found: false,
        source: best?.source || '',
        score: best?.score || 0,
        candidateCount: candidates.length,
        headers: defaultHeaders,
        rows: [],
      };
    }
    return {
      found: true,
      source: best.source,
      score: best.score,
      candidateCount: candidates.length,
      headers: best.headers,
      rows: best.rows,
    };
  }, DEFAULT_HEADERS);
}

async function clickNextPage(page, payload) {
  const nextButtonSelector = payload.advanced?.next_button_selector || '';
  const nextButtonText = payload.advanced?.next_button_text || 'Proxima pagina';
  const selectors = [
    nextButtonSelector,
    `button:has-text("${nextButtonText}")`,
    'button:has-text("Próxima página")',
    'button:has-text("Proxima pagina")',
    'button:has-text("Próximo")',
    'button:has-text("Proximo")',
    'button:has-text("Next")',
    'button[aria-label*="Próxima" i]',
    'button[aria-label*="Proxima" i]',
    'button[aria-label*="Next" i]',
    'button[title*="Próxima" i]',
    'button[title*="Proxima" i]',
    'button[title*="Next" i]',
  ].filter(Boolean);

  for (const selector of selectors) {
    try {
      const locator = page.locator(selector).first();
      if (!(await locator.count()) || !(await locator.isVisible().catch(() => false))) continue;
      const disabled = await locator.evaluate((el) => (
        el.disabled
        || el.getAttribute('aria-disabled') === 'true'
        || el.classList.contains('disabled')
      )).catch(() => false);
      if (disabled) continue;
      await locator.click({ timeout: 4000 }).catch(async () => {
        await locator.scrollIntoViewIfNeeded().catch(() => {});
        await locator.click({ force: true, timeout: 4000 });
      });
      return selector;
    } catch {
      // Try next selector.
    }
  }
  return '';
}

function rowFingerprint(row) {
  return row.map((cell) => normalizeKey(cell)).join('|');
}

async function waitForGridChange(page, beforeFingerprint, waitMs) {
  const deadline = Date.now() + Math.max(waitMs, 1500) + 6000;
  while (Date.now() < deadline) {
    await sleep(500);
    const grid = await extractBestGrid(page).catch(() => null);
    const first = grid?.rows?.[0] ? rowFingerprint(grid.rows[0]) : '';
    if (first && first !== beforeFingerprint) return true;
  }
  return false;
}

async function collectAllRows(page, payload, warnings, jobId) {
  const waitMs = Number(payload.advanced?.wait_ms ?? 2200);
  const maxPages = Number(payload.advanced?.max_pages ?? 500);
  let headers = null;
  const uniqueRows = new Map();
  let pageCount = 0;

  while (pageCount < maxPages) {
    const grid = await extractBestGrid(page);
    if (!grid.found) {
      if (pageCount === 0) {
        throw new Error(`Nao foi possivel localizar a grade de propostas. Candidatos: ${grid.candidateCount}, melhor score: ${grid.score}.`);
      }
      warnings.push('A grade de propostas deixou de ser encontrada durante a paginacao.');
      break;
    }

    if (!headers) headers = grid.headers;
    appendJobLog(jobId, `Pagina ${pageCount + 1}: ${grid.rows.length} linhas capturadas via ${grid.source}.`);

    for (const row of grid.rows) {
      const key = rowFingerprint(row);
      if (key) uniqueRows.set(key, row);
    }

    const beforeFingerprint = grid.rows[0] ? rowFingerprint(grid.rows[0]) : '';
    pageCount += 1;

    const clickedSelector = await clickNextPage(page, payload);
    if (!clickedSelector) break;
    appendJobLog(jobId, `Avancando pagina via ${clickedSelector}.`);
    await page.waitForLoadState('networkidle').catch(() => {});
    const changed = await waitForGridChange(page, beforeFingerprint, waitMs);
    if (!changed) {
      warnings.push('O botao de proxima pagina foi acionado, mas a primeira linha nao mudou. A paginacao foi encerrada para evitar loop.');
      break;
    }
  }

  return {
    headers: headers || DEFAULT_HEADERS,
    rows: [...uniqueRows.values()],
    pageCount,
  };
}

async function saveDiagnostic(page, jobId, label) {
  ensureStorage();
  const safeLabel = String(label || 'erro').replace(/[^a-z0-9_-]+/gi, '-').toLowerCase();
  const filePath = path.join(DIAGNOSTICS_DIR, `${jobId}-${safeLabel}.png`);
  await page.screenshot({ path: filePath, fullPage: true }).catch(() => null);
  return fs.existsSync(filePath) ? filePath : null;
}

export async function runExtraction(jobId, payload) {
  const startedAt = Date.now();
  patchJob(jobId, { status: 'running', message: 'Abrindo navegador e autenticando no V8.' });

  let browser;
  let page;
  const warnings = [];
  try {
    browser = await chromium.launch({
      headless: process.env.PLAYWRIGHT_HEADLESS !== 'false',
      args: ['--disable-gpu', '--no-sandbox', '--disable-dev-shm-usage'],
    });
    const context = await browser.newContext({
      locale: 'pt-BR',
      timezoneId: 'America/Sao_Paulo',
      acceptDownloads: true,
    });
    page = await context.newPage();
    page.setDefaultTimeout(30000);

    appendJobLog(jobId, 'Abrindo tela de login do V8.');
    await page.goto(payload.loginUrl, { waitUntil: 'domcontentloaded', timeout: 120000 });
    await page.waitForLoadState('networkidle').catch(() => {});
    await sleep(2500);

    await openRealLogin(page, jobId);
    await fillSmart(page, 'email', payload.username, payload.advanced?.user_selectors, jobId);
    await fillSmart(page, 'password', payload.password, payload.advanced?.password_selectors, jobId);

    const submitted = await clickFirst(page, [
      ...(payload.advanced?.submit_selectors || []),
      'button:has-text("Entrar na minha conta")',
      'button:has-text("Entrar")',
      'button:has-text("LOG IN")',
      'button[type="submit"]',
    ], 12000);
    if (!submitted) {
      await page.keyboard.press('Enter');
      appendJobLog(jobId, 'Formulario enviado com Enter.');
    } else {
      appendJobLog(jobId, `Formulario enviado via ${submitted}.`);
    }

    await waitAfterLogin(page, jobId);
    appendJobLog(jobId, 'Abrindo tela de propostas.');
    await page.goto(payload.proposalsUrl, { waitUntil: 'domcontentloaded', timeout: 120000 });
    await page.waitForLoadState('networkidle').catch(() => {});
    await sleep(1800);

    await tryApplyFilters(page, payload, warnings, jobId);
    patchJob(jobId, { message: 'Filtro aplicado. Coletando propostas e percorrendo paginas.' });

    const collected = await collectAllRows(page, payload, warnings, jobId);
    const records = normalizeRows(collected.headers, collected.rows);
    const summary = buildSummary(records);
    summary.pagesVisited = collected.pageCount;

    if (!records.length) {
      throw new Error('Nenhuma proposta foi coletada. O worker nao marca execucao vazia como sucesso; verifique filtros, permissao do usuario ou layout do V8.');
    }

    const files = await createWorkbook(jobId, records, summary);
    const durationSeconds = Math.max(1, Math.round((Date.now() - startedAt) / 1000));

    patchJob(jobId, {
      status: 'success',
      message: `Extracao concluida com ${summary.rows} linhas unicas.`,
      summary,
      warnings,
      downloadPath: `/api/v1/v8-extractions/${jobId}/download`,
      csvPath: `/api/v1/v8-extractions/${jobId}/download.csv`,
      filePath: files.xlsxPath,
      csvFilePath: files.csvPath,
      durationSeconds,
      finishedAt: new Date().toISOString(),
    });
  } catch (error) {
    const diagnosticPath = page ? await saveDiagnostic(page, jobId, 'erro').catch(() => null) : null;
    if (diagnosticPath) warnings.push(`Screenshot diagnostico salvo em: ${diagnosticPath}`);
    patchJob(jobId, {
      status: 'error',
      message: error instanceof Error ? error.message : 'Falha nao identificada no worker V8.',
      warnings,
      diagnosticPath,
      durationSeconds: Math.max(1, Math.round((Date.now() - startedAt) / 1000)),
      finishedAt: new Date().toISOString(),
    });
  } finally {
    if (browser) await browser.close().catch(() => {});
  }
}

export function startExtraction(payload) {
  const job = createJob(payload);
  void runExtraction(job.id, payload);
  return job;
}
