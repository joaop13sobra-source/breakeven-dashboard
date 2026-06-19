const http    = require('http');
const https   = require('https');
const fs      = require('fs');
const path    = require('path');
const { URL } = require('url');
const XLSX    = require('xlsx');
const ExcelJS = require('exceljs');

// Load .env if present
const envPath = path.join(__dirname, '.env');
if (fs.existsSync(envPath)) {
  fs.readFileSync(envPath, 'utf-8').split('\n').forEach(line => {
    const m = line.match(/^([^#=]+)=(.*)$/);
    if (m) process.env[m[1].trim()] = m[2].trim();
  });
}

const PORT     = process.env.PORT || 3000;
const API_KEY  = process.env.ANTHROPIC_API_KEY;
const HTML_FILE = path.join(__dirname, 'public', 'index.html');

// ── Utilities ────────────────────────────────────────────────────────────────

const parseBody = req => new Promise((res, rej) => {
  const c = [];
  req.on('data', d => c.push(d));
  req.on('end', () => { try { res(JSON.parse(Buffer.concat(c))); } catch(e) { rej(e); } });
  req.on('error', rej);
});

function sendJSON(res, status, data) {
  const body = JSON.stringify(data);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(body);
}

function httpsGet(urlStr, redirects = 0) {
  if (redirects > 5) return Promise.reject(new Error('Too many redirects'));
  return new Promise((resolve, reject) => {
    const parsed = new URL(urlStr);
    const opts = {
      hostname: parsed.hostname,
      path: parsed.pathname + parsed.search,
      method: 'GET',
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; BreakevenBot/1.0)' }
    };
    https.request(opts, res => {
      if ([301,302,303,307,308].includes(res.statusCode) && res.headers.location) {
        const loc = res.headers.location.startsWith('http')
          ? res.headers.location
          : new URL(res.headers.location, urlStr).href;
        return httpsGet(loc, redirects + 1).then(resolve).catch(reject);
      }
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => resolve({
        status: res.statusCode,
        body: Buffer.concat(chunks).toString('utf-8'),
        ct: res.headers['content-type'] || ''
      }));
    }).on('error', reject).end();
  });
}

function callClaudeRaw(params) {
  return new Promise((resolve, reject) => {
    const body = Buffer.from(JSON.stringify(params));
    const req = https.request({
      hostname: 'api.anthropic.com',
      path: '/v1/messages',
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': API_KEY,
        'anthropic-version': '2023-06-01',
        'Content-Length': body.length
      }
    }, res => {
      const chunks = [];
      res.on('data', c => chunks.push(c));
      res.on('end', () => {
        try {
          const parsed = JSON.parse(Buffer.concat(chunks).toString());
          if (parsed.error) reject(new Error(parsed.error.message));
          else resolve(parsed);
        } catch(e) { reject(e); }
      });
    });
    req.on('error', reject);
    req.write(body); req.end();
  });
}

function callClaude(system, userMsg, maxTokens = 3000) {
  return callClaudeRaw({
    model: 'claude-haiku-4-5-20251001',
    max_tokens: maxTokens,
    system,
    messages: [{ role: 'user', content: userMsg }]
  }).then(r => r.content[0].text);
}

function buildGPSample(gpData) {
  const { months, data: d, totalMonths: n } = gpData;
  const idx = Math.max(0, n - Math.min(3, n));
  const fmtN = v => v != null && v > 0 ? Number(v).toLocaleString('pt-BR') : null;
  const fmtR = v => v != null && v > 0 ? 'R$ ' + Number(v).toLocaleString('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2}) : null;
  return {
    totalMonths: n,
    firstMonth: months[0],
    lastMonth: months[n - 1],
    sampleMonth: months[idx] || months[n - 1],
    investimento: fmtR(d.verba?.[idx] ?? d.fee?.[idx]),
    leads:    fmtN(d.leads?.[idx]),
    lqls:     fmtN(d.lqls?.[idx]),
    mqls:     fmtN(d.mqls?.[idx]),
    sqls:     fmtN(d.sqls?.[idx]),
    vendas:   fmtN(d.vendas?.[idx]),
    sessoes:  fmtN(d.visitas?.[idx]),
    purchase: fmtN(d.purchase?.[idx]),
    receita:  fmtR(d.receita?.[idx]),
  };
}

// ── Growth Pack CSV Parser ───────────────────────────────────────────────────

function sheetsToCSV(url) {
  const m = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (!m) return null;
  const gid = (url.match(/[?&#]gid=(\d+)/) || [])[1] || '0';
  return `https://docs.google.com/spreadsheets/d/${m[1]}/export?format=csv&gid=${gid}`;
}

function parseCSVLine(line) {
  const fields = [];
  let cur = '', inQ = false;
  for (const ch of line) {
    if (ch === '"') inQ = !inQ;
    else if (ch === ',' && !inQ) { fields.push(cur); cur = ''; }
    else cur += ch;
  }
  fields.push(cur);
  return fields.map(f => f.replace(/^"|"$/g, '').trim());
}

function parseVal(raw) {
  if (!raw) return null;
  const s = String(raw).trim();
  if (!s || /DIV\/0|#N\/A|#REF|#VALUE/.test(s)) return null;
  const cleaned = s
    .replace(/R\$\s*/g, '')
    .replace(/\s/g, '')
    .replace(/%/g, '')
    .replace(/\./g, '')
    .replace(',', '.');
  const n = parseFloat(cleaned);
  return isNaN(n) ? null : n;
}

function norm(s) {
  return s.toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9 ]/g, ' ')
    .replace(/\s+/g, ' ').trim();
}

function findRow(rows, ...searches) {
  for (const search of searches) {
    const sn = norm(search);
    const key = Object.keys(rows).find(k => norm(k).includes(sn));
    if (key) return rows[key];
  }
  return null;
}

// Month abbreviation → full name map (PT + EN)
const MONTH_MAP = {
  jan:'janeiro',fev:'fevereiro',mar:'marco',abr:'abril',
  mai:'maio',jun:'junho',jul:'julho',ago:'agosto',
  set:'setembro',out:'outubro',nov:'novembro',dez:'dezembro',
  january:'janeiro',february:'fevereiro',march:'marco',april:'abril',
  may:'maio',june:'junho',july:'julho',august:'agosto',
  september:'setembro',october:'outubro',november:'novembro',december:'dezembro',
  // full PT names pass through
  janeiro:'janeiro',fevereiro:'fevereiro',marco:'marco',abril:'abril',
  maio:'maio',junho:'junho',julho:'julho',agosto:'agosto',
  setembro:'setembro',outubro:'outubro',novembro:'novembro',dezembro:'dezembro',
};

function expandMonth(raw, year) {
  if (!raw || !raw.trim()) return '';
  const key = norm(raw).replace(/ /g,'');
  const full = MONTH_MAP[key] || raw.toLowerCase().trim();
  const cap  = full.charAt(0).toUpperCase() + full.slice(1);
  return year ? `${cap} ${year}` : cap;
}

function parseGrowthPack(csv) {
  const rawLines = csv.split('\n').map(l => l.replace(/\r/g, ''));
  // Keep ALL lines for index alignment; filter empties only for header scan
  if (rawLines.filter(l => l.trim()).length < 3) throw new Error('Planilha não reconhecida ou vazia.');

  // ── Find the header row (where col 0 = "Mês" / "Mes" / "INDICADOR" / "Months") ──
  // Scan up to 10 rows; also capture year row and date row if present above it.
  let headerLineIdx = -1;
  let yearRow   = null; // row with "Ano" / year numbers
  let dateRow   = null; // row with "01/MM/YYYY" dates (gives actual year per column)

  for (let i = 0; i < Math.min(10, rawLines.length); i++) {
    const f = parseCSVLine(rawLines[i]);
    const first = norm(f[0] || '');
    if (/^(mes|mes referencia|periodo|months|indicador)$/.test(first)) {
      headerLineIdx = i;
      break;
    }
    // Year label row: col0 = "Ano" / "Year", values are 4-digit years
    if (/^(ano|year)$/.test(first)) {
      yearRow = f.slice(1).map(h => h.trim());
      continue;
    }
    // Date row: col0 empty, values look like DD/MM/YYYY
    if (!first && f.slice(1).some(h => /\d{2}\/\d{2}\/\d{4}/.test(h.trim()))) {
      if (!dateRow) dateRow = f.slice(1).map(h => h.trim()); // first date row = start dates
      continue;
    }
    // Fallback: if all non-empty non-col0 values in this row are 4-digit years → year row
    const vals = f.slice(1).map(h => h.trim()).filter(h => h);
    if (vals.length && vals.every(h => /^\d{4}$/.test(h))) {
      yearRow = f.slice(1).map(h => h.trim());
    }
  }

  // If no "Mês" row found, assume row 0 is the header
  if (headerLineIdx === -1) headerLineIdx = 0;

  const headers     = parseCSVLine(rawLines[headerLineIdx]);
  const rawColMonths = headers.slice(1).map(h => h.trim());

  // ── Build full month labels ───────────────────────────────────────────────
  let colMonths;
  if (dateRow) {
    // Prefer actual dates (DD/MM/YYYY → extract year)
    colMonths = rawColMonths.map((m, i) => {
      if (!m) return '';
      const d   = dateRow[i] || '';
      const yr  = (d.match(/(\d{4})$/) || [])[1] || null;
      return expandMonth(m, yr);
    });
  } else if (yearRow) {
    let curYear = null;
    colMonths = rawColMonths.map((m, i) => {
      if (yearRow[i]) curYear = yearRow[i];
      return expandMonth(m, curYear);
    });
  } else {
    colMonths = rawColMonths;
  }

  // ── Parse data rows — deduplicate keys (keeps first occurrence) ───────────
  const rows = {};
  const rowOrder = []; // insertion order for findRow
  for (let i = headerLineIdx + 1; i < rawLines.length; i++) {
    const f = parseCSVLine(rawLines[i]);
    const name = (f[0] || '').trim();
    if (!name) continue;
    if (rows[name] === undefined) {
      rows[name] = f.slice(1, 1 + colMonths.length).map(parseVal);
      rowOrder.push(name);
    }
  }

  // ── Separator: first empty col marks end of realized data ─────────────────
  const sepIdx      = colMonths.findIndex(h => !h || h.trim() === '');
  const realColCount = sepIdx >= 0 ? sepIdx : colMonths.length;

  // ── Find last month with positive data ────────────────────────────────────
  const detectorCandidates = [
    // Ad spend / investment
    findRow(rows, 'investimento', 'verba de midia', 'verba', 'fee mensal', 'fee', 'honorario'),
    // Top-of-funnel volume
    findRow(rows, 'leads', 'leads por mes', 'leads gerados'),
    findRow(rows, 'sessoes', 'sessoes por mes', 'visitas', 'sessions'),
    findRow(rows, 'vendas', 'novos clientes', 'fechamentos'),
    findRow(rows, 'purchase', 'compras', 'pedidos'),
  ].filter(Boolean);

  let lastIdx = 0;
  for (const row of detectorCandidates) {
    for (let i = realColCount - 1; i > lastIdx; i--) {
      if (row[i] !== null && row[i] > 0) { lastIdx = i; break; }
    }
  }

  const n = lastIdx + 1;
  const months = colMonths.slice(0, n).filter(Boolean);
  const sl = arr => (arr || []).slice(0, n);

  return {
    months,
    lastMonth:   months[months.length - 1] || '',
    totalMonths: n,
    data: {
      // Inside Sales funnel
      leads:          sl(findRow(rows, 'leads', 'leads por mes', 'leads gerados', 'total de leads')),
      lqls:           sl(findRow(rows, 'lql', 'lqls', 'lead qualificado', 'leads qualificados leads', 'lql por mes', 'leads lql')),
      mqls:           sl(findRow(rows, 'mql', 'mqls', 'leads qualificados', 'mqls por mes', 'mql por mes')),
      sqls:           sl(findRow(rows, 'sql', 'sqls', 'oportunidades', 'reunioes', 'sqls por mes')),
      vendas:         sl(findRow(rows, 'vendas', 'novos clientes', 'fechamentos', 'contratos', 'clientes novos')),
      ticket:         sl(findRow(rows, 'ticket medio', 'ticket', 'valor medio', 'valor do contrato')),
      // Ecommerce funnel
      visitas:        sl(findRow(rows, 'sessoes', 'sessoes por mes', 'visitas', 'sessions', 'usuarios')),
      add_to_cart:    sl(findRow(rows, 'add to cart', 'adicionou ao carrinho', 'carrinho')),
      checkout:       sl(findRow(rows, 'checkout', 'iniciou checkout', 'checkouts iniciados')),
      add_payment:    sl(findRow(rows, 'add payment info', 'informacoes de pagamento')),
      purchase:       sl(findRow(rows, 'purchase', 'compras', 'pedidos finalizados', 'transacoes')),
      receita:        sl(findRow(rows, 'receita faturada', 'receita gerada', 'receita', 'faturamento', 'revenue')),
      // Custos
      verba:          sl(findRow(rows, 'investimento', 'verba de midia', 'verba', 'investimento em midia', 'midia')),
      fee:            sl(findRow(rows, 'fee mensal', 'fee v4', 'fee', 'honorario', 'mensalidade')),
      // Resultado
      resultado_mes:  sl(findRow(rows, 'resultado liquido mes', 'resultado liquido m', 'resultado mes', 'resultado mensal', 'resultado')),
      resultado_acum: sl(findRow(rows, 'resultado liquido acumulado', 'resultado acumulado', 'acumulado')),
      // ROI
      roi_mes:        sl(findRow(rows, 'roi no mes', 'roi mes', 'roi mensal', 'roas')),
      roi_projeto:    sl(findRow(rows, 'roi projeto', 'roi acumulado', 'roi proj')),
      // Conversão
      taxa_lead_mql:  sl(findRow(rows, 'lead mql', '% lead mql', 'taxa lead mql', 'conversao lead', 'taxa de conversao lead')),
      taxa_mql_sql:   sl(findRow(rows, 'mql sql', '% mql sql', 'taxa mql sql', 'conversao mql', 'taxa de conversao mql')),
      taxa_sql_venda: sl(findRow(rows, 'sql venda', '% sql venda', 'taxa sql venda', 'conversao sql', 'taxa de conversao sql', 'taxa de conversao')),
      cac:            sl(findRow(rows, 'cac', 'custo de aquisicao', 'custo por cliente', 'custo por compra')),
      cpl:            sl(findRow(rows, 'custo por lead', 'cpl')),
    }
  };
}

// ── Analysis Context Builder ─────────────────────────────────────────────────

function buildContext(projectData) {
  const { clientName, niche, salesType, fee, margin, gpData } = projectData;
  const d    = gpData.data;
  const n    = gpData.totalMonths;
  const isEc = salesType === 'ecommerce';

  const monthly = gpData.months.map((mes, i) => {
    const verba  = d.verba?.[i]  ?? 0;
    const feeVal = fee || d.fee?.[i] || 0;

    let receita_bruta;
    let funnel;

    if (isEc) {
      receita_bruta = d.receita?.[i] ?? 0;
      funnel = {
        visitas:     d.visitas?.[i]     ?? null,
        add_to_cart: d.add_to_cart?.[i] ?? null,
        checkout:    d.checkout?.[i]    ?? null,
        add_payment: d.add_payment?.[i] ?? null,
        purchase:    d.purchase?.[i]    ?? null,
      };
    } else {
      const vendas = d.vendas?.[i] ?? 0;
      const ticket = d.ticket?.[i] ?? 0;
      receita_bruta = vendas * ticket;
      funnel = {
        leads:  d.leads?.[i] ?? null,
        lqls:   d.lqls?.[i]  ?? null,
        mqls:   d.mqls?.[i]  ?? null,
        sqls:   d.sqls?.[i]  ?? null,
        vendas,
        ticket,
      };
    }

    const receita_liquida = receita_bruta * ((margin || 0) / 100);
    const custo_total     = feeVal + verba;
    const resultado_mes   = receita_liquida - custo_total;

    return {
      mes,
      ...funnel,
      verba,
      fee:    feeVal,
      receita_bruta,
      receita_liquida,
      custo_total,
      resultado_mes,
      resultado_acum: 0,
    };
  });

  let acum = 0;
  monthly.forEach(m => { acum += m.resultado_mes; m.resultado_acum = acum; });

  const beIdx               = monthly.findIndex(m => m.resultado_acum >= 0);
  const totalInvestido      = monthly.reduce((s, m) => s + m.custo_total, 0);
  const totalReceitaBruta   = monthly.reduce((s, m) => s + m.receita_bruta, 0);
  const totalReceitaLiquida = monthly.reduce((s, m) => s + m.receita_liquida, 0);
  const resultadoFinal      = monthly[n - 1]?.resultado_acum ?? 0;

  // Detect which funnel stages are actually present
  const hasLql = !isEc && monthly.some(m => (m.lqls ?? 0) > 0);
  const hasSql = !isEc && monthly.some(m => (m.sqls ?? 0) > 0);
  const funnelStages = isEc
    ? ['visitas', 'add_to_cart', 'checkout', 'purchase']
    : (() => {
        const s = ['leads'];
        if (hasLql) s.push('lqls');
        s.push('mqls');
        if (hasSql) s.push('sqls');
        s.push('vendas');
        return s;
      })();

  return {
    clientName, niche, salesType, fee, margin,
    totalMonths:  n,
    firstMonth:   gpData.months[0]     || '',
    lastMonth:    gpData.months[n - 1] || '',
    funnelStages,
    monthly,
    summary: {
      totalInvestido,
      totalReceitaBruta,
      totalReceitaLiquida,
      resultadoFinal,
      mesBreakeven: beIdx >= 0 ? beIdx + 1 : null,
      jaNoAzul:     resultadoFinal >= 0,
      roi:          totalInvestido > 0 ? totalReceitaLiquida / totalInvestido : null,
    }
  };
}

// ── Claude Prompt ────────────────────────────────────────────────────────────

function buildPrompt(ctx) {
  const { clientName, niche, salesType, margin, monthly, summary, totalMonths, firstMonth, lastMonth } = ctx;
  const fmt  = v => v != null ? v.toLocaleString('pt-BR', {minimumFractionDigits:2,maximumFractionDigits:2}) : 'N/D';
  const fmtN = v => v != null ? String(v) : 'N/D';
  const isEc = salesType === 'ecommerce';

  const { funnelStages } = ctx;
  const stages = funnelStages || [];
  const hasLql = !isEc && stages.includes('lqls');
  const hasSql = !isEc && stages.includes('sqls');
  const funnelLabel = isEc
    ? 'Visitas → Add to Cart → Checkout → Purchase'
    : stages.join(' → ').replace(/\b(\w)/g, c => c.toUpperCase()) || 'Lead → MQL → SQL → Venda';

  const tableRows = monthly.map(m => {
    let funnelStr;
    if (isEc) {
      funnelStr = `visitas=${fmtN(m.visitas)}, add_cart=${fmtN(m.add_to_cart)}, checkout=${fmtN(m.checkout)}, purchase=${fmtN(m.purchase)}`;
    } else {
      const parts = [`leads=${fmtN(m.leads)}`];
      if (hasLql) parts.push(`lqls=${fmtN(m.lqls)}`);
      parts.push(`mqls=${fmtN(m.mqls)}`);
      if (hasSql) parts.push(`sqls=${fmtN(m.sqls)}`);
      parts.push(`vendas=${fmtN(m.vendas)}`);
      funnelStr = parts.join(', ');
    }
    return `${m.mes}: ${funnelStr}, receita_bruta=R$${fmt(m.receita_bruta)}, receita_liq=R$${fmt(m.receita_liquida)}, custo=R$${fmt(m.custo_total)}, resultado=R$${fmt(m.resultado_mes)}, acumulado=R$${fmt(m.resultado_acum)}`;
  }).join('\n');

  return `Analise o balanço financeiro completo do projeto "${clientName}" (nicho: ${niche}).

CONFIGURAÇÃO: Formato de venda: ${isEc ? 'E-commerce' : 'Inside Sales'} | Funil: ${funnelLabel} | Margem de contribuição: ${margin}% | Período: ${firstMonth} → ${lastMonth} (${totalMonths} meses)

HISTÓRICO MÊS A MÊS:
${tableRows}

TOTAIS DO PROJETO:
- Total investido (fee + mídia): R$ ${fmt(summary.totalInvestido)}
- Total receita bruta gerada: R$ ${fmt(summary.totalReceitaBruta)}
- Total receita líquida (${margin}%): R$ ${fmt(summary.totalReceitaLiquida)}
- Resultado final acumulado: R$ ${fmt(summary.resultadoFinal)}
- Breakeven: ${summary.mesBreakeven ? 'Atingido no mês ' + summary.mesBreakeven : 'Ainda não atingido'}
- ROI do projeto: ${summary.roi != null ? summary.roi.toFixed(2)+'x' : 'N/D'}

Retorne APENAS JSON válido (sem texto fora do JSON):
{
  "status_geral": "critico" | "atencao" | "bom" | "excelente",
  "resumo_executivo": string,
  "analise_financeira": {
    "texto": string,
    "meses_para_breakeven": number | null
  },
  "tendencias": {
    "funil": string,
    "receita": string,
    "resultado": string
  },
  "principais_alavancas": [
    { "titulo": string, "descricao": string, "impacto": "alto" | "medio" | "baixo" }
  ],
  "forecast": {
    "projecao_3meses": string,
    "recomendacao_principal": string
  }
}`;
}

// ── Month label helpers ───────────────────────────────────────────────────────

const MESES_PT_CAP = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const MESES_PT_LC  = ['janeiro','fevereiro','marco','abril','maio','junho','julho','agosto','setembro','outubro','novembro','dezembro'];

function parseMonthYear(s) {
  if (!s) return null;
  const n = String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const parts = n.split(/[\s\/\-]+/);
  let m = -1, y = -1;
  for (const p of parts) {
    const mi = MESES_PT_LC.findIndex(mn => p === mn || (p.length >= 3 && mn.startsWith(p.slice(0, 3))));
    if (mi >= 0) m = mi;
    const num = parseInt(p);
    if (num >= 2020 && num <= 2040) y = num;
  }
  return (m >= 0 && y >= 0) ? { m, y } : null;
}

function projMonthLabel(base, offset) {
  if (!base) return `Proj.+${offset}`;
  const raw = base.m + offset;
  return `${MESES_PT_CAP[((raw % 12) + 12) % 12]} ${base.y + Math.floor(raw / 12)}`;
}

// ── Projection Builder ────────────────────────────────────────────────────────
// Sempre 12 meses. Busca binária encontra a taxa mínima de crescimento do
// topo do funil que faz o Resultado Líquido Acumulado ficar positivo dentro
// dos 12 meses, melhorando progressivamente taxas de conversão e ticket.

function buildProjection(ctx) {
  const { salesType, margin, monthly } = ctx;
  const isEc = salesType === 'ecommerce';
  const n = monthly.length;
  if (!n) return [];

  const N = 12; // sempre 12 meses de projeção
  const last3 = monthly.slice(Math.max(0, n - 3));

  const avg = arr => {
    const v = arr.filter(x => x != null && !isNaN(x) && isFinite(x));
    return v.length ? v.reduce((s, x) => s + x, 0) / v.length : 0;
  };
  const safeDiv = (a, b) => (b && b > 0) ? a / b : 0;

  const avgFee    = avg(last3.map(m => m.fee));
  const avgVerba  = avg(last3.map(m => m.verba));
  const currAcum  = monthly[n - 1].resultado_acum;

  // Detect funnel shape from ctx
  const fStages  = ctx.funnelStages || [];
  const hasLql   = !isEc && fStages.includes('lqls');
  const hasSql   = !isEc && (fStages.includes('sqls') || fStages.length === 0);

  // Baseline funnel metrics from last 3 months
  const base = isEc ? {
    top:  Math.max(avg(last3.map(m => m.visitas    || 0)), 100),
    atc:  Math.max(avg(last3.filter(m => (m.visitas||0)    > 0).map(m => safeDiv(m.add_to_cart||0, m.visitas))),    0.005),
    cko:  Math.max(avg(last3.filter(m => (m.add_to_cart||0)>0).map(m => safeDiv(m.checkout||0,    m.add_to_cart))), 0.01),
    ped:  Math.max(avg(last3.filter(m => (m.checkout||0)   >0).map(m => safeDiv(m.purchase||0,    m.checkout))),    0.01),
    tick: Math.max(avg(last3.filter(m => (m.purchase||0)   >0).map(m => safeDiv(m.receita_bruta,  m.purchase))),    10),
  } : {
    top:  Math.max(avg(last3.map(m => m.leads || 0)), 1),
    // leads → LQL (if hasLql), otherwise 1 (pass-through)
    llql: hasLql ? Math.max(avg(last3.filter(m => (m.leads||0)>0).map(m => safeDiv(m.lqls||0, m.leads))), 0.01) : 1,
    // LQL → MQL (if hasLql), or leads → MQL (if !hasLql)
    lmql: hasLql
      ? Math.max(avg(last3.filter(m => (m.lqls||0)>0).map(m => safeDiv(m.mqls||0, m.lqls))), 0.01)
      : Math.max(avg(last3.filter(m => (m.leads||0)>0).map(m => safeDiv(m.mqls||0, m.leads))), 0.01),
    // MQL → SQL (if hasSql), otherwise 1 (pass-through)
    msql: hasSql ? Math.max(avg(last3.filter(m => (m.mqls||0)>0).map(m => safeDiv(m.sqls||0, m.mqls))), 0.01) : 1,
    // SQL → venda (if hasSql), or MQL → venda (if !hasSql)
    svd: hasSql
      ? Math.max(avg(last3.filter(m => (m.sqls||0)>0).map(m => safeDiv(m.vendas||0, m.sqls))), 0.01)
      : Math.max(avg(last3.filter(m => (m.mqls||0)>0).map(m => safeDiv(m.vendas||0, m.mqls))), 0.01),
    tick: Math.max(avg(last3.filter(m => (m.ticket||0)>0).map(m => m.ticket)), 100),
    hasLql, hasSql,
  };

  // Simulate N months with a given top-of-funnel monthly growth rate.
  // Conversion rates improve progressively each month (toward realistic caps).
  // Ticket grows 2 % / month.
  function simulate(topGrowth) {
    let top    = base.top;
    let acum   = currAcum;
    const proj = [];

    if (isEc) {
      let atc  = base.atc,  cko = base.cko,  ped = base.ped,  tick = base.tick;
      for (let i = 0; i < N; i++) {
        top  *= (1 + topGrowth);
        atc   = Math.min(0.18, atc  * 1.04);  // sessão → cart: cap 18 %
        cko   = Math.min(0.75, cko  * 1.03);  // cart → checkout: cap 75 %
        ped   = Math.min(0.70, ped  * 1.03);  // checkout → pedido: cap 70 %
        tick *= 1.02;

        const visitas     = Math.round(top);
        const add_to_cart = Math.round(visitas * atc);
        const checkout    = Math.round(add_to_cart * cko);
        const purchase    = Math.round(checkout * ped);
        const rb = purchase * tick;
        const rl = rb * (margin / 100);
        const ct = avgFee + avgVerba;
        acum += rl - ct;
        proj.push({ visitas, add_to_cart, checkout, purchase, receita_bruta: rb,
          receita_liquida: rl, fee: avgFee, verba: avgVerba, custo_total: ct,
          resultado_mes: rl - ct, resultado_acum: acum });
      }
    } else {
      let llql = base.llql, lmql = base.lmql, msql = base.msql, svd = base.svd, tick = base.tick;
      const hl = base.hasLql, hs = base.hasSql;
      for (let i = 0; i < N; i++) {
        top  *= (1 + topGrowth);
        if (hl) llql = Math.min(0.65, llql * 1.04);  // lead → LQL: cap 65 %
        lmql  = Math.min(0.40, lmql * 1.05);          // lead/LQL → MQL: cap 40 %
        if (hs) msql = Math.min(0.85, msql * 1.03);   // MQL → SQL: cap 85 %
        svd   = Math.min(0.40, svd  * 1.05);           // last stage → venda: cap 40 %
        tick *= 1.02;

        const leads  = Math.round(top);
        const lqls   = hl ? Math.round(leads * llql) : null;
        const mqls   = Math.round((hl ? lqls : leads) * lmql);
        const sqls   = hs ? Math.round(mqls  * msql) : null;
        const vendas = Math.round((hs ? sqls  : mqls) * svd);
        const rb = vendas * tick;
        const rl = rb * (margin / 100);
        const ct = avgFee + avgVerba;
        acum += rl - ct;
        proj.push({ leads, lqls, mqls, sqls, vendas, ticket: tick, receita_bruta: rb,
          receita_liquida: rl, fee: avgFee, verba: avgVerba, custo_total: ct,
          resultado_mes: rl - ct, resultado_acum: acum });
      }
    }
    return proj;
  }

  // Se já está no azul, projeta com crescimento histórico simples (5 %)
  if (currAcum >= 0) return simulate(0.05);

  // Busca binária: taxa mínima que faz acumulado >= 0 em algum dos 12 meses
  let lo = 0.00, hi = 0.60, bestRate = hi;
  for (let iter = 0; iter < 30; iter++) {
    const mid = (lo + hi) / 2;
    const achieves = simulate(mid).some(m => m.resultado_acum >= 0);
    if (achieves) { bestRate = mid; hi = mid; }
    else           { lo = mid; }
  }

  // Cap: máximo 40 % / mês (se não é possível em 12 meses, mostra melhor cenário)
  return simulate(Math.min(0.40, bestRate));
}

// ── Excel Workbook Builder (exceljs — full color/style support) ───────────────

async function buildExcelWorkbook(ctx, projData) {
  const { salesType, clientName, niche, margin, monthly, summary, firstMonth, lastMonth, funnelStages } = ctx;
  const isEc   = salesType === 'ecommerce';
  const stages = funnelStages || [];
  const hasLql = !isEc && stages.includes('lqls');
  const hasSql = !isEc && (stages.includes('sqls') || stages.length === 0);

  const r2 = v => (v == null || isNaN(v) || !isFinite(v)) ? null : Math.round(v * 100) / 100;
  const ri = v => (v == null || isNaN(v) || !isFinite(v)) ? null : Math.round(v);
  const rp = v => (v == null || isNaN(v) || !isFinite(v)) ? null : Math.round(v * 10000) / 10000;
  const lastParsed = parseMonthYear(lastMonth);

  // ── ExcelJS colors (ARGB = alpha+RGB) ─────────────────────────────────────
  const DARK   = 'FF1F1F1F';
  const SECT   = 'FF3C3C3C';
  const HEAD_C = 'FF262626';
  const YELL   = 'FFFFE699';
  const LGRAY  = 'FFF2F2F2';
  const MGRAY  = 'FFD9D9D9';
  const PURP   = 'FFA64D79';
  const WHITE  = 'FFFFFFFF';
  const BLK    = 'FF1A1A1A';
  const GRNBG  = 'FFC6EFCE';
  const GRNTX  = 'FF276221';
  const REDBG  = 'FFFFC7CE';
  const REDTX  = 'FF9C0006';
  const INFOBG = 'FFF5F5F5';
  const INFOTX = 'FF444444';

  const solid = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb }, bgColor: { argb } });

  // Apply style to a row
  function styleRowCells(row, bgArgb, fgArgb, bold, sz, numFmt, skipFirst) {
    row.eachCell({ includeEmpty: true }, (cell, colNo) => {
      if (skipFirst && colNo === 1) return;
      cell.fill = solid(bgArgb);
      cell.font = { color: { argb: fgArgb }, bold: bold || false, size: sz || 10, name: 'Calibri' };
      if (numFmt && colNo > 1) cell.numFmt = numFmt;
    });
  }

  // Style all cells of a row the same way, including col1
  function styleFullRow(row, bgArgb, fgArgb, bold, sz) {
    row.eachCell({ includeEmpty: true }, cell => {
      cell.fill = solid(bgArgb);
      cell.font = { color: { argb: fgArgb }, bold: bold || false, size: sz || 10, name: 'Calibri' };
    });
  }

  // Build indicator rows for a worksheet, returning the final row count added
  function buildIndicatorRows(ws, data, mcAccStart, ctAccStart) {
    let mcAcc = mcAccStart, ctAcc = ctAccStart;
    const mcAcum = data.map(m => { mcAcc += m.receita_liquida; return r2(mcAcc); });
    const ctAcum = data.map(m => { ctAcc += m.custo_total;     return r2(ctAcc); });

    const nCols = data.length + 1; // Indicador + N meses
    const FMT_CURRENCY = '"R$ "#,##0.00;[Red]"-R$ "#,##0.00';
    const FMT_INT      = '#,##0';
    const FMT_PCT      = '0.00%';
    const FMT_ROI      = '0.00x';

    function addSect(label) {
      const r = ws.addRow([label, ...Array(data.length).fill('')]);
      r.height = 18;
      for (let c = 1; c <= nCols; c++) {
        const cell = r.getCell(c);
        cell.fill = solid(SECT);
        cell.font = { color: { argb: WHITE }, bold: true, size: 10, name: 'Calibri' };
      }
    }

    function addEmpty() { ws.addRow([]); }

    function addData(label, values, bgArgb, fgArgb, numFmt, boldData) {
      const r = ws.addRow([label, ...values]);
      r.height = 16;
      // label cell
      const lc = r.getCell(1);
      lc.fill = solid(bgArgb);
      lc.font = { color: { argb: fgArgb }, size: 10, name: 'Calibri' };
      // value cells
      for (let c = 2; c <= nCols; c++) {
        const cell = r.getCell(c);
        cell.fill = solid(bgArgb);
        cell.font = { color: { argb: fgArgb }, bold: boldData || false, size: 10, name: 'Calibri' };
        if (numFmt) cell.numFmt = numFmt;
      }
    }

    function addConv(label, values) {
      addData(label, values, PURP, WHITE, FMT_PCT);
    }

    function addCond(label, values) {
      const r = ws.addRow([label, ...values]);
      r.height = 16;
      r.getCell(1).fill = solid(MGRAY);
      r.getCell(1).font = { color: { argb: BLK }, bold: true, size: 10, name: 'Calibri' };
      for (let c = 2; c <= nCols; c++) {
        const cell = r.getCell(c);
        const val = values[c - 2];
        const isPos = (val != null && typeof val === 'number' && val >= 0);
        cell.fill = solid(isPos ? GRNBG : REDBG);
        cell.font = { color: { argb: isPos ? GRNTX : REDTX }, bold: true, size: 10, name: 'Calibri' };
        cell.numFmt = FMT_CURRENCY;
      }
    }

    const g = fn => data.map(fn);

    addSect('— CUSTOS —');
    addData('Custos Fixos V4 + Mídia', g(m => r2(m.custo_total)), LGRAY, BLK, FMT_CURRENCY);
    addData('Fee Mensal',               g(m => r2(m.fee)),         LGRAY, BLK, FMT_CURRENCY);
    addData('Verba de mídia',            g(m => r2(m.verba)),       LGRAY, BLK, FMT_CURRENCY);
    addEmpty();
    addSect('— FUNIL —');

    if (isEc) {
      addData('Sessões por mês',     g(m => ri(m.visitas)),     LGRAY, BLK, FMT_INT);
      addData('Add to Cart',         g(m => ri(m.add_to_cart)), LGRAY, BLK, FMT_INT);
      addConv('Taxa Sessão → Cart',  g(m => rp((m.visitas||0)>0 ? (m.add_to_cart||0)/m.visitas : null)));
      addData('Checkouts',           g(m => ri(m.checkout)),    LGRAY, BLK, FMT_INT);
      addConv('Taxa Cart → Checkout',g(m => rp((m.add_to_cart||0)>0 ? (m.checkout||0)/m.add_to_cart : null)));
      addData('Purchase (Pedidos)',  g(m => ri(m.purchase)),    LGRAY, BLK, FMT_INT);
      addConv('Taxa Checkout → Pedido',g(m => rp((m.checkout||0)>0 ? (m.purchase||0)/m.checkout : null)));
    } else {
      addData('Leads por mês', g(m => ri(m.leads)), LGRAY, BLK, FMT_INT);
      if (hasLql) {
        addConv('Taxa Lead → LQL', g(m => rp((m.leads||0)>0 ? (m.lqls||0)/m.leads : null)));
        addData('LQLs por mês',    g(m => ri(m.lqls)),  LGRAY, BLK, FMT_INT);
        addConv('Taxa LQL → MQL',  g(m => rp((m.lqls||0)>0 ? (m.mqls||0)/m.lqls : null)));
      } else {
        addConv('Taxa Lead → MQL', g(m => rp((m.leads||0)>0 ? (m.mqls||0)/m.leads : null)));
      }
      addData('MQLs por mês', g(m => ri(m.mqls)), LGRAY, BLK, FMT_INT);
      if (hasSql) {
        addConv('Taxa MQL → SQL',   g(m => rp((m.mqls||0)>0 ? (m.sqls||0)/m.mqls : null)));
        addData('SQLs por mês',     g(m => ri(m.sqls)), LGRAY, BLK, FMT_INT);
        addConv('Taxa SQL → Venda', g(m => rp((m.sqls||0)>0 ? (m.vendas||0)/m.sqls : null)));
      } else {
        addConv('Taxa MQL → Venda', g(m => rp((m.mqls||0)>0 ? (m.vendas||0)/m.mqls : null)));
      }
      addData('Novos clientes (Vendas)', g(m => ri(m.vendas)), LGRAY, BLK, FMT_INT);
      addData('Ticket médio',             g(m => r2(m.ticket)), LGRAY, BLK, FMT_CURRENCY);
      addData('CAC', g(m => r2((m.vendas||0)>0 ? m.custo_total/m.vendas : null)), LGRAY, BLK, FMT_CURRENCY);
      addData('Taxa Conversão do Funil', g(m => rp((m.leads||0)>0 ? (m.vendas||0)/m.leads : null)), MGRAY, BLK, FMT_PCT, true);
    }

    addEmpty();
    addSect('— RECEITA —');
    if (isEc) {
      addData('Faturamento (Receita Bruta)',     g(m => r2(m.receita_bruta)),   LGRAY, BLK, FMT_CURRENCY);
    } else {
      addData('Valor de Venda (Receita Bruta)',  g(m => r2(m.receita_bruta)),   LGRAY, BLK, FMT_CURRENCY);
    }
    addData('Margem Contribuição (%)',           g(() => margin/100),           YELL, BLK, FMT_PCT);
    addData('Resultado MC/mês (Receita Líq.)',   g(m => r2(m.receita_liquida)), LGRAY, BLK, FMT_CURRENCY);

    addEmpty();
    addSect('— RESULTADO —');
    addData('Custo V4 + mídia/mês',              g(m => r2(m.custo_total)),      LGRAY, BLK, FMT_CURRENCY);
    addData('Custo V4 + mídia/acumulado',        ctAcum,                         LGRAY, BLK, FMT_CURRENCY);
    addData('Resultado MC/mês',                  g(m => r2(m.receita_liquida)),  LGRAY, BLK, FMT_CURRENCY);
    addData('Resultado MC/acumulado',            mcAcum,                         LGRAY, BLK, FMT_CURRENCY);
    addCond('Resultado líquido Mês',             g(m => r2(m.resultado_mes)));
    addCond('Resultado líquido Acumulado',       g(m => r2(m.resultado_acum)));
    addData('ROI no mês',   g(m => r2(m.custo_total>0 ? m.receita_liquida/m.custo_total : null)), MGRAY, BLK, FMT_ROI, true);
    addData('ROI Projeto',  mcAcum.map((mc,i) => r2(ctAcum[i]>0 ? mc/ctAcum[i] : null)),         MGRAY, BLK, FMT_ROI, true);
  }

  // ── Helper to build a worksheet ──────────────────────────────────────────
  function addWorksheet(wb, name, hdrs, monthly_data, projData_data, acumMC, acumCT) {
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 7 }] });

    const nCols = hdrs.length + 1;
    ws.columns = [
      { key: 'col0', width: 40 },
      ...hdrs.map(() => ({ width: 16 })),
    ];

    return ws;
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'V4 Company — Breakeven Dashboard';
  wb.created = new Date();

  const fmtMoney = v => v != null ? 'R$ ' + Number(v).toLocaleString('pt-BR', {minimumFractionDigits:2}) : 'N/D';

  // ── FUNÇÃO GENÉRICA PARA CONSTRUIR CADA ABA ──────────────────────────────
  function buildSheet(sheetName, hdrs, data, metaLines, indicMcStart, indicCtStart) {
    const ws = wb.addWorksheet(sheetName, { views: [{ state: 'frozen', ySplit: 7 }] });
    const nCols = hdrs.length + 1;

    ws.columns = [
      { key: 'indicador', width: 40 },
      ...hdrs.map(() => ({ width: 16 })),
    ];

    // Row 1: Título
    const titleRow = ws.addRow([sheetName.toUpperCase() + ' — ' + clientName.toUpperCase()]);
    titleRow.height = 28;
    for (let c = 1; c <= nCols; c++) {
      const cell = titleRow.getCell(c);
      cell.fill = solid(DARK);
      cell.font = { color: { argb: WHITE }, bold: true, size: 14, name: 'Calibri' };
    }
    ws.mergeCells(1, 1, 1, Math.max(nCols, 4));

    // Rows 2-4: Metadata
    metaLines.forEach(line => {
      const mr = ws.addRow([line]);
      mr.height = 16;
      for (let c = 1; c <= Math.max(nCols, 4); c++) {
        const cell = mr.getCell(c);
        cell.fill = solid(INFOBG);
        cell.font = { color: { argb: INFOTX }, size: 10, name: 'Calibri' };
      }
      try { ws.mergeCells(mr.number, 1, mr.number, Math.max(nCols, 4)); } catch(e) {}
    });

    // Row 5: empty spacer
    const spacer = ws.addRow([]);
    spacer.height = 6;

    // Row 6: Column headers
    const headRow = ws.addRow(['Indicador', ...hdrs]);
    headRow.height = 20;
    for (let c = 1; c <= nCols; c++) {
      const cell = headRow.getCell(c);
      cell.fill = solid(HEAD_C);
      cell.font = { color: { argb: WHITE }, bold: true, size: 10, name: 'Calibri' };
      cell.alignment = { horizontal: c === 1 ? 'left' : 'center', vertical: 'middle' };
    }

    // Row 7: separator
    ws.addRow([]);

    // Data rows
    buildIndicatorRows(ws, data, indicMcStart, indicCtStart);

    // Apply alignment to all data rows (col1=left, rest=right)
    ws.eachRow({ includeEmpty: false }, (row, rowNo) => {
      if (rowNo <= 7) return;
      row.eachCell({ includeEmpty: false }, (cell, colNo) => {
        cell.alignment = { horizontal: colNo === 1 ? 'left' : 'right', vertical: 'middle' };
      });
    });

    return ws;
  }

  // ── ABA REALIZADO ────────────────────────────────────────────────────────────
  const realHdrs = monthly.map(m => m.mes);
  buildSheet('Realizado', realHdrs, monthly,
    [
      `Tipo: ${isEc ? 'E-commerce' : 'Inside Sales'}   |   Nicho: ${niche}   |   Margem MC: ${margin}%`,
      `Período: ${firstMonth}  →  ${lastMonth}  (${monthly.length} meses)`,
      `Investido: ${fmtMoney(summary.totalInvestido)}   ·   Receita Líq.: ${fmtMoney(summary.totalReceitaLiquida)}   ·   Resultado: ${fmtMoney(summary.resultadoFinal)}   ·   ${summary.mesBreakeven ? '✓ Breakeven: Mês ' + summary.mesBreakeven : '✗ Breakeven não atingido'}`,
    ],
    0, 0
  );

  // ── ABA PROJETADO ────────────────────────────────────────────────────────────
  const projHdrs     = projData.map((_, i) => projMonthLabel(lastParsed, i + 1));
  const histMcTotal  = monthly.reduce((s, m) => s + m.receita_liquida, 0);
  const histCtTotal  = monthly.reduce((s, m) => s + m.custo_total, 0);
  const histLastAcum = monthly[monthly.length - 1]?.resultado_acum ?? 0;
  const beMes        = projData.findIndex(m => m.resultado_acum >= 0);
  const beProj = summary.mesBreakeven
    ? `✓ Breakeven já atingido no histórico (Mês ${summary.mesBreakeven})`
    : beMes >= 0 ? `✓ Breakeven projetado: ${projHdrs[beMes]}` : '✗ Breakeven não atingido na projeção';

  buildSheet('Projetado', projHdrs, projData,
    [
      `Tipo: ${isEc ? 'E-commerce' : 'Inside Sales'}   |   Nicho: ${niche}   |   Margem MC: ${margin}%`,
      `Projeção: ${projHdrs[0] || ''}  →  ${projHdrs[projHdrs.length-1] || ''}  (${projData.length} meses)`,
      `Histórico acumulado: ${fmtMoney(histLastAcum)}   ·   ${beProj}`,
    ],
    histMcTotal, histCtTotal
  );

  return wb;
}

// ── Export Handler ────────────────────────────────────────────────────────────

async function handleExport(req, res) {
  const { clientName, salesType, niche, fee, margin, gpUrl } = await parseBody(req);

  // Re-fetch and re-parse the Growth Pack fresh — ensures all months are captured
  const csvUrl = sheetsToCSV(gpUrl);
  if (!csvUrl) return sendJSON(res, 400, { error: 'URL da planilha inválida. Refaça a análise.' });

  let result;
  try { result = await httpsGet(csvUrl); }
  catch(e) { return sendJSON(res, 502, { error: 'Não consegui re-acessar a planilha para gerar o Excel.' }); }

  if (result.status !== 200 || result.body.includes('<!DOCTYPE') || result.body.includes('accounts.google')) {
    return sendJSON(res, 403, { error: 'Planilha sem acesso público. Verifique as permissões.' });
  }

  let gpData;
  try { gpData = parseGrowthPack(result.body); }
  catch(e) { return sendJSON(res, 422, { error: `Erro ao ler planilha: ${e.message}` }); }

  const projectData = { clientName, salesType, niche, fee, margin, gpData };
  const ctx      = buildContext(projectData);
  const projData = buildProjection(ctx);
  const wb       = await buildExcelWorkbook(ctx, projData);

  const buf        = await wb.xlsx.writeBuffer();
  const fname      = `breakeven_${ctx.clientName.replace(/[^a-zA-Z0-9]/g, '_')}.xlsx`;
  const monthsInfo = `${ctx.firstMonth} - ${ctx.lastMonth} (${ctx.totalMonths} meses)`.replace(/[^\x20-\x7E]/g, '?');

  res.writeHead(200, {
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="${fname}"`,
    'Content-Length': buf.length,
    'X-GP-Months': monthsInfo,
  });
  res.end(buf);
}

// ── Route Handlers ───────────────────────────────────────────────────────────

async function serveHTML(req, res) {
  try {
    const data = fs.readFileSync(HTML_FILE);
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
    res.end(data);
  } catch(e) {
    res.writeHead(500); res.end('App ainda não instalado.');
  }
}

async function handleFetchGrowthPack(req, res) {
  const { url } = await parseBody(req);
  if (!url) return sendJSON(res, 400, { error: 'URL não informada.' });

  const csvUrl = sheetsToCSV(url);
  if (!csvUrl) return sendJSON(res, 400, { error: 'Link inválido. Cole o link completo do Google Sheets.' });

  let result;
  try { result = await httpsGet(csvUrl); }
  catch(e) { return sendJSON(res, 502, { error: 'Não consegui acessar a planilha. Verifique a conexão.' }); }

  if (result.status !== 200 || result.body.includes('<!DOCTYPE') || result.body.includes('accounts.google')) {
    return sendJSON(res, 403, {
      error: 'Planilha sem acesso público. Vá em Compartilhar → "Qualquer pessoa com o link pode ver" e tente novamente.'
    });
  }

  try {
    const gpData = parseGrowthPack(result.body);
    sendJSON(res, 200, { ok: true, gpData });
  } catch(e) {
    sendJSON(res, 422, { error: `Erro ao ler planilha: ${e.message}` });
  }
}

async function handleAnalyze(req, res) {
  if (!API_KEY) return sendJSON(res, 500, { error: 'ANTHROPIC_API_KEY não configurada no servidor.' });

  const projectData = await parseBody(req);
  const ctx = buildContext(projectData);
  const prompt = buildPrompt(ctx);

  const system = `Você é um especialista sênior em marketing de performance e growth da V4 Company.
Analisa dados de breakeven de projetos de tráfego pago e gera insights precisos com benchmarks de mercado.
Responda APENAS com JSON válido, sem texto fora do JSON, sem markdown, sem explicações adicionais.
Use aspas duplas. Nunca use undefined, NaN ou valores null em arrays de ações.`;

  let raw;
  try { raw = await callClaude(system, prompt, 3000); }
  catch(e) { return sendJSON(res, 502, { error: `Erro na análise: ${e.message}` }); }

  // Extract JSON from response (in case Claude adds surrounding text)
  const jsonMatch = raw.match(/\{[\s\S]*\}/);
  if (!jsonMatch) return sendJSON(res, 422, { error: 'Resposta inválida da IA. Tente novamente.' });

  try {
    const analysis = JSON.parse(jsonMatch[0]);
    sendJSON(res, 200, { ok: true, analysis, context: ctx });
  } catch(e) {
    sendJSON(res, 422, { error: 'Erro ao processar análise. Tente novamente.' });
  }
}

// ── Conversational Chat Handler ───────────────────────────────────────────────

const CHAT_SYSTEM = `Você é um especialista em análise de breakeven da V4 Company. Converse em português brasileiro de forma natural — como um colega que domina o assunto, não como um formulário ou automação.

OBJETIVO: Coletar as informações abaixo e gerar a análise financeira de breakeven.

INFORMAÇÕES NECESSÁRIAS:
- Nome do cliente
- Tipo de venda: "inside-sales" ou "ecommerce"
- Nicho/segmento do negócio
- Link do Growth Pack (Google Sheets com histórico do projeto)
- Fee mensal em R$ cobrado pela V4
- Margem de contribuição do produto/serviço em %

FUNIS POSSÍVEIS (inside-sales):
O funil varia por projeto. Pode ser qualquer combinação:
- Clássico: Leads → MQL → SQL → Venda
- Com LQL: Leads → LQL → MQL → SQL → Venda
- Sem SQL: Leads → LQL → MQL → Venda, ou Leads → MQL → Venda
- Variações com nomes diferentes (Oportunidades, Reuniões, Cotações, Propostas...)
Ao ler o GP, identifique quais etapas existem e adapte — não assuma que é sempre Lead→MQL→SQL.

FLUXO DE CONVERSA:
1. Colete nome, tipo de venda e nicho em 1-2 mensagens
2. Peça o link do Growth Pack
3. Ao receber qualquer link do Google Sheets → chame fetch_growth_pack imediatamente
4. Com os dados retornados, mostre resumo de amostra para validar:
   - Mencione quantos meses leu, o período, e os principais números do mês de amostra
   - Se o projeto tem LQL, mencione isso também
   - Pergunte se bate com o que está na planilha
5. Se confirmar → colete fee e margem
6. Se apontar erro → peça direcionamento e chame fetch_growth_pack novamente
7. Com tudo confirmado → chame trigger_analysis

REGRAS:
- 1-2 perguntas por mensagem no máximo
- Se o usuário fornecer várias infos juntas, absorva tudo e avance
- Nunca liste os dados como formulário
- Após buscar o GP, SEMPRE valide antes de pedir fee/margem
- Só chame trigger_analysis com: nome, tipo, nicho, fee, margem e GP validado`;

const CHAT_TOOLS = [
  {
    name: 'fetch_growth_pack',
    description: 'Busca e processa o Growth Pack do cliente (Google Sheets) para extrair dados históricos do projeto.',
    input_schema: {
      type: 'object',
      properties: { url: { type: 'string', description: 'URL completo do Google Sheets' } },
      required: ['url']
    }
  },
  {
    name: 'trigger_analysis',
    description: 'Gera o painel completo de breakeven. Chamar apenas quando todos os dados estão coletados e o Growth Pack foi validado pelo usuário.',
    input_schema: {
      type: 'object',
      properties: {
        clientName: { type: 'string' },
        salesType:  { type: 'string', enum: ['inside-sales', 'ecommerce'] },
        niche:      { type: 'string' },
        fee:        { type: 'number', description: 'Fee mensal em R$' },
        margin:     { type: 'number', description: 'Margem de contribuição em %, ex: 25 para 25%' }
      },
      required: ['clientName', 'salesType', 'niche', 'fee', 'margin']
    }
  }
];

async function handleChat(req, res) {
  if (!API_KEY) return sendJSON(res, 500, { error: 'ANTHROPIC_API_KEY não configurada.' });

  const { messages, state = {} } = await parseBody(req);
  let { gpData, gpUrl } = state;

  let loopMsgs = messages;

  for (let iter = 0; iter < 8; iter++) {
    let resp;
    try {
      resp = await callClaudeRaw({
        model: 'claude-haiku-4-5-20251001',
        max_tokens: 600,
        system: CHAT_SYSTEM,
        tools: CHAT_TOOLS,
        messages: loopMsgs,
      });
    } catch(e) {
      return sendJSON(res, 502, { error: `Erro na API: ${e.message}` });
    }

    const toolBlocks = (resp.content || []).filter(b => b.type === 'tool_use');
    const textBlocks = (resp.content || []).filter(b => b.type === 'text');

    // No tool calls → Claude responded with text, return to frontend
    if (!toolBlocks.length) {
      const text = textBlocks.map(b => b.text).join('').trim();
      return sendJSON(res, 200, { type: 'message', text, state: { gpData, gpUrl } });
    }

    // Execute each tool call
    const toolResults = [];
    for (const block of toolBlocks) {
      let result;

      if (block.name === 'fetch_growth_pack') {
        const url = block.input.url;
        gpUrl = url;
        const csvUrl = sheetsToCSV(url);
        if (!csvUrl) {
          result = { ok: false, error: 'URL inválida — precisa ser um link do Google Sheets.' };
        } else {
          try {
            const fetched = await httpsGet(csvUrl);
            if (fetched.status !== 200 || fetched.body.includes('<!DOCTYPE') || fetched.body.includes('accounts.google')) {
              result = { ok: false, error: 'Planilha sem acesso público. O usuário precisa ir em Compartilhar → "Qualquer pessoa com o link pode ver".' };
            } else {
              gpData = parseGrowthPack(fetched.body);
              result = { ok: true, sample: buildGPSample(gpData) };
            }
          } catch(e) {
            result = { ok: false, error: `Erro ao ler planilha: ${e.message}` };
          }
        }

      } else if (block.name === 'trigger_analysis') {
        if (!gpData) {
          result = { ok: false, error: 'Growth Pack ainda não foi carregado. Busque o link primeiro.' };
        } else {
          const { clientName, salesType, niche, fee, margin } = block.input;
          try {
            const ctx = buildContext({ clientName, salesType, niche, fee: Number(fee), margin: Number(margin), gpData });
            buildProjection(ctx); // validate
            const prompt = buildPrompt(ctx);
            const anSystem = `Você é especialista sênior em marketing de performance da V4 Company. Responda APENAS com JSON válido, sem texto fora do JSON, sem markdown.`;
            const raw = await callClaude(anSystem, prompt, 3000);
            const jsonMatch = raw.match(/\{[\s\S]*\}/);
            if (!jsonMatch) return sendJSON(res, 422, { error: 'Resposta inválida da IA. Tente novamente.' });
            const analysis = JSON.parse(jsonMatch[0]);
            const projData = buildProjection(ctx);
            return sendJSON(res, 200, {
              type: 'analysis',
              text: 'Análise pronta! O painel completo está acima.',
              analysis,
              context: { ...ctx, projData },
              exportData: { clientName, salesType, niche, fee: Number(fee), margin: Number(margin), gpData, gpUrl }
            });
          } catch(e) {
            return sendJSON(res, 500, { error: `Erro ao gerar análise: ${e.message}` });
          }
        }
      } else {
        result = { ok: false, error: 'Ferramenta desconhecida.' };
      }

      toolResults.push({ type: 'tool_result', tool_use_id: block.id, content: JSON.stringify(result) });
    }

    // Continue the agentic loop with tool results
    loopMsgs = [
      ...loopMsgs,
      { role: 'assistant', content: resp.content },
      { role: 'user',      content: toolResults }
    ];
  }

  return sendJSON(res, 500, { error: 'Limite interno atingido. Tente novamente.' });
}

// ── Server ────────────────────────────────────────────────────────────────────

async function handleDebugGP(req, res) {
  const { url } = await parseBody(req);
  const csvUrl = sheetsToCSV(url);
  if (!csvUrl) return sendJSON(res, 400, { error: 'URL inválida.' });
  let result;
  try { result = await httpsGet(csvUrl); } catch(e) { return sendJSON(res, 502, { error: e.message }); }
  if (result.status !== 200) return sendJSON(res, result.status, { error: `HTTP ${result.status}` });
  const lines = result.body.split('\n').slice(0, 12).map(l => l.replace(/\r/,''));
  let gpData = null;
  try { gpData = parseGrowthPack(result.body); } catch(e) { gpData = { error: e.message }; }
  sendJSON(res, 200, { firstLines: lines, gpData });
}

const ROUTES = {
  'GET /':                     serveHTML,
  'POST /api/chat':             handleChat,
  'POST /api/fetch-growthpack': handleFetchGrowthPack,
  'POST /api/analyze':          handleAnalyze,
  'POST /api/export':           handleExport,
  'POST /api/debug-gp':         handleDebugGP,
};

const server = http.createServer(async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }

  const key = `${req.method} ${req.url.split('?')[0]}`;
  const handler = ROUTES[key];

  if (handler) {
    try { await handler(req, res); }
    catch(e) { sendJSON(res, 500, { error: e.message }); }
  } else {
    res.writeHead(404, { 'Content-Type': 'text/plain' });
    res.end('Not found');
  }
});

server.listen(PORT, () => console.log(`Breakeven Dashboard rodando na porta ${PORT}`));
