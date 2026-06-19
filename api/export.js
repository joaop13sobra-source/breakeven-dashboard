'use strict';
const {
  parseBody, sendJSON, httpsGet,
  sheetsToCSV, parseGrowthPack,
  buildContext, buildProjection, buildExcelWorkbook,
} = require('../lib/core');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }
  if (req.method !== 'POST') { res.writeHead(405); return res.end('Method Not Allowed'); }

  const { clientName, salesType, niche, fee, margin, gpUrl } = await parseBody(req);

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

  const ctx      = buildContext({ clientName, salesType, niche, fee, margin, gpData });
  const projData = buildProjection(ctx);
  const wb       = await buildExcelWorkbook(ctx, projData);

  const buf    = await wb.xlsx.writeBuffer();
  const fname  = `breakeven_${ctx.clientName.replace(/[^a-zA-Z0-9]/g, '_')}.xlsx`;
  const monthsInfo = `${ctx.firstMonth} - ${ctx.lastMonth} (${ctx.totalMonths} meses)`.replace(/[^\x20-\x7E]/g, '?');

  res.writeHead(200, {
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="${fname}"`,
    'Content-Length': buf.length,
    'X-GP-Months': monthsInfo,
    'Access-Control-Allow-Origin': '*',
  });
  res.end(buf);
};
