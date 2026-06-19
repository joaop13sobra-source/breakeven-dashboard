'use strict';
const { parseBody, sendJSON, httpsGet, sheetsToCSV, parseGrowthPack } = require('../lib/core');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }
  if (req.method !== 'POST') { res.writeHead(405); return res.end('Method Not Allowed'); }

  const { url } = await parseBody(req);
  if (!url) return sendJSON(res, 400, { error: 'URL não informada.' });

  const csvUrl = sheetsToCSV(url);
  if (!csvUrl) return sendJSON(res, 400, { error: 'Link inválido. Cole o link completo do Google Sheets.' });

  let result;
  try { result = await httpsGet(csvUrl); }
  catch(e) { return sendJSON(res, 502, { error: 'Não consegui acessar a planilha.' }); }

  if (result.status !== 200 || result.body.includes('<!DOCTYPE') || result.body.includes('accounts.google')) {
    return sendJSON(res, 403, { error: 'Planilha sem acesso público. Compartilhe como "Qualquer pessoa com o link pode ver".' });
  }

  try {
    const gpData = parseGrowthPack(result.body);
    sendJSON(res, 200, { ok: true, gpData });
  } catch(e) {
    sendJSON(res, 422, { error: `Erro ao ler planilha: ${e.message}` });
  }
};
