'use strict';
const { parseBody, sendJSON, httpsGet, sheetsToCSV, parseGrowthPack } = require('../lib/core');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }
  if (req.method !== 'POST') { res.writeHead(405); return res.end('Method Not Allowed'); }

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
};
