'use strict';
const { parseBody, sendJSON, callClaude, buildContext, buildPrompt } = require('../lib/core');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }
  if (req.method !== 'POST') { res.writeHead(405); return res.end('Method Not Allowed'); }

  if (!process.env.ANTHROPIC_API_KEY) {
    return sendJSON(res, 500, { error: 'ANTHROPIC_API_KEY não configurada no servidor.' });
  }

  const projectData = await parseBody(req);
  const ctx    = buildContext(projectData);
  const prompt = buildPrompt(ctx);

  const system = `Você é um especialista sênior em marketing de performance e growth da V4 Company.
Analisa dados de breakeven de projetos de tráfego pago e gera insights precisos com benchmarks de mercado.
Responda APENAS com JSON válido, sem texto fora do JSON, sem markdown, sem explicações adicionais.
Use aspas duplas. Nunca use undefined, NaN ou valores null em arrays de ações.`;

  let raw;
  try { raw = await callClaude(system, prompt, 3000); }
  catch(e) { return sendJSON(res, 502, { error: `Erro na análise: ${e.message}` }); }

  const jsonMatch = raw.match(/\{[\s\S]*\}/);
  if (!jsonMatch) return sendJSON(res, 422, { error: 'Resposta inválida da IA. Tente novamente.' });

  try {
    const analysis = JSON.parse(jsonMatch[0]);
    sendJSON(res, 200, { ok: true, analysis, context: ctx });
  } catch(e) {
    sendJSON(res, 422, { error: 'Erro ao processar análise. Tente novamente.' });
  }
};
