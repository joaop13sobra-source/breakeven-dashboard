'use strict';
const {
  parseBody, sendJSON, httpsGet, callClaudeRaw, callClaude,
  buildGPSample, sheetsToCSV, parseGrowthPack,
  buildContext, buildPrompt, buildProjection,
  CHAT_SYSTEM, CHAT_TOOLS,
} = require('../lib/core');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  if (req.method === 'OPTIONS') { res.writeHead(204); return res.end(); }
  if (req.method !== 'POST') { res.writeHead(405); return res.end('Method Not Allowed'); }

  if (!process.env.ANTHROPIC_API_KEY) {
    return sendJSON(res, 500, { error: 'ANTHROPIC_API_KEY não configurada.' });
  }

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

    if (!toolBlocks.length) {
      const text = textBlocks.map(b => b.text).join('').trim();
      return sendJSON(res, 200, { type: 'message', text, state: { gpData, gpUrl } });
    }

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

    loopMsgs = [
      ...loopMsgs,
      { role: 'assistant', content: resp.content },
      { role: 'user',      content: toolResults }
    ];
  }

  return sendJSON(res, 500, { error: 'Limite interno atingido. Tente novamente.' });
};
