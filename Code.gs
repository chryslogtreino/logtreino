/**
 * LOGTREINO — parte do Google (Apps Script ligado à planilha).
 *
 * O que este arquivo faz:
 *  - recebe o que você falou/digitou e pede ao Claude para transformar em séries;
 *  - grava as séries confirmadas na aba "Séries" (uma linha por série);
 *  - grava o fechamento do treino (fadiga e sensação) na aba "Sessões".
 *
 * Configuração (uma vez só): veja o arquivo COMO-INSTALAR.md.
 */

var ABA_SERIES = 'Séries';
var ABA_SESSOES = 'Sessões';
var CAB_SERIES = ['Data', 'Exercício', 'Série', 'Tipo', 'Carga', 'Unidade', 'Reps', 'Obs', 'Registro'];
var CAB_SESSOES = ['Registro', 'Data', 'Início', 'Fim', 'Exercícios', 'Séries', 'Fadiga', 'Sensação'];
var MODELO = 'claude-haiku-5-5';
// Preço do Haiku 5.5 em dólares por milhão de tokens (entrada / saída).
var PRECO_ENTRADA = 0.10, PRECO_SAIDA = 0.50;
// TRAVA DE GASTO: quando o gasto do mês passar deste valor, o sistema para de chamar o Claude até o mês virar.
var LIMITE_MENSAL_REAIS = 10;
var COTACAO_DOLAR = 6; // R$ por US$ (valor aproximado, de propósito um pouco alto para errar a favor)

// ---------------------------------------------------------------- instalação

/** Rode esta função UMA vez pelo editor (botão "Executar"). */
function configurar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  prepararAba_(ss, ABA_SERIES, CAB_SERIES);
  prepararAba_(ss, ABA_SESSOES, CAB_SESSOES);
  var props = PropertiesService.getScriptProperties();
  var codigo = props.getProperty('CODIGO_ACESSO');
  if (!codigo) {
    codigo = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    props.setProperty('CODIGO_ACESSO', codigo);
  }
  var temChave = !!props.getProperty('CLAUDE_API_KEY');
  Logger.log('Abas prontas.');
  Logger.log('Seu código de acesso (guarde, a página vai pedir): ' + codigo);
  Logger.log(temChave ? 'Chave do Claude: OK.' : 'FALTA a chave do Claude: rode a função salvarChaveClaude depois de colar a chave nela.');
}

/** Cole sua chave entre as aspas, rode a função uma vez e depois APAGUE a chave daqui. */
function salvarChaveClaude() {
  var chave = 'COLE_SUA_CHAVE_AQUI';
  if (chave.indexOf('sk-') !== 0) throw new Error('Cole a chave (começa com sk-) entre as aspas antes de rodar.');
  PropertiesService.getScriptProperties().setProperty('CLAUDE_API_KEY', chave);
  Logger.log('Chave salva. Agora apague a chave deste arquivo e salve.');
}

function prepararAba_(ss, nome, cabecalho) {
  var aba = ss.getSheetByName(nome) || ss.insertSheet(nome);
  if (aba.getLastRow() === 0) {
    aba.appendRow(cabecalho);
    aba.getRange(1, 1, 1, cabecalho.length).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

// ---------------------------------------------------------------- entrada web

/** Abre a página quando o endereço do script é aberto direto (modo "só Google"). */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Logtreino')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** Recebe chamadas da página hospedada fora do Google (modo GitHub Pages). */
function doPost(e) {
  var resp;
  try {
    var corpo = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    resp = api(corpo);
  } catch (err) {
    resp = { ok: false, erro: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(resp)).setMimeType(ContentService.MimeType.JSON);
}

/** Ponto único de entrada (usado pelo doPost e pelo google.script.run). */
function api(corpo) {
  try {
    var codigo = PropertiesService.getScriptProperties().getProperty('CODIGO_ACESSO');
    if (!codigo) return { ok: false, erro: 'Planilha ainda não configurada. Rode a função configurar.' };
    if (!corpo || String(corpo.codigo || '').trim() !== codigo) return { ok: false, erro: 'Código de acesso errado.', codigoErrado: true };
    switch (corpo.acao) {
      case 'ping': return { ok: true, nomes: nomesExistentes_().length };
      case 'interpretar': return interpretar_(corpo);
      case 'gravar': return gravar_(corpo);
      case 'fechar': return fechar_(corpo);
      default: return { ok: false, erro: 'Ação desconhecida.' };
    }
  } catch (err) {
    return { ok: false, erro: String(err && err.message || err) };
  }
}

// ---------------------------------------------------------------- planilha

function nomesExistentes_() {
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_SERIES);
  if (!aba || aba.getLastRow() < 2) return [];
  var valores = aba.getRange(2, 2, aba.getLastRow() - 1, 1).getValues();
  var vistos = {}, nomes = [];
  for (var i = 0; i < valores.length; i++) {
    var n = String(valores[i][0] || '').trim();
    if (n && !vistos[normalizar_(n)]) { vistos[normalizar_(n)] = true; nomes.push(n); }
  }
  return nomes;
}

function normalizar_(s) {
  return String(s || '').toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/\b(com|de|do|da|no|na|em|o|a|os|as)\b/g, ' ')
    .replace(/s\b/g, '')
    .replace(/[^a-z0-9]+/g, ' ').trim();
}

/** Se o nome (depois de normalizado) já existe, usa a grafia da primeira vez. */
function padronizarNome_(nome, existentes) {
  var alvo = normalizar_(nome);
  for (var i = 0; i < existentes.length; i++) {
    if (normalizar_(existentes[i]) === alvo) return existentes[i];
  }
  return nome;
}

function paraData_(iso) {
  var p = String(iso || '').split('-');
  if (p.length !== 3) return new Date();
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function jaGravado_(aba, coluna, registro) {
  if (aba.getLastRow() < 2) return false;
  return !!aba.getRange(2, coluna, aba.getLastRow() - 1, 1)
    .createTextFinder(registro).matchEntireCell(true).findNext();
}

function gravar_(c) {
  if (!c.registro || !c.exercicio || !c.series || !c.series.length) return { ok: false, erro: 'Nada para gravar.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var aba = prepararAba_(ss, ABA_SERIES, CAB_SERIES);
    // Evita duplicar se a página repetir o envio depois de uma falha de rede.
    if (jaGravado_(aba, 9, c.registro)) return { ok: true, repetido: true };
    var data = paraData_(c.data);
    var linhas = c.series.map(function (s) {
      return [data, c.exercicio, s.serie, s.tipo || '', s.carga === null || s.carga === undefined ? '' : s.carga,
        s.unidade || '', s.reps === null || s.reps === undefined ? '' : s.reps, s.obs || '', c.registro];
    });
    var inicio = aba.getLastRow() + 1;
    aba.getRange(inicio, 1, linhas.length, CAB_SERIES.length).setValues(linhas);
    aba.getRange(inicio, 1, linhas.length, 1).setNumberFormat('dd/mm/yyyy');
    return { ok: true, linhas: linhas.length };
  } finally {
    lock.releaseLock();
  }
}

function fechar_(c) {
  if (!c.registro) return { ok: false, erro: 'Treino sem identificação.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var aba = prepararAba_(ss, ABA_SESSOES, CAB_SESSOES);
    if (jaGravado_(aba, 1, c.registro)) return { ok: true, repetido: true };
    aba.appendRow([c.registro, paraData_(c.data), c.inicio || '', c.fim || '',
      c.exercicios || 0, c.series || 0, c.fadiga || '', c.sensacao || '']);
    aba.getRange(aba.getLastRow(), 2).setNumberFormat('dd/mm/yyyy');
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- Claude

var ESQUEMA = {
  type: 'object',
  additionalProperties: false,
  required: ['acao', 'mensagem', 'exercicio', 'series'],
  properties: {
    acao: { type: 'string', enum: ['exercicio', 'correcao', 'fim', 'nao_entendi'] },
    mensagem: { type: 'string' },
    exercicio: { type: 'string' },
    series: {
      type: 'array',
      items: {
        type: 'object',
        additionalProperties: false,
        required: ['serie', 'tipo', 'carga', 'unidade', 'reps', 'obs'],
        properties: {
          serie: { type: 'integer' },
          tipo: { type: 'string' },
          carga: { anyOf: [{ type: 'number' }, { type: 'null' }] },
          unidade: { anyOf: [{ type: 'string', enum: ['placas', 'kg/lado', 'kg'] }, { type: 'null' }] },
          reps: { anyOf: [{ type: 'integer' }, { type: 'null' }] },
          obs: { type: 'string' }
        }
      }
    }
  }
};

var INSTRUCOES = [
  'Você transforma o que um atleta falou na academia (português do Brasil, vindo de reconhecimento de voz, pode ter erros de transcrição) em séries de musculação estruturadas.',
  '',
  'Regras:',
  '- Um exercício por mensagem. O atleta costuma falar o exercício inteiro com todas as séries de uma vez.',
  '- exercicio: nome curto em português, primeira letra maiúscula (ex.: "Supino com halteres").',
  '- NOMES JÁ USADOS: se o exercício falado for o mesmo de um nome da lista de nomes já usados (variação de palavras, ordem, plural, abreviação, palavra faltando, erro de transcrição), devolva EXATAMENTE o nome da lista. Equipamento ou ângulo diferente é outro exercício (ex.: supino inclinado ≠ supino reto; halteres ≠ barra).',
  '- serie: número da série como falado; se não falou, numere 1, 2, 3...',
  '- tipo: em minúsculas, como ele falou: "aquecimento", "pré-aquecimento", "prep", "válida" ou outro termo que ele usar. Se não disse, use "válida".',
  '- carga: só o número, sem converter nada. "meia placa" = 0.5; "cinco placas e meia" = 5.5.',
  '- unidade: "placas" se ele falou placas; "kg/lado" para halteres (o valor falado é de cada mão/lado, não some); "kg" para outros pesos em kg. Peso do corpo ou sem carga: carga null e unidade null.',
  '- reps: número inteiro de repetições; null se não disse.',
  '- obs: comentários da série como ele falou (ex.: "leve", "ok", "pesado", como se sente, dor, técnica como drop set, rest-pause, falha, parcial). Texto vazio se nada.',
  '- "3 séries de 10 com 20 kg" vira 3 linhas iguais.',
  '- Drop set: cada queda é uma linha própria com o MESMO número de série; ponha "drop set" na obs.',
  '- Corrija erros óbvios de transcrição ("plaquetas" → placas, "repetiçoes", números por extenso → dígitos).',
  '- acao "fim": se a mensagem for para encerrar o treino ("treino concluído", "acabei o treino").',
  '- acao "nao_entendi": se não for registro de treino ou faltar o essencial; explique em mensagem curta o que faltou. Com mais de um exercício na mesma fala, use "nao_entendi" e peça para falar um por vez.',
  '- Quando houver RASCUNHO ATUAL: se a fala corrige esse rascunho ("a 3ª série foram 4 placas", "eram 12 reps na primeira", "o nome é..."), use acao "correcao" e devolva o rascunho INTEIRO com só o que foi pedido alterado, todo o resto idêntico. Se a fala for claramente um exercício novo, use acao "exercicio".',
  '- mensagem: vazia quando tudo certo; senão uma frase curta em português.',
  '- Nunca invente séries ou números que ele não falou.'
].join('\n');

function interpretar_(c) {
  var texto = String(c.texto || '').trim();
  if (!texto) return { ok: false, erro: 'Não recebi nenhum texto.' };
  var nomes = nomesExistentes_();
  (c.nomesSessao || []).forEach(function (n) { if (nomes.indexOf(n) < 0) nomes.push(n); });

  var partes = [];
  partes.push('NOMES JÁ USADOS:\n' + (nomes.length ? nomes.map(function (n) { return '- ' + n; }).join('\n') : '(nenhum ainda)'));
  if (c.rascunho) partes.push('RASCUNHO ATUAL:\n' + JSON.stringify(c.rascunho));
  partes.push('FALA DO ATLETA:\n' + texto);

  var r = chamarClaude_(INSTRUCOES, partes.join('\n\n'));
  if (r.exercicio) {
    var existentes = nomesExistentes_();
    r.exercicio = padronizarNome_(r.exercicio, existentes.concat(c.nomesSessao || []));
  }
  r.ok = true;
  return r;
}

function chamarClaude_(sistema, conteudo) {
  var chave = PropertiesService.getScriptProperties().getProperty('CLAUDE_API_KEY');
  if (!chave) throw new Error('Falta a chave do Claude. Rode salvarChaveClaude.');
  var corpo = {
    model: MODELO,
    max_tokens: 8000,
    output_config: { effort: 'low', format: { type: 'json_schema', schema: ESQUEMA } },
    system: sistema,
    messages: [{ role: 'user', content: conteudo }]
  };
  var gasto = gastoDoMes_();
  if (gasto.reais >= LIMITE_MENSAL_REAIS) {
    throw new Error('Limite de R$ ' + LIMITE_MENSAL_REAIS + ' do mês atingido. O Claude volta a funcionar no mês que vem (ou aumente LIMITE_MENSAL_REAIS no Code.gs).');
  }
  var resp = enviarClaude_(chave, corpo);
  var codigo = resp.getResponseCode();
  var json = {};
  try { json = JSON.parse(resp.getContentText()); } catch (e) { /* segue */ }
  if (codigo !== 200) {
    var msg = (json.error && json.error.message) || resp.getContentText().slice(0, 200);
    if (codigo === 401) throw new Error('Chave do Claude inválida.');
    if (codigo === 429 || codigo === 529) throw new Error('Claude ocupado agora. Tente de novo em instantes.');
    throw new Error('Erro do Claude (' + codigo + '): ' + msg);
  }
  registrarGasto_(json.usage);
  if (json.stop_reason === 'refusal') return { acao: 'nao_entendi', mensagem: 'Não consegui interpretar. Tente falar de outro jeito.', exercicio: '', series: [] };
  if (json.stop_reason === 'max_tokens') throw new Error('Resposta do Claude veio cortada. Tente falar em partes menores.');
  var textoResp = (json.content || []).filter(function (b) { return b.type === 'text'; }).map(function (b) { return b.text; }).join('');
  return JSON.parse(textoResp);
}

function enviarClaude_(chave, corpo) {
  var headers = { 'x-api-key': chave, 'anthropic-version': '2026-10-21' };
  return UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', headers: headers,
    payload: JSON.stringify(corpo), muteHttpExceptions: true
  });
}

// ---------------------------------------------------------------- controle de gasto

function mesAtual_() { var d = new Date(); return d.getFullYear() + '-' + (d.getMonth() + 1); }

function gastoDoMes_() {
  var props = PropertiesService.getScriptProperties();
  var dolares = props.getProperty('GASTO_MES') === mesAtual_() ? Number(props.getProperty('GASTO_US') || 0) : 0;
  return { dolares: dolares, reais: dolares * COTACAO_DOLAR };
}

function registrarGasto_(uso) {
  if (!uso) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var entrada = (uso.input_tokens || 0) + (uso.cache_creation_input_tokens || 0) + (uso.cache_read_input_tokens || 0);
    var custo = (entrada * PRECO_ENTRADA + (uso.output_tokens || 0) * PRECO_SAIDA) / 1e6;
    var props = PropertiesService.getScriptProperties();
    var atual = gastoDoMes_().dolares;
    props.setProperty('GASTO_MES', mesAtual_());
    props.setProperty('GASTO_US', String(atual + custo));
  } finally {
    lock.releaseLock();
  }
}

/** Rode pelo editor para ver quanto já foi gasto no mês (aparece no Registro de execução). */
function verGasto() {
  var g = gastoDoMes_();
  Logger.log('Gasto estimado neste mês: US$ ' + g.dolares.toFixed(4) + ' (~R$ ' + g.reais.toFixed(2) + ') de um limite de R$ ' + LIMITE_MENSAL_REAIS);
}

/** Teste rápido pelo editor: rode e veja o resultado em "Registro de execução". */
function testarInterpretacao() {
  var r = interpretar_({ texto: 'Supino com halteres, série 1 aquecimento 12 kg 12 reps leve, série 2 válida 26 kg 8 reps pesado' });
  Logger.log(JSON.stringify(r, null, 2));
}
