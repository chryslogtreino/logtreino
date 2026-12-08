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
var CAB_SESSOES = ['Registro', 'Data', 'Início', 'Fim', 'Exercícios', 'Séries', 'Fadiga', 'Sensação', 'Observações'];
// false = modo SEM CUSTO: entende a fala com regras, não usa IA, não precisa de chave.
// true = usa o Claude Haiku (gasta, com trava mensal de LIMITE_MENSAL_REAIS).
var USAR_CLAUDE = false;
// Versão mostrada na tela inicial: se aparecer a antiga, a planilha ainda não recebeu o Deploy novo.
var VERSAO = 'v17 (08/12)';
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
  Logger.log(!USAR_CLAUDE ? 'Modo sem custo: não precisa de chave do Claude.' : (temChave ? 'Chave do Claude: OK.' : 'FALTA a chave do Claude: rode a função salvarChaveClaude depois de colar a chave nela.'));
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
      case 'ping': return { ok: true, nomes: nomesExistentes_().length, versao: VERSAO };
      case 'interpretar': return interpretar_(corpo);
      case 'gravar': return gravar_(corpo);
      case 'fechar': return fechar_(corpo);
      case 'descartar': return descartar_(corpo);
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

/** Apaga as séries de um treino que o atleta quer descartar (linhas cujo Registro começa com o id do treino). */
function descartar_(c) {
  if (!c.sessao) return { ok: false, erro: 'Treino sem identificação.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_SERIES);
    if (!aba || aba.getLastRow() < 2) return { ok: true, apagadas: 0 };
    var vals = aba.getRange(2, 9, aba.getLastRow() - 1, 1).getValues();
    var apagadas = 0;
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').indexOf(c.sessao) === 0) { aba.deleteRow(i + 2); apagadas++; }
    }
    return { ok: true, apagadas: apagadas };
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
    // Planilhas criadas antes desta versão não têm a coluna Observações: cria o cabeçalho na hora.
    if (aba.getRange(1, 9).getValue() === '') aba.getRange(1, 9).setValue('Observações').setFontWeight('bold');
    aba.appendRow([c.registro, paraData_(c.data), c.inicio || '', c.fim || '',
      c.exercicios || 0, c.series || 0, c.fadiga || '', c.sensacao || '', c.observacoes || '']);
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
  if (isConsulta_(texto)) return consultar_(texto);
  var nomes = nomesExistentes_();
  (c.nomesSessao || []).forEach(function (n) { if (nomes.indexOf(n) < 0) nomes.push(n); });

  if (!USAR_CLAUDE) {
    var rr = interpretarRegras_(texto, c.rascunho || null, c.ultimoExercicio || '');
    if (rr.exercicio) rr.exercicio = padronizarNome_(rr.exercicio, nomes);
    rr.ok = true;
    return rr;
  }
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

// ---------------------------------------------------------------- consulta (não grava nada)

/** "quanto fiz no supino?", "qual foi o último treino de remada?" */
function isConsulta_(texto) {
  var n = semAcento_(texto);
  return /\b(quanto|quantas?|quais|qual|ultim[oa]|mostr[ae]r?|lembr[ae]|ver|fiz|fez|fazia|peguei|pegou|pegava|usei|usou|levantei|levantou|treinei|treinou|como foi)\b/.test(n)
    && !/\b(serie|series|reps?|repeticoes|placas?|kgs?|quilos?|kilos?)\b/.test(n)
    && !/\d/.test(n);
}

function dataBR_(d) { return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear(); }

function consultar_(texto) {
  var naoAchou = { ok: true, consulta: false, acao: 'nao_entendi', mensagem: 'Não achei esse exercício. Fale o nome do jeito que você costuma falar.', series: [] };
  var alvo = normalizar_(texto).split(' ');
  var melhor = '', tamanho = 0;
  nomesExistentes_().forEach(function (nome) {
    var toks = normalizar_(nome).split(' ').filter(Boolean);
    var bate = toks.length && toks.every(function (t) { return alvo.indexOf(t) >= 0; });
    var tam = toks.join(' ').length;
    if (bate && tam > tamanho) { melhor = nome; tamanho = tam; }
  });
  if (!melhor) return naoAchou;
  var aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_SERIES);
  if (!aba || aba.getLastRow() < 2) return naoAchou;
  var chave = normalizar_(melhor);
  var todas = aba.getRange(2, 1, aba.getLastRow() - 1, 8).getValues();
  var linhas = [];
  todas.forEach(function (l, i) {
    if (l[0] && typeof l[0].getTime === 'function' && normalizar_(l[1]) === chave) linhas.push({ l: l, ordem: i });
  });
  if (!linhas.length) return naoAchou;
  var ultima = linhas.reduce(function (m, x) { return x.l[0].getTime() > m ? x.l[0].getTime() : m; }, 0);
  var series = linhas.filter(function (x) { return x.l[0].getTime() === ultima; })
    .map(function (x) {
      var l = x.l;
      var num = parseFloat(String(l[2]).replace(/[^0-9.,]/g, '').replace(',', '.'));
      return { serie: l[2], num: isNaN(num) ? 9999 : num, ordem: x.ordem, tipo: l[3], carga: l[4], unidade: l[5], reps: l[6], obs: l[7] };
    })
    .sort(function (a, b) { return a.ordem - b.ordem; })
    .map(function (s) { return { serie: s.serie, tipo: s.tipo, carga: s.carga, unidade: s.unidade, reps: s.reps, obs: s.obs }; });
  return { ok: true, consulta: true, exercicio: melhor, data: dataBR_(new Date(ultima)), series: series };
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

// ================================================================ MODO SEM CUSTO (regras, sem IA)
// Entende a fala com regras simples, do jeito que o atleta costuma falar. Não gasta nada.
// Para voltar a usar o Claude, troque USAR_CLAUDE para true no topo do arquivo.

function semAcento_(s) { return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(); }
function ehNumero_(s) { return /^\d+(\.\d+)?$/.test(s); }
function ehInteiro_(s) { return /^\d+$/.test(s); }
function tem_(obj, chave) { return Object.prototype.hasOwnProperty.call(obj, chave); }
function capitalizar_(s) { s = String(s || '').trim(); return s ? s.charAt(0).toUpperCase() + s.slice(1) : ''; }
function naoEntendi_(msg) { return { acao: 'nao_entendi', mensagem: msg, exercicio: '', series: [] }; }

var NUM_PALAVRAS = { zero: 0, um: 1, uma: 1, dois: 2, duas: 2, tres: 3, quatro: 4, cinco: 5, seis: 6, sete: 7, oito: 8, nove: 9, dez: 10, onze: 11, doze: 12, treze: 13, catorze: 14, quatorze: 14, quinze: 15, dezesseis: 16, dezessete: 17, dezoito: 18, dezenove: 19, vinte: 20, trinta: 30, quarenta: 40, cinquenta: 50, sessenta: 60, setenta: 70, oitenta: 80, noventa: 90, cem: 100 };
var ORDINAIS_PAL = { primeira: 1, primeiro: 1, segunda: 2, segundo: 2, terceira: 3, terceiro: 3, quarta: 4, quarto: 4, quinta: 5, quinto: 5, sexta: 6, sexto: 6, setima: 7, setimo: 7, oitava: 8, oitavo: 8, nona: 9, nono: 9, decima: 10, decimo: 10 };
var PAL_SERIE = { serie: 1, series: 1 };
var PAL_REPS = { rep: 1, reps: 1, repeticao: 1, repeticoes: 1, vez: 1, vezes: 1 };
var PAL_PLACA = { placa: 1, placas: 1, plaqueta: 1, plaquetas: 1 };
var PAL_KG = { kg: 1, kgs: 1, quilo: 1, quilos: 1, quilograma: 1, quilogramas: 1, kilo: 1, kilos: 1 };
var PAL_VALIDA = { valida: 1, validas: 1, valido: 1, validos: 1, efetiva: 1, efetivo: 1 };
var PAL_PREP = { prep: 1, preparacao: 1, preparatoria: 1, preparo: 1 };
var PAL_PARADA = { serie: 1, series: 1, rep: 1, reps: 1, repeticao: 1, repeticoes: 1, vez: 1, vezes: 1, placa: 1, placas: 1, plaqueta: 1, plaquetas: 1, kg: 1, kgs: 1, quilo: 1, quilos: 1, quilograma: 1, quilogramas: 1, kilo: 1, kilos: 1, aquecimento: 1, preaquecimento: 1, valida: 1, validas: 1, valido: 1, validos: 1, efetiva: 1, efetivo: 1, prep: 1, preparacao: 1, preparatoria: 1, preparo: 1 };
var PAL_ARTIGO_CORR = { a: 1, o: 1, as: 1, os: 1, na: 1, no: 1, nas: 1, nos: 1, da: 1, do: 1, pra: 1, para: 1 };
var PAL_VERBO_CORR = { foi: 1, foram: 1, era: 1, eram: 1, e: 1, esta: 1, estao: 1, estava: 1, estavam: 1, fica: 1, ficou: 1, ficaram: 1, mudou: 1, mudaram: 1, passou: 1, passaram: 1, muda: 1, troca: 1, trocou: 1 };
var PAL_IGNORAR = { de: 1, com: 1, e: 1, a: 1, o: 1, as: 1, os: 1, do: 1, da: 1, no: 1, na: 1, em: 1, pra: 1, para: 1, foi: 1, foram: 1, era: 1, eram: 1, sao: 1, um: 1, uma: 1, ao: 1, que: 1, por: 1, esta: 1, estao: 1, estava: 1, fica: 1, ficou: 1, ficaram: 1, mudou: 1, passou: 1 };

// 1) Quebra a fala em palavras, guardando a versão original (com acento) e a versão sem acento.
function tokensFala_(texto) {
  var t = String(texto || '');
  t = t.replace(/(\d),(\d)/g, '$1.$2');            // "2,5" vira "2.5"
  t = t.replace(/(\d+(?:\.\d+)?)(kgs?|quilos?|kilos?|kilogramas?|placas?|plaquetas?|reps?|repeticoes|repetições|repetiçoes|vezes)/gi, '$1 $2'); // "12kg" vira "12 kg"
  t = t.replace(/(\d+)[ªº°]/g, '$1 ');              // "3ª" vira "3"
  t = t.replace(/(\d+)a(?=\s+s[ée]ri)/gi, '$1 ');  // "3a série" vira "3 série"
  t = t.replace(/[^\p{L}\p{N}\s.]/gu, ' ');         // tira pontuação e hífen
  var out = [];
  t.split(/\s+/).forEach(function (p) {
    p = p.replace(/^\.+|\.+$/g, '');
    if (p) out.push({ o: p, n: semAcento_(p) });
  });
  return out;
}

// 2) "vinte e cinco" vira 25, "dez" vira 10, "série um" vira 1.
function numerosEmDigitos_(tk) {
  var out = [], i = 0;
  while (i < tk.length) {
    var n = tk[i].n, prev = out[out.length - 1];
    var ehUm = (n === 'um' || n === 'uma') && ((tk[i + 1] && /^(placas?|plaquetas?|kgs?|quilos?|kilos?|reps?|repeticoes|vezes|series?)$/.test(tk[i + 1].n)) || (prev && tem_(PAL_SERIE, prev.n)));
    if (tem_(NUM_PALAVRAS, n) && ((n !== 'um' && n !== 'uma') || ehUm)) {
      var total = NUM_PALAVRAS[n], j = i;
      while (tk[j + 1] && tk[j + 1].n === 'e' && tk[j + 2] && tem_(NUM_PALAVRAS, tk[j + 2].n) && total >= 20 && total < 100 && total % 10 === 0 && NUM_PALAVRAS[tk[j + 2].n] < 10) {
        total += NUM_PALAVRAS[tk[j + 2].n];
        j += 2;
      }
      out.push({ o: String(total), n: String(total) });
      i = j + 1;
    } else {
      out.push(tk[i]);
      i++;
    }
  }
  return out;
}

// 3) "5 placas e meia" vira 5.5 ; "meia placa" vira 0.5
function meiaEmDecimal_(tk) {
  var out = [];
  for (var i = 0; i < tk.length; i++) {
    var t = tk[i];
    if (t.n === 'meia') {
      // "5 e meia" ou "5 placas e meia" -> 5.5
      var idx = out.length - 1;
      if (idx >= 0 && out[idx].n === 'e') idx--;
      var alvo = -1;
      if (idx >= 0 && ehNumero_(out[idx].n)) alvo = idx;
      else if (idx >= 1 && /^(placas?|plaquetas?|kg|quilos?|kilos?)$/.test(out[idx].n) && ehNumero_(out[idx - 1].n)) alvo = idx - 1;
      if (alvo >= 0) {
        out.length = idx + 1; // tira o "e" que ficou por último
        var v = String(Number(out[alvo].n) + 0.5);
        out[alvo] = { o: v, n: v };
        continue;
      }
      var prox = tk[i + 1] ? tk[i + 1].n : '';
      if (/^(placas?|plaquetas?|kg|quilos?|kilos?)$/.test(prox)) { out.push({ o: '0.5', n: '0.5' }); continue; }
    }
    out.push(t);
  }
  return out;
}

// 4) "a terceira série" vira "a 3 série"
function ordinaisEmDigitos_(tk) {
  return tk.map(function (t, i) {
    if (!tem_(ORDINAIS_PAL, t.n)) return t;
    var prox = tk[i + 1] ? tk[i + 1].n : '';
    var ant = tk[i - 1] ? tk[i - 1].n : '';
    if (tem_(PAL_SERIE, prox) || tem_(PAL_ARTIGO_CORR, ant)) { var v = String(ORDINAIS_PAL[t.n]); return { o: v, n: v }; }
    return t;
  });
}

function prepararFala_(texto) {
  return ordinaisEmDigitos_(meiaEmDecimal_(numerosEmDigitos_(tokensFala_(corrigirFala_(texto)))));
}

// Erros comuns do reconhecimento de voz e jeitos de falar que viram uma palavra só.
function corrigirFala_(texto) {
  return String(texto || '')
    .replace(/\b(uni|un|onde|on)[\s-]*lateral(is)?\b/gi, 'unilateral')
    .replace(/\bdrop[\s-]*set\b|\bdropset\b|\bdrop\b/gi, 'dropset');
}

// 5) Separa a fala em blocos: um bloco para cada "série N". "3 séries de ..." vira 3 séries iguais.
function segmentar_(tk) {
  var segs = [{ num: null, qtd: 1, toks: [] }];
  for (var i = 0; i < tk.length; i++) {
    var t = tk[i], atual = segs[segs.length - 1], ult = atual.toks[atual.toks.length - 1];
    if (t.n === 'queda') {
      segs.push({ num: null, qtd: 1, toks: [] });
    } else if (t.n === 'serie') {
      var num = null;
      if (tk[i + 1] && ehInteiro_(tk[i + 1].n)) { num = parseInt(tk[i + 1].n, 10); i++; }
      else if (ult && ehInteiro_(ult.n)) { num = parseInt(ult.n, 10); atual.toks.pop(); }
      segs.push({ num: num, qtd: 1, toks: [] });
    } else if (t.n === 'series') {
      if (ult && ehInteiro_(ult.n)) { atual.toks.pop(); segs.push({ num: null, qtd: parseInt(ult.n, 10), toks: [] }); }
      else segs.push({ num: null, qtd: 1, toks: [] });
    } else {
      atual.toks.push(t);
    }
  }
  return segs;
}

function ehParada_(toks, i) {
  var n = toks[i].n;
  if (ehNumero_(n)) return true;
  if (n === 'pre' && toks[i + 1] && toks[i + 1].n === 'aquecimento') return true;
  return tem_(PAL_PARADA, n);
}

// O nome é tudo antes do primeiro número ou palavra de série/tipo/unidade.
function nomeDaFala_(toks) {
  // Ignora palavras de tipo/série no começo ("aquecimento handstand" -> "Handstand").
  var inicio = 0;
  while (inicio < toks.length && (tem_(PAL_VALIDA, toks[inicio].n) || tem_(PAL_PREP, toks[inicio].n) || toks[inicio].n === 'aquecimento' || toks[inicio].n === 'preaquecimento' || (toks[inicio].n === 'pre' && toks[inicio + 1] && toks[inicio + 1].n === 'aquecimento'))) {
    inicio += (toks[inicio].n === 'pre') ? 2 : 1;
  }
  var k = inicio;
  while (k < toks.length && !ehParada_(toks, k) && !/^\d/.test(toks[k].n)) k++;
  var palavras = toks.slice(inicio, k);
  if (palavras.length && palavras[0].n === 'exercicio') palavras.shift();
  var nome = palavras.map(function (t) { return t.o; }).join(' ');
  // Tipo e obs que vieram antes do nome voltam para o resto da fala.
  var antes = toks.slice(0, inicio);
  return { nome: capitalizar_(nome), resto: antes.concat(toks.slice(k)) };
}

// 6) Lê, de um bloco, o tipo, as repetições, a carga, a unidade e o comentário (obs).
function lerCampos_(toks, halter) {
  var usado = toks.map(function () { return false; });
  var r = { tipo: undefined, reps: undefined, carga: undefined, unidade: undefined, obs: '' };
  var i, n, a, b;

  for (i = 0; i < toks.length && r.tipo === undefined; i++) {
    n = toks[i].n;
    if (n === 'pre' && toks[i + 1] && toks[i + 1].n === 'aquecimento') { r.tipo = 'pré-aquecimento'; usado[i] = usado[i + 1] = true; }
    else if (n === 'preaquecimento') { r.tipo = 'pré-aquecimento'; usado[i] = true; }
    else if (n === 'aquecimento') { r.tipo = 'aquecimento'; usado[i] = true; }
    else if (tem_(PAL_PREP, n)) { r.tipo = 'prep'; usado[i] = true; }
    else if (tem_(PAL_VALIDA, n)) { r.tipo = 'válida'; usado[i] = true; }
  }

  for (i = 0; i < toks.length; i++) {
    if (!tem_(PAL_REPS, toks[i].n)) continue;
    a = toks[i - 1]; b = toks[i + 1];
    if (a && ehInteiro_(a.n) && !usado[i - 1]) { r.reps = parseInt(a.n, 10); usado[i - 1] = usado[i] = true; break; }
    if (b && ehInteiro_(b.n) && !usado[i + 1]) { r.reps = parseInt(b.n, 10); usado[i] = usado[i + 1] = true; break; }
  }

  var lado = false;
  for (i = 1; i < toks.length; i++) {
    n = toks[i].n;
    if (!usado[i] && !usado[i - 1] && (n === 'lado' || n === 'mao' || n === 'maos' || n === 'braco' || n === 'bracos') && (toks[i - 1].n === 'por' || toks[i - 1].n === 'cada')) {
      lado = true; usado[i] = usado[i - 1] = true;
    }
  }

  for (i = 0; i < toks.length; i++) {
    n = toks[i].n;
    if (n === 'sem' && toks[i + 1] && toks[i + 1].n === 'carga') { r.carga = null; r.unidade = null; usado[i] = usado[i + 1] = true; break; }
    if (n === 'peso' && toks[i + 1] && toks[i + 1].n === 'corporal') { r.carga = null; r.unidade = null; usado[i] = usado[i + 1] = true; break; }
    if (n === 'peso' && toks[i + 1] && toks[i + 1].n === 'do' && toks[i + 2] && toks[i + 2].n === 'corpo') { r.carga = null; r.unidade = null; usado[i] = usado[i + 1] = usado[i + 2] = true; break; }
  }

  if (r.carga === undefined) {
    for (i = 0; i < toks.length; i++) {
      if (usado[i] || !ehNumero_(toks[i].n)) continue;
      b = toks[i + 1];
      if (b && !usado[i + 1] && tem_(PAL_PLACA, b.n)) { r.carga = parseFloat(toks[i].n); r.unidade = 'placas'; usado[i] = usado[i + 1] = true; break; }
      if (b && !usado[i + 1] && tem_(PAL_KG, b.n)) { r.carga = parseFloat(toks[i].n); r.unidade = 'kg'; usado[i] = usado[i + 1] = true; break; }
    }
  }
  if (r.carga === undefined) {
    for (i = 0; i < toks.length; i++) {
      if (!usado[i] && ehNumero_(toks[i].n)) { r.carga = parseFloat(toks[i].n); usado[i] = true; break; }
    }
  }
  if (lado && r.carga !== undefined && r.carga !== null && (r.unidade === undefined || r.unidade === 'kg')) r.unidade = 'kg/lado';

  var resto = [];
  toks.forEach(function (t, k) { if (!usado[k] && !tem_(PAL_IGNORAR, t.n)) resto.push(t.o); });
  r.obs = resto.join(' ');
  return r;
}

// Unidade final de uma série nova: halteres são sempre "kg/lado" quando o peso é em kg.
function montarUnidade_(c, halter) {
  if (c.carga === undefined || c.carga === null) return null;
  if (!c.unidade || c.unidade === 'kg') return halter ? 'kg/lado' : (c.unidade || 'kg');
  return c.unidade;
}

// Nunca bloqueia: se não entender, grava o texto inteiro na Obs, para conferir e corrigir depois.
function interpretarRegras_(texto, rascunho, ultimo) {
  var r = interpretarRegrasBase_(texto, rascunho, ultimo);
  if (r.acao !== 'nao_entendi' || !String(texto || '').trim()) return r;
  var ehCorrecao = rascunho && rascunho.series && rascunho.series.length && /corrigir|Não encontrei/.test(r.mensagem || '');
  if (ehCorrecao) return r; // correção que não entendeu mantém o rascunho na tela
  return {
    acao: 'exercicio',
    mensagem: 'Não consegui separar tudo. Gravei o texto inteiro na Obs. Confira, toque em Sim para gravar ou corrija por voz (ex.: "o nome é Handstand").',
    exercicio: 'Sem identificar',
    series: [{ serie: 1, tipo: '', carga: null, unidade: null, reps: null, obs: String(texto).trim() }]
  };
}

function interpretarRegrasBase_(texto, rascunho, ultimo) {
  var tk = prepararFala_(texto);
  // "drop set" é uma marca da fala inteira: não entra no nome nem nas séries; vira obs.
  // Antes do primeiro número/"série" é só a marca da técnica; depois, "drop" separa uma queda (vira uma linha da mesma série).
  var temDrop = tk.some(function (t) { return t.n === 'dropset'; });
  var jaTemNumero = false;
  tk = tk.filter(function (t) {
    if (t.n === 'dropset') { if (!jaTemNumero) return false; t.n = 'queda'; return true; }
    if (ehNumero_(t.n) || t.n === 'serie') jaTemNumero = true;
    return true;
  });
  // Drop set sem a palavra "drop": "10 kg 10 reps, 8 kg 10 reps, 6 kg 10 reps" sem "série" entre eles
  // são quedas da mesma série (uma linha por carga, com "drop set" na obs).
  var nova = [], cargasVistas = 0;
  tk.forEach(function (t, i) {
    if (t.n === 'serie' || t.n === 'series' || t.n === 'queda') cargasVistas = 0;
    var prox = tk[i + 1];
    if (ehNumero_(t.n) && prox && /^(kgs?|quilos?|kilos?|kilogramas?|placas?|plaquetas?)$/.test(prox.n)) {
      if (cargasVistas > 0) { nova.push({ n: 'queda', o: 'drop' }); temDrop = true; }
      cargasVistas++;
    }
    nova.push(t);
  });
  tk = nova;
  if (tk.length && tk[0].n === 'nao') tk.shift();
  if (!tk.length) return naoEntendi_('Não ouvi nada. Fale o exercício e as séries.');

  var p = tk[0].n;
  var temRascunho = !!(rascunho && rascunho.series && rascunho.series.length);
  var temTipo = tk.some(function (t) { return tem_(PAL_VALIDA, t.n) || tem_(PAL_PREP, t.n) || t.n === 'aquecimento' || t.n === 'preaquecimento' || (t.n === 'pre' && true); });
  var temReps = tk.some(function (t) { return tem_(PAL_REPS, t.n); });
  var comecaSerie = tem_(PAL_SERIE, p) || ehNumero_(p);
  // Correção só se a fala for claramente um ajuste: começa com artigo/verbo/"todas"/"nome", ou é "série N" sem tipo e sem reps.
  var correcao = temRascunho && (tem_(PAL_ARTIGO_CORR, p) || tem_(PAL_VERBO_CORR, p) || p === 'todas' || p === 'todos' || p === 'nome' || (comecaSerie && !temTipo));
  if (correcao) return corrigirRascunho_(tk, rascunho);

  var segs = segmentar_(tk);
  var cab = nomeDaFala_(segs[0].toks);
  segs[0].toks = cab.resto;
  // Série sem nome depois de um exercício já gravado: é mais uma série do mesmo exercício.
  if (!cab.nome && ultimo) cab.nome = ultimo;
  if (!cab.nome) return naoEntendi_('Não ouvi o nome do exercício. Fale o nome primeiro, depois as séries.');
  var halter = /halter/.test(semAcento_(cab.nome));

  var series = [], numeros = [], ultimo = 0;
  segs.forEach(function (seg) {
    var c = lerCampos_(seg.toks, halter);
    var temAlgo = c.carga !== undefined || c.reps !== undefined || c.tipo !== undefined || !!c.obs;
    if (!temAlgo && seg.num === null) return;
    if (seg.num !== null) numeros.push(seg.num);
    for (var k = 0; k < seg.qtd; k++) {
      // Drop set: a queda (linha sem "série N") fica com o mesmo número da série anterior.
      var num = (k === 0 && seg.num !== null) ? seg.num
        : (k === 0 && seg.num === null && temDrop && ultimo > 0) ? ultimo
        : ultimo + 1;
      ultimo = num;
      series.push({
        serie: num,
        tipo: c.tipo || '', // sem tipo falado: fica em branco
        carga: c.carga === undefined ? null : c.carga,
        unidade: montarUnidade_(c, halter),
        reps: c.reps === undefined ? null : c.reps,
        obs: temDrop ? ('drop set' + (c.obs ? ' ' + c.obs : '')) : (c.obs || '')
      });
    }
  });

  for (var q = 1; q < numeros.length; q++) {
    if (numeros[q] <= numeros[q - 1]) return naoEntendi_('Parece que falou mais de um exercício. Fale um por vez.');
  }
  // Regra de números ambíguos: "série 2 ... 2,2 kg" pode ser carga 2 ou 2,2. Não chuta: deixa para confirmar.
  series.forEach(function (sr) {
    if (typeof sr.carga === 'number' && sr.carga % 1 !== 0 && numeros.indexOf(Math.floor(sr.carga)) >= 0) {
      sr.obs = ('carga ambígua: ' + String(sr.carga).replace('.', ',') + ' ou ' + Math.floor(sr.carga) + ' kg, confirme. ' + sr.obs).trim();
      sr.carga = null; sr.unidade = null;
    }
  });
  if (!series.length) return naoEntendi_('Não entendi as séries. Exemplo: Supino com halteres, série 1 aquecimento 12 kg 12 reps leve.');
  return { acao: 'exercicio', mensagem: '', exercicio: cab.nome, series: series };
}

// Correção do rascunho que está na tela: "a 3ª série foram 4 placas", "o nome é ...", "todas as séries foram 10 reps".
function corrigirRascunho_(tk, rascunho) {
  var series = JSON.parse(JSON.stringify(rascunho.series));
  var exercicio = rascunho.exercicio || '';
  var halter = /halter/.test(semAcento_(exercicio));

  // Nome novo
  for (var k = 0; k < Math.min(3, tk.length); k++) {
    if (tk[k].n === 'nome' || tk[k].n === 'exercicio') {
      for (var m = k + 1; m < tk.length; m++) {
        if (tk[m].n === 'e') {
          var novo = tk.slice(m + 1).map(function (t) { return t.o; }).join(' ').trim();
          if (novo) return { acao: 'correcao', mensagem: '', exercicio: capitalizar_(novo), series: series };
          break;
        }
      }
      break;
    }
  }

  // Qual série (ou todas)
  var usado = tk.map(function () { return false; });
  var todas = false, alvo = null;
  for (var i = 0; i < tk.length; i++) {
    var n = tk[i].n, prox = tk[i + 1] ? tk[i + 1].n : '', ant = tk[i - 1] ? tk[i - 1].n : '';
    if ((n === 'todas' || n === 'todos') && !usado[i]) {
      todas = true; usado[i] = true;
      for (var j = i + 1; j < tk.length && (tem_(PAL_ARTIGO_CORR, tk[j].n) || tem_(PAL_SERIE, tk[j].n)); j++) usado[j] = true;
      continue;
    }
    if (alvo === null && !todas && ehInteiro_(n) && tem_(PAL_SERIE, prox)) { alvo = parseInt(n, 10); usado[i] = usado[i + 1] = true; continue; }
    if (alvo === null && !todas && tem_(PAL_SERIE, n) && ehInteiro_(prox)) { alvo = parseInt(prox, 10); usado[i] = usado[i + 1] = true; i++; continue; }
    if (alvo === null && !todas && ehInteiro_(n) && tem_(PAL_ARTIGO_CORR, ant) && tem_(PAL_VERBO_CORR, prox)) { alvo = parseInt(n, 10); usado[i] = true; continue; }
  }

  var indices;
  if (todas) {
    indices = series.map(function (s, q) { return q; });
  } else if (alvo !== null) {
    var achou = -1;
    series.forEach(function (s, q) { if (s.serie === alvo) achou = q; });
    if (achou < 0) {
      // Série nova do mesmo exercício, falada no meio do rascunho: acrescenta.
      series.push({ serie: alvo, tipo: '', carga: null, unidade: null, reps: null, obs: '' });
      series.sort(function (a, b) { return a.serie - b.serie; });
      series.forEach(function (s, q) { if (s.serie === alvo) achou = q; });
    }
    indices = [achou];
  } else if (series.length === 1) {
    indices = [0];
  } else {
    return naoEntendi_('Qual série você quer corrigir? Exemplo: "a 3ª série foram 4 placas".');
  }

  var resto = tk.filter(function (t, q) { return !usado[q]; });
  var c = lerCampos_(resto, halter);
  if (c.tipo === undefined && c.reps === undefined && c.carga === undefined && !c.obs) {
    return naoEntendi_('Não entendi o que corrigir. Exemplo: "a 3ª série foram 4 placas".');
  }
  indices.forEach(function (q) {
    var s = series[q];
    if (c.tipo !== undefined) s.tipo = c.tipo;
    if (c.reps !== undefined) s.reps = c.reps;
    if (c.carga !== undefined) {
      s.carga = c.carga;
      if (c.carga === null) { s.unidade = null; }
      else {
        var u = c.unidade;
        if (u === undefined) u = s.unidade || 'kg';
        if (u === 'kg' && halter) u = 'kg/lado';
        s.unidade = u;
      }
    }
    if (c.obs) s.obs = c.obs;
  });
  return { acao: 'correcao', mensagem: '', exercicio: exercicio, series: series };
}
