/**
 * Direx — consulta da Diretoria (DGMCG/SES-PE) — teste
 * Lê as pastas "LEIS E DECRETOS" e "PDF PARECERES CTAI" do Drive,
 * responde perguntas com IA (Gemini), mostra as fontes, gera PDF e compartilha.
 * Autor: Cleuton Vieira
 */

const CFG = {
  PASTAS: [
    { id: '1DYcxUTdPl4KJ-NcLC1kPe5nXJmMBIB11', nome: 'Leis, decretos, contratos e termos aditivos' },
    { id: '1QWmg87DniuXNW2uPvzvfxe519KpZ0_42', nome: 'Pareceres CTAI (PDF)' }
  ],
  MODELO: 'gemini-2.5-flash',          // responde as perguntas
  MODELO_LEITURA: 'gemini-2.5-flash',  // lê os PDFs grandes
  PAGINAS_POR_LEITURA: 10,             // páginas lidas por vez nos PDFs grandes
  TAM_TRECHO: 2500,                    // tamanho de cada pedaço de texto guardado no índice
  MAX_TRECHOS: 25,                     // quantos pedaços vão para a IA em cada pergunta
  PASTA_PDFS: 'Direx - PDFs',
  // GAOCG (app do Anderson): API só de leitura com SOF, notas de empenho, recibos e cadastro das unidades
  GAOCG_URL: 'https://script.google.com/macros/s/AKfycbzbLozyF4h0HLbCeJdWyj1skAmxgrUhjV17FvKzXKVqF9l3gIAnS6ufmvj-PvjAOv4ZTg/exec',
  GAOCG_LINK: 'https://dgmcg-ses-pe.github.io/gaocg-sistema/'
};

const P = PropertiesService.getScriptProperties();

const TIPOS = {
  docs: 'application/vnd.google-apps.document',
  sheet: 'application/vnd.google-apps.spreadsheet',
  pdf: 'application/pdf',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  txt: 'text/plain',
  html: 'text/html'
};

const PARADAS = ('a o as os um uma uns umas de do da dos das em no na nos nas por para pra com sem sobre entre ' +
  'e ou que qual quais quem quando onde como porque se ja nao sim ao aos foi foram ser esta esse essa isso isto ' +
  'aquele aquela tem ter ha mais menos muito muita meu minha seu sua nosso nossa voce senhora ela ele eles elas ' +
  'gente fez feito fizemos fazer olhar veja vc me te lhe nesse nessa neste nesta dele dela tambem so ate apos ' +
  'existe existem houve algum alguma alguns algumas todo toda todos todas cada sao era eram parte').split(' ');

/* ====================== TELA ====================== */

// A tela do Direx fica no GitHub Pages (analistape.github.io/direx).
// Este script é só o "motor": recebe as chamadas da tela por POST e devolve JSON.
function doGet() {
  return json_({ ok: true, app: 'Direx', mensagem: 'Motor do Direx no ar. A tela fica no GitHub Pages.' });
}

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    let r;
    if (d.acao === 'entrar') r = entrar(d.pin);
    else if (d.acao === 'perguntar') r = perguntar(d.pin, d.pergunta);
    else if (d.acao === 'gerarPdf') r = gerarPdf(d.pin, d.dados);
    else throw new Error('Ação desconhecida.');
    return json_({ ok: true, data: r });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ====================== CONFIGURAÇÃO (rodar 1 vez) ====================== */

function configurar() {
  planilha_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['indexar', 'sincronizarGaocg'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('indexar').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('sincronizarGaocg').timeBased().everyHours(6).create();
  if (!P.getProperty('PIN')) P.setProperty('PIN', '1234');
  if (P.getProperty('GAOCG_CHAVE')) { try { sincronizarGaocg(); } catch (e) { Logger.log('GAOCG: ' + e.message); } }
  indexar();
}

function planilha_() {
  let id = P.getProperty('INDICE_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Direx - Índice (não editar)');
    P.setProperty('INDICE_ID', ss.getId());
    const a = ss.getSheets()[0];
    a.setName('Arquivos');
    a.appendRow(['arquivo_id', 'nome', 'pasta', 'link', 'modificado', 'situacao', 'trechos', 'paginas', 'lidas', 'tentativas', 'indexado_em']);
    const t = ss.insertSheet('Trechos');
    t.appendRow(['arquivo_id', 'nome', 'pasta', 'link', 'parte', 'texto', 'busca']);
    const l = ss.insertSheet('Perguntas');
    l.appendRow(['quando', 'pergunta', 'resposta', 'fontes']);
  }
  return ss;
}

/* ====================== ÍNDICE (roda sozinho a cada 10 min) ====================== */
// Colunas da aba Arquivos:
// 1 arquivo_id | 2 nome | 3 pasta | 4 link | 5 modificado | 6 situacao | 7 trechos | 8 paginas | 9 lidas | 10 tentativas | 11 indexado_em

function indexar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const inicio = Date.now();
    const tempoOk = function () { return Date.now() - inicio < 4.5 * 60 * 1000; };
    const ss = planilha_();
    const shA = ss.getSheetByName('Arquivos'), shT = ss.getSheetByName('Trechos');
    const reg = {};
    const dadosA = shA.getDataRange().getValues();
    for (let i = 1; i < dadosA.length; i++) {
      const d = dadosA[i];
      reg[d[0]] = { linha: i + 1, mod: String(d[4]), situacao: String(d[5]), trechos: Number(d[6]) || 0,
        paginas: Number(d[7]) || 0, lidas: Number(d[8]) || 0, tentativas: Number(d[9]) || 0 };
    }

    const fila = [];
    CFG.PASTAS.forEach(function (p) { listar_(DriveApp.getFolderById(p.id), p.nome, fila); });

    for (let k = 0; k < fila.length && tempoOk(); k++) {
      const f = fila[k], arq = f.arq, id = arq.getId();
      const mod = String(arq.getLastUpdated().getTime());
      let r = reg[id];

      if (r && r.mod === mod) {
        if (r.situacao === 'ok' || r.situacao === 'sem texto') continue;
        if (r.situacao.indexOf('erro') === 0 && r.tentativas >= 3) continue;
      }
      if (r && r.mod !== mod) { apagarTrechos_(shT, id); r = null; }
      if (!r) r = { linha: 0, mod: mod, situacao: '', trechos: 0, paginas: 0, lidas: 0, tentativas: 0 };

      const nome = arq.getName(), link = arq.getUrl();
      const gravar = function (textos, rotulos) {
        if (!textos.length) return;
        const linhas = textos.map(function (t, i) {
          return [id, nome, f.pasta, link, rotulos[i], t, normal_(nome + ' ' + f.pasta + ' ' + t)];
        });
        shT.getRange(shT.getLastRow() + 1, 1, linhas.length, 7).setValues(linhas);
        r.trechos += linhas.length;
      };

      try {
        if (arq.getMimeType() === TIPOS.pdf && pdfGrande_(arq, r)) {
          // PDF grande: a IA lê por faixas de páginas, e continua na próxima rodada se faltar tempo
          const fileUri = geminiUpload_(arq.getBlob());
          if (!r.paginas) r.paginas = contarPaginas_(arq.getBlob(), fileUri);
          while (r.lidas < r.paginas && tempoOk()) {
            const de = r.lidas + 1, ate = Math.min(r.lidas + CFG.PAGINAS_POR_LEITURA, r.paginas);
            const partes = partir_(geminiTranscrever_(fileUri, de, ate));
            gravar(partes, partes.map(function () { return 'págs. ' + de + '–' + ate; }));
            r.lidas = ate;
          }
          r.situacao = r.lidas >= r.paginas ? (r.trechos ? 'ok' : 'sem texto') : 'em andamento';
        } else {
          const partes = partir_(extrair_(arq));
          gravar(partes, partes.map(function (_, i) { return 'parte ' + (i + 1); }));
          r.situacao = partes.length ? 'ok' : 'sem texto';
        }
      } catch (e) {
        r.tentativas++;
        r.situacao = 'erro: ' + String(e.message).slice(0, 200);
      }

      const linha = [id, nome, f.pasta, link, mod, r.situacao, r.trechos, r.paginas, r.lidas, r.tentativas, new Date()];
      if (r.linha) shA.getRange(r.linha, 1, 1, 11).setValues([linha]);
      else { shA.appendRow(linha); r.linha = shA.getLastRow(); }
      reg[id] = r;
    }
  } finally {
    lock.releaseLock();
  }
}

function listar_(pasta, caminho, fila) {
  const fs = pasta.getFiles();
  while (fs.hasNext()) {
    const a = fs.next();
    const mt = a.getMimeType();
    if ([TIPOS.docs, TIPOS.sheet, TIPOS.pdf, TIPOS.docx, TIPOS.doc, TIPOS.txt, TIPOS.html].indexOf(mt) >= 0) {
      fila.push({ arq: a, pasta: caminho });
    }
  }
  const ps = pasta.getFolders();
  while (ps.hasNext()) {
    const p = ps.next();
    listar_(p, caminho + ' / ' + p.getName(), fila);
  }
}

function apagarTrechos_(sh, id) {
  const achados = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findAll();
  achados.map(function (r) { return r.getRow(); }).sort(function (a, b) { return b - a; })
    .forEach(function (l) { sh.deleteRow(l); });
}

// A conversão do Google só lê bem PDFs de até 10 páginas e 2 MB; acima disso a IA lê.
function pdfGrande_(arq, r) {
  if (r.paginas > 10 || r.lidas > 0) return true;
  if (arq.getSize() > 2 * 1024 * 1024) return true;
  const n = paginasPorContagem_(arq.getBlob());
  return n === 0 || n > 10;
}

function paginasPorContagem_(blob) {
  const s = blob.getDataAsString('ISO-8859-1');
  const m = s.match(/\/Type\s*\/Page(?!s)/g);
  return m ? m.length : 0;
}

function contarPaginas_(blob, fileUri) {
  const n = paginasPorContagem_(blob);
  if (n > 0) return n;
  const t = geminiArquivo_(fileUri, 'Quantas páginas tem este PDF? Responda só com o número.', 50);
  const v = parseInt(String(t).replace(/\D/g, ''), 10);
  if (!v) throw new Error('não consegui contar as páginas');
  return v;
}

function extrair_(arq) {
  const mt = arq.getMimeType(), id = arq.getId();
  if (mt === TIPOS.docs) return exportar_('https://docs.google.com/document/d/' + id + '/export?format=txt');
  if (mt === TIPOS.sheet) return exportar_('https://docs.google.com/spreadsheets/d/' + id + '/export?format=csv');
  if (mt === TIPOS.txt) return arq.getBlob().getDataAsString();
  if (mt === TIPOS.html) {
    return arq.getBlob().getDataAsString()
      .replace(/<style[\s\S]*?<\/style>|<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<br\s*\/?>|<\/p>|<\/div>|<\/tr>/gi, '\n')
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  }
  // DOCX, DOC e PDF pequeno: cópia temporária em Google Docs, lê e apaga
  const tmp = Drive.Files.copy({ name: 'tmp_consulta_' + id, mimeType: TIPOS.docs }, id, { ocrLanguage: 'pt' });
  try {
    return exportar_('https://docs.google.com/document/d/' + tmp.id + '/export?format=txt');
  } finally {
    try { Drive.Files.remove(tmp.id); } catch (e) {}
  }
}

function exportar_(url) {
  const r = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) throw new Error('não consegui ler (HTTP ' + r.getResponseCode() + ')');
  return r.getContentText();
}

function partir_(t) {
  t = String(t || '').replace(/\r/g, '').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
  const out = [];
  let i = 0;
  while (i < t.length) {
    let fim = Math.min(i + CFG.TAM_TRECHO, t.length);
    if (fim < t.length) {
      const q = t.lastIndexOf('\n', fim);
      if (q > i + CFG.TAM_TRECHO * 0.6) fim = q;
    }
    out.push(t.slice(i, fim));
    i = fim;
  }
  return out;
}

function normal_(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}

/* ---------- IA lendo PDF grande ---------- */

function chave_() {
  const key = P.getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Falta a chave GEMINI_API_KEY nas Propriedades do script.');
  return key;
}

function geminiUpload_(blob) {
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files?key=' + chave_(), {
    method: 'post',
    contentType: 'application/pdf',
    headers: { 'X-Goog-Upload-Protocol': 'raw' },
    payload: blob.getBytes(),
    muteHttpExceptions: true
  });
  const j = JSON.parse(r.getContentText());
  if (r.getResponseCode() !== 200 || !j.file) throw new Error('envio do PDF para a IA falhou: ' + ((j.error && j.error.message) || r.getResponseCode()));
  let f = j.file;
  for (let i = 0; i < 20 && f.state === 'PROCESSING'; i++) {
    Utilities.sleep(3000);
    f = JSON.parse(UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + f.name + '?key=' + chave_()).getContentText());
  }
  if (f.state && f.state !== 'ACTIVE') throw new Error('a IA não conseguiu abrir o PDF');
  return f.uri;
}

function geminiTranscrever_(fileUri, de, ate) {
  return geminiArquivo_(fileUri,
    'Transcreva fielmente o texto das páginas ' + de + ' a ' + ate + ' deste PDF, na ordem. ' +
    'Antes do texto de cada página escreva a linha "=== Página N ===". ' +
    'Tabelas: uma linha por linha da tabela, colunas separadas por " | ". ' +
    'Não resuma, não comente, não traduza. Se uma página não tiver texto, escreva "(sem texto)".', 65000);
}

function geminiArquivo_(fileUri, instrucao, maxTokens) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + CFG.MODELO_LEITURA + ':generateContent?key=' + chave_();
  const r = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ role: 'user', parts: [{ file_data: { mime_type: 'application/pdf', file_uri: fileUri } }, { text: instrucao }] }],
      generationConfig: { temperature: 0, maxOutputTokens: maxTokens, thinkingConfig: { thinkingBudget: 0 } }
    })
  });
  const j = JSON.parse(r.getContentText());
  if (r.getResponseCode() !== 200) throw new Error('leitura pela IA falhou: ' + ((j.error && j.error.message) || r.getResponseCode()));
  const c = j.candidates && j.candidates[0];
  return c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
}

/* ====================== GAOCG: dados de pagamento (a cada 6 horas) ====================== */
// Lê a API de consulta externa do GAOCG (só leitura) e guarda um resumo por unidade na aba TrechosGAOCG.
// A chave fica em Propriedades do script: GAOCG_CHAVE.

function sincronizarGaocg() {
  const chave = P.getProperty('GAOCG_CHAVE');
  if (!chave) throw new Error('Falta a chave GAOCG_CHAVE nas Propriedades do script.');
  const unidades = gaocg_('api_unidades', chave);
  const sofs = gaocg_('api_sof', chave);
  const nes = gaocg_('api_notasEmpenho', chave);
  const recibos = gaocg_('api_recibos', chave);

  const nomeDe = {};
  unidades.forEach(function (u) { nomeDe[u.id] = u.nome; });
  const textos = []; // { id, nome, texto }
  const add = function (id, nome, linhas) { if (linhas.length) textos.push({ id: id, nome: nome, texto: linhas.join('\n') }); };

  // 1) cadastro da unidade e termos aditivos
  unidades.forEach(function (u) {
    const l = ['Cadastro no GAOCG da unidade ' + u.nome + ' (' + v_(u.tipo) + ')',
      'OSS: ' + v_(u.oss) + ' | CNPJ: ' + v_(u.cnpj),
      'Contrato de Gestão nº ' + v_(u.contrato_gestao) + ' | situação: ' + v_(u.situacao_contrato) +
        ' | vigência: ' + data_(u.data_inicial_instrumento) + ' a ' + data_(u.data_final_instrumento),
      'Valor do contrato de gestão: ' + rs_(u.valor_contrato_gestao) + ' | valor SUS: ' + rs_(u.valor_contrato_gestao_sus),
      'Repasse mensal total (contrato + SUS + termos aditivos): ' + rs_(u.parcela_mensal_total) +
        ' | repasse mensal regular (sem aditivos sazonais): ' + rs_(u.parcela_mensal_regular),
      'Unidade ativa: ' + (u.ativo === false || u.ativo === 'false' ? 'não' : 'sim')];
    (u.tas || []).forEach(function (t) {
      l.push('Termo aditivo nº ' + v_(t.numero_ta) + ' ao Contrato de Gestão ' + v_(u.contrato_gestao) + ': ' + v_(t.objeto_ta) +
        ' | valor ' + rs_(t.valor_ta) + ' | pagamento ' + v_(t.tipo_pagamento) + ' | vencimento ' + data_(t.data_vencimento));
    });
    add('gaocg:unidade:' + u.id, 'GAOCG – Cadastro e termos aditivos – ' + u.nome, l);
  });

  // 2) SOF (Solicitação Orçamentária e Financeira) por unidade
  agrupar_(sofs, 'unidade_id').forEach(function (g) {
    const nome = nomeDe[g.chave] || g.chave;
    add('gaocg:sof:' + g.chave, 'GAOCG – SOF (solicitações orçamentárias) – ' + nome, g.itens.map(function (x) {
      return 'SOF nº ' + v_(x.sof_numero) + ' da unidade ' + nome + ' (processo SEI ' + v_(x.sei) + '): ' + v_(x.objeto) +
        ' | tipo ' + v_(x.tipo) + ' | período ' + data_(x.periodo_inicio) + ' a ' + data_(x.periodo_fim) +
        ' | andamento atual: ' + v_(x.andamento) + ' (desde ' + data_(x.data_ultima_alteracao_andamento) + ')' +
        (x.ta ? ' | termo aditivo ' + x.ta : '') + (x.dea ? ' | DEA (despesa de exercício anterior): ' + x.dea : '') +
        ' | nota de empenho emitida: ' + (x.possui_ne ? 'sim ' + (x.notas_empenho_numeros || []).join(', ') : 'não') +
        (x.observacao ? ' | observação: ' + x.observacao : '');
    }));
  });

  // 3) Notas de empenho por unidade
  agrupar_(nes, 'sof_unidade_id').forEach(function (g) {
    const nome = (g.itens[0] && g.itens[0].unidade_nome) || nomeDe[g.chave] || g.chave;
    add('gaocg:ne:' + g.chave, 'GAOCG – Notas de empenho – ' + nome, g.itens.map(function (x) {
      return 'Nota de empenho nº ' + v_(x.numero_ne) + ' (' + v_(x.ano) + ') da unidade ' + nome + ', do SOF nº ' + v_(x.sof_numero) +
        ' (processo SEI ' + v_(x.sof_sei) + '): ' + v_(x.objeto || x.sof_objeto) + ' | fonte ' + v_(x.fonte) +
        ' | valor empenhado ' + rs_(x.valor_atual) + ' | liquidado ' + rs_(x.valor_liquidado) + ' | saldo ' + rs_(x.saldo_atual) +
        (x.alerta ? ' | ALERTA: saldo abaixo da parcela mensal' : '');
    }));
  });

  // 4) Recibos (pagamentos) por unidade e ano
  const porUnidAno = {};
  recibos.forEach(function (x) {
    const ano = String(x.competencia || '').slice(0, 4) || 'sem ano';
    const k = x.unidade_id + '|' + ano;
    (porUnidAno[k] = porUnidAno[k] || []).push(x);
  });
  Object.keys(porUnidAno).forEach(function (k) {
    const p = k.split('|'), nome = nomeDe[p[0]] || p[0];
    add('gaocg:recibo:' + k, 'GAOCG – Recibos e pagamentos ' + p[1] + ' – ' + nome, porUnidAno[k].map(function (x) {
      return 'Recibo da unidade ' + nome + ', competência ' + comp_(x.competencia) + ': ' + v_(x.objeto) + ' | parcela ' + v_(x.parcela_contratual) +
        ' | fonte ' + v_(x.fonte) + ' | nota de empenho ' + v_(x.nota_empenho) + ' | valor liquidado ' + rs_(x.valor_liquidado) +
        ' | valor pago ' + rs_(x.valor_pago) + ' | situação ' + v_(x.status) +
        (x.numero_processo ? ' | processo SEI ' + x.numero_processo : '') +
        (x.alerta_divergencia_valores ? ' | ATENÇÃO: valor pago diferente do liquidado' : '') +
        (x.parcela_dividida_grupo_id ? ' | parcela dividida entre fontes (não somar em duplicidade)' : '');
    }));
  });

  // grava tudo de novo na aba TrechosGAOCG
  const ss = planilha_();
  let sh = ss.getSheetByName('TrechosGAOCG');
  if (!sh) sh = ss.insertSheet('TrechosGAOCG');
  sh.clearContents();
  sh.appendRow(['arquivo_id', 'nome', 'pasta', 'link', 'parte', 'texto', 'busca']);
  const linhas = [];
  textos.forEach(function (t) {
    partir_(t.texto).forEach(function (pedaco, i) {
      const cab = t.nome + ' (dados de ' + Utilities.formatDate(new Date(), 'America/Recife', 'dd/MM/yyyy HH:mm') + ')\n';
      linhas.push([t.id, t.nome, 'GAOCG (pagamentos)', CFG.GAOCG_LINK, 'parte ' + (i + 1), cab + pedaco, normal_(t.nome + ' ' + pedaco)]);
    });
  });
  if (linhas.length) sh.getRange(2, 1, linhas.length, 7).setValues(linhas);
  P.setProperty('GAOCG_ATUALIZADO', new Date().toISOString());
  return linhas.length;
}

// Rode esta função no editor para conferir se a chave do GAOCG funciona (resultado em Execuções/Registro)
function testarGaocg() {
  const chave = P.getProperty('GAOCG_CHAVE');
  ['api_unidades', 'api_sof', 'api_notasEmpenho', 'api_recibos'].forEach(function (a) {
    Logger.log(a + ': ' + gaocg_(a, chave).length + ' registros');
  });
  Logger.log('Trechos gravados no Direx: ' + sincronizarGaocg());
}

function gaocg_(acao, chave) {
  const url = CFG.GAOCG_URL + '?action=' + acao + '&chave=' + encodeURIComponent(chave) + '&pageSize=100000';
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  let j;
  try { j = JSON.parse(r.getContentText()); } catch (e) { throw new Error('GAOCG ' + acao + ': resposta inválida (HTTP ' + r.getResponseCode() + ')'); }
  if (!j.ok) throw new Error('GAOCG ' + acao + ': ' + j.error);
  return (j.data && j.data.items) || [];
}

function agrupar_(lista, campo) {
  const m = {};
  lista.forEach(function (x) { const k = String(x[campo] || 'sem unidade'); (m[k] = m[k] || []).push(x); });
  return Object.keys(m).map(function (k) { return { chave: k, itens: m[k] }; });
}

function v_(x) { return (x === null || x === undefined || x === '') ? 'não informado' : String(x); }

function rs_(n) {
  if (n === null || n === undefined || n === '' || isNaN(Number(n))) return 'não informado';
  const p = Number(n).toFixed(2).split('.');
  return 'R$ ' + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + p[1];
}

function comp_(x) {
  const m = String(x || '').match(/^(\d{4})-(\d{2})/);
  return m ? m[2] + '/' + m[1] : v_(x);
}

function data_(x) {
  if (!x) return 'não informada';
  const m = String(x).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[3] + '/' + m[2] + '/' + m[1] : String(x);
}

/* ====================== PERGUNTA ====================== */

function entrar(pin) {
  checarPin_(pin);
  return true;
}

function checarPin_(pin) {
  if (String(pin || '') !== String(P.getProperty('PIN') || '')) throw new Error('Código de acesso incorreto.');
}

function termos_(pergunta) {
  const vistos = {};
  return normal_(pergunta).replace(/[^a-z0-9\/\.\-\s]/g, ' ').split(/\s+/)
    .map(function (w) { return w.replace(/^[\.\-\/]+|[\.\-\/]+$/g, ''); })
    .filter(function (w) {
      if (w.length < 3 || PARADAS.indexOf(w) >= 0 || vistos[w]) return false;
      vistos[w] = 1;
      return true;
    })
    .slice(0, 10);
}

function perguntar(pin, pergunta) {
  checarPin_(pin);
  pergunta = String(pergunta || '').trim().slice(0, 1000);
  if (!pergunta) throw new Error('Escreva a pergunta.');
  let termos = termos_(pergunta);
  if (!termos.length) throw new Error('Pergunta muito curta. Inclua, por exemplo, o nome da unidade e o assunto.');
  try { termos = termos.concat(termos_(expandir_(pergunta).join(' '))).filter(function (t, i, a) { return a.indexOf(t) === i; }).slice(0, 18); } catch (e) {}

  // procura nos documentos (aba Trechos) e nos dados de pagamento do GAOCG (aba TrechosGAOCG)
  const ss = planilha_();
  const abas = ['Trechos', 'TrechosGAOCG'].map(function (n) { return ss.getSheetByName(n); })
    .filter(function (sh) { return sh && sh.getLastRow() > 1; });
  if (!abas.length) throw new Error('O índice ainda está sendo montado. Tente de novo em alguns minutos.');
  let total = 0;
  abas.forEach(function (sh) { total += sh.getLastRow() - 1; });

  // pontua cada trecho: palavras raras valem mais
  const placar = {};
  termos.forEach(function (t) {
    const porAba = abas.map(function (sh) {
      return sh.getRange(2, 7, sh.getLastRow() - 1, 1).createTextFinder(t).matchCase(false).findAll();
    });
    const qtd = porAba.reduce(function (a, x) { return a + x.length; }, 0);
    if (!qtd) return;
    const peso = Math.log(1 + total / qtd);
    porAba.forEach(function (achados, k) {
      const vistos = {};
      achados.forEach(function (r) {
        const chave = k + ':' + r.getRow();
        if (vistos[chave]) return;
        vistos[chave] = 1;
        placar[chave] = (placar[chave] || 0) + peso;
      });
    });
  });
  const linhas = Object.keys(placar).sort(function (a, b) { return placar[b] - placar[a]; }).slice(0, CFG.MAX_TRECHOS);

  const quando = Utilities.formatDate(new Date(), 'America/Recife', 'dd/MM/yyyy HH:mm');
  if (!linhas.length) {
    return { pergunta: pergunta, quando: quando, fontes: [],
      resposta: 'Não encontrei nada sobre isso nos documentos consultados (leis, decretos, contratos de gestão, termos aditivos, pareceres da CTAI e dados de pagamento do GAOCG).' };
  }

  const trechos = linhas.map(function (chave, i) {
    const p = chave.split(':');
    const v = abas[Number(p[0])].getRange(Number(p[1]), 1, 1, 6).getValues()[0];
    return { n: i + 1, nome: v[1], pasta: v[2], link: v[3], parte: v[4], texto: v[5] };
  });

  const resposta = gemini_(prompt_(pergunta, trechos));
  const usados = {};
  (resposta.match(/\[(\d+)\]/g) || []).forEach(function (x) { usados[Number(x.replace(/\D/g, ''))] = 1; });
  const fontes = trechos.filter(function (t) { return usados[t.n]; })
    .map(function (t) { return { n: t.n, nome: t.nome, pasta: t.pasta, link: t.link, parte: t.parte }; });

  try {
    planilha_().getSheetByName('Perguntas').appendRow([new Date(), pergunta, resposta,
      fontes.map(function (f) { return '[' + f.n + '] ' + f.nome; }).join('\n')]);
  } catch (e) {}

  return { pergunta: pergunta, quando: quando, resposta: resposta, fontes: fontes };
}

// Pede à IA palavras-chave extras: sinônimos, siglas e nomes completos das unidades
function expandir_(pergunta) {
  const t = gemini_('Você ajuda a buscar documentos de contratos de gestão de saúde da SES-PE (hospitais, UPA, UPAE, OSS, pareceres CTAI, termos aditivos, leis). ' +
    'Para a pergunta abaixo, liste até 10 palavras-chave curtas (1 a 3 palavras cada) que provavelmente aparecem nos documentos que a respondem: ' +
    'sinônimos (ex.: reforma, requalificação, obra, adequação), sigla e nome completo da unidade (ex.: HMV e Mestre Vitalino), nome da OSS se souber. ' +
    'Responda só com as palavras separadas por ponto e vírgula, sem explicação.\n\nPergunta: ' + pergunta);
  return t.split(/[;\n]/).map(function (x) { return x.trim(); }).filter(String).slice(0, 10);
}

function prompt_(pergunta, trechos) {
  const blocos = trechos.map(function (t) {
    return '[' + t.n + '] Documento: ' + t.nome + ' | Pasta: ' + t.pasta + ' | ' + t.parte + '\n' + t.texto;
  }).join('\n\n-----\n\n');
  return [
    'Você é o assistente de consulta da Diretoria Geral de Monitoramento dos Contratos de Gestão (DGMCG/SES-PE).',
    'Responda à pergunta da diretora usando SOMENTE os trechos abaixo.',
    'Regras:',
    '- Escreva em português claro e direto, para leitura rápida no celular. Comece pela resposta.',
    '- Depois de cada informação, indique de qual trecho ela veio, assim: [3].',
    '- Sempre diga a que se refere cada número: unidade de saúde, número do contrato, tipo de documento (parecer CTAI, termo aditivo, lei, decreto). Nunca deixe um número SEI ou de documento solto.',
    '- Valores em reais como estão no documento. Datas no formato dd/mm/aaaa.',
    '- Se os trechos não trazem a resposta, ou trazem só parte, diga isso claramente e diga o que faltou. Não invente nada.',
    '- Sem tabelas. Pode usar listas curtas com "-" e negrito com **texto**.',
    '- Trechos da pasta "GAOCG (pagamentos)" mostram o que o Estado empenhou e pagou à OSS (SOF, notas de empenho, recibos) e o cadastro do contrato. Eles não mostram em que a OSS gastou o dinheiro. Deixe isso claro quando a pergunta for sobre gastos, obras ou compras da OSS.',
    '',
    'PERGUNTA: ' + pergunta,
    '',
    'TRECHOS:',
    blocos
  ].join('\n');
}

function gemini_(prompt) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + CFG.MODELO + ':generateContent?key=' + chave_();
  const r = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ role: 'user', parts: [{ text: prompt }] }],
      generationConfig: { temperature: 0.2, maxOutputTokens: 4096 }
    })
  });
  const j = JSON.parse(r.getContentText());
  if (r.getResponseCode() !== 200) throw new Error('Erro da IA: ' + ((j.error && j.error.message) || r.getResponseCode()));
  const c = j.candidates && j.candidates[0];
  const txt = c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
  if (!txt.trim()) throw new Error('A IA não devolveu resposta. Tente reformular a pergunta.');
  return txt.trim();
}

/* ====================== PDF ====================== */

function gerarPdf(pin, d) {
  checarPin_(pin);
  const esc = function (s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  let corpo = '', lista = false;
  esc(d.resposta).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').split(/\n/).forEach(function (l) {
    if (/^\s*[-•]\s+/.test(l)) {
      if (!lista) { corpo += '<ul>'; lista = true; }
      corpo += '<li>' + l.replace(/^\s*[-•]\s+/, '') + '</li>';
    } else {
      if (lista) { corpo += '</ul>'; lista = false; }
      if (l.trim()) corpo += '<p>' + l + '</p>';
    }
  });
  if (lista) corpo += '</ul>';
  const fontes = (d.fontes || []).map(function (f) {
    return '<li>[' + f.n + '] ' + esc(f.nome) + ' — ' + esc(f.pasta) + ' (' + esc(f.parte) + ')<br><span class="u">' + esc(f.link) + '</span></li>';
  }).join('');
  const html = '<html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:11pt;color:#1a1a1a;margin:28px}' +
    'h1{font-size:15pt;margin:0 0 4px}.m{color:#666;font-size:9pt;margin-bottom:16px}' +
    '.q{background:#f2f4f7;padding:10px 12px;border-left:4px solid #1f4e79;margin-bottom:14px}' +
    'h2{font-size:12pt;margin:18px 0 6px;color:#1f4e79}p{margin:0 0 8px;line-height:1.45}' +
    'ul{margin:0 0 8px 18px;padding:0}li{margin-bottom:5px;line-height:1.4}.u{color:#666;font-size:8pt}' +
    '.r{margin-top:24px;color:#888;font-size:8pt;border-top:1px solid #ddd;padding-top:6px}</style></head><body>' +
    '<h1>Direx — Consulta da Diretoria · DGMCG/SES-PE</h1><div class="m">Gerado em ' + esc(d.quando) + '</div>' +
    '<div class="q"><b>Pergunta:</b> ' + esc(d.pergunta) + '</div>' +
    '<h2>Resposta</h2>' + corpo +
    (fontes ? '<h2>Documentos consultados</h2><ul>' + fontes + '</ul>' : '') +
    '<div class="r">Resposta montada por IA a partir dos documentos do Drive (leis, decretos, contratos de gestão, termos aditivos e pareceres da CTAI) e dos dados de pagamento do GAOCG. Confira nas fontes antes de usar em decisão formal. Desenvolvido por Cleuton Vieira.</div>' +
    '</body></html>';

  const nome = 'Direx - ' + d.quando.replace(/[\/:]/g, '-') + '.pdf';
  const pdf = Utilities.newBlob(html, 'text/html', 'r.html').getAs('application/pdf').setName(nome);
  const arq = pastaPdfs_().createFile(pdf);
  arq.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { nome: nome, url: arq.getUrl(), base64: Utilities.base64Encode(pdf.getBytes()) };
}

function pastaPdfs_() {
  const id = P.getProperty('PASTA_PDFS_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const p = DriveApp.createFolder(CFG.PASTA_PDFS);
  P.setProperty('PASTA_PDFS_ID', p.getId());
  return p;
}
