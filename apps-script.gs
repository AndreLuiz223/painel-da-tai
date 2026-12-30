/**
 * Painel da Tai - servidor de sincronização
 * Só responde a quem envia o código de acesso (aba "acesso" desta planilha).
 * @OnlyCurrentDoc
 */
const ABA = 'dados', ABA_ACESSO = 'acesso';
const SITE = 'https://andreluiz223.github.io/painel-da-tai/';

/** Rode uma vez. Cria as abas e o código de acesso. */
function instalar() {
  aba_();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('CODIGO')) p.setProperty('CODIGO', novoCodigo_());
  mostrarCodigo_();
}

/** Rode só se o código vazar: os aparelhos precisarão do código novo. */
function trocarCodigo() {
  PropertiesService.getScriptProperties().setProperty('CODIGO', novoCodigo_());
  mostrarCodigo_();
}

function novoCodigo_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 24).match(/.{4}/g).join('-');
}

function mostrarCodigo_() {
  const c = PropertiesService.getScriptProperties().getProperty('CODIGO');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName(ABA_ACESSO) || ss.insertSheet(ABA_ACESSO);
  s.getRange(1, 1, 4, 2).setNumberFormat('@').setValues([
    ['Código de acesso', c],
    ['Link que já entra conectado', SITE + '#acesso=' + c],
    ['Site', SITE],
    ['Atenção', 'Quem tiver o código vê e altera todo o painel. Não compartilhe esta planilha.']]);
  s.setColumnWidth(1, 220).setColumnWidth(2, 620);
}

function aba_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(ABA);
  if (!s) {
    s = ss.insertSheet(ABA);
    s.getRange(1, 1, s.getMaxRows(), 4).setNumberFormat('@');
    s.getRange(1, 1, 1, 4).setValues([['item', 'conteudo', 'rev', 'alterado']]);
    s.setFrozenRows(1);
  }
  return s;
}

function doGet() { return json_({ ok: true, app: 'painel-tai' }); }

/** Recebe {codigo, desde, itens:[[item, conteudo|null, alterado]]} e devolve o que mudou depois de "desde". */
function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (x) { return json_({ erro: 'pedido' }); }
  const codigo = PropertiesService.getScriptProperties().getProperty('CODIGO');
  if (!codigo || !p || String(p.codigo) !== codigo) return json_({ erro: 'codigo' });
  const itens = Array.isArray(p.itens) ? p.itens : [];
  if (!itens.every(i => Array.isArray(i) && /^[a-z]+\/[\w-]{1,40}$/.test(i[0]) &&
      (i[1] === null || typeof i[1] === 'string' && i[1].length < 49000) && i[2] > 0)) return json_({ erro: 'itens' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ erro: 'ocupado' });
  try {
    const s = aba_(), n = s.getLastRow() - 1;
    const linhas = n > 0 ? s.getRange(2, 1, n, 4).getValues().map(l => l.map(String)) : [];
    const onde = {};
    let rev = 0;
    linhas.forEach((l, i) => { onde[l[0]] = i; rev = Math.max(rev, +l[2] || 0); });
    const recusados = {}, novos = linhas.length;
    itens.forEach(([k, v, t]) => {
      const i = onde[k];
      if (i !== undefined && +linhas[i][3] > t) { recusados[k] = 1; return; }
      const l = [k, v === null ? '' : v, String(++rev), String(t)];
      if (i === undefined) { onde[k] = linhas.length; linhas.push(l); }
      else { linhas[i] = l; if (i < novos) s.getRange(i + 2, 1, 1, 4).setNumberFormat('@').setValues([l]); }
    });
    if (linhas.length > novos) {
      if (s.getMaxRows() < linhas.length + 1) s.insertRowsAfter(s.getMaxRows(), linhas.length + 1 - s.getMaxRows());
      s.getRange(novos + 2, 1, linhas.length - novos, 4).setNumberFormat('@').setValues(linhas.slice(novos));
    }
    SpreadsheetApp.flush();
    // se a planilha foi restaurada para uma versão antiga, manda tudo de novo
    const desde = +p.desde > rev ? 0 : +p.desde || 0;
    return json_({ ok: true, rev: rev, itens: linhas.filter(l => +l[2] > desde || recusados[l[0]]).map(l => [l[0], l[1] || null]) });
  } finally { lock.releaseLock(); }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
