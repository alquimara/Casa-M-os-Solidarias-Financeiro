const SPREADSHEET_ID = '1Pf1Mf2BLiA7Uc9rALOJepeui8NL688hctGeynKzRTDk';
const SHEET_LANC = 'Lançamentos';
const SHEET_MENS = 'Mensalistas';
const SHEET_MPAG = 'MesesPagos';

function formatarMesAno(val) {
  if (!val) return '';
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, '0');
    return `${y}-${m}`;
  }
  return String(val);
}

function formatarAno(val) {
  if (!val) return 0;
  if (val instanceof Date) return val.getFullYear();
  return parseInt(val) || 0;
}

function criarResposta(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Casa Solidária')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  let result;
  try {
    if (action === 'getLancamentos')      result = getLancamentos();
    else if (action === 'getMensalistas') result = getMensalistas();
    else if (action === 'getMesesPagos')  result = getMesesPagos();
    else result = { ok: false, erro: 'Ação desconhecida' };
  } catch(err) {
    result = { ok: false, erro: err.message };
  }
  return criarResposta(result);
}

function doPost(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    if (action === 'addLancamento')      result = addLancamento(body.params);
    else if (action === 'delLancamento') result = delLancamento(body.params);
    else if (action === 'addMensalista') result = addMensalista(body.params);
    else if (action === 'delMensalista') result = delMensalista(body.params);
    else if (action === 'toggleMes')     result = toggleMes(body.params);
    else result = { ok: false, erro: 'Ação desconhecida' };
  } catch(err) {
    result = { ok: false, erro: err.message };
  }
  return criarResposta(result);
}

function inicializar() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_LANC);
  if (!sh) { sh = ss.insertSheet(SHEET_LANC); sh.appendRow(['id','tipo','nome','mesano','valor','obs']); }
  let sm = ss.getSheetByName(SHEET_MENS);
  if (!sm) { sm = ss.insertSheet(SHEET_MENS); sm.appendRow(['id','nome','tipo','valor','ano']); }
  let sp = ss.getSheetByName(SHEET_MPAG);
  if (!sp) { sp = ss.insertSheet(SHEET_MPAG); sp.appendRow(['mensalistaId','mesIdx']); }
  return { ok: true };
}

function getLancamentos() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_LANC);
  if (!sh) return { ok: true, dados: [] };
  const rows = sh.getDataRange().getValues();
  const dados = rows.slice(1).map(r => ({
    id: String(r[0]), tipo: String(r[1]), nome: String(r[2]),
    mesano: formatarMesAno(r[3]), valor: parseFloat(r[4]) || 0, obs: String(r[5] || '')
  }));
  return { ok: true, dados };
}

function addLancamento(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_LANC);
  if (!sh) { inicializar(); sh = ss.getSheetByName(SHEET_LANC); }
  if (p.tipo === 'doacao') {
    const rows = sh.getDataRange().getValues();
    const dup = rows.slice(1).find(r =>
      r[1] === 'doacao' &&
      String(r[2]).toLowerCase() === p.nome.toLowerCase() &&
      formatarMesAno(r[3]) === p.mesano
    );
    if (dup) return { ok: false, erro: `"${p.nome}" já tem doação em ${p.mesano}.` };
  }
  const id = String(Date.now());
  sh.appendRow([id, p.tipo, p.nome, p.mesano, p.valor, p.obs || '']);
  return { ok: true, id };
}

function delLancamento(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_LANC);
  if (!sh) return { ok: false, erro: 'Aba não encontrada' };
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.id)) { sh.deleteRow(i + 1); return { ok: true }; }
  }
  return { ok: false, erro: 'Não encontrado' };
}

function getMensalistas() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_MENS);
  if (!sh) return { ok: true, dados: [] };
  const rows = sh.getDataRange().getValues();
  const dados = rows.slice(1).map(r => ({
    id: String(r[0]), nome: String(r[1]), tipo: String(r[2]),
    valor: parseFloat(r[3]) || 0, ano: formatarAno(r[4])
  }));
  return { ok: true, dados };
}

function addMensalista(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_MENS);
  if (!sh) { inicializar(); sh = ss.getSheetByName(SHEET_MENS); }
  const rows = sh.getDataRange().getValues();
  const dup = rows.slice(1).find(r =>
    String(r[1]).toLowerCase() === p.nome.toLowerCase() &&
    formatarAno(r[4]) === parseInt(p.ano)
  );
  if (dup) return { ok: false, erro: `"${p.nome}" já cadastrado em ${p.ano}.` };
  const id = String(Date.now());
  sh.appendRow([id, p.nome, p.tipo, p.valor || 0, p.ano]);
  return { ok: true, id };
}

function delMensalista(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_MENS);
  const sp = ss.getSheetByName(SHEET_MPAG);
  if (!sh) return { ok: false, erro: 'Aba não encontrada' };
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.id)) { sh.deleteRow(i + 1); break; }
  }
  if (sp) {
    const pRows = sp.getDataRange().getValues();
    for (let i = pRows.length - 1; i >= 1; i--) {
      if (String(pRows[i][0]) === String(p.id)) sp.deleteRow(i + 1);
    }
  }
  return { ok: true };
}

function getMesesPagos() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_MPAG);
  if (!sh) return { ok: true, dados: [] };
  const rows = sh.getDataRange().getValues();
  const dados = rows.slice(1).map(r => ({
    mensalistaId: String(r[0]), mesIdx: parseInt(r[1])
  }));
  return { ok: true, dados };
}

function toggleMes(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sp = ss.getSheetByName(SHEET_MPAG);
  if (!sp) { inicializar(); sp = ss.getSheetByName(SHEET_MPAG); }
  const rows = sp.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.id) && parseInt(rows[i][1]) === parseInt(p.mesIdx)) {
      sp.deleteRow(i + 1);
      return { ok: true, acao: 'removido' };
    }
  }
  sp.appendRow([String(p.id), parseInt(p.mesIdx)]);
  return { ok: true, acao: 'adicionado' };
}
