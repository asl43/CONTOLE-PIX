/**
 * CONTROLE DE ENTRADA PIX — Backend Google Apps Script (vinculado à planilha)
 * Sincronização bidirecional: a última alteração vence (coluna atualizado_em).
 *
 * INSTALAÇÃO (ou ATUALIZAÇÃO: cole o código novo e rode "instalar" de novo para autorizar o Drive)
 * 1) Planilha > Extensões > Apps Script > cole este código.
 * 2) Troque o TOKEN por uma senha sua.
 * 3) Execute "instalar" uma vez (autorize). Cria abas, formatação, aba Resumo e gatilhos.
 * 4) Implantar > Gerenciar implantações > Editar > Nova versão (ou Nova implantação > App da Web)
 *    Executar como: Eu | Quem pode acessar: Qualquer pessoa
 * 5) No sistema, botão ☁️: cole a URL (/exec) e o TOKEN.
 *
 * EXCLUIR PELA PLANILHA: escreva "sim" na coluna "excluido" (não apague a linha).
 * HISTÓRICO: aba "Histórico" registra criações, alterações, exclusões e restaurações (app e planilha).
 * LEMBRETE: e-mail diário às 9h com recebimentos esperados ainda sem registro.
 * TAGS: coluna "tags" (separe por vírgula).
 * COMPROVANTES: ficam na pasta privada "Comprovantes Pix" do seu Drive (só você abre).
 */
const TOKEN = 'TROQUE-ESTA-SENHA';
const ABA = 'Entradas', CFG = 'Config', PASTA = 'Comprovantes Pix';
const COLS = ['id', 'data', 'hora', 'valor', 'remetente', 'origem', 'conta', 'descricao', 'atualizado_em', 'excluido', 'comprovante', 'tags'];
const CATS_PADRAO = ['Trabalho/serviço', 'Venda de produto', 'Aluguel', 'Empréstimo recebido', 'Transferência entre minhas contas', 'Presente/doação', 'Reembolso/ressarcimento', 'Outros'];
const DIAS_LIXEIRA = 90;
const HIST = 'Histórico';
const CAMPOS = [[1, 'date', 'data'], [2, 'time', 'hora'], [3, 'value', 'valor'], [4, 'sender', 'remetente'], [5, 'category', 'origem'], [6, 'account', 'conta'], [7, 'description', 'descrição'], [10, 'proof', 'comprovante'], [11, 'tags', 'tags']];

/* ---------- Instalação ---------- */
function instalar() {
  const { c } = preparar_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('aoEditar').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  ScriptApp.newTrigger('lembreteEsperados').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('limparExcluidos').timeBased().everyDays(1).atHour(3).create();
  ScriptApp.newTrigger('backupSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(4).create();
  DriveApp.getFoldersByName(PASTA).hasNext() || DriveApp.createFolder(PASTA);
  resumo_(cfg_(c, {}).cats || CATS_PADRAO);
  SpreadsheetApp.getActive().toast('Instalado! Agora faça a implantação como App da Web.', 'Pix', 8);
}

function preparar_() {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(ABA) || ss.insertSheet(ABA);
  s.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#123b65').setFontColor('#ffffff');
  s.setFrozenRows(1);
  s.getRange('B:C').setNumberFormat('@');
  s.getRange('D:D').setNumberFormat('R$ #,##0.00');
  s.getRange('I:I').setNumberFormat('0');
  const c = ss.getSheetByName(CFG) || ss.insertSheet(CFG);
  if (c.getLastRow() === 0) c.getRange(1, 1, 1, 2).setValues([['chave', 'valor']]);
  return { s, c };
}

/* ---------- Automação na planilha ---------- */
function aoEditar(e) {
  const r = e.range, s = r.getSheet();
  if (s.getName() !== ABA || r.getRow() < 2) return;
  if (r.getColumn() === 9 && r.getLastColumn() === 9) return;
  const now = Date.now();
  for (let i = r.getRow(); i <= r.getLastRow(); i++) {
    const idc = s.getRange(i, 1);
    const tem = s.getRange(i, 2, 1, 7).getValues()[0].some(v => v !== '');
    if (!idc.getValue() && tem) idc.setValue(Utilities.getUuid());
    if (idc.getValue()) s.getRange(i, 9).setValue(now);
  }
  if (r.getNumRows() === 1 && r.getNumColumns() === 1 && r.getColumn() !== 9) {
    const l = s.getRange(r.getRow(), 1, 1, COLS.length).getValues()[0];
    if (l[0]) logHist_([[new Date(), 'alterado', 'planilha', l[0], l[4], Number(l[3]) || 0, dataStr_(l[1]),
      COLS[r.getColumn() - 1] + ': ' + (e.oldValue === undefined ? '' : e.oldValue) + ' → ' + (e.value === undefined ? '' : e.value)]]);
  }
}

function limparExcluidos() {
  const { s } = preparar_(), n = s.getLastRow();
  if (n < 2) return;
  const lim = Date.now() - DIAS_LIXEIRA * 864e5;
  const v = s.getRange(2, 1, n - 1, COLS.length).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (excl_(v[i][9]) && Number(v[i][8]) < lim) s.deleteRow(i + 2);
  const h = histSheet_(), hn = h.getLastRow();
  if (hn > 5000) h.deleteRows(2, hn - 5000);
}

function backupSemanal() {
  const ss = SpreadsheetApp.getActive();
  DriveApp.getFileById(ss.getId()).makeCopy('Backup Pix ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'));
}

/* ---------- Aba Resumo (fórmulas automáticas) ---------- */
function resumo_(cats) {
  const ss = SpreadsheetApp.getActive(), r = ss.getSheetByName('Resumo') || ss.insertSheet('Resumo');
  r.clear();
  const R = c => 'Entradas!$' + c + '$2:$' + c + '$5000';
  const B = R('B'), D = R('D'), F = R('F'), J = R('J');
  r.getRange('A1').setValue('Ano:'); r.getRange('B1').setFormula('=YEAR(TODAY())'); r.getRange('C1').setValue('← pode digitar outro ano');
  r.getRange('A3:C3').setValues([['Mês', 'Total (R$)', 'Registros']]);
  const meses = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
  const linhas = meses.map((m, i) => {
    const k = 'LEFT(' + B + ',7)=$B$1&"-' + ('0' + (i + 1)).slice(-2) + '"';
    return [m, '=SUMPRODUCT((' + k + ')*(' + J + '<>"sim")*' + D + ')', '=SUMPRODUCT((' + k + ')*(' + J + '<>"sim"))'];
  });
  r.getRange(4, 1, 12, 3).setFormulas(linhas);
  r.getRange('A16:C16').setFormulas([['Total do ano', '=SUM(B4:B15)', '=SUM(C4:C15)']]).setFontWeight('bold');
  r.getRange('E3:G3').setValues([['Origem (ano)', 'Total (R$)', 'Registros']]);
  const o = cats.map((c, i) => {
    const k = '(LEFT(' + B + ',4)=$B$1&"")*(' + F + '=E' + (i + 4) + ')*(' + J + '<>"sim")';
    return [c, '=SUMPRODUCT(' + k + '*' + D + ')', '=SUMPRODUCT(' + k + ')'];
  });
  r.getRange(4, 5, o.length, 3).setFormulas(o);
  r.getRange('A3:C3').setFontWeight('bold').setBackground('#123b65').setFontColor('#fff');
  r.getRange('E3:G3').setFontWeight('bold').setBackground('#123b65').setFontColor('#fff');
  r.getRange('B4:B16').setNumberFormat('R$ #,##0.00'); r.getRange(4, 6, o.length, 1).setNumberFormat('R$ #,##0.00');
  r.setColumnWidth(1, 150); r.setColumnWidth(5, 260);
  dashboard_(cats.length);
}

/* ---------- Aba Dashboard (gráficos ligados ao Resumo) ---------- */
function dashboard_(nCats) {
  const ss = SpreadsheetApp.getActive(), r = ss.getSheetByName('Resumo');
  const d = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');
  d.getCharts().forEach(c => d.removeChart(c));
  d.getRange('A1').setValue('Dashboard — Entradas Pix').setFontSize(16).setFontWeight('bold');
  d.getRange('A2').setFormula('="Ano: "&Resumo!B1&"   |   Total: R$ "&ROUND(Resumo!B16,2)&"   |   Registros: "&Resumo!C16');
  d.insertChart(d.newChart().setChartType(Charts.ChartType.COLUMN).addRange(r.getRange('A3:B15')).setNumHeaders(1)
    .setPosition(4, 1, 0, 0).setOption('title', 'Total recebido por mês (R$)').setOption('legend', { position: 'none' })
    .setOption('width', 640).setOption('height', 320).build());
  d.insertChart(d.newChart().setChartType(Charts.ChartType.PIE).addRange(r.getRange(3, 5, nCats + 1, 2)).setNumHeaders(1)
    .setPosition(4, 10, 0, 0).setOption('title', 'Por origem (ano)').setOption('width', 520).setOption('height', 320).build());
  d.insertChart(d.newChart().setChartType(Charts.ChartType.COLUMN).addRange(r.getRange('A3:A15')).addRange(r.getRange('C3:C15')).setNumHeaders(1)
    .setPosition(22, 1, 0, 0).setOption('title', 'Registros por mês').setOption('legend', { position: 'none' })
    .setOption('width', 640).setOption('height', 280).build());
}

/* ---------- API Web ---------- */
function doGet(e) {
  const p = e.parameter || {};
  return p.action === 'hist' ? histOut_(p.token) : sync_({ token: p.token });
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, erro: 'JSON inválido' }); }
  return b.action === 'upload' ? upload_(b) : sync_(b);
}

function upload_(b) {
  if (b.token !== TOKEN) return out_({ ok: false, erro: 'Token inválido' });
  try {
    const it = DriveApp.getFoldersByName(PASTA), pasta = it.hasNext() ? it.next() : DriveApp.createFolder(PASTA);
    const blob = Utilities.newBlob(Utilities.base64Decode(b.data), b.mime || 'image/jpeg', b.name || ('pix_' + Date.now() + '.jpg'));
    return out_({ ok: true, url: pasta.createFile(blob).getUrl() });
  } catch (err) { return out_({ ok: false, erro: String(err) }); }
}

function sync_(b) {
  if (b.token !== TOKEN) return out_({ ok: false, erro: 'Token inválido' });
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { s, c } = preparar_();
    corrigirLinhas_(s);
    if (Array.isArray(b.entries) && b.entries.length) gravar_(s, b.entries);
    const cf = cfg_(c, b);
    if (cf.catsMudou || !SpreadsheetApp.getActive().getSheetByName('Resumo')) resumo_(cf.cats || CATS_PADRAO);
    const res = Object.assign({ ok: true, now: Date.now(), entries: ler_(s) }, cf);
    delete res.catsMudou;
    return out_(res);
  } catch (err) {
    return out_({ ok: false, erro: String(err) });
  } finally { lock.releaseLock(); }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- Auxiliares ---------- */
function excl_(v) { return ['sim', 'true', '1', 'x', 's'].indexOf(String(v).trim().toLowerCase()) >= 0; }
function dataStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const t = String(v).trim(), m = t.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return m ? m[3] + '-' + m[2] + '-' + m[1] : t;
}
function horaStr_(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm') : String(v).trim().slice(0, 5);
}

function corrigirLinhas_(s) {
  const n = s.getLastRow();
  if (n < 2) return;
  const r = s.getRange(2, 1, n - 1, COLS.length), v = r.getValues();
  let mudou = false;
  v.forEach(l => {
    const tem = l.slice(1, 8).some(x => x !== '');
    if (tem && !l[0]) { l[0] = Utilities.getUuid(); l[8] = Date.now(); mudou = true; }
    if (tem && !l[8]) { l[8] = Date.now(); mudou = true; }
  });
  if (mudou) r.setValues(v);
}

function ler_(s) {
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, COLS.length).getValues().filter(l => l[0]).map(l => ({
    id: String(l[0]), date: dataStr_(l[1]), time: horaStr_(l[2]), value: Number(l[3]) || 0,
    sender: String(l[4]), category: String(l[5]), account: String(l[6]), description: String(l[7]),
    u: Number(l[8]) || 0, x: excl_(l[9]), proof: String(l[10] || ''),
    tags: String(l[11] || '').split(',').map(t => t.trim()).filter(Boolean)
  }));
}

function gravar_(s, lista) {
  const n = s.getLastRow();
  const ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])) : [];
  const us = n > 1 ? s.getRange(2, 9, n - 1, 1).getValues().map(r => Number(r[0]) || 0) : [];
  const novos = [], logs = [];
  lista.forEach(e => {
    if (!e || !e.id) return;
    const tg = Array.isArray(e.tags) ? e.tags.join(', ') : String(e.tags || '');
    const E2 = Object.assign({}, e, { tags: tg });
    const linha = [e.id, e.date, e.time, Number(e.value) || 0, e.sender || '', e.category || '', e.account || '',
      e.description || '', Number(e.u) || Date.now(), e.x ? 'sim' : '', e.proof || '', tg];
    const i = ids.indexOf(String(e.id));
    if (i < 0) {
      novos.push(linha); ids.push(String(e.id)); us.push(linha[8]);
      logs.push([new Date(), e.x ? 'criado (já excluído)' : 'criado', 'app', e.id, e.sender || '', linha[3], e.date || '', '']);
    } else if (linha[8] >= us[i]) {
      const old = s.getRange(i + 2, 1, 1, COLS.length).getValues()[0];
      const dif = CAMPOS.map(c => {
        const a = c[1] === 'date' ? dataStr_(old[c[0]]) : c[1] === 'time' ? horaStr_(old[c[0]]) : c[1] === 'value' ? String(Number(old[c[0]]) || 0) : String(old[c[0]] || '').trim();
        const b = c[1] === 'value' ? String(Number(e.value) || 0) : String(E2[c[1]] || '').trim();
        return a === b ? null : c[2] + ': ' + a + ' → ' + b;
      }).filter(Boolean);
      const ex0 = excl_(old[9]), ex1 = !!e.x;
      s.getRange(i + 2, 1, 1, COLS.length).setValues([linha]); us[i] = linha[8];
      const acao = !ex0 && ex1 ? 'excluído' : ex0 && !ex1 ? 'restaurado' : dif.length ? 'alterado' : '';
      if (acao) logs.push([new Date(), acao, 'app', e.id, e.sender || '', linha[3], e.date || '', dif.join('; ')]);
    }
  });
  if (novos.length) s.getRange(s.getLastRow() + 1, 1, novos.length, COLS.length).setValues(novos);
  logHist_(logs);
}

// Configurações sincronizadas (cards e origens): a mais recente vence.
function cfg_(c, b) {
  const n = c.getLastRow(), m = {}, lin = {};
  if (n > 1) c.getRange(2, 1, n - 1, 2).getValues().forEach((r, i) => { m[r[0]] = r[1]; lin[r[0]] = i + 2; });
  const put = (k, v) => { if (lin[k]) c.getRange(lin[k], 2).setValue(v); else { c.appendRow([k, v]); lin[k] = c.getLastRow(); } };
  const out = {};
  ['cards', 'cats', 'tpls', 'goals', 'exps'].forEach(k => {
    let at = Number(m[k + 'At']) || 0, json = m[k] || '';
    if (Array.isArray(b[k]) && Number(b[k + 'At']) > at) {
      at = Number(b[k + 'At']); json = JSON.stringify(b[k]); put(k, json); put(k + 'At', at);
      if (k === 'cats') out.catsMudou = true;
    }
    let v = null; try { v = json ? JSON.parse(json) : null; } catch (e) {}
    out[k] = v; out[k + 'At'] = at;
  });
  return out;
}

/* ---------- Histórico de alterações ---------- */
function histSheet_() {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(HIST);
  if (!h) {
    h = ss.insertSheet(HIST);
    h.getRange(1, 1, 1, 8).setValues([['quando', 'ação', 'origem', 'id', 'remetente', 'valor', 'data', 'detalhe']])
      .setFontWeight('bold').setBackground('#123b65').setFontColor('#ffffff');
    h.setFrozenRows(1);
    h.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    h.getRange('G:G').setNumberFormat('@');
  }
  return h;
}

function logHist_(l) {
  if (!l.length) return;
  const h = histSheet_();
  h.getRange(h.getLastRow() + 1, 1, l.length, 8).setValues(l);
}

function histOut_(token) {
  if (token !== TOKEN) return out_({ ok: false, erro: 'Token inválido' });
  const h = histSheet_(), n = h.getLastRow(), tz = Session.getScriptTimeZone();
  const q = n < 2 ? [] : h.getRange(Math.max(2, n - 199), 1, Math.min(200, n - 1), 8).getValues().reverse().map(r => ({
    q: Utilities.formatDate(new Date(r[0]), tz, 'dd/MM/yyyy HH:mm'), a: r[1], o: r[2], s: r[4], v: Number(r[5]) || 0, d: dataStr_(r[6]), t: r[7]
  }));
  return out_({ ok: true, hist: q });
}

/* ---------- Lembrete diário por e-mail (recebimentos esperados) ---------- */
function casa_(x, e) {
  return x.sender ? e.sender.toLowerCase().indexOf(String(x.sender).toLowerCase()) >= 0 : Math.abs(e.value - x.value) < 0.005;
}

function lembreteEsperados() {
  const { s, c } = preparar_(), ex = cfg_(c, {}).exps || [];
  if (!ex.length) return;
  const hoje = new Date(), m = Utilities.formatDate(hoje, Session.getScriptTimeZone(), 'yyyy-MM');
  const ult = new Date(hoje.getFullYear(), hoje.getMonth() + 1, 0).getDate();
  const es = ler_(s).filter(e => !e.x && e.date.indexOf(m) === 0);
  const pend = ex.filter(x => Math.min(Number(x.day) || 1, ult) <= hoje.getDate() && !es.some(e => casa_(x, e)));
  if (!pend.length) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Pix: ' + pend.length + ' recebimento(s) esperado(s) sem registro',
    pend.map(x => '• ' + x.sender + ' — R$ ' + Number(x.value).toFixed(2) + ' (dia ' + x.day + ')').join('\n'));
}
