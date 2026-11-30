/**
 * FJK - MENU — banco de dados na nuvem (Google Planilhas)
 * ------------------------------------------------------------------
 * Guarda os aparelhos que abrem o menu Gestão FJK e quais sistemas
 * cada um pode ver. Mesma sistemática dos outros sistemas FJK:
 * vale sempre a alteração mais nova.
 *
 * Pastas no Google Drive (criadas sozinhas):
 *   FJK - MENU
 *     ├ CODIGOS DO SISTEMA
 *     ├ BACKUP BANCO DE DADOS
 *     └ ARQUIVOS
 * Backup automático (todo dia de madrugada) e manual: guarda os 20
 * automáticos e os 20 manuais mais novos.
 *
 * COMO PUBLICAR (uma vez só):
 *  1. script.google.com → Novo projeto → nome "FJK - MENU"
 *  2. Cole este arquivo inteiro → Salvar
 *  3. Rode a função "instalar" uma vez (autorize)
 *  4. Implantar → Nova implantação → App da Web · Executar como: Eu · Qualquer pessoa
 *  5. O link /exec vai no index.html do menu (const API)
 */
const PASTA = 'FJK - MENU';
const SITE = 'https://fjk-agropecuaria.github.io/menu/';
const ARQS_CODIGO = ['index.html', 'sw.js', 'manifest.json', 'versao.json'];
const ABAS = { aparelhos: 'Aparelhos', perms: 'Acessos', cfg: 'Configurações' };
const SIS = { tratos: 'Tratos', parcerias: 'Parcerias', funcionarios: 'Funcionários', piscicultura: 'Piscicultura', abastecimentos: 'Abastecimentos', localizar: 'Localizar Animais', config: 'Configurações' };
function dh(v) { return v ? Utilities.formatDate(new Date(v), 'America/Belem', 'dd/MM/yyyy HH:mm') : ''; }
const COLS = {
  aparelhos: [['Responsável', 'nome'], ['Tipo', 'tipo'], ['Primeiro acesso', r => dh(r.primeiro)], ['Último acesso', r => dh(r.ultimo)]],
  perms: [['Aparelho', 'nomeDisp'], ['Sistemas liberados', r => (r.sis || []).map(s => SIS[s] || s).join(', ')]],
  cfg: [['Senha das Configurações', r => r.senha ? '****' : '']]
};
function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function pasta(nome, mae) {
  const it = mae ? mae.getFoldersByName(nome) : DriveApp.getFoldersByName(nome);
  return it.hasNext() ? it.next() : (mae ? mae.createFolder(nome) : DriveApp.createFolder(nome));
}
function pastas() {
  const raiz = pasta(PASTA);
  return { raiz: raiz, cod: pasta('CODIGOS DO SISTEMA', raiz), bk: pasta('BACKUP BANCO DE DADOS', raiz), arq: pasta('ARQUIVOS', raiz) };
}
function planilha() {
  const pr = PropertiesService.getScriptProperties();
  const id = pr.getProperty('planilhaId');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { } }
  const ss = SpreadsheetApp.create('FJK - MENU - Banco de dados');
  DriveApp.getFileById(ss.getId()).moveTo(pastas().raiz);
  pr.setProperty('planilhaId', ss.getId());
  return ss;
}
function aba(ss, tab) {
  const nome = ABAS[tab];
  const cab = ['id', 'alterado', 'recebido', 'json'].concat(COLS[tab].map(c => c[0]));
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#11253d').setFontColor('#ffffff').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    sh.hideColumns(1, 4);
    const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
    if (padrao && ss.getSheets().length > 1) ss.deleteSheet(padrao);
  }
  return sh;
}
function linhaDe(tab, r, rec) {
  return [r.id, r.alt || '', rec, JSON.stringify(r)].concat(COLS[tab].map((c, i) => {
    if (r.del) return i === 0 ? '(excluído)' : '';
    const v = typeof c[1] === 'function' ? c[1](r) : r[c[1]];
    return v == null ? '' : v;
  }));
}
function indice(sh) {
  const m = {};
  if (sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach((l, i) => m[l[0]] = { lin: i + 2, alt: String(l[1] || '') });
  return m;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const acao = p.acao || 'listar';
  try {
    if (acao === 'ping') return saida({ ok: true });
    if (acao === 'backup') { backup('MANUAL'); return saida({ ok: true }); }
    if (acao === 'listar') {
      const ss = planilha(), dados = {};
      Object.keys(ABAS).forEach(t => {
        const sh = ss.getSheetByName(ABAS[t]);
        if (!sh || sh.getLastRow() < 2) { dados[t] = []; return; }
        dados[t] = sh.getRange(2, 4, sh.getLastRow() - 1, 1).getValues()
          .map(l => { try { return JSON.parse(l[0]); } catch (x) { return null; } }).filter(Boolean);
      });
      return saida({ ok: true, dados: dados });
    }
    return saida({ ok: false, erro: 'ação desconhecida' });
  } catch (err) { return saida({ ok: false, erro: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const op = JSON.parse(e.postData.contents);
    const ss = planilha();
    const ops = op.acao === 'lote' ? op.ops : [op];
    const rec = new Date().toISOString();
    const porTab = {};
    ops.forEach(o => { if (o && ABAS[o.tab]) (porTab[o.tab] = porTab[o.tab] || []).push(o.dados); });
    Object.keys(porTab).forEach(t => {
      const sh = aba(ss, t), idx = indice(sh), novas = [];
      porTab[t].forEach(r => {
        if (!r || !r.id) return;
        const a = idx[r.id];
        if (a && String(r.alt || '') < a.alt) return; // já existe uma alteração mais nova
        const v = linhaDe(t, r, rec);
        if (a && a.lin > 0) { sh.getRange(a.lin, 1, 1, v.length).setValues([v]); a.alt = String(r.alt || ''); }
        else { novas.push(v); idx[r.id] = { lin: -1, alt: String(r.alt || '') }; }
      });
      if (novas.length) sh.getRange(sh.getLastRow() + 1, 1, novas.length, novas[0].length).setValues(novas);
    });
    return saida({ ok: true });
  } catch (err) {
    return saida({ ok: false, erro: String(err) });
  } finally { lock.releaseLock(); }
}

/* ---------- backup: códigos do sistema + banco de dados ---------- */
function backup(tipo) {
  tipo = tipo || 'AUTOMATICO';
  const P = pastas(), ss = planilha();
  const quando = Utilities.formatDate(new Date(), 'America/Belem', 'yyyy-MM-dd HH-mm');
  DriveApp.getFileById(ss.getId()).makeCopy('BACKUP ' + tipo + ' ' + quando, P.bk);
  limpar(P.bk, 'BACKUP ' + tipo + ' ', 20);
  const sub = P.cod.createFolder('CODIGO ' + tipo + ' ' + quando);
  ARQS_CODIGO.forEach(n => { try { const r = UrlFetchApp.fetch(SITE + n + '?t=' + Date.now(), { muteHttpExceptions: true }); if (r.getResponseCode() === 200) sub.createFile(n, r.getContentText()); } catch (x) { } });
  try { const r = UrlFetchApp.fetch('https://raw.githubusercontent.com/FJK-AGROPECUARIA/menu/main/Code.gs', { muteHttpExceptions: true }); if (r.getResponseCode() === 200) sub.createFile('Code.gs', r.getContentText()); } catch (x) { }
  limparPastas(P.cod, 'CODIGO ' + tipo + ' ', 20);
}
function limpar(p, prefixo, n) {
  const l = [], it = p.getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(prefixo) === 0) l.push(f); }
  l.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(n).forEach(f => f.setTrashed(true));
}
function limparPastas(p, prefixo, n) {
  const l = [], it = p.getFolders();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(prefixo) === 0) l.push(f); }
  l.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(n).forEach(f => f.setTrashed(true));
}
function backupAutomatico() { backup('AUTOMATICO'); }
function backupManual() { backup('MANUAL'); }

/* rode uma vez: cria pastas, planilha e o backup automático diário */
function instalar() {
  pastas(); const ss = planilha(); Object.keys(ABAS).forEach(t => aba(ss, t));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'backupAutomatico').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupAutomatico').timeBased().everyDays(1).atHour(3).create();
}
