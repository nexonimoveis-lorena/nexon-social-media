/**
 * NEXON IMÓVEIS · Controle Social Media
 * Backend em Google Apps Script — usa esta planilha como banco de dados.
 *
 * Abas criadas automaticamente: cards, etiquetas, metas, historico
 * Nada é apagado de verdade: "excluir" só marca a linha como excluída (coluna excluido = 1).
 */

const TZ = 'America/Sao_Paulo';

const COLS = {
  cards: ['id', 'semana', 'etiqueta_id', 'titulo', 'sugestao', 'conteudo', 'obs', 'dia',
          'status', 'ordem', 'excluido', 'criado_em', 'atualizado_em'],
  etiquetas: ['id', 'nome', 'cor', 'excluido'],
  metas: ['id', 'semana', 'etiqueta_id', 'qtd'],
  historico: ['id', 'card_id', 'acao', 'detalhe', 'criado_em']
};

const STATUS = ['A gravar', 'Gravado', 'Aprovado', 'Postado'];

const ETIQUETAS_PADRAO = [
  { nome: 'Educativo', cor: '#2f7fe0' },
  { nome: 'Locação', cor: '#1f8a4c' },
  { nome: 'Venda', cor: '#e08a1e' },
  { nome: 'Post / arte', cor: '#8b5cf6' }
];

/** Rode esta função uma vez pelo editor para criar as abas e as etiquetas iniciais. */
function setup() {
  Object.keys(COLS).forEach(sheet_);
  semear_();
}

// ---- Senha da equipe ----
// Use a MESMA senha das outras ferramentas (8+ caracteres). Sem senha configurada, ninguém entra.
const SENHA = '';

function auth_(k) {
  const c = CacheService.getScriptCache();
  const falhas = Number(c.get('falhas') || 0);
  if (!SENHA) throw new Error('sem-senha');
  if (falhas >= 20) throw new Error('bloqueado');
  if (String(k || '') !== SENHA) {
    c.put('falhas', String(falhas + 1), 600);
    throw new Error('senha');
  }
}

/* ---------- Leitura ---------- */

function dados_() {
  semear_();
  return { cards: read_('cards'), etiquetas: read_('etiquetas'), metas: read_('metas') };
}

function doGet(e) {
  try {
    auth_(e && e.parameter ? e.parameter.k : '');
    return out_(Object.assign({ ok: true }, dados_()));
  } catch (err) {
    return out_({ ok: false, erro: String(err.message || err) });
  }
}

/* ---------- Escrita ---------- */

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const req = JSON.parse(e.postData.contents);
    auth_(req.k);
    let res;
    if (req.action === 'salvar_card') res = salvarCard_(req.item || {});
    else if (req.action === 'mover') res = mover_(req.id, req.semana, req.ids || []);
    else if (req.action === 'excluir') res = alterar_(req.id, { excluido: '1' }, 'Excluiu');
    else if (req.action === 'restaurar') res = alterar_(req.id, { excluido: '' }, 'Restaurou');
    else if (req.action === 'salvar_etiqueta') res = salvarEtiqueta_(req.item || {});
    else if (req.action === 'excluir_etiqueta') res = excluirEtiqueta_(req.id);
    else if (req.action === 'salvar_metas') res = salvarMetas_(req.metas || []);
    else throw new Error('Ação inválida');
    return out_(Object.assign({ ok: true }, res, { dados: dados_() }));
  } catch (err) {
    return out_({ ok: false, erro: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function salvarCard_(item) {
  const titulo = txt_(item.titulo, 200);
  if (!titulo) throw new Error('Informe o título / tema');
  const semana = semana_(item.semana);
  const campos = {
    semana: semana,
    etiqueta_id: txt_(item.etiqueta_id, 60),
    titulo: titulo,
    sugestao: txt_(item.sugestao, 2000),
    conteudo: txt_(item.conteudo, 4000),
    obs: txt_(item.obs, 2000),
    dia: dia_(item.dia),
    status: STATUS.indexOf(item.status) >= 0 ? item.status : STATUS[0]
  };
  if (item.id) {
    const a = findRow_('cards', item.id);
    if (!a) throw new Error('Card não encontrado');
    campos.atualizado_em = now_();
    setCampos_(a, 'cards', campos);
    log_(item.id, 'Editou', titulo);
    return { id: item.id };
  }
  const r = Object.assign({
    id: Utilities.getUuid(),
    ordem: String(proximaOrdem_(semana)),
    excluido: '',
    criado_em: now_(),
    atualizado_em: now_()
  }, campos);
  append_('cards', r);
  log_(r.id, 'Criou', titulo + ' · Semana ' + semana);
  return { id: r.id };
}

// Move um card para a semana "semana" e grava a ordem de todos os cards dessa coluna (ids, de cima para baixo).
function mover_(id, semana, ids) {
  const sem = semana_(semana);
  const sh = sheet_('cards');
  const last = sh.getLastRow();
  if (last < 2) throw new Error('Card não encontrado');
  const head = COLS.cards;
  const cSem = head.indexOf('semana') + 1, cOrd = head.indexOf('ordem') + 1, cAt = head.indexOf('atualizado_em') + 1;
  const idsCol = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  const semVals = sh.getRange(2, cSem, last - 1, 1).getDisplayValues();
  const ordVals = sh.getRange(2, cOrd, last - 1, 1).getDisplayValues();
  const pos = {};
  ids.forEach((x, i) => { pos[x] = i; });
  let achou = false, antes = '';
  for (let i = 0; i < idsCol.length; i++) {
    const cid = idsCol[i][0];
    if (cid === String(id)) { achou = true; antes = semVals[i][0]; semVals[i][0] = sem; }
    if (cid in pos) ordVals[i][0] = String(pos[cid]);
  }
  if (!achou) throw new Error('Card não encontrado');
  sh.getRange(2, cSem, last - 1, 1).setNumberFormat('@').setValues(semVals);
  sh.getRange(2, cOrd, last - 1, 1).setNumberFormat('@').setValues(ordVals);
  if (antes !== sem) {
    const a = findRow_('cards', id);
    sh.getRange(a.row, cAt).setNumberFormat('@').setValue(now_());
    log_(id, 'Moveu', 'Semana ' + antes + ' → Semana ' + sem);
  }
  return { id: id };
}

function alterar_(id, campos, acao) {
  const a = findRow_('cards', id);
  if (!a) throw new Error('Card não encontrado');
  campos.atualizado_em = now_();
  setCampos_(a, 'cards', campos);
  log_(id, acao, a.sh.getRange(a.row, COLS.cards.indexOf('titulo') + 1).getDisplayValue());
  return { id: id };
}

function salvarEtiqueta_(item) {
  const nome = txt_(item.nome, 40);
  if (!nome) throw new Error('Informe o nome da etiqueta');
  const cor = /^#[0-9a-fA-F]{6}$/.test(String(item.cor || '')) ? item.cor : '#64748b';
  if (item.id) {
    const a = findRow_('etiquetas', item.id);
    if (!a) throw new Error('Etiqueta não encontrada');
    setCampos_(a, 'etiquetas', { nome: nome, cor: cor });
    return { id: item.id };
  }
  const r = { id: Utilities.getUuid(), nome: nome, cor: cor, excluido: '' };
  append_('etiquetas', r);
  return { id: r.id };
}

function excluirEtiqueta_(id) {
  const a = findRow_('etiquetas', id);
  if (!a) throw new Error('Etiqueta não encontrada');
  setCampos_(a, 'etiquetas', { excluido: '1' });
  return { id: id };
}

// metas: [{ semana, etiqueta_id, qtd }]
function salvarMetas_(metas) {
  const sh = sheet_('metas');
  const existentes = read_('metas');
  metas.forEach(m => {
    const sem = semana_(m.semana), et = txt_(m.etiqueta_id, 60);
    if (!et) return;
    const qtd = String(Math.max(0, Math.min(99, parseInt(m.qtd, 10) || 0)));
    const ja = existentes.find(x => x.semana === sem && x.etiqueta_id === et);
    if (ja) {
      const a = findRow_('metas', ja.id);
      if (a) setCampos_(a, 'metas', { qtd: qtd });
    } else {
      append_('metas', { id: Utilities.getUuid(), semana: sem, etiqueta_id: et, qtd: qtd });
    }
  });
  return {};
}

/* ---------- Auxiliares ---------- */

function semear_() {
  const sh = sheet_('etiquetas');
  if (sh.getLastRow() >= 2) return;
  ETIQUETAS_PADRAO.forEach(e => append_('etiquetas', { id: Utilities.getUuid(), nome: e.nome, cor: e.cor, excluido: '' }));
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function read_(name) {
  const sh = sheet_(name);
  const values = sh.getDataRange().getDisplayValues();
  const head = values.shift() || [];
  return values
    .filter(r => r[0] !== '')
    .map(r => { const o = {}; head.forEach((k, i) => { o[k] = r[i]; }); return o; });
}

function append_(name, obj) {
  const sh = sheet_(name);
  const row = COLS[name].map(k => safe_(obj[k]));
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}

function findRow_(name, id) {
  if (!id) return null;
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === String(id)) return { sh: sh, row: i + 2 };
  }
  return null;
}

function setCampos_(a, name, campos) {
  const head = COLS[name];
  Object.keys(campos).forEach(k => {
    a.sh.getRange(a.row, head.indexOf(k) + 1).setNumberFormat('@').setValue(safe_(campos[k]));
  });
}

function proximaOrdem_(semana) {
  const doDia = read_('cards').filter(c => c.semana === semana);
  let max = -1;
  doDia.forEach(c => { max = Math.max(max, Number(c.ordem) || 0); });
  return max + 1;
}

function log_(cardId, acao, detalhe) {
  append_('historico', { id: Utilities.getUuid(), card_id: cardId, acao: acao, detalhe: detalhe, criado_em: now_() });
}

function semana_(v) { const n = parseInt(v, 10); return String(n >= 1 && n <= 4 ? n : 1); }
function dia_(v) { const m = String(v || '').match(/^\d{4}-\d{2}-\d{2}/); return m ? m[0] : ''; }
function txt_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }

// Evita que um texto começando com = + - @ vire fórmula na planilha
function safe_(v) {
  const s = v == null ? '' : String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
