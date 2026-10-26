/**
 * API de Patrimônio — Google Apps Script (backend único das duas aplicações)
 *   - Atualizador da planilha  (equipamentosonline.vercel.app) → API_TOKEN  → leitura + gravação
 *   - Gerenciador de Patrimônio (patrimonio-ten.vercel.app)   → READ_TOKEN → somente leitura
 *
 * ONDE IMPLANTAR: funciona em qualquer um dos dois formatos de projeto:
 *   • projeto VINCULADO à planilha (Extensões › Apps Script) — não precisa de configuração extra;
 *   • projeto AVULSO — cadastre a propriedade do script PLANILHA_PATRIMONIO_ID (ID da planilha).
 *   O gatilho onEdit (edição manual na planilha) só funciona no projeto vinculado.
 *
 * Propriedades do script (Configurações do projeto › Propriedades do script):
 *   API_TOKEN  (obrigatória) — lê e grava. Fica só no projeto Vercel do Atualizador.
 *   READ_TOKEN (recomendada) — só lê. Fica no projeto Vercel do Gerenciador.
 *
 * Planilha: aba "Patrimônio aferido" com cabeçalho na linha 1; coluna A = "ID" (preenchida automaticamente).
 *
 * v3.0 — mudanças em relação à v2.1:
 *   • PROX. (próxima preventiva) passa a ser CALCULADA AQUI, e não mais pelas fórmulas da planilha:
 *       PREV. ATUAL + prazo conforme a CATEGORIA (ver PRAZO_POR_PREFIXO). Sem PREV. ATUAL → PROX. vazia.
 *     – na leitura (GET): PROX. devolvida sempre derivada de PREV. ATUAL + CATEGORIA (apps sempre corretos);
 *     – na gravação (create/update): PROX. é calculada e gravada como data na planilha;
 *     – edição manual na planilha (CATEGORIA ou PREV. ATUAL): o gatilho onEdit recalcula a PROX. da linha;
 *     – recalcularProx(): recálculo em massa (executar manualmente uma vez; substitui as fórmulas por datas).
 *   • gravação mais rápida: o preenchimento de IDs saiu do caminho das gravações (agora só ocorre na
 *     leitura, aproveitando a mesma leitura da planilha) e a linha é localizada por TextFinder;
 *   • update NÃO apaga mais colunas ausentes no registro enviado (mescla com a linha existente) e
 *     preserva fórmulas de outras colunas;
 *   • datas usam o FUSO DA PLANILHA (antes: fuso do script ≠ fuso da planilha, gerando datas com
 *     hora 20:00/19:00 e deslocadas em um dia);
 *   • corrigirDatasDeslocadas(): reparo único das datas já gravadas com hora.
 *
 * v3.1 — coluna SITUAÇÃO (botão Ativar/Inativar do Equipamentos Online v10):
 *   • se a aba não tiver a coluna (aceita "SITUAÇÃO", "Situacao", "SITUACAO"…), ela é criada no fim do
 *     cabeçalho na primeira leitura ou gravação, com lista suspensa ATIVO / INATIVO para edição manual;
 *   • valores gravados pela API são padronizados para ATIVO ou INATIVO;
 *   • célula vazia = equipamento ativo (registros antigos não precisam ser alterados).
 *
 * Contrato da API inalterado (doGet/doPost).
 */
const SHEET_NAME = 'Patrimônio aferido';
const ID_COL = 'ID';
const COL_SIT = 'SITUAÇÃO';
const COL_CAT = 'CATEGORIA';
const COL_PREV = 'PREV. ATUAL';
const COL_PROX = 'PROX.';

/* Prazo (em dias) até a próxima preventiva, pelas 4 primeiras letras da CATEGORIA
   (sem acento, sem diferenciar maiúsculas) — mesmos critérios da fórmula original.
   Atenção: "HEMO" = HEMOGLOBINA e HEMOCULTURA. HEMATOLOGIA começa com "HEMA" e cai no padrão (360).
   Se HEMATOLOGIA também deve ser 365, acrescente  HEMA: 365  abaixo. */
const PRAZO_POR_PREFIXO = { GASO: 180, URIN: 180, ELET: 180, DEIO: 180, HEMO: 365 };
const PRAZO_PADRAO = 360;

/* ───────────── autenticação ───────────── */
function getToken_() { return PropertiesService.getScriptProperties().getProperty('API_TOKEN') || ''; }
function getReadToken_() { return PropertiesService.getScriptProperties().getProperty('READ_TOKEN') || ''; }

/** Leitura: aceita o token de gravação ou o de leitura. Tokens vazios nunca são aceitos. */
function canRead_(token) {
  const t = String(token || '');
  if (!t) return false;
  return t === getToken_() || (getReadToken_() !== '' && t === getReadToken_());
}
/** Gravação: somente o API_TOKEN. */
function canWrite_(token) {
  const t = String(token || '');
  return t !== '' && t === getToken_();
}

/* ───────────── utilitários ───────────── */
/** Planilha: pela propriedade PLANILHA_PATRIMONIO_ID (projeto avulso) ou a planilha à qual o projeto está vinculado. */
let SS_ = null;   // memoriza dentro da execução: openById custa caro se repetido
function ss_() {
  if (!SS_) {
    const id = PropertiesService.getScriptProperties().getProperty('PLANILHA_PATRIMONIO_ID');
    SS_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActive();
  }
  return SS_;
}

function tz_() { return ss_().getSpreadsheetTimeZone(); }

function sheet_() {
  const sh = ss_().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Aba "' + SHEET_NAME + '" não encontrada');
  if (String(sh.getRange(1, 1).getValue()).trim() !== ID_COL) {
    sh.insertColumnBefore(1);
    sh.getRange(1, 1).setValue(ID_COL);
  }
  return sh;
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
}

/** Date → 'yyyy-MM-dd' no fuso da planilha; demais valores inalterados ('' para vazio). */
function fmt_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz || tz_(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : v;
}

/** 'yyyy-MM-dd' → Date à meia-noite NO FUSO DA PLANILHA; demais valores inalterados. */
function toCell_(key, v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(String(v))) return Utilities.parseDate(String(v), tz || tz_(), 'yyyy-MM-dd');
  return v;
}

function has_(o, k) { return Object.prototype.hasOwnProperty.call(o, k); }

/* ───────────── situação (ATIVO / INATIVO) ───────────── */
const semAcento_ = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z]/gi, '').toLowerCase();

/** Garante a coluna SITUAÇÃO. Recebe os cabeçalhos já lidos e devolve os cabeçalhos (atualizados se criou). */
function ensureSitCol_(sh, h) {
  if (h.some(c => semAcento_(c) === 'situacao')) return h;
  const col = h.length + 1;
  if (col > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1, col).setValue(COL_SIT);
  const n = Math.max(sh.getMaxRows() - 1, 1);
  sh.getRange(2, col, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['ATIVO', 'INATIVO'], true).setAllowInvalid(true).build());
  return h.concat(COL_SIT);
}

/** Nome real do cabeçalho da situação (pode estar escrito sem acento na planilha). */
function sitKey_(h) { return h.find(c => semAcento_(c) === 'situacao') || COL_SIT; }

/** Aceita a situação com o nome padrão ou o nome real do cabeçalho e grava sempre ATIVO / INATIVO. */
function normSit_(rec, h) {
  const k = sitKey_(h);
  const chave = has_(rec, k) ? k : has_(rec, COL_SIT) ? COL_SIT : null;
  if (chave === null) return;
  const v = semAcento_(rec[chave]);
  const val = v.startsWith('inativ') ? 'INATIVO' : 'ATIVO';
  if (chave !== k) delete rec[chave];
  rec[k] = val;
}

/* ───────────── cálculo da próxima preventiva ───────────── */
function prazo_(categoria) {
  const p = String(categoria || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().trim().slice(0, 4);
  return PRAZO_POR_PREFIXO[p] || PRAZO_PADRAO;
}

/** Soma dias a 'yyyy-MM-dd' (aritmética em UTC: sem efeito de fuso/horário de verão). */
function addDays_(iso, n) {
  const [y, m, d] = iso.split('-').map(Number);
  return Utilities.formatDate(new Date(Date.UTC(y, m - 1, d + n)), 'UTC', 'yyyy-MM-dd');
}

/** PROX. = PREV. ATUAL + prazo da categoria. Sem PREV. ATUAL válida → ''. */
function calcProx_(categoria, prevIso) {
  const s = String(prevIso === null || prevIso === undefined ? '' : prevIso);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? addDays_(s, prazo_(categoria)) : '';
}

/* ───────────── leitura ───────────── */
function list_() {
  const sh = sheet_();
  let h = headers_(sh);
  if (!h.some(c => semAcento_(c) === 'situacao')) {          // cria a coluna SITUAÇÃO uma única vez
    const lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) { try { h = ensureSitCol_(sh, headers_(sh)); } finally { lock.releaseLock(); } }
  }
  const last = sh.getLastRow();
  if (last < 2) return { headers: h, rows: [] };
  const tz = tz_();
  const vals = sh.getRange(2, 1, last - 1, h.length).getValues();   // única leitura da planilha

  // linhas com conteúdo mas sem ID (digitadas direto na planilha) recebem ID agora
  const faltam = [];
  vals.forEach((r, i) => {
    if (String(r[0]).trim() === '' && r.slice(1).some(c => c !== '' && c !== null)) faltam.push(i);
  });
  if (faltam.length) {
    const lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) {              // se ocupado, tenta na próxima leitura
      try {
        const idRange = sh.getRange(2, 1, last - 1, 1);
        const ids = idRange.getValues();
        faltam.forEach(i => {
          if (String(ids[i][0]).trim() === '') { ids[i][0] = Utilities.getUuid(); vals[i][0] = ids[i][0]; }
        });
        idRange.setValues(ids);
      } finally { lock.releaseLock(); }
    }
  }

  const iCat = h.indexOf(COL_CAT), iPrev = h.indexOf(COL_PREV), iProx = h.indexOf(COL_PROX);
  const rows = vals
    .filter(r => r.slice(1).some(c => c !== '' && c !== null))
    .map(r => {
      const o = Object.fromEntries(h.map((k, i) => [k, fmt_(r[i], tz)]));
      if (iProx >= 0 && iCat >= 0 && iPrev >= 0) o[COL_PROX] = calcProx_(o[COL_CAT], o[COL_PREV]);
      return o;
    });
  return { headers: h, rows };
}

/* ───────────── gravação ───────────── */
function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2 || !id) return -1;
  const f = sh.getRange(2, 1, last - 1, 1).createTextFinder(String(id)).matchEntireCell(true).matchCase(true).findNext();
  return f ? f.getRow() : -1;
}

function create_(rec) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(); const h = ensureSitCol_(sh, headers_(sh)); const tz = tz_();
    rec[ID_COL] = Utilities.getUuid();
    if (!has_(rec, sitKey_(h)) && !has_(rec, COL_SIT)) rec[COL_SIT] = 'ATIVO';   // novo equipamento nasce ativo
    normSit_(rec, h);
    rec[COL_PROX] = calcProx_(rec[COL_CAT], rec[COL_PREV]);
    sh.appendRow(h.map(k => toCell_(k, rec[k], tz)));
    return rec;
  } finally { lock.releaseLock(); }
}

function update_(rec) {
  if (!rec || !rec[ID_COL]) throw new Error('Registro sem ID');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(); const h = ensureSitCol_(sh, headers_(sh)); const tz = tz_();
    normSit_(rec, h);
    const row = findRow_(sh, rec[ID_COL]);
    if (row < 0) throw new Error('Registro não encontrado');
    const rg = sh.getRange(row, 1, 1, h.length);
    const atual = rg.getValues()[0], formulas = rg.getFormulas()[0];

    // registro final = linha atual + campos enviados (colunas ausentes no envio são preservadas)
    const m = {};
    h.forEach((k, i) => { m[k] = has_(rec, k) ? rec[k] : fmt_(atual[i], tz); });
    m[ID_COL] = rec[ID_COL];
    m[COL_PROX] = calcProx_(m[COL_CAT], m[COL_PREV]);

    const novo = h.map((k, i) => {
      if (k !== COL_PROX && !has_(rec, k) && formulas[i]) return formulas[i];   // preserva fórmulas de outras colunas
      return toCell_(k, m[k], tz);
    });
    rg.setValues([novo]);
    return m;
  } finally { lock.releaseLock(); }
}

function remove_(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_();
    const row = findRow_(sh, id);
    if (row < 0) throw new Error('Registro não encontrado');
    sh.deleteRow(row);
    return { id };
  } finally { lock.releaseLock(); }
}

/* ───────────── endpoints ───────────── */
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (!canRead_(p.token)) return json_({ ok: false, error: 'Token inválido' });
    if (p.action === 'ping') return json_({ ok: true, data: { sheet: SHEET_NAME, at: new Date().toISOString() } });
    return json_({ ok: true, data: list_() });
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!canWrite_(body.token)) return json_({ ok: false, error: 'Token sem permissão de gravação' });
    let data;
    switch (body.action) {
      case 'create': data = create_(body.record); break;
      case 'update': data = update_(body.record); break;
      case 'delete': data = remove_(body.id); break;
      default: throw new Error('Ação inválida');
    }
    return json_({ ok: true, data });
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

/* ───────────── edição manual na planilha ─────────────
   Gatilho simples (dispensa configuração): ao editar CATEGORIA ou PREV. ATUAL direto na planilha,
   recalcula a PROX. das linhas afetadas. Não dispara para gravações feitas pela API (que já calculam). */
function onEdit(e) {
  try {
    const rg = e.range, sh = rg.getSheet();
    if (sh.getName() !== SHEET_NAME) return;
    const h = headers_(sh);
    const cCat = h.indexOf(COL_CAT) + 1, cPrev = h.indexOf(COL_PREV) + 1, cProx = h.indexOf(COL_PROX) + 1;
    if (!cCat || !cPrev || !cProx) return;
    const c1 = rg.getColumn(), c2 = rg.getLastColumn();
    const toca = c => c >= c1 && c <= c2;
    if (!toca(cCat) && !toca(cPrev)) return;
    const ini = Math.max(2, rg.getRow()), fim = Math.min(rg.getLastRow(), sh.getLastRow());
    if (fim < ini) return;
    const n = fim - ini + 1, tz = tz_();
    const cats = sh.getRange(ini, cCat, n, 1).getValues();
    const prevs = sh.getRange(ini, cPrev, n, 1).getValues();
    const out = cats.map((c, i) => [toCell_(COL_PROX, calcProx_(c[0], fmt_(prevs[i][0], tz)), tz)]);
    sh.getRange(ini, cProx, n, 1).setValues(out).setNumberFormat('dd/mm/yyyy');
  } catch (err) { /* gatilho nunca deve interromper a edição */ }
}

/* ───────────── manutenção (executar manualmente, no editor: escolher a função › Executar) ─────────────
   ORDEM: 1) corrigirDatasDeslocadas()   2) recalcularProx()
   Faça uma cópia da planilha antes (Arquivo › Fazer uma cópia). */

/** Reparo único: datas de INSTALAÇÃO e PREV. ATUAL gravadas com hora (ex.: 14/10 20:00 em vez de 15/10)
    voltam à meia-noite do dia mais próximo. Só mexe em células de data que tenham hora diferente de 00:00. */
function corrigirDatasDeslocadas() {
  const sh = sheet_(); const h = headers_(sh); const last = sh.getLastRow(); const tz = tz_();
  if (last < 2) return;
  let total = 0;
  ['INSTALAÇÃO', COL_PREV].forEach(nome => {
    const c = h.indexOf(nome) + 1; if (!c) return;
    const rg = sh.getRange(2, c, last - 1, 1);
    const vals = rg.getValues(); let mudou = false;
    vals.forEach(r => {
      const v = r[0];
      if (!(v instanceof Date) || Utilities.formatDate(v, tz, 'HHmm') === '0000') return;
      const dia = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      const hora = Number(Utilities.formatDate(v, tz, 'H'));
      r[0] = Utilities.parseDate(hora >= 12 ? addDays_(dia, 1) : dia, tz, 'yyyy-MM-dd');
      mudou = true; total++;
    });
    if (mudou) rg.setValues(vals);
  });
  Logger.log('Datas corrigidas: ' + total);
}

/** Recalcula a PROX. de TODAS as linhas (substitui as fórmulas por datas). Linhas sem PREV. ATUAL ficam vazias. */
function recalcularProx() {
  const sh = sheet_(); const h = headers_(sh); const last = sh.getLastRow(); const tz = tz_();
  const iCat = h.indexOf(COL_CAT), iPrev = h.indexOf(COL_PREV), iProx = h.indexOf(COL_PROX);
  if (iCat < 0 || iPrev < 0 || iProx < 0) throw new Error('Cabeçalhos CATEGORIA / PREV. ATUAL / PROX. não encontrados');
  if (last < 2) return;
  const n = last - 1;
  const cats = sh.getRange(2, iCat + 1, n, 1).getValues();
  const prevs = sh.getRange(2, iPrev + 1, n, 1).getValues();
  const out = cats.map((c, i) => [toCell_(COL_PROX, calcProx_(c[0], fmt_(prevs[i][0], tz)), tz)]);
  sh.getRange(2, iProx + 1, n, 1).setValues(out).setNumberFormat('dd/mm/yyyy');
  Logger.log('PROX. recalculada em ' + n + ' linhas (' + out.filter(r => r[0] !== '').length + ' com data).');
}
