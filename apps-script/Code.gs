/**
 * APP Comisiones AMELIFE GR — Backend (Google Apps Script)
 * Germán Rodríguez · AME LIFE 911 LLC
 * Versión: 2026-12-01 14:30 ARG · v2.0 (GitHub Pages + Google Sheets)
 *
 * Pestañas: Resumen · Comisiones · Cobros · Config (CLAVE/VALOR, incluye "pin")
 * API: POST text/plain {pin, action, payload} → {ok, data | error, code}
 *   getAll                → {com, cob, cfg}
 *   save {key, data}      → reescribe la pestaña (key: com | cob | cfg)
 */

const SHEET_ID = '14Q-ql_Ti6QXtlG4X9Z9Whenxfoeo7RNrRNoqnOEnFKU';
const SS_ = () => SpreadsheetApp.openById(SHEET_ID);
const TZ = 'America/Argentina/Buenos_Aires';
const SH = { com: 'Comisiones', cob: 'Cobros', cfg: 'Config' };
const COM = ['ID','FECHA','CLIENTE','DESCRIPCION','CUENTA','MONTO','TASA','COMISION','ESTADO','FECHA_COBRO','PAGADO_HIST','NOTA','ORIGEN','REVISAR'];
const COB = ['ID','FECHA','MONTO','TIPO','SE_DESCUENTA_DE','DETALLE','CUENTA','ORIGEN'];

function doGet() { return json_({ ok: true, data: { app: 'comisiones-gr', version: '2.0' } }); }

function doPost(e) {
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkPin_(b.pin);
    const p = b.payload || {};
    if (b.action === 'getAll') return json_({ ok: true, data: { com: readCom_(), cob: readCob_(), cfg: readCfg_() } });
    if (b.action === 'save') return json_({ ok: true, data: withLock_(() => save_(p.key, p.data)) });
    throw err_('Acción desconocida', 'action');
  } catch (x) {
    return json_({ ok: false, error: String(x.message || x), code: x.code || 'error' });
  }
}

/* ---------- seguridad ---------- */
function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 5) throw err_('Bloqueado 10 minutos', 'locked');
  const real = String(cfgRaw_().pin || '');
  if (!real || String(pin || '') !== real) { cache.put('fails', String(fails + 1), 600); throw err_('PIN incorrecto', 'pin'); }
  cache.remove('fails');
}

/* ---------- lectura ---------- */
function rows_(name) {
  const sh = SS_().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().filter(r => String(r[0]) !== '');
}
function readCom_() {
  return rows_(SH.com).map(r => {
    const o = { id: String(r[0]), fecha: d_(r[1]), cliente: String(r[2]), desc: String(r[3]), cuenta: String(r[4]),
      monto: n_(r[5]), tasa: n_(r[6]), estado: String(r[8] || 'acreditado'), nota: String(r[11] || ''), origen: String(r[12] || '') };
    const fc = d_(r[9]); if (fc) o.fechaCobro = fc;
    if (n_(r[10])) o.pagadoHist = n_(r[10]);
    if (String(r[13]).toUpperCase() === 'SI') o.revisar = true;
    return o;
  });
}
function readCob_() {
  return rows_(SH.cob).map(r => ({ id: String(r[0]), fecha: d_(r[1]), monto: n_(r[2]), tipo: String(r[3] || ''),
    de: String(r[4] || 'comisiones'), forma: String(r[5] || ''), cuenta: String(r[6] || ''), origen: String(r[7] || '') }));
}
function cfgRaw_() {
  const o = {};
  rows_(SH.cfg).forEach(([k, v]) => { o[String(k)] = v; });
  return o;
}
function readCfg_() {
  const raw = cfgRaw_(), o = {};
  Object.keys(raw).forEach(k => {
    if (k === 'pin') return;
    const v = raw[k];
    if (k === 'rules' || k === 'cuentas') { try { o[k] = JSON.parse(v); } catch (e) { o[k] = []; } }
    else if (k === 'ctaFecha') o[k] = d_(v) || String(v || '');
    else o[k] = (typeof v === 'number') ? v : (isFinite(Number(v)) && v !== '' ? Number(v) : v);
  });
  return o;
}

/* ---------- escritura ---------- */
function save_(key, data) {
  const ss = SS_();
  if (key === 'cfg') {
    const pin = cfgRaw_().pin;
    const sh = ss.getSheetByName(SH.cfg);
    const vals = [['defaultPct', n_(data.defaultPct)], ['rules', JSON.stringify(data.rules || [])], ['cuentas', JSON.stringify(data.cuentas || [])],
      ['ctaInicial', n_(data.ctaInicial)], ['ctaFecha', data.ctaFecha || ''], ['pin', pin]];
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    sh.getRange(2, 1, vals.length, 2).setValues(vals);
    return { ok: true };
  }
  const list = Array.isArray(data) ? data : [];
  if (key === 'com') {
    const vals = list.map((r, i) => { const n = i + 2; return [r.id, dIn_(r.fecha), r.cliente || '', r.desc || '', r.cuenta || '', n_(r.monto), n_(r.tasa),
      '=IF(I' + n + '="pendiente",0,F' + n + '*G' + n + ')', r.estado || 'acreditado', dIn_(r.fechaCobro), r.pagadoHist ? n_(r.pagadoHist) : '',
      r.nota || '', r.origen || '', r.revisar ? 'SI' : '']; });
    write_(SH.com, COM, vals, [[2, 'dd/mm/yyyy'], [10, 'dd/mm/yyyy'], [6, '#,##0.00'], [8, '#,##0.00'], [11, '#,##0.00'], [7, '0.00%']]);
    return { filas: vals.length };
  }
  if (key === 'cob') {
    const vals = list.map(r => [r.id, dIn_(r.fecha), n_(r.monto), r.tipo || '', r.de || 'comisiones', r.forma || '', r.cuenta || '', r.origen || '']);
    write_(SH.cob, COB, vals, [[2, 'dd/mm/yyyy'], [3, '#,##0.00']]);
    return { filas: vals.length };
  }
  throw err_('Clave inválida', 'key');
}
function write_(name, head, vals, fmts) {
  const sh = SS_().getSheetByName(name);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), head.length)).clearContent();
  if (vals.length) {
    sh.getRange(2, 1, vals.length, head.length).setValues(vals);
    fmts.forEach(([c, f]) => sh.getRange(2, c, vals.length, 1).setNumberFormat(f));
  }
}

/* ---------- utilidades ---------- */
function d_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim(); return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : null;
}
function dIn_(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3], 12) : ''; }
function n_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function err_(m, c) { const e = new Error(m); e.code = c; return e; }
