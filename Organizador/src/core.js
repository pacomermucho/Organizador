/* ===== Núcleo: lectura y escritura de Excel (usa ExcelJS) ===== */
const norm = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
const pad2 = n => String(n).padStart(2, '0');

const FIELD_LABELS = {
  title: 'Tarea', estado: 'Estado', prioridad: 'Prioridad', responsable: 'Responsable',
  inicio: 'Fecha de inicio', vence: 'Fecha de vencimiento', avance: '% de avance',
  detalle: 'Detalle del estado', comentario: 'Comentario de avance',
  menuEstado: 'Lista de estados', menuPrioridad: 'Lista de prioridades', menuResp: 'Lista de responsables',
  extra: 'Dato adicional (se conserva)', ignorar: 'No usar'
};
const FIELD_RULES = [
  [/^(titulo( de la tarea)?|tarea|tareas|descripcion( de (la )?tarea)?|actividad|asunto|pendiente)$/, 'title'],
  [/^(estado|status|situacion)$/, 'estado'],
  [/^prioridad$/, 'prioridad'],
  [/^(responsable|encargado|asignado( a)?)$/, 'responsable'],
  [/vencimiento|fecha limite|fecha de entrega|plazo|fecha fin/, 'vence'],
  [/^(fecha de inicio|inicio|fecha de ingreso|fecha)$/, 'inicio'],
  [/^(comentario|ultimo avance)/, 'comentario'],
  [/^(porcentaje de avance|avance|% ?(de )?avance|%)$/, 'avance'],
  [/^(estados|detalle|observaciones|observacion)$/, 'detalle']
];
function guessField(header) {
  const n = norm(header);
  if (!n) return null;
  if (n.startsWith('menu')) return n.includes('estado') ? 'menuEstado' : n.includes('priori') ? 'menuPrioridad' : 'menuResp';
  for (const [re, f] of FIELD_RULES) if (re.test(n)) return f;
  return 'extra';
}
function cellVal(cell) {
  let v = cell ? cell.value : null;
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map(r => r.text).join('');
    if ('result' in v) v = v.result;
    else if (v.formula || v.sharedFormula) return null;
    else if (v.text !== undefined) v = v.text;
    else if (v.error) return null;
    if (v && typeof v === 'object' && !(v instanceof Date)) return v.error ? null : String(v.text ?? '');
  }
  if (typeof v === 'string') { v = v.trim(); return v === '' ? null : v; }
  return v;
}
function toISO(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date) return isNaN(v) ? null : `${v.getUTCFullYear()}-${pad2(v.getUTCMonth() + 1)}-${pad2(v.getUTCDate())}`;
  if (typeof v === 'number') { if (v < 20000 || v > 80000) return null; return toISO(new Date(Math.round((v - 25569) * 86400000))); }
  const m = String(v).match(/(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})/);
  if (!m) return null;
  let a = +m[1], b = +m[2], c = +m[3], y, mo, d;
  if (m[1].length === 4) { y = a; mo = b; d = c; }
  else { y = c < 100 ? 2000 + c : c; if (b > 12 && a <= 12) { mo = a; d = b; } else { d = a; mo = b; } }
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  return `${y}-${pad2(mo)}-${pad2(d)}`;
}
function toPct(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'string') { const n = parseFloat(v.replace(',', '.')); if (isNaN(n)) return 0; v = v.includes('%') ? n / 100 : n; }
  if (typeof v !== 'number' || isNaN(v)) return 0;
  if (v <= 1) v = v * 100;
  return Math.max(0, Math.min(100, Math.round(v)));
}
function showVal(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) { const i = toISO(v); return i ? i.split('-').reverse().join('/') : ''; }
  return String(v);
}

/* Paso 1: reconocer hojas y columnas */
function analyzeWorkbook(wb) {
  const out = [];
  wb.eachSheet(ws => {
    let best = null;
    const maxR = Math.min(ws.rowCount, 12);
    for (let r = 1; r <= maxR; r++) {
      const row = ws.getRow(r); let score = 0, hasTitle = false; const cols = [];
      row.eachCell({ includeEmpty: false }, (cell, c) => {
        const h = cellVal(cell); if (typeof h !== 'string') return;
        const f = guessField(h); cols.push({ c, header: h, field: f });
        if (f && f !== 'extra') score++; if (f === 'title') hasTitle = true;
      });
      if (hasTitle && score >= 2 && (!best || score > best.score)) best = { r, score, cols };
    }
    if (!best) { out.push({ name: ws.name, recognized: false, cols: [], count: 0 }); return; }
    const seen = {};
    best.cols.forEach(col => {
      if (col.field === 'extra' || !col.field) return;
      if (seen[col.field]) col.field = col.field === 'responsable' ? 'menuResp' : 'extra';
      else seen[col.field] = true;
    });
    const tc = best.cols.find(x => x.field === 'title').c; let count = 0;
    for (let r = best.r + 1; r <= ws.rowCount; r++) { const t = cellVal(ws.getRow(r).getCell(tc)); if (t && norm(t) !== 'avance total') count++; }
    out.push({ name: ws.name, recognized: true, headerRow: best.r, cols: best.cols, count });
  });
  return out;
}

const DATE_IN_TEXT = /(\d{1,2})[./](\d{1,2})[./](\d{2,4})/;
function histFromExcel(detalle, comentario, avance) {
  const h = [];
  if (detalle) {
    const parts = String(detalle).split(/(?=Comentario\s+\d{1,2}[./]\d{1,2}[./]\d{2,4}\s*:)/i).map(s => s.trim()).filter(Boolean);
    const dated = parts.filter(p => /^Comentario\s+\d/i.test(p));
    if (dated.length) parts.forEach(p => {
      const m = p.match(/^Comentario\s+(\d{1,2}[./]\d{1,2}[./]\d{2,4})\s*:\s*/i);
      h.push({ f: m ? toISO(m[1]) : null, p: null, t: m ? p.slice(m[0].length).trim() : p, by: 'Excel' });
    });
    else h.push({ f: null, p: null, t: String(detalle), by: 'Excel' });
  }
  if (comentario) { const m = String(comentario).match(DATE_IN_TEXT); h.push({ f: m ? toISO(m[0]) : null, p: null, t: String(comentario), by: 'Excel' }); }
  if (!h.length) h.push({ f: null, p: null, t: 'Sin comentarios en el Excel', by: 'Excel' });
  h[h.length - 1].p = avance;
  return h;
}

/* Paso 2: convertir a tableros y tareas */
function buildFromWorkbook(wb, analysis, defaultArea) {
  const boards = [], tasks = [], skipped = [];
  let n = 0;
  analysis.forEach(a => {
    if (!a.recognized) { skipped.push(a.name); return; }
    const ws = wb.getWorksheet(a.name);
    const cols = {}, extraCols = [];
    a.cols.forEach(col => {
      if (!col.field || col.field === 'ignorar') return;
      if (col.field === 'extra') extraCols.push({ c: col.c, header: String(col.header).trim() });
      else if (!cols[col.field]) cols[col.field] = col.c;
    });
    if (!cols.title) { skipped.push(a.name); return; }
    const menu = c => { const set = []; if (!c) return set; for (let r = a.headerRow + 1; r <= ws.rowCount; r++) { const v = cellVal(ws.getRow(r).getCell(c)); if (v && !set.includes(String(v))) set.push(String(v)); } return set; };
    const board = { id: 'b' + (boards.length + 1) + '_' + Date.now().toString(36), name: a.name, sheet: a.name, area: defaultArea, headerRow: a.headerRow, cols, extraCols,
      estados: menu(cols.menuEstado), prioridades: menu(cols.menuPrioridad), responsables: menu(cols.menuResp), hidden: false };
    const occ = {};
    for (let r = a.headerRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r); const g = f => cols[f] ? cellVal(row.getCell(cols[f])) : null;
      const title = g('title'); if (!title || norm(title) === 'avance total') continue;
      const extra = {}; extraCols.forEach(e => { const v = showVal(cellVal(row.getCell(e.c))); if (v !== '') extra[e.header] = v; });
      const avance = toPct(g('avance')); const detalle = g('detalle'); const comentario = g('comentario');
      const t = { id: 't' + (++n) + '_' + r, board: board.id, title: String(title), estado: g('estado') ? String(g('estado')) : '', prioridad: g('prioridad') ? String(g('prioridad')) : '',
        responsable: g('responsable') ? String(g('responsable')) : '', inicio: toISO(g('inicio')), vence: toISO(g('vence')), avance,
        detalle: detalle ? String(detalle) : '', comentario: comentario ? String(comentario) : '', extra, hist: histFromExcel(detalle, comentario, avance), src: { row: r }, dirty: {} };
      const k0 = norm(t.title); occ[k0] = (occ[k0] || 0) + 1; t.key = k0 + '#' + occ[k0];
      ['estado', 'prioridad', 'responsable'].forEach(f => { const list = board[f === 'estado' ? 'estados' : f === 'prioridad' ? 'prioridades' : 'responsables']; if (t[f] && !list.includes(t[f])) list.push(t[f]); });
      tasks.push(t);
    }
    boards.push(board);
  });
  return { boards, tasks, skipped };
}

/* Actualizar lo que ya está con un Excel más nuevo: cada cambio queda en el historial */
function mergeImport(state, incoming, todayISO, locked) {
  let nuevos = 0, cambios = 0;
  incoming.boards.forEach(nb => {
    let b = state.boards.find(x => x.sheet && norm(x.sheet) === norm(nb.sheet) && x.area === nb.area);
    if (!b) { state.boards.push(nb); b = nb; }
    else { Object.assign(b, { headerRow: nb.headerRow, cols: nb.cols, extraCols: nb.extraCols, sheet: nb.sheet }); ['estados', 'prioridades', 'responsables'].forEach(k => nb[k].forEach(v => { if (!b[k].includes(v)) b[k].push(v); })); }
    const mine = state.tasks.filter(t => t.board === b.id);
    incoming.tasks.filter(t => t.board === nb.id).forEach(nt => {
      const old = mine.find(t => t.key === nt.key);
      if (!old) { nt.board = b.id; nt.id = typeof newId === 'function' ? newId() : 't' + Date.now().toString(36) + '_' + nuevos + '_' + nt.src.row; nuevos++; state.tasks.push(nt); return; }
      const changed = old.avance !== nt.avance || old.comentario !== nt.comentario || old.detalle !== nt.detalle || norm(old.estado) !== norm(nt.estado);
      if (changed) {
        const txt = old.comentario !== nt.comentario && nt.comentario ? nt.comentario : old.detalle !== nt.detalle && nt.detalle ? nt.detalle : 'Actualizado desde el Excel';
        old.hist.push({ f: todayISO, p: nt.avance, t: txt, by: 'Excel' }); cambios++;
      }
      old._seen = true;
      if (locked && locked(old)) Object.assign(old, { estado: nt.estado, avance: nt.avance, detalle: nt.detalle, comentario: nt.comentario, src: nt.src, dirty: {} });
      else Object.assign(old, { estado: nt.estado, prioridad: nt.prioridad, responsable: nt.responsable, inicio: nt.inicio, vence: nt.vence, avance: nt.avance, detalle: nt.detalle, comentario: nt.comentario, extra: nt.extra, src: nt.src, dirty: {} });
    });
    mine.forEach(t => { if (t._seen) delete t._seen; else t.src = null; });
  });
  return { nuevos, cambios };
}

const isoToDate = iso => { const [y, m, d] = iso.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); };

/* Exportar sobre el archivo original: solo se tocan las celdas que cambiaron en la app */
function ensureSheet(wb, b, state) {
  if (b.sheet && wb.getWorksheet(b.sheet) && b.cols && b.cols.title) return;
  let name = String(b.name || 'Tablero').replace(/[\\/*?:\[\]]/g, ' ').slice(0, 31); if (wb.getWorksheet(name)) name = name.slice(0, 27) + ' (2)';
  const ws = wb.addWorksheet(name);
  const heads = ['Tarea', 'Estado', 'Prioridad', 'Responsable', 'Fecha de inicio', 'Fecha de vencimiento', '% de avance', 'Detalle', 'Último avance'];
  const widths = [55, 13, 11, 22, 13, 13, 12, 45, 50];
  ws.getCell('A1').value = b.name || 'Tareas'; ws.getCell('A1').font = { bold: true, size: 14 };
  heads.forEach((h, i) => { const c = ws.getRow(2).getCell(i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F5C63' } }; c.alignment = { wrapText: true, vertical: 'middle' }; ws.getColumn(i + 1).width = widths[i]; });
  Object.assign(b, { sheet: name, headerRow: 2, cols: { title: 1, estado: 2, prioridad: 3, responsable: 4, inicio: 5, vence: 6, avance: 7, detalle: 8, comentario: 9 } });
  state.tasks.forEach(t => { if (t.board === b.id) t.src = null; });
}
function patchWorkbook(wb, state) {
  let written = 0;
  state.boards.forEach(b => {
    ensureSheet(wb, b, state);
    const ws = wb.getWorksheet(b.sheet);
    const used = new Set(state.tasks.filter(t => t.board === b.id && t.src).map(t => t.src.row));
    let scan = b.headerRow + 1;
    const freeRow = () => { for (; ; scan++) { if (used.has(scan)) continue; if (!cellVal(ws.getRow(scan).getCell(b.cols.title))) { used.add(scan); return scan; } } };
    state.tasks.filter(t => t.board === b.id).forEach(t => {
      const isNew = !t.src; if (isNew) t.src = { row: freeRow() };
      const row = ws.getRow(t.src.row);
      const set = (f, val) => { if (!b.cols[f]) return; if (!isNew && !(t.dirty && t.dirty[f])) return; row.getCell(b.cols[f]).value = val; written++; };
      set('title', t.title); set('estado', t.estado || null); set('prioridad', t.prioridad || null); set('responsable', t.responsable || null);
      set('inicio', t.inicio ? isoToDate(t.inicio) : null); set('vence', t.vence ? isoToDate(t.vence) : null);
      set('avance', t.avance / 100); set('detalle', t.detalle || null); set('comentario', t.comentario || null);
      if (isNew) { if (b.cols.avance) row.getCell(b.cols.avance).numFmt = '0%'; ['inicio', 'vence'].forEach(f => { if (b.cols[f] && t[f]) row.getCell(b.cols[f]).numFmt = 'dd/mm/yyyy'; }); }
      row.commit && row.commit();
    });
  });
  addHistorySheet(wb, state);
  return written;
}
function addHistorySheet(wb, state, tasks) {
  const name = 'Historial (app)'; const old = wb.getWorksheet(name); if (old) wb.removeWorksheet(old.id);
  const ws = wb.addWorksheet(name);
  ws.columns = [{ header: 'Tablero', width: 18 }, { header: 'Tarea', width: 60 }, { header: 'Fecha', width: 12 }, { header: '% avance', width: 10 }, { header: 'Avance registrado', width: 70 }, { header: 'Registrado por', width: 18 }, { header: 'Reunión', width: 26 }];
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F5C63' } };
  const bn = id => (state.boards.find(b => b.id === id) || {}).name || '';
  const mn = id => { const m = (state.meetings || []).find(x => x.id === id); return m ? m.titulo : ''; };
  (tasks || state.tasks).forEach(t => t.hist.forEach(h => {
    const r = ws.addRow([bn(t.board), t.title, h.f ? isoToDate(h.f) : 'Sin fecha', h.p === null || h.p === undefined ? '' : h.p / 100, h.t, h.by || '', h.m ? mn(h.m) : '']);
    if (h.f) r.getCell(3).numFmt = 'dd/mm/yyyy'; r.getCell(4).numFmt = '0%'; r.getCell(5).alignment = { wrapText: true, vertical: 'top' }; r.getCell(2).alignment = { wrapText: true, vertical: 'top' };
  }));
  ws.views = [{ state: 'frozen', ySplit: 1 }];
}
/* Exportar reporte o resumen simple, sin plantilla */
function buildSimpleWorkbook(ExcelJS, state, tasks, titulo, hoy) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Tareas');
  const heads = ['Tarea', 'Tablero', 'Reunión', 'Subgerencia', 'Responsable', 'Prioridad', 'Inicio', 'Vencimiento', '% avance', 'Estado', 'Cierre real', 'Días de retraso', 'A tiempo', 'Última fecha', 'Último avance'];
  const widths = [60, 18, 26, 13, 24, 11, 12, 13, 10, 14, 12, 10, 10, 13, 60];
  ws.getCell('A1').value = titulo || 'CRE R.L. - Gerencia de Gestión Comercial'; ws.getCell('A1').font = { bold: true, size: 13 };
  heads.forEach((h, i) => { const c = ws.getRow(2).getCell(i + 1); c.value = h; c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17665E' } }; c.alignment = { wrapText: true, vertical: 'middle' }; ws.getColumn(i + 1).width = widths[i]; });
  const dd = (a, b) => Math.round((isoToDate(a) - isoToDate(b)) / 864e5);
  (tasks || state.tasks).forEach(t => {
    const b = state.boards.find(x => x.id === t.board); const m = (state.meetings || []).find(x => x.id === t.meeting); const last = t.hist[t.hist.length - 1] || {};
    const lf = [...t.hist].reverse().find(h => h.f); const done = !!t.closed || t.avance >= 100;
    const retraso = t.vence ? Math.max(0, t.closed ? dd(t.closed, t.vence) : done ? 0 : dd(hoy, t.vence)) : '';
    const r = ws.addRow([t.title, b ? b.name : '', m ? m.titulo : '', t.dept || '', t.responsable, t.prioridad, t.inicio ? isoToDate(t.inicio) : '', t.vence ? isoToDate(t.vence) : '', t.avance / 100, t.estado, t.closed ? isoToDate(t.closed) : '', retraso, t.closed && t.vence ? (t.closed <= t.vence ? 'Sí' : 'No') : '', lf ? isoToDate(lf.f) : '', last.t || '']);
    [7, 8, 11, 14].forEach(c => r.getCell(c).numFmt = 'dd/mm/yyyy'); r.getCell(9).numFmt = '0%';
    [1, 15].forEach(c => r.getCell(c).alignment = { wrapText: true, vertical: 'top' });
  });
  ws.views = [{ state: 'frozen', ySplit: 2 }];
  addHistorySheet(wb, state, tasks);
  return wb;
}
const CORE = { norm, guessField, analyzeWorkbook, buildFromWorkbook, mergeImport, patchWorkbook, buildSimpleWorkbook, toISO, FIELD_LABELS };
if (typeof module !== 'undefined') module.exports = CORE;
