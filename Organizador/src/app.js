/* ===== Gestión Comercial: reuniones, tareas y puente con Excel ===== */
const LS_TPL = 'cre-gestion-plantilla-v3';
try { ['cre-seguimiento-v1', 'cre-seguimiento-plantilla', 'cre-seguimiento-v2', 'cre-seguimiento-plantilla-v2', 'cre-seguimiento-usuario', 'cre-db-v1', 'cre-gestion-v3', 'cre-gestion-usuario-v3'].forEach(k => localStorage.removeItem(k)); } catch (e) { }
const EXCELJS_URL = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
const JSPDF_URL = 'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js';
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const mem = {};
const put = (k, v) => { try { localStorage.setItem(k, v); } catch (e) { mem[k] = v; } };
const get = k => { try { const v = localStorage.getItem(k); return v === null ? (mem[k] ?? null) : v; } catch (e) { return mem[k] ?? null; } };
const del = k => { try { localStorage.removeItem(k); } catch (e) { } delete mem[k]; };
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; };
const addDays = (iso, n) => { const d = isoToDate(iso); d.setUTCDate(d.getUTCDate() + n); return toISO(d); };
const diffDays = (a, b) => Math.round((isoToDate(a) - isoToDate(b)) / 864e5);
const DIAS = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'], MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const fmt = iso => iso ? iso.split('-').reverse().join('/') : 'Sin fecha';
const fmtD = iso => iso ? `${DIAS[isoToDate(iso).getUTCDay()]} ${iso.slice(8)}/${iso.slice(5, 7)}` : 'Sin fecha';
const uid = () => newId();
const LOGO = $('#logoData').textContent.trim();

let S, user = null, route = 'dashboard', tplBuf = null;
let ui = { board: 'todos', q: '', filtro: 'abiertas', kanban: false, f: { dept: '', prio: '', from: '', to: '' }, calMode: 'Mes', cursor: today(), panel: null, meet: null, imp: null, ob: null, msg: '', reply: null, showVenc: false, edit: false, repDone: false, actaId: null };


function cat(e) { const n = norm(e); if (/realiz|complet|hecho|termin|cerrad/.test(n)) return 'hecho'; if (/revis/.test(n)) return 'rev'; if (/curso|proceso|ejecuc/.test(n)) return 'curso'; if (/stand|espera|paus|suspend/.test(n)) return 'pausa'; return 'pend'; }
const prioCat = p => { const n = norm(p); return n.startsWith('a') ? 'Alta' : n.startsWith('m') ? 'Media' : n.startsWith('b') ? 'Baja' : ''; };
const admin = () => user && user.role === 'admin';
const P = () => S.prefsBy[user.id] || (S.prefsBy[user.id] = defPrefs(user.role === 'admin'));
const isOpen = t => cat(t.estado) !== 'hecho' && t.avance < 100;
const isLate = t => isOpen(t) && t.vence && t.vence < today();
const board = id => S.boards.find(b => b.id === id);
const meeting = id => S.meetings.find(m => m.id === id);
const deptName = k => S.depts[k] ? `${S.depts[k]} (${k})` : (k || 'Sin subgerencia');
const mine = t => t.dept === user.dept;
const canAdvance = t => admin() || (mine(t) && (t.origin !== 'ger' || S.perms.avanceGer));
const canDefine = t => admin() || (mine(t) && t.origin !== 'ger' && S.perms.editar);
const canCreate = () => admin() || S.perms.crear;
const canImport = () => admin() || S.perms.importar;
const visTasks = () => S.tasks.filter(t => !(board(t.board) || {}).hidden && (admin() || t.dept === user.dept || t.transversal));
const visBoards = () => { const ids = new Set(visTasks().map(t => t.board)); return S.boards.filter(b => !b.hidden && (ids.has(b.id) || admin() || b.area === user.dept)); };
const visMeetings = () => S.meetings.filter(m => admin() || m.conv.includes(user.dept));
const lastH = t => t.hist[t.hist.length - 1] || { t: '', f: null };
const lastDate = t => { for (let i = t.hist.length - 1; i >= 0; i--) if (t.hist[i].f) return t.hist[i].f; return null; };
const avg = ts => ts.length ? Math.round(ts.reduce((a, t) => a + t.avance, 0) / ts.length) : 0;
const stLabel = t => isLate(t) ? 'Vencida' : (t.estado || 'Sin estado');
const cumpl = t => t.closed && t.vence ? (t.closed <= t.vence ? 'A tiempo' : 'Fuera de plazo') : '';
const CANAL = { app: 'la aplicación', correo: 'correo electrónico', whatsapp: 'WhatsApp', chatbot: 'el chatbot de CRE' };
const PRONTO = { whatsapp: true, chatbot: true };
const canalTxt = () => { const c = Object.keys(CANAL).filter(k => P().canales[k] && !PRONTO[k]).map(k => k === 'correo' && P().correo ? `${CANAL[k]} (${P().correo})` : CANAL[k]); return c.length > 1 ? c.slice(0, -1).join(', ') + ' y ' + c[c.length - 1] : c[0] || CANAL.app; };
function defPrefs(isAdmin) { return { done: false, chart: 'circulo', canales: { app: true, correo: false, whatsapp: false, chatbot: false }, size: 'normal', dias: 2, grupo: 'responsable',
  bloques: { kpis: true, subg: isAdmin, tableros: !isAdmin, dist: true, evol: true, reunion: true, venc: false, com: false, grupos: false, datos: false }, cols: { resp: true, vence: true, prio: false }, nav: { reportes: true, comunicacion: true, recordatorios: true } }; }

/* ---------- base de datos compartida (Supabase) ---------- */
const SB_URL = 'https://vbcpjucwoaovboymlsti.supabase.co', SB_KEY = 'sb_publishable_2enDehigG5j_QYKSUDcLGw_RT5xBxSo';
const SB_LIB = 'https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2.118.0/dist/umd/supabase.js';
let sb = null, snap = null, chain = Promise.resolve(), syncTimer = null, busySync = false, lastSync = 0, reloadTimer = null, rtChan = null, entering = false, recovering = false;
const isUUID = s => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(s || ''));
const newId = () => (window.crypto && crypto.randomUUID) ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
const nz = v => v === '' || v === undefined ? null : v;
const num = v => Number.isFinite(+v) && v !== null && v !== '' ? Math.max(0, Math.min(100, Math.round(+v))) : null;
const TB = { subgerencias: { key: 'sigla', ins: false, del: false }, permisos: { key: 'id', ins: false, del: false }, usuarios_iniciales: { key: 'email' },
  tableros: { key: 'id' }, reuniones: { key: 'id' }, tareas: { key: 'id' }, avances: { key: 'id' }, anuncios: { key: 'id' }, respuestas: { key: 'id' }, preferencias: { key: 'usuario', upsert: true } };
const ORDER = Object.keys(TB);
const seedDepts = () => JSON.parse($('#seed').textContent).depts;

/* estado de la app -> filas de la base */
function toRows() { const R = {};
  R.subgerencias = Object.entries(S.depts).map(([sigla, nombre]) => ({ sigla, nombre }));
  R.permisos = [{ id: true, crear: !!S.perms.crear, editar: !!S.perms.editar, importar: !!S.perms.importar, avance_ger: !!S.perms.avanceGer }];
  if (admin()) R.usuarios_iniciales = S.autorizados.map(a => ({ email: a.email, nombre: a.nombre, rol: a.rol, subgerencia: a.rol === 'gerente' ? null : a.subgerencia }));
  R.tableros = S.boards.map(b => ({ id: b.id, nombre: b.name, subgerencia: nz(b.area), hoja: nz(b.sheet), fila_encabezado: b.headerRow ?? null, columnas: b.cols || {}, columnas_extra: b.extraCols || [], estados: b.estados || [], prioridades: b.prioridades || [], responsables: b.responsables || [], oculto: !!b.hidden, auto: !!b.auto }));
  R.reuniones = S.meetings.map(m => ({ id: m.id, titulo: m.titulo, fecha: m.fecha, hora: m.hora, modalidad: m.modalidad, enlace: m.link || '', agenda: m.agenda || '', estado: m.estado, convocadas: m.conv || [] }));
  R.tareas = []; R.avances = [];
  S.tasks.forEach(t => { R.tareas.push({ id: t.id, tablero: t.board, titulo: t.title, estado: t.estado || '', prioridad: t.prioridad || '', responsable: t.responsable || '', subgerencia: t.dept, inicio: nz(t.inicio), vence: nz(t.vence), avance: num(t.avance) || 0, detalle: t.detalle || '', comentario: t.comentario || '', extra: t.extra || {}, reunion: nz(t.meeting), cierre: nz(t.closed), transversal: !!t.transversal, origen: t.origin === 'ger' ? 'ger' : 'sub', fila_excel: (t.src && t.src.row) || null, clave_excel: t.key || null, cambios: t.dirty || {} });
    t.hist.forEach((h, i) => { if (!h.id) h.id = newId(); R.avances.push({ id: h.id, tarea: t.id, fecha: nz(h.f), porcentaje: num(h.p), texto: h.t || '', autor: h.by || '', reunion: nz(h.m), evidencia_ruta: h.ev || null, evidencia_nombre: h.evName || null, orden: i }); }); });
  R.anuncios = S.anuncios.map(a => ({ id: a.id, titulo: a.titulo, texto: a.texto, fecha: a.fecha, para: a.para || [], pedir_confirmacion: !!a.confirmar }));
  R.respuestas = []; S.anuncios.forEach(a => a.resp.forEach(r => { if (!r.id) r.id = newId(); R.respuestas.push({ id: r.id, anuncio: a.id, subgerencia: r.area, tipo: r.tipo, texto: r.texto || '', fecha: r.fecha }); }));
  R.preferencias = S.prefsBy[user.id] ? [{ usuario: user.id, datos: S.prefsBy[user.id] }] : [];
  return R; }
function rowsMap(R) { const M = {}; for (const t in R) M[t] = new Map(R[t].map(r => [String(r[TB[t].key]), JSON.stringify(r)])); return M; }

/* filas de la base -> estado de la app */
function mergePrefs(base, d) { const o = { ...base, ...(d || {}) }; ['canales', 'bloques', 'cols', 'nav'].forEach(k => { o[k] = { ...base[k], ...((d || {})[k] || {}) }; }); return o; }
function fromDb(D, meId) {
  const order = Object.keys(seedDepts()), rank = k => { const i = order.indexOf(k); return i < 0 ? 99 : i; };
  const depts = {}; D.subgerencias.slice().sort((a, b) => rank(a.sigla) - rank(b.sigla) || a.sigla.localeCompare(b.sigla)).forEach(s => { depts[s.sigla] = s.nombre; });
  const users = D.perfiles.filter(p => p.estado !== 'pendiente').map(p => ({ id: p.id, email: p.email, nombre: p.nombre, username: p.email.split('@')[0], role: p.rol === 'gerente' ? 'admin' : 'dept', dept: p.subgerencia || '' }))
    .sort((a, b) => (a.role === 'admin' ? -1 : 0) - (b.role === 'admin' ? -1 : 0) || rank(a.dept) - rank(b.dept) || a.nombre.localeCompare(b.nombre));
  const pm = D.permisos[0] || {}, perms = { crear: pm.crear !== false, editar: pm.editar !== false, importar: pm.importar !== false, avanceGer: pm.avance_ger !== false };
  const byC = (a, b) => String(a.creado || '').localeCompare(String(b.creado || ''));
  const boards = D.tableros.slice().sort(byC).map(b => ({ id: b.id, name: b.nombre, sheet: b.hoja || null, area: b.subgerencia || '', headerRow: b.fila_encabezado ?? undefined, cols: b.columnas || {}, extraCols: b.columnas_extra || [], estados: b.estados || [], prioridades: b.prioridades || [], responsables: b.responsables || [], hidden: !!b.oculto, auto: !!b.auto }));
  const H = {}; D.avances.forEach(a => (H[a.tarea] = H[a.tarea] || []).push(a));
  const tasks = D.tareas.slice().sort((a, b) => byC(b, a) || (a.fila_excel ?? 1e9) - (b.fila_excel ?? 1e9)).map(t => ({ id: t.id, board: t.tablero, title: t.titulo, estado: t.estado, prioridad: t.prioridad, responsable: t.responsable, dept: t.subgerencia, inicio: t.inicio, vence: t.vence, avance: t.avance, detalle: t.detalle, comentario: t.comentario, extra: t.extra || {},
    hist: (H[t.id] || []).sort((a, b) => (a.orden - b.orden) || byC(a, b)).map(a => { const h = { id: a.id, f: a.fecha, p: a.porcentaje, t: a.texto, by: a.autor }; if (a.reunion) h.m = a.reunion; if (a.evidencia_ruta) { h.ev = a.evidencia_ruta; h.evName = a.evidencia_nombre || 'evidencia'; } return h; }),
    src: t.fila_excel ? { row: t.fila_excel } : null, key: t.clave_excel || undefined, dirty: t.cambios || {}, meeting: t.reunion || '', closed: t.cierre, transversal: !!t.transversal, origin: t.origen }));
  const meetings = D.reuniones.slice().sort((a, b) => (a.fecha + a.hora).localeCompare(b.fecha + b.hora)).map(m => ({ id: m.id, titulo: m.titulo, fecha: m.fecha, hora: m.hora, modalidad: m.modalidad, estado: m.estado, link: m.enlace, agenda: m.agenda, conv: m.convocadas || [] }));
  const RS = {}; D.respuestas.forEach(r => (RS[r.anuncio] = RS[r.anuncio] || []).push({ id: r.id, area: r.subgerencia, tipo: r.tipo, texto: r.texto, fecha: r.fecha }));
  const anuncios = D.anuncios.slice().sort(byC).map(a => ({ id: a.id, de: 'GC', fecha: a.fecha, titulo: a.titulo, texto: a.texto, para: a.para || [], confirmar: a.pedir_confirmacion, resp: RS[a.id] || [] }));
  const me = users.find(u => u.id === meId), pr = D.preferencias.find(p => p.usuario === meId), prefsBy = {};
  if (me) prefsBy[meId] = mergePrefs(defPrefs(me.role === 'admin'), pr && pr.datos);
  const autorizados = (D.usuarios_iniciales || []).map(a => ({ email: a.email, nombre: a.nombre, rol: a.rol, subgerencia: a.subgerencia || '' }))
    .sort((a, b) => (a.rol === 'gerente' ? -1 : 0) - (b.rol === 'gerente' ? -1 : 0) || rank(a.subgerencia) - rank(b.subgerencia) || a.email.localeCompare(b.email));
  const solicitudes = D.perfiles.filter(p => p.estado === 'pendiente').map(p => ({ id: p.id, email: p.email, nombre: p.nombre, subgerencia: p.subgerencia || '' }));
  return { v: 4, depts, users, solicitudes, perms, prefsBy, boards, tasks, meetings, anuncios, autorizados, tplSource: get(LS_TPL) ? 'import' : 'none' };
}
async function fetchAll(t, key) { let out = [], from = 0;
  for (;;) { const { data, error } = await sb.from(t).select('*').order(key, { ascending: true }).range(from, from + 999); if (error) throw error; out = out.concat(data || []); if (!data || data.length < 1000) return out; from += 1000; } }
async function reloadAll(meId = user && user.id, retried = false) {
  const keys = { subgerencias: 'sigla', perfiles: 'id', permisos: 'id', preferencias: 'usuario' }, D = {};
  await Promise.all(['subgerencias', 'perfiles', 'permisos', 'tableros', 'reuniones', 'tareas', 'avances', 'anuncios', 'respuestas', 'preferencias'].map(async n => { D[n] = await fetchAll(n, keys[n] || 'id'); }));
  let me = D.perfiles.find(p => p.id === meId);
  if (me && me.estado === 'pendiente') { const e = new Error('pendiente'); e.perfil = me; throw e; }
  if (!me) { if (retried) throw new Error('perfil'); const { data } = await sb.rpc('recuperar_perfil'); if (data !== true) throw new Error('perfil'); return reloadAll(meId, true); }
  D.usuarios_iniciales = me.rol === 'gerente' ? await fetchAll('usuarios_iniciales', 'email') : [];
  S = fromDb(D, meId); user = S.users.find(u => u.id === meId); snap = rowsMap(toRows()); }

/* guardar: compara con lo último guardado y manda solo los cambios */
function save() { clearTimeout(syncTimer); syncTimer = setTimeout(syncNow, 400); }
function syncNow() { clearTimeout(syncTimer); syncTimer = null; chain = chain.then(doSync, doSync); return chain; }
const flush = () => syncTimer ? syncNow() : chain;
const must = async q => { const { error } = await q; if (error) throw error; };
async function doSync() {
  if (!sb || !user || !snap) return; busySync = true; lastSync = Date.now();
  try { const cur = rowsMap(toRows());
    for (const t of ORDER) { const a = snap[t] || new Map(), b = cur[t], sp = TB[t]; if (!b) continue; const ins = [], upd = [];
      for (const [k, j] of b) { if (!a.has(k)) ins.push(JSON.parse(j)); else if (a.get(k) !== j) upd.push(JSON.parse(j)); }
      if (sp.upsert) { if (ins.length + upd.length) await must(sb.from(t).upsert(ins.concat(upd))); continue; }
      if (sp.ins !== false) for (let i = 0; i < ins.length; i += 1000) await must(sb.from(t).insert(ins.slice(i, i + 1000)));
      for (const r of upd) await must(sb.from(t).update(r).eq(sp.key, r[sp.key])); }
    for (const t of ORDER.slice().reverse()) { const a = snap[t], b = cur[t], sp = TB[t]; if (!a || !b || sp.del === false) continue;
      let gone = [...a.keys()].filter(k => !b.has(k));
      if (t === 'avances') { const tk = new Set(cur.tareas.keys()); gone = gone.filter(k => tk.has(JSON.parse(a.get(k)).tarea)); }
      for (let i = 0; i < gone.length; i += 200) await must(sb.from(t).delete().in(sp.key, gone.slice(i, i + 200))); }
    snap = cur;
  } catch (e) { toast('No se pudo guardar el último cambio: ' + errTxt(e) + ' Se volvió a cargar lo guardado.'); try { await reloadAll(); render(); } catch (e2) { } }
  finally { busySync = false; lastSync = Date.now(); } }
function errTxt(e) { const m = String((e && (e.message || e.error_description)) || e || '');
  if (/Failed to fetch|NetworkError|network/i.test(m)) return 'no hay conexión con la base de datos.';
  if (/al menos un gerente/i.test(m)) return 'debe quedar al menos un gerente.';
  if (/row-level security|permission denied|Solo Gerencia|protegid/i.test(m)) return 'tu rol no tiene permiso para ese cambio.';
  return m.endsWith('.') ? m : m + '.'; }

/* cambios hechos por otras personas: se recargan solos */
function subscribe() { if (rtChan) sb.removeChannel(rtChan); rtChan = sb.channel('organizador').on('postgres_changes', { event: '*', schema: 'public' }, onRemote).subscribe(); }
function onRemote() { if (busySync || syncTimer || Date.now() - lastSync < 2500) return; clearTimeout(reloadTimer); reloadTimer = setTimeout(remoteReload, 800); }
async function remoteReload() { if (!user) return; const a = document.activeElement;
  if (busySync || syncTimer || (a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && a.id !== 'q')) { reloadTimer = setTimeout(remoteReload, 3000); return; }
  try { await reloadAll(); if (user) render(); } catch (e) { } }

/* entrar y salir */
async function enter(session) { if (entering) return; entering = true; ui.login = 'cargando'; ui.msg = ''; render();
  try { const s = session || (await sb.auth.getSession()).data.session; if (!s) { ui.login = 'entrar'; return render(); }
    await reloadAll(s.user.id); subscribe(); ui.login = 'entrar'; ui.ok = '';
    const h = location.hash.replace('#', ''); if (h && !NAV.some(n => n && n[0] === h)) history.replaceState(null, '', '#dashboard'); go();
  } catch (e) { user = null; S = null; ui.login = 'entrar';
    if (e && e.message === 'pendiente') { ui.login = 'espera'; ui.espera = { nombre: e.perfil.nombre, subgerencia: e.perfil.subgerencia ? `${e.perfil.subgerencia} · ${seedDepts()[e.perfil.subgerencia] || ''}` : '' }; }
    else if (e && e.message === 'perfil') { try { await sb.auth.signOut(); } catch (x) { } ui.msg = 'Tu cuenta no tiene acceso. Si crees que es un error, habla con Gerencia.'; }
    else ui.msg = 'No se pudo cargar la información: ' + errTxt(e);
    render(); }
  finally { entering = false; } }
function leave() { user = null; S = null; snap = null; if (rtChan && sb) { sb.removeChannel(rtChan); rtChan = null; } clearTimeout(syncTimer); syncTimer = null;
  Object.assign(ui, { panel: null, meet: null, msg: '', imp: null, ob: null, board: 'todos', login: 'entrar', f: { dept: '', prio: '', from: '', to: '' } }); render(); }
function authTxt(e, m) { const s = String((e && e.message) || e || '');
  if (/Invalid login credentials/i.test(s)) return 'Correo o contraseña incorrectos.';
  if (/Email not confirmed/i.test(s)) return 'Falta confirmar el correo. Abre el enlace que te llegó y vuelve a intentar.';
  if (/no autorizado|Database error saving new user|unexpected_failure/i.test(s)) return 'Ese correo no está autorizado. Pide a Gerencia que lo agregue en Configuración.';
  if (/already registered|already been registered/i.test(s)) return 'Ese correo ya tiene cuenta. Inicia sesión o usa Olvidé mi contraseña.';
  if (/rate limit|too many|security purposes/i.test(s)) return 'Se hicieron demasiados intentos. Espera unos minutos y vuelve a probar.';
  if (/weak|at least|should be/i.test(s) && m !== 'entrar') return 'La contraseña es muy débil. Usa al menos 8 caracteres, con letras y números.';
  if (/Failed to fetch|NetworkError/i.test(s)) return 'No hay conexión con la base de datos. Revisa internet.';
  return s || 'Algo salió mal. Vuelve a intentar.'; }
async function boot() {
  $('#logoImg').src = LOGO; ui.login = 'cargando'; recovering = /type=recovery/.test(location.hash); render();
  try { await loadScript(SB_LIB, 'supabase'); } catch (e) { ui.login = 'entrar'; ui.msg = 'No se pudo cargar la conexión. Revisa internet y recarga la página.'; return render(); }
  sb = window.supabase.createClient(SB_URL, SB_KEY, { auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: true } });
  sb.auth.onAuthStateChange((ev, session) => {
    if (ev === 'PASSWORD_RECOVERY') { recovering = true; user = null; S = null; ui.login = 'nueva'; ui.msg = ''; setTimeout(render, 0); }
    else if (ev === 'SIGNED_IN' && !user && !recovering) setTimeout(() => enter(session), 0);
    else if (ev === 'SIGNED_OUT' && user) setTimeout(leave, 0); });
  const { data } = await sb.auth.getSession();
  if (recovering) { ui.login = 'nueva'; return render(); }
  if (data && data.session) return enter(data.session);
  ui.login = 'entrar'; render(); }
const rolOpts = a => `<option value="gerente" ${a.rol === 'gerente' ? 'selected' : ''}>Gerente</option>${Object.keys(S.depts).map(k => `<option value="${k}" ${a.rol !== 'gerente' && a.subgerencia === k ? 'selected' : ''}>Subgerente ${k}</option>`).join('')}`;

/* ---------- piezas visuales ---------- */
function prog(p, size = 'm', style = P().chart) {
  p = Math.round(p); const dn = p >= 100 ? ' done' : '';
  if (style === 'barra') return `<span class="bar ${size}${dn}" role="img" aria-label="${p}% de avance"><span class="bar-t"><i style="width:${p}%"></i></span><b>${p}%</b></span>`;
  if (style === 'linea') return `<span class="line ${size}${dn}" role="img" aria-label="${p}% de avance"><span class="line-t"><i style="width:${p}%"></i><u style="left:${p}%"></u></span><b>${p}%</b></span>`;
  const r = size === 'l' ? 36 : 18, sw = size === 'l' ? 9 : 5, w = (r + sw) * 2, c = 2 * Math.PI * r, col = p >= 100 ? 'var(--good)' : 'var(--accent)';
  return `<span class="ring ${size}" role="img" aria-label="${p}% de avance"><svg width="${w}" height="${w}" viewBox="0 0 ${w} ${w}"><circle cx="${w / 2}" cy="${w / 2}" r="${r}" fill="none" stroke="var(--track)" stroke-width="${sw}"/><circle cx="${w / 2}" cy="${w / 2}" r="${r}" fill="none" stroke="${col}" stroke-width="${sw}" stroke-linecap="round" stroke-dasharray="${(c * p / 100).toFixed(1)} ${c.toFixed(1)}" transform="rotate(-90 ${w / 2} ${w / 2})"/></svg><b>${p}%</b></span>`;
}
const pill = t => `<span class="pill ${isLate(t) ? 'venc' : t.avance >= 100 ? 'hecho' : cat(t.estado)}">${esc(stLabel(t))}</span>`;
/* semáforo de días */
function light(t) { if (!isOpen(t)) return `<span class="pill ok">Cerrada</span>`; if (!t.vence) return `<span class="pill neutral">Sin vencimiento</span>`; const d = diffDays(t.vence, today());
  return d < 0 ? `<span class="pill venc">${-d} ${d === -1 ? 'día' : 'días'} de retraso</span>` : d === 0 ? `<span class="pill amber">Vence hoy</span>` : d <= 3 ? `<span class="pill amber">${d} ${d === 1 ? 'día' : 'días'}</span>` : `<span class="pill ok">${d} días</span>`; }
const ICON = {
  dashboard: '<path d="M4 13h6V4H4zM14 20h6v-9h-6zM4 20h6v-3H4zM14 7h6V4h-6z"/>', tareas: '<path d="M9 6h11M9 12h11M9 18h11M4 6l1 1 2-2M4 12l1 1 2-2M4 18l1 1 2-2"/>',
  calendario: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>', comunicacion: '<path d="M4 5h16v11H9l-5 4z"/>', reportes: '<path d="M6 3h9l4 4v14H6zM14 3v5h5M9 13h7M9 17h7"/>',
  recordatorios: '<path d="M6 17V11a6 6 0 0 1 12 0v6l2 2H4zM10 21h4"/>', excel: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M9 9l6 6M15 9l-6 6"/>',
  configuracion: '<circle cx="12" cy="12" r="3"/><path d="M12 3v3M12 18v3M3 12h3M18 12h3M5.6 5.6l2.1 2.1M16.3 16.3l2.1 2.1M5.6 18.4l2.1-2.1M16.3 7.7l2.1-2.1"/>', guia: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.7.4-1 1-1 1.7M12 17h.01"/>'
};
const NAV = [['dashboard', 'Dashboard'], ['calendario', 'Calendario'], ['tareas', 'Tareas'], ['reportes', 'Reportes'], null, ['comunicacion', 'Comunicación'], ['recordatorios', 'Recordatorios'], ['excel', 'Excel'], null, ['configuracion', 'Configuración'], ['guia', 'Guía de uso']];
function toast(msg) { document.querySelectorAll('.toast').forEach(x => x.remove()); const el = document.createElement('div'); el.className = 'toast'; el.setAttribute('role', 'status'); el.textContent = msg; document.body.appendChild(el); setTimeout(() => el.remove(), 4500); }
const proximas = dias => { const t = today(); return visTasks().filter(x => isOpen(x) && x.vence && x.vence >= t && diffDays(x.vence, t) <= dias).sort((a, b) => a.vence.localeCompare(b.vence)); };
const vencidas = () => visTasks().filter(isLate).sort((a, b) => b.vence.localeCompare(a.vence));
const sinResponder = () => admin() ? 0 : S.anuncios.filter(a => a.para.includes(user.dept) && !a.resp.some(r => r.area === user.dept)).length;
const alertCount = () => visTasks().filter(t => isOpen(t) && t.vence && diffDays(t.vence, today()) <= 3).length;
function head(title, sub, actions = '') { return `<div class="head"><div><div class="eyebrow">Gerencia de Gestión Comercial</div><h1>${title}</h1><p>${sub}</p></div><div class="row">${actions}<a class="btn quiet sm" href="#recordatorios">Alertas (${alertCount()})</a></div></div>`; }
const options = (arr, val) => arr.map(x => `<option ${x === val ? 'selected' : ''}>${esc(x)}</option>`).join('');
const deptOptions = (val, all) => (all ? `<option value="">${all}</option>` : '') + Object.keys(S.depts).map(k => `<option value="${k}" ${k === val ? 'selected' : ''}>${esc(deptName(k))}</option>`).join('');

/* ---------- navegación ---------- */
function renderNav() {
  const al = proximas(P().dias).length, sr = sinResponder();
  $('#nav').innerHTML = NAV.map(n => { if (!n) return '<hr>'; const [k, l] = n; if (P().nav[k] === false) return '';
    const c = k === 'recordatorios' && al ? al : k === 'comunicacion' && sr ? sr : 0;
    return `<a href="#${k}" ${route === k ? 'aria-current="page"' : ''}><svg viewBox="0 0 24 24" aria-hidden="true">${ICON[k]}</svg>${l}${c ? `<span class="count" aria-label="${c} pendientes">${c}</span>` : ''}</a>`; }).join('');
  $('#who').innerHTML = `<div><b>${esc(user.nombre)}</b><small>${admin() ? 'Gerente' : 'Subgerente · ' + esc(user.dept)}</small></div><button class="btn sm" data-act="logout">Salir</button>`;
  $('#brandTxt').innerHTML = `CRE · ${admin() ? 'GC' : esc(user.dept)}<small>${admin() ? 'Gerencia de Gestión Comercial' : esc(S.depts[user.dept] || '')}</small>`;
  document.documentElement.dataset.size = P().size;
}
let busy = false, again = false;
function render() { if (busy) { again = true; return; } busy = true; try { render0(); } finally { busy = false; } if (again) { again = false; render(); } }
function render0() {
  if (!user) { $('#shell').hidden = true; document.documentElement.dataset.size = 'normal'; $('#layer').innerHTML = vLogin(); return; }
  $('#shell').hidden = false; renderNav();
  const V = { dashboard: vDash, calendario: vCal, tareas: vTareas, reportes: vReportes, comunicacion: vCom, recordatorios: vRec, excel: vExcel, configuracion: vConfig, guia: vGuia };
  $('#main').innerHTML = (V[route] || vDash)(); layer0();
}
function renderLayer() { if (busy) { again = true; return; } busy = true; try { layer0(); } finally { busy = false; } if (again) { again = false; render(); } }
function layer0() { let h = ''; if (!user) h = vLogin(); else if (!P().done) h = vOnboarding(); else if (ui.panel) h = ui.panel.type === 'task' ? vTaskPanel() : vMeetPanel(); $('#layer').innerHTML = h; }
function go() { const h = location.hash.replace('#', ''); route = NAV.some(n => n && n[0] === h) ? h : 'dashboard'; if (route !== 'calendario') ui.meet = null; ui.panel = null; render(); window.scrollTo(0, 0); }

/* ---------- ENTRADA ---------- */
function vLogin() { const m = ui.login || 'entrar', PW = 'style="background:var(--surface);border:2px solid var(--line);border-radius:8px;padding:.5rem .65rem;min-height:2.7rem;width:100%"';
  const inp = (id, lbl, type, ac) => `<label class="f">${lbl}<input type="${type}" id="${id}" autocomplete="${ac}" required ${PW}></label>`;
  const link = (mode, txt) => `<button type="button" class="btn sm quiet" data-act="lgMode" data-id="${mode}">${txt}</button>`;
  let body;
  if (m === 'cargando') body = `<p class="muted" role="status">Conectando con la base de datos…</p>`;
  else if (m === 'espera') body = `<div class="stack" style="gap:.8rem"><h2>Tu cuenta está en espera</h2><p>Hola ${esc(ui.espera ? ui.espera.nombre : '')}. Gerencia tiene que aprobar tu cuenta${ui.espera && ui.espera.subgerencia ? ` para <b>${esc(ui.espera.subgerencia)}</b>` : ''}. Cuando te avisen, pulsa <b>Ya me aprobaron</b>.</p><button class="btn pri" type="button" data-act="lgRetry">Ya me aprobaron</button></div><div class="row">${link('salir', 'Salir')}</div>`;
  else if (m === 'nueva') body = `<form id="loginForm" class="stack" style="gap:.8rem"><h2>Crea tu contraseña nueva</h2>${inp('lgPass', 'Contraseña nueva (mínimo 8 caracteres)', 'password', 'new-password')}${inp('lgPass2', 'Repetir la contraseña', 'password', 'new-password')}<button class="btn pri" type="submit">Guardar contraseña</button></form>`;
  else if (m === 'olvido') body = `<form id="loginForm" class="stack" style="gap:.8rem"><h2>Olvidé mi contraseña</h2><p class="small muted">Te enviamos un enlace a tu correo para crear una contraseña nueva.</p>${inp('lgEmail', 'Correo', 'email', 'email')}<button class="btn pri" type="submit">Enviar enlace</button></form><div class="row">${link('entrar', 'Volver a Iniciar sesión')}</div>`;
  else if (m === 'crear') body = `<form id="loginForm" class="stack" style="gap:.8rem"><h2>Crear mi cuenta</h2><p class="small muted">Usa tu propio correo. Gerencia aprueba tu cuenta antes de que veas la información.</p>${inp('lgNombre', 'Tu nombre y apellido', 'text', 'name')}<label class="f">Tu subgerencia<select id="lgSub" required ${PW}><option value="">Elige una</option>${Object.entries(seedDepts()).map(([k, v]) => `<option value="${k}">${k} · ${esc(v)}</option>`).join('')}</select></label>${inp('lgEmail', 'Correo', 'email', 'email')}${inp('lgPass', 'Contraseña (mínimo 8 caracteres)', 'password', 'new-password')}${inp('lgPass2', 'Repetir la contraseña', 'password', 'new-password')}<button class="btn pri" type="submit">Crear mi cuenta</button></form><div class="row">${link('entrar', 'Ya tengo cuenta')}</div>`;
  else body = `<form id="loginForm" class="stack" style="gap:.8rem">${inp('lgEmail', 'Correo', 'email', 'username')}${inp('lgPass', 'Contraseña', 'password', 'current-password')}<button class="btn pri" type="submit">Iniciar sesión</button></form><div class="row">${link('crear', 'Crear mi cuenta')}${link('olvido', 'Olvidé mi contraseña')}</div>`;
  return `<div class="ob"><div class="login-card"><img src="${LOGO}" alt="Logo de CRE"><div><h1>Gestión Comercial</h1><p class="muted">Reuniones y seguimiento de tareas · CRE R.L.</p></div>${body}
  ${ui.msg ? `<p class="note" role="alert" style="background:var(--bad-soft)">${esc(ui.msg)}</p>` : ''}${ui.ok ? `<p class="note" role="status">${esc(ui.ok)}</p>` : ''}</div></div>`; }
function vOnboarding() { const o = ui.ob || (ui.ob = { step: 0 }), p = P();
  const steps = [`<h1>Hola, ${esc(user.nombre.split(' ')[0])}</h1><p>Tres preguntas cortas para dejar la aplicación a tu gusto. Todo se puede cambiar después en Configuración.</p><h2>¿Cómo prefieres ver el avance?</h2><p class="muted">Así se muestra una tarea que va en 65%.</p>${optBtns('chart', CHART_OPTS(), p.chart)}`,
    `<h1>¿Por dónde quieres los recordatorios?</h1><p>Puedes elegir varios. Se avisa ${p.dias} días antes de que venza una tarea. Si eliges Correo, escribe tu dirección.</p>${canalBtns()}`,
    `<h1>¿Qué tamaño de letra te resulta cómodo?</h1><p>Este texto cambia al elegir.</p>${optBtns('size', SIZE_OPTS, p.size)}`];
  return `<div class="ob"><div class="ob-card" role="dialog" aria-modal="true" aria-label="Cuestionario inicial"><div class="steps" aria-hidden="true">${steps.map((_, i) => `<i class="${i <= o.step ? 'on' : ''}"></i>`).join('')}</div><p class="muted small">Pregunta ${o.step + 1} de ${steps.length}</p>${steps[o.step]}<div class="row" style="justify-content:space-between">${o.step ? '<button class="btn quiet" data-act="obBack">Atrás</button>' : '<button class="btn quiet" data-act="obSkip">Saltar</button>'}<button class="btn pri" data-act="obNext">${o.step === steps.length - 1 ? 'Entrar a la aplicación' : 'Siguiente'}</button></div></div></div>`; }

/* ---------- DASHBOARD ---------- */
function miniTask(t, extra) { return `<button class="mini" data-act="open" data-id="${t.id}"><span class="mini-t">${esc(t.title)}<small>${extra}</small></span>${prog(t.avance)}</button>`; }
function lastMeeting() { const t = today(); return visMeetings().filter(m => m.estado === 'Finalizada' || (m.fecha <= t && m.estado !== 'Cancelada' && S.tasks.some(x => x.hist.some(h => h.m === m.id)))).sort((a, b) => (b.fecha + b.hora).localeCompare(a.fecha + a.hora))[0]; }
function vDash() {
  const B = P().bloques, ts = visTasks(), done = ts.filter(t => !isOpen(t)).length, late = ts.filter(isLate).length, pend = ts.length - done - late, pct = ts.length ? Math.round(done / ts.length * 100) : 0, al = proximas(P().dias), blocks = [];
  const kpis = B.kpis ? `<div class="kpis">${[['Reuniones realizadas', visMeetings().filter(m => m.estado === 'Finalizada').length, ''], ['Tareas asignadas', ts.length, ''], ['Cumplimiento global', pct + '%', ''], ['Vencidas críticas', ts.filter(t => isLate(t) && prioCat(t.prioridad) === 'Alta').length, 'alert']].map(([l, v, c]) => `<div class="card kpi ${v && c ? c : ''}"><small>${l}</small><div class="big">${v}</div></div>`).join('')}</div>` : '';
  if (B.subg) { const keys = Object.keys(S.depts).filter(k => admin() || k === user.dept);
    blocks.push(`<section class="card"><h2>Tareas por subgerencia</h2><div class="legend" style="margin:0 0 .5rem"><span><span class="dot" style="background:var(--accent)"></span>Realizadas</span><span><span class="dot" style="background:var(--mid)"></span>Pendientes</span><span><span class="dot" style="background:var(--bad)"></span>Vencidas</span></div>${keys.map(k => { const x = ts.filter(t => t.dept === k), r = x.filter(t => !isOpen(t)).length, v = x.filter(isLate).length, p = x.length - r - v, w = n => x.length ? n / x.length * 100 : 0;
      return `<button class="srow" data-act="subg" data-id="${k}" title="${esc(S.depts[k])}: ${r} realizadas, ${p} pendientes, ${v} vencidas"><b>${k}</b><span class="stk" role="img" aria-label="${r} realizadas, ${p} pendientes, ${v} vencidas"><i style="width:${w(r)}%;background:var(--accent)"></i><i style="width:${w(p)}%;background:var(--mid)"></i><i style="width:${w(v)}%;background:var(--bad)"></i></span><span style="text-align:right">${x.length}</span></button>`; }).join('')}</section>`); }
  if (B.tableros) blocks.push(`<section class="card"><h2>Avance por tablero</h2>${visBoards().map(b => { const bt = ts.filter(t => t.board === b.id), dn = bt.filter(t => !isOpen(t)).length; return `<button class="mini" data-act="board" data-id="${b.id}"><span class="mini-t">${esc(b.name)}<small>${dn} de ${bt.length} realizadas</small></span>${prog(avg(bt))}</button>`; }).join('') || '<p class="muted">Todavía no hay tableros.</p>'}</section>`);
  if (B.dist) { const r = 54, c = 2 * Math.PI * r, n = ts.length || 1, seg = (k, off, col) => k ? `<circle cx="70" cy="70" r="${r}" fill="none" stroke="${col}" stroke-width="22" stroke-dasharray="${(c * k / n).toFixed(1)} ${c.toFixed(1)}" stroke-dashoffset="${(-c * off / n).toFixed(1)}" transform="rotate(-90 70 70)"/>` : '';
    blocks.push(`<section class="card"><h2>Distribución general</h2><div class="row" style="gap:1.4rem;justify-content:center"><svg width="140" height="140" viewBox="0 0 140 140" role="img" aria-label="${done} realizadas, ${pend} pendientes, ${late} vencidas"><circle cx="70" cy="70" r="${r}" fill="none" stroke="var(--track)" stroke-width="22"/>${seg(done, 0, 'var(--accent)')}${seg(pend, done, 'var(--mid)')}${seg(late, done + pend, 'var(--bad)')}<text x="70" y="78" text-anchor="middle" font-size="24" font-weight="700" fill="var(--ink)" font-family="Archivo,sans-serif">${pct}%</text></svg><div class="stack" style="gap:.3rem"><span><span class="dot" style="background:var(--accent)"></span><b>${done}</b> realizadas</span><span><span class="dot" style="background:var(--mid)"></span><b>${pend}</b> pendientes</span><span><span class="dot" style="background:var(--bad)"></span><b>${late}</b> vencidas</span></div></div></section>`); }
  if (B.reunion) { const m = lastMeeting(), pd = m ? ts.filter(t => isOpen(t) && (t.meeting === m.id || t.hist.some(h => h.m === m.id))) : [];
    blocks.push(`<section class="card"><h2>Pendientes de la última reunión</h2>${m ? `<p class="muted small" style="margin-bottom:.4rem">${esc(m.titulo)} · ${fmtD(m.fecha)}</p>` + (pd.slice(0, 4).map(t => miniTask(t, light(t))).join('') || '<p>No quedó nada pendiente.</p>') + (pd.length > 4 ? `<p class="small muted">y ${pd.length - 4} más</p>` : '') : '<p class="muted">Todavía no hay reuniones finalizadas.</p>'}<p style="margin-top:.7rem"><a class="btn sm" href="#calendario">Ir al Calendario</a></p></section>`); }
  if (B.venc) { const ve = vencidas(); blocks.push(`<section class="card"><h2>Vencimientos</h2><div class="row" style="gap:2rem;margin-bottom:.6rem"><div><div class="big">${al.length}</div><span class="muted small">vencen en ${P().dias} días o menos</span></div><div><div class="big" style="color:var(--bad)">${ve.length}</div><span class="muted small">vencidas sin terminar</span></div></div>${al.slice(0, 4).map(t => miniTask(t, `Vence ${fmtD(t.vence)} · ${esc(t.responsable || 'Sin responsable')}`)).join('')}</section>`); }
  if (B.com) { const an = S.anuncios.filter(a => admin() || a.para.includes(user.dept)).sort((a, b) => b.fecha.localeCompare(a.fecha)).slice(0, 2);
    blocks.push(`<section class="card"><h2>Comunicación interna</h2>${an.map(a => { const mine = a.resp.find(r => r.area === user.dept); return `<div class="mini" style="cursor:default"><span class="mini-t">${esc(a.titulo)}<small>Gerencia · ${fmtD(a.fecha)}</small></span>${admin() ? `<span class="pill neutral">${a.resp.length} de ${a.para.length} respondieron</span>` : mine ? `<span class="pill hecho">Respondido</span>` : `<span class="pill pend">Sin responder</span>`}</div>`; }).join('') || '<p class="muted">Sin anuncios.</p>'}<p style="margin-top:.7rem"><a class="btn sm" href="#comunicacion">Abrir Comunicación</a></p></section>`); }
  if (B.grupos) { const opts = [['responsable', 'Responsable'], ['prioridad', 'Prioridad']]; const ex = new Set(); const dv = {}; ts.forEach(t => Object.entries(t.extra || {}).forEach(([k, v]) => { (dv[k] = dv[k] || new Set()).add(v); })); Object.keys(dv).forEach(k => { if (dv[k].size > 1 && dv[k].size <= 15) ex.add(k); }); ex.forEach(k => opts.push([k, k[0] + k.slice(1).toLowerCase()]));
    const g = P().grupo, m = {}; ts.forEach(t => { const v = (g === 'responsable' || g === 'prioridad' ? t[g] : (t.extra || {})[g]) || ''; if (!v) return; m[v] = m[v] || { n: 0, ab: 0 }; m[v].n++; if (isOpen(t)) m[v].ab++; });
    const rows = Object.entries(m).sort((a, b) => b[1].n - a[1].n).slice(0, 10), mx = Math.max(1, ...rows.map(r => r[1].n));
    blocks.push(`<section class="card"><h2>Tareas agrupadas <select id="grupoSel" data-ch="grupo" style="width:auto;min-height:2.2rem" aria-label="Agrupar por">${opts.map(o => `<option value="${esc(o[0])}" ${o[0] === g ? 'selected' : ''}>por ${esc(o[1])}</option>`).join('')}</select></h2>${rows.map(([k, v]) => `<div class="hbar"><span>${esc(k)}</span><span class="bar-t"><i style="width:${v.n / mx * 100}%"></i></span><span><b>${v.n}</b> <span class="muted">(${v.ab} abiertas)</span></span></div>`).join('') || '<p class="muted">Sin datos para agrupar.</p>'}</section>`); }
  if (B.datos) { const inc = [['Dicen estar realizadas pero el avance es menor a 100%', ts.filter(t => cat(t.estado) === 'hecho' && t.avance < 100)], ['Avance de 100% pero el estado no dice realizada', ts.filter(t => t.avance >= 100 && cat(t.estado) !== 'hecho')], ['Abiertas sin fecha de vencimiento', ts.filter(t => isOpen(t) && !t.vence)], ['Sin responsable', ts.filter(t => !t.responsable)]];
    blocks.push(`<section class="card"><h2>Revisión de datos</h2>${inc.map(([l, a]) => `<div class="mini" style="cursor:default"><span class="mini-t" style="font-weight:400">${l}</span><span class="pill ${a.length ? 'pend' : 'hecho'}">${a.length}</span></div>`).join('')}<p class="small muted" style="margin-top:.5rem">Son datos del Excel que conviene corregir. La app no los cambia sola.</p></section>`); }
  let evol = '';
  if (B.evol) { const t0 = today(), y = +t0.slice(0, 4), mo = +t0.slice(5, 7), months = Array.from({ length: 6 }, (_, i) => { const d = new Date(Date.UTC(y, mo - 6 + i, 1)); return toISO(d).slice(0, 7); });
    const vals = months.map(m => { const x = ts.filter(t => t.vence && t.vence.startsWith(m)); return x.length ? { v: Math.round(x.filter(t => !isOpen(t) && (!t.closed || t.closed <= t.vence)).length / x.length * 100), n: x.length } : null; });
    const X = i => 60 + i * 100, Y = v => 130 - v, pts = vals.map((v, i) => v ? `${X(i)},${Y(v.v)}` : null).filter(Boolean);
    evol = `<section class="card" style="margin-top:1rem"><h2>Evolución mensual · tareas cumplidas por mes de vencimiento</h2><div class="scroll"><svg viewBox="0 0 600 175" width="100%" style="max-height:230px;min-width:26rem" role="img" aria-label="Porcentaje de tareas cumplidas en cada uno de los últimos seis meses">${[0, 50, 100].map(v => `<line x1="40" x2="585" y1="${Y(v)}" y2="${Y(v)}" stroke="var(--line)"/><text x="6" y="${Y(v) + 4}" font-size="11" fill="var(--muted)">${v}%</text>`).join('')}${pts.length > 1 ? `<polyline points="${pts.join(' ')}" fill="none" stroke="var(--accent)" stroke-width="3"/>` : ''}${vals.map((v, i) => `${v ? `<circle cx="${X(i)}" cy="${Y(v.v)}" r="5" fill="var(--accent)"><title>${v.v}% de ${v.n} tareas</title></circle><text x="${X(i)}" y="${Y(v.v) - 10}" font-size="11" font-weight="700" text-anchor="middle" fill="var(--ink)">${v.v}%</text>` : ''}<text x="${X(i)}" y="152" font-size="11" text-anchor="middle" fill="var(--muted)">${MESES[+months[i].slice(5) - 1].slice(0, 3)} ${months[i].slice(2, 4)}</text><text x="${X(i)}" y="167" font-size="10" text-anchor="middle" fill="var(--muted)">${v ? v.n + (v.n === 1 ? ' tarea' : ' tareas') : 'sin tareas'}</text>`).join('')}</svg></div><p class="small muted">Tareas realizadas dentro de plazo sobre las que vencían ese mes. Si el Excel no trae fecha de cierre, la tarea realizada se cuenta como cumplida.</p></section>`; }
  return head('Dashboard ejecutivo', `${esc(user.nombre)} · ${admin() ? 'Gerencia' : esc(deptName(user.dept))} · ${fmtD(today())}`, '<a class="btn quiet sm" href="#configuracion">Elegir qué ver aquí</a>') +
    (admin() && S.solicitudes.length ? `<div class="banner" style="margin-bottom:1rem"><span><b>${S.solicitudes.length === 1 ? '1 persona pide' : S.solicitudes.length + ' personas piden'} acceso a la aplicación.</b></span><a class="btn sm" href="#configuracion">Revisar solicitudes</a></div>` : '') +
    (al.length ? `<div class="banner" style="margin-bottom:1rem"><span><b>${al.length} ${al.length === 1 ? 'tarea vence' : 'tareas vencen'} en ${P().dias} días o menos.</b> Se avisa por ${canalTxt()}.</span><a class="btn sm" href="#recordatorios">Ver cuáles</a></div>` : '') +
    (!ts.length ? `<div class="card" style="margin-bottom:1rem"><h2>Todavía no hay tareas</h2><p style="max-width:65ch">${canCreate() ? 'Crea la primera en la sección Tareas con el botón Nueva tarea, o trae tu propio archivo en la sección Excel.' : 'Cuando Gerencia te asigne tareas aparecerán aquí.'}</p><div class="row" style="margin-top:.8rem"><a class="btn pri" href="#tareas">Ir a Tareas</a>${canImport() ? '<a class="btn" href="#excel">Importar mi Excel</a>' : ''}</div></div>` : '') +
    kpis + `<div class="grid2">${blocks.join('')}</div>` + evol + (!kpis && !blocks.length && !evol ? '<p class="muted">Ocultaste todos los bloques. Actívalos en Configuración.</p>' : '');
}

/* ---------- CALENDARIO Y REUNIONES ---------- */
function vCal() {
  if (ui.meet && ui.meet.acta) return vActa(ui.meet.id, true);
  if (ui.meet) return vMeetMode();
  const cur = ui.cursor, mode = ui.calMode, ms = visMeetings(), t0 = today(), dow = iso => (isoToDate(iso).getUTCDay() + 6) % 7; let days = [], title = `${MESES[+cur.slice(5, 7) - 1]} de ${cur.slice(0, 4)}`;
  if (mode === 'Mes') { const first = cur.slice(0, 8) + '01', off = dow(first), dim = new Date(Date.UTC(+cur.slice(0, 4), +cur.slice(5, 7), 0)).getUTCDate(), n = Math.ceil((off + dim) / 7) * 7; days = Array.from({ length: n }, (_, i) => addDays(first, i - off)); }
  else if (mode === 'Semana') { const st = addDays(cur, -dow(cur)); days = Array.from({ length: 7 }, (_, i) => addDays(st, i)); title = `Semana del ${fmt(st).slice(0, 5)} al ${fmt(days[6]).slice(0, 5)}`; }
  else if (mode === 'Día') { days = [cur]; title = `${fmtD(cur)}/${cur.slice(0, 4)}`; }
  const ev = m => `<button class="ev ${m.estado === 'Finalizada' ? 'fin' : m.estado === 'Cancelada' ? 'can' : ''}" data-act="openMeet" data-id="${m.id}">${esc(m.hora)} · ${esc(m.titulo)}</button>`;
  const dueOn = d => visTasks().filter(t => isOpen(t) && t.vence === d).length;
  const grid = mode === 'Agenda' ? `<div class="stack" style="gap:.4rem">${ms.slice().sort((a, b) => (a.fecha + a.hora).localeCompare(b.fecha + b.hora)).map(m => `<div class="mini" style="cursor:default"><span class="mini-t">${esc(m.titulo)}<small>${fmtD(m.fecha)}/${m.fecha.slice(0, 4)} · ${esc(m.hora)} · ${esc(m.modalidad)} · ${m.conv.map(esc).join(', ')}</small></span><span class="row"><span class="pill ${m.estado === 'Finalizada' ? 'hecho' : m.estado === 'Cancelada' ? 'venc' : 'curso'}">${esc(m.estado)}</span><button class="btn sm" data-act="openMeet" data-id="${m.id}">Abrir</button></span></div>`).join('') || '<p class="muted">No hay reuniones.</p>'}</div>`
    : `<div class="scroll"><div class="cal ${mode === 'Día' ? 'day' : ''}">${mode !== 'Día' ? ['Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb', 'Dom'].map(x => `<b>${x}</b>`).join('') : ''}${days.map(d => { const n = dueOn(d); return `<div class="cell ${d === t0 ? 'today' : ''} ${mode === 'Mes' && d.slice(0, 7) !== cur.slice(0, 7) ? 'out' : ''}"><b>${+d.slice(8)}</b>${ms.filter(m => m.fecha === d).sort((a, b) => a.hora.localeCompare(b.hora)).map(ev).join('')}${n ? `<button class="due" data-act="dueDay" data-id="${d}">${n} ${n === 1 ? 'tarea vence' : 'tareas vencen'}</button>` : ''}</div>`; }).join('')}</div></div>`;
  return head('Calendario', admin() ? 'Reuniones de la Gerencia y vencimientos de tareas.' : 'Reuniones a las que está convocada tu subgerencia y vencimientos de tus tareas.', admin() ? '<button class="btn pri" data-act="newMeet">Nueva reunión</button>' : '') +
    `<div class="stack"><section class="card"><div class="row" style="margin-bottom:.8rem"><button class="btn sm" data-act="calMove" data-id="-1" aria-label="Anterior">‹</button><button class="btn sm" data-act="calMove" data-id="1" aria-label="Siguiente">›</button><button class="btn quiet sm" data-act="calToday">Hoy</button><h2 style="flex:1;min-width:10rem">${mode === 'Agenda' ? 'Agenda' : title[0].toUpperCase() + title.slice(1)}</h2><select id="calMode" data-ch="calMode" style="width:auto;min-height:2.3rem" aria-label="Vista">${options(['Mes', 'Semana', 'Día', 'Agenda'], mode)}</select></div>${grid}</section>${ui.actaId ? vActa(ui.actaId) : ''}</div>`;
}
function meetDraft() { return { id: null, titulo: '', fecha: ui.cursor, hora: '09:00', modalidad: 'Presencial', link: '', agenda: '', estado: 'Programada', conv: [] }; }
function vMeetPanel() {
  const m = ui.panel.id ? meeting(ui.panel.id) : meetDraft(); if (!m) return ''; const isNew = !m.id;
  const der = isNew ? [] : visTasks().filter(t => t.meeting === m.id), rev = isNew ? 0 : S.tasks.reduce((a, t) => a + t.hist.filter(h => h.m === m.id).length, 0);
  const myDepts = admin() ? m.conv : [user.dept], qb = isNew ? [] : visBoards().map(b => [b, S.tasks.filter(t => t.board === b.id && isOpen(t) && canAdvance(t) && (!myDepts.length || myDepts.includes(t.dept))).length]).filter(x => x[1]);
  const safeLink = /^https:\/\//.test(m.link) ? `<a href="${esc(m.link)}" target="_blank" rel="noopener">${esc(m.link)}</a>` : esc(m.link);
  return `<div class="ovl" data-act="closeOvl"><aside class="panel" role="dialog" aria-modal="true" aria-label="Reunión">
  <div class="panel-top"><div class="stack" style="gap:.4rem"><span class="muted small">Reunión</span><h2>${isNew ? 'Nueva reunión' : esc(m.titulo)}</h2>${isNew ? '' : `<div class="row"><span class="pill ${m.estado === 'Finalizada' ? 'hecho' : m.estado === 'Cancelada' ? 'venc' : 'curso'}">${esc(m.estado)}</span><span class="muted small">${fmtD(m.fecha)}/${m.fecha.slice(0, 4)} · ${esc(m.hora)} · ${esc(m.modalidad)}</span></div>`}</div><button class="btn quiet sm" data-act="close">Cerrar</button></div>
  ${admin() ? `<section class="card"><h2>${isNew ? 'Datos de la reunión' : 'Editar reunión'}</h2><div class="stack" style="gap:.7rem"><label class="f">Título<input type="text" id="mpTit" value="${esc(m.titulo)}"></label><div class="fgrid"><label class="f">Fecha<input type="date" id="mpFecha" value="${m.fecha}"></label><label class="f">Hora<input type="text" id="mpHora" value="${esc(m.hora)}" placeholder="09:00" inputmode="numeric"></label><label class="f">Modalidad<select id="mpMod">${options(['Presencial', 'Virtual'], m.modalidad)}</select></label><label class="f">Estado<select id="mpEst">${options(['Programada', 'En curso', 'Finalizada', 'Cancelada'], m.estado)}</select></label></div><label class="f">Enlace (si es virtual)<input type="text" id="mpLink" value="${esc(m.link)}" placeholder="https://"></label>
    <fieldset style="border:0;padding:0;margin:0"><legend style="font-weight:700;font-size:.92rem;padding:0">Subgerencias convocadas</legend>${Object.keys(S.depts).map((k, i) => `<label class="c"><input type="checkbox" id="mpC${i}" ${m.conv.includes(k) ? 'checked' : ''}>${esc(deptName(k))}</label>`).join('')}</fieldset><label class="f">Agenda<textarea id="mpAg">${esc(m.agenda)}</textarea></label><div><button class="btn pri" data-act="meetSave">Guardar reunión</button></div></div></section>`
    : `<section class="card"><dl class="kv"><dt>Convocadas</dt><dd>${m.conv.map(k => esc(deptName(k))).join(', ')}</dd>${m.link ? `<dt>Enlace</dt><dd>${safeLink}</dd>` : ''}<dt>Agenda</dt><dd>${esc(m.agenda || 'Sin agenda')}</dd></dl></section>`}
  ${isNew ? '' : `<section class="card"><h2>Tareas derivadas de esta reunión <span class="pill neutral">${der.length}</span></h2>${der.map(t => miniTask(t, `${esc(t.dept)} · ${esc(t.responsable || 'Sin responsable')} · ${esc(stLabel(t))}`)).join('') || '<p class="muted">Todavía no se derivó ninguna tarea.</p>'}${admin() ? `<p style="margin-top:.8rem"><button class="btn" data-act="derivar" data-id="${m.id}">Derivar tarea</button></p>` : ''}</section>
  <section class="card"><h2>Revisar tareas en la reunión</h2><p class="muted small" style="margin-bottom:.6rem">La app muestra las tareas abiertas una por una para registrar el avance y arma el acta.</p>${qb.length ? `<div class="fgrid"><label class="f">Tablero a revisar<select id="mpBoard">${qb.map(([b, n]) => `<option value="${b.id}">${esc(b.name)} (${n} abiertas)</option>`).join('')}</select></label></div><div class="row" style="margin-top:.8rem"><button class="btn pri" data-act="meetStart" data-id="${m.id}">Empezar revisión</button>${rev ? `<button class="btn" data-act="acta" data-id="${m.id}">Ver acta</button>` : ''}</div>` : `<p>No hay tareas abiertas de las subgerencias convocadas.</p>${rev ? `<p style="margin-top:.6rem"><button class="btn" data-act="acta" data-id="${m.id}">Ver acta</button></p>` : ''}`}</section>`}
  </aside></div>`;
}
function vMeetMode() { const M = ui.meet, t = S.tasks.find(x => x.id === M.queue[M.i]), l = lastH(t);
  return `<div class="head"><div><div class="eyebrow">Reunión en curso</div><h1>${esc(M.titulo)}</h1><p>${fmtD(M.fecha)} · ${esc((board(t.board) || {}).name)} · tarea ${M.i + 1} de ${M.queue.length}</p></div><button class="btn" data-act="meetEnd">Terminar reunión</button></div>
  <div class="steps" style="margin-bottom:1rem" aria-hidden="true">${M.queue.length <= 40 ? M.queue.map((_, i) => `<i class="${i <= M.i ? 'on' : ''}"></i>`).join('') : `<i class="on" style="flex:${M.i + 1}"></i><i style="flex:${M.queue.length - M.i - 1}"></i>`}</div>
  <div class="stack"><section class="card"><div class="row" style="justify-content:space-between;align-items:flex-start;gap:1rem"><div class="stack" style="gap:.4rem;flex:1;min-width:14rem"><h2>${esc(t.title)}</h2><div class="row">${pill(t)}${light(t)}<span class="muted small">${esc(t.dept)} · ${esc(t.responsable || 'Sin responsable')}</span></div></div><div style="flex:1;min-width:9rem;max-width:16rem;display:flex;justify-content:flex-end">${prog(t.avance, 'l')}</div></div>
  <p class="note" style="margin-top:.8rem"><b>Último avance (${lastDate(t) ? fmt(lastDate(t)) : 'sin fecha'}):</b> ${esc(l.t)}</p></section>
  <section class="card"><h2>Avance de hoy</h2>${advForm(t, 'm')}<div class="row" style="margin-top:.9rem"><button class="btn pri" data-act="meetSave2">Guardar y siguiente</button><button class="btn" data-act="meetNone">Sin avance</button><button class="btn quiet" data-act="meetSkip">Saltar</button></div></section></div>`; }
function vActa(id, full) { const m = meeting(id); if (!m) return ''; const rows = []; visTasks().forEach(t => t.hist.forEach(h => { if (h.m === id) rows.push({ t, h }); }));
  return `${full ? `<div class="head"><div><div class="eyebrow">Reunión terminada</div><h1>Acta de la reunión</h1><p>${esc(m.titulo)} · ${fmtD(m.fecha)}</p></div><button class="btn pri" data-act="meetClose">Volver al Calendario</button></div>` : ''}<section class="card" id="acta"><h2>${full ? 'Lo que se registró' : 'Acta: ' + esc(m.titulo)}<button class="btn sm" data-act="copyActa" data-id="${id}">Copiar acta</button></h2><div class="scroll"><table class="t"><thead><tr><th>Tarea</th><th>Avance</th><th>Comentario</th><th>Responsable</th></tr></thead><tbody>${rows.map(({ t, h }) => `<tr><td>${esc(t.title)}</td><td>${h.p ?? ''}%</td><td>${esc(h.t)}</td><td>${esc(t.responsable)}</td></tr>`).join('') || '<tr><td colspan="4">No se registraron avances.</td></tr>'}</tbody></table></div></section>`; }
function actaTexto(id) { const m = meeting(id); const L = [`ACTA · ${m.titulo} · ${fmt(m.fecha)}`, '']; visTasks().forEach(t => t.hist.forEach(h => { if (h.m === id) L.push(`- ${t.title} (${t.responsable || 'sin responsable'}): ${h.p}% · ${h.t}`); })); return L.join('\n'); }

/* ---------- TAREAS ---------- */
function applyF(ts) { const f = ui.f; return ts.filter(t => (!f.dept || t.dept === f.dept) && (!f.prio || prioCat(t.prioridad) === f.prio) && (!f.from || (t.vence && t.vence >= f.from)) && (!f.to || (t.vence && t.vence <= f.to))); }
function filteredTasks() { let ts = applyF(visTasks()); if (ui.board !== 'todos') ts = ts.filter(t => t.board === ui.board);
  const q = norm(ui.q); if (q) ts = ts.filter(t => norm(t.title + ' ' + t.responsable + ' ' + t.dept + ' ' + Object.values(t.extra || {}).join(' ')).includes(q));
  if (ui.filtro === 'abiertas') ts = ts.filter(isOpen); else if (ui.filtro === 'hechas') ts = ts.filter(t => !isOpen(t)); else if (ui.filtro === 'vencidas') ts = ts.filter(isLate); return ts; }
function filterUI() { const f = ui.f, on = f.dept || f.prio || f.from || f.to;
  return `<details class="more" ${on ? 'open' : ''}><summary>Más filtros${on ? ' (activos)' : ''}</summary><div class="fgrid" style="margin-top:.5rem">${admin() ? `<label class="f">Subgerencia<select id="fDept" data-ch="flt" data-k="dept">${deptOptions(f.dept, 'Todas')}</select></label>` : ''}<label class="f">Prioridad<select id="fPrio" data-ch="flt" data-k="prio"><option value="">Todas</option>${options(['Alta', 'Media', 'Baja'], f.prio)}</select></label><label class="f">Vence desde<input type="date" id="fFrom" data-ch="flt" data-k="from" value="${f.from}"></label><label class="f">Vence hasta<input type="date" id="fTo" data-ch="flt" data-k="to" value="${f.to}"></label></div>${on ? '<p style="margin-top:.5rem"><button class="link" data-act="fltClear">Quitar filtros</button></p>' : ''}</details>`; }
function taskRow(t) { const l = lastH(t), ld = lastDate(t), C = P().cols, st = isLate(t) ? 'venc' : (t.avance >= 100 ? 'hecho' : cat(t.estado));
  const chips = [admin() ? esc(t.dept) : '', C.resp && t.responsable ? esc(t.responsable) : '', C.vence && t.vence ? 'Vence ' + fmt(t.vence) : '', C.prio && t.prioridad ? 'Prioridad ' + esc(t.prioridad.toLowerCase()) : '', ui.board === 'todos' ? esc((board(t.board) || {}).name) : '', t.transversal ? 'Transversal' : '', !admin() && t.origin === 'ger' ? 'Asignada por Gerencia' : ''].filter(Boolean);
  return `<button class="trow s-${st}" data-act="open" data-id="${t.id}"><span class="trow-main"><span class="trow-title">${esc(t.title)}</span><span class="trow-last"><b>${ld ? fmt(ld) : 'Sin fecha'}</b> · ${esc(l.t)}</span>${chips.length ? `<span class="trow-chips">${chips.join(' · ')}</span>` : ''}</span><span class="trow-side">${prog(t.avance)}<span>${isOpen(t) && t.vence ? light(t) : pill(t)}</span></span></button>`; }
const kcol = t => isLate(t) ? 'venc' : !isOpen(t) ? 'hecho' : cat(t.estado) === 'curso' ? 'curso' : cat(t.estado) === 'rev' ? 'rev' : 'pend';
function kanban(ts) { return `<div class="kanban">${[['pend', 'Pendiente'], ['curso', 'En proceso'], ['rev', 'En revisión'], ['hecho', 'Realizada'], ['venc', 'Vencida']].map(([k, l]) => { const x = ts.filter(t => kcol(t) === k);
  return `<div class="lane"><b>${l}<span class="muted">${x.length}</span></b>${x.slice(0, 25).map(t => `<button class="kcard" data-act="open" data-id="${t.id}"><b>${esc(t.title)}</b><small>${esc(t.dept)} · ${esc(t.responsable || 'Sin responsable')} · ${t.avance}%</small><span>${light(t)}</span></button>`).join('')}${x.length > 25 ? `<p class="small muted">y ${x.length - 25} más. Usa los filtros para verlas.</p>` : ''}</div>`; }).join('')}</div>`; }
function listHTML(ts) { return ui.kanban ? kanban(ts) : `<div class="tlist">${ts.map(taskRow).join('') || (visTasks().length ? '<p class="card">No hay tareas con ese filtro.</p>' : '<p class="card">Todavía no hay tareas.</p>')}</div>`; }
function vTareas() {
  const bs = visBoards(); if (ui.board !== 'todos' && !bs.some(b => b.id === ui.board)) ui.board = 'todos';
  const ts = filteredTasks(), all = visTasks();
  return head('Tareas', 'Se muestra solo el último avance. Haz clic en una tarea para ver su historial.', `<button class="btn" data-act="toggleKanban">${ui.kanban ? 'Ver como lista' : 'Ver como pizarra'}</button>${canCreate() ? '<button class="btn pri" data-act="nueva">Nueva tarea</button>' : ''}`) +
  `<div class="stack"><div class="tabs" role="group" aria-label="Tableros"><button class="tab" data-act="tab" data-id="todos" aria-pressed="${ui.board === 'todos'}">Todos<span>${all.length}</span></button>${bs.map(b => `<button class="tab" data-act="tab" data-id="${b.id}" aria-pressed="${ui.board === b.id}">${esc(b.name)}${admin() && b.area ? ' · ' + esc(b.area) : ''}<span>${all.filter(t => t.board === b.id).length}</span></button>`).join('')}</div>
  <div class="fgrid"><label class="f">Buscar<input type="search" id="q" data-in="q" value="${esc(ui.q)}" placeholder="Tarea o responsable"></label><label class="f">Mostrar<select id="filtro" data-ch="filtro">${[['abiertas', 'Abiertas'], ['todas', 'Todas'], ['vencidas', 'Vencidas'], ['hechas', 'Realizadas']].map(o => `<option value="${o[0]}" ${ui.filtro === o[0] ? 'selected' : ''}>${o[1]}</option>`).join('')}</select></label></div>${filterUI()}
  <p class="muted small" id="cuenta">${ts.length} ${ts.length === 1 ? 'tarea' : 'tareas'}</p><div id="tlist">${listHTML(ts)}</div></div>`;
}

/* ---------- DETALLE DE TAREA ---------- */
function advForm(t, pfx) { const b = board(t.board) || { estados: [] }; const es = b.estados.length ? b.estados : ['Pendiente', 'En Proceso', 'En Revisión', 'Realizada'];
  return `<div class="stack" style="gap:.7rem"><label class="f">¿Qué se avanzó?<textarea id="${pfx}txt" placeholder="Ejemplo: se envió la carta y se espera respuesta"></textarea></label>
  <div class="fgrid"><label class="f">Fecha<input type="date" id="${pfx}fecha" value="${ui.meet ? ui.meet.fecha : today()}"></label><label class="f">Estado<select id="${pfx}estado">${es.map(e => `<option ${e === t.estado ? 'selected' : ''}>${esc(e)}</option>`).join('')}${t.estado && !es.includes(t.estado) ? `<option selected>${esc(t.estado)}</option>` : ''}</select></label></div>
  <label class="f">Avance: <span id="${pfx}pv">${t.avance}%</span><input type="range" id="${pfx}pct" min="0" max="100" step="5" value="${t.avance}" data-in="pct" data-out="${pfx}pv"></label>
  <label class="f">Evidencia (opcional, máximo 1 MB)<input type="file" id="${pfx}ev"></label></div>`; }
function vTaskPanel() {
  const t = S.tasks.find(x => x.id === ui.panel.id); if (!t) return ''; const b = board(t.board) || {}, ed = canDefine(t), av = canAdvance(t), mt = t.meeting && meeting(t.meeting);
  const hitos = Object.keys(t.extra || {}).filter(k => /^H\d$/.test(k)).sort(), otros = Object.entries(t.extra || {}).filter(([k]) => !/^H\d$/.test(k)), cu = cumpl(t);
  const sel = (id, list, val, f) => `<select id="${id}" data-ch="tf" data-f="${f}"><option value="">Sin dato</option>${[...new Set([...(list || []), val].filter(Boolean))].map(v => `<option ${v === val ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>`;
  return `<div class="ovl" data-act="closeOvl"><aside class="panel" role="dialog" aria-modal="true" aria-label="Detalle de la tarea">
  <div class="panel-top"><div class="stack" style="gap:.4rem"><span class="muted small">${esc(b.name || '')}${t.transversal ? ' · Tarea transversal' : ''}${t.origin === 'ger' ? ' · Asignada por Gerencia' : ''}</span><h2>${esc(t.title)}</h2><div class="row">${pill(t)}${light(t)}${t.prioridad ? `<span class="pill neutral">Prioridad ${esc(t.prioridad.toLowerCase())}</span>` : ''}</div></div><button class="btn quiet sm" data-act="close">Cerrar</button></div>
  <section class="card"><div class="row" style="justify-content:space-between;gap:1.2rem"><div style="flex:1;min-width:10rem">${prog(t.avance, 'l')}</div><dl class="kv" style="flex:2;min-width:14rem"><dt>Subgerencia</dt><dd>${esc(deptName(t.dept))}</dd><dt>Responsable</dt><dd>${esc(t.responsable || 'Sin responsable')}</dd><dt>Inicio</dt><dd>${fmt(t.inicio)}</dd><dt>Vencimiento</dt><dd>${t.vence ? fmtD(t.vence) + '/' + t.vence.slice(0, 4) : 'Sin fecha'}</dd>${mt ? `<dt>Reunión de origen</dt><dd>${esc(mt.titulo)} · ${fmt(mt.fecha)}</dd>` : ''}${!isOpen(t) ? `<dt>Cierre real</dt><dd>${t.closed ? fmt(t.closed) + (cu ? ` · <b>${cu}</b>` : '') : 'Sin fecha de cierre registrada'}</dd>` : ''}</dl></div>
  ${hitos.length ? `<div class="row" style="margin-top:.8rem"><span class="muted small">Hitos</span><span class="hitos">${hitos.map(h => `<span class="hito ${String(t.extra[h]) === '1' ? 'on' : ''}">${h}</span>`).join('')}</span></div>` : ''}
  ${ed ? `<p style="margin-top:.8rem"><button class="link" data-act="editar">${ui.edit ? 'Ocultar edición' : 'Editar datos de la tarea'}</button></p>` : `<p class="note" style="margin-top:.8rem">${!mine(t) ? 'Tarea de otra subgerencia. Puedes verla, pero no cambiarla.' : t.origin === 'ger' ? 'Tarea asignada por Gerencia. ' + (av ? 'Puedes registrar avances; sus datos solo los cambia Gerencia.' : 'Solo Gerencia puede cambiarla.') : 'Gerencia desactivó la edición de tareas para las subgerencias.'}</p>`}
  ${ed && ui.edit ? `<label class="f" style="margin-top:.6rem">Descripción de la tarea<input type="text" id="eTit" data-ch="tf" data-f="title" value="${esc(t.title)}"></label><div class="fgrid" style="margin-top:.6rem"><label class="f">Responsable<input type="text" id="eResp" data-ch="tf" data-f="responsable" value="${esc(t.responsable)}" list="respList"><datalist id="respList">${(b.responsables || []).map(r => `<option value="${esc(r)}"></option>`).join('')}</datalist></label><label class="f">Prioridad${sel('ePrio', b.prioridades, t.prioridad, 'prioridad')}</label><label class="f">Inicio<input type="date" id="eIni" data-ch="tf" data-f="inicio" value="${t.inicio || ''}"></label><label class="f">Vencimiento<input type="date" id="eVen" data-ch="tf" data-f="vence" value="${t.vence || ''}"></label>${admin() ? `<label class="f">Subgerencia<select id="eDept" data-ch="tf" data-f="dept">${deptOptions(t.dept)}</select></label><label class="f">Reunión de origen<select id="eMeet" data-ch="tf" data-f="meeting"><option value="">Sin reunión</option>${S.meetings.map(m => `<option value="${m.id}" ${m.id === t.meeting ? 'selected' : ''}>${esc(fmt(m.fecha).slice(0, 5) + ' · ' + m.titulo)}</option>`).join('')}</select></label>` : ''}</div>${admin() ? `<label class="c" style="margin-top:.5rem"><input type="checkbox" id="eTrans" data-ch="ttrans" ${t.transversal ? 'checked' : ''}>Tarea transversal (la ven todas las subgerencias)</label>` : ''}` : ''}</section>
  ${av ? `<section class="card"><h2>Registrar avance</h2>${advForm(t, 'a')}<div class="row" style="margin-top:.8rem"><button class="btn pri" data-act="guardarAv">Guardar avance</button><button class="btn" data-act="sinAv">Sin avance</button></div></section>` : ''}
  <section class="card"><h2>Historial de avances <span class="pill neutral">${t.hist.length}</span></h2><ol class="tl">${[...t.hist].reverse().map(h => { const m = h.m && meeting(h.m); return `<li><div><div class="when">${h.f ? fmtD(h.f) + '/' + h.f.slice(0, 4) : 'Sin fecha en el Excel'}${h.p !== null && h.p !== undefined ? `<span class="pill ${h.p >= 100 ? 'hecho' : 'curso'}">${h.p}%</span>` : ''}</div><div class="txt">${esc(h.t)}</div>${h.ev ? `<div><button class="link" data-act="evGet" data-id="${esc(h.ev)}" data-name="${esc(h.evName)}">Evidencia: ${esc(h.evName)}</button></div>` : ''}<div class="muted small">${esc(h.by || '')}${m ? ' · ' + esc(m.titulo) : ''}</div></div></li>`; }).join('')}</ol></section>
  ${otros.length || t.detalle ? `<section class="card"><h2>Más datos del Excel</h2><dl class="kv">${otros.map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v)}</dd>`).join('')}${t.detalle ? `<dt>Estados</dt><dd>${esc(t.detalle)}</dd>` : ''}</dl></section>` : ''}
  </aside></div>`;
}
function registrar(t, { f, txt, p, estado, m, sin, ev, evName }) {
  if (sin) { t.hist.push({ f, p: t.avance, t: 'Sin avance', by: user.nombre, m }); save(); return 'Se anotó que no hubo avance.'; }
  const b = board(t.board) || { estados: [] }; let extra = '';
  if (cat(estado) === 'hecho') p = 100;
  else if (p >= 100) { const done = b.estados.find(e => cat(e) === 'hecho') || 'Realizada'; estado = done; extra = ` El estado pasó a ${done}.`; }
  const h = { f, p, t: txt, by: user.nombre, m }; if (ev) { h.ev = ev; h.evName = evName; } t.hist.push(h);
  t.avance = p; t.comentario = txt; t.dirty = t.dirty || {}; t.dirty.avance = 1; t.dirty.comentario = 1;
  if (estado !== t.estado) { t.estado = estado; t.dirty.estado = 1; }
  if (cat(estado) === 'hecho') { if (!t.closed) { t.closed = f; extra += ` Cierre real: ${fmt(f)}.`; } } else t.closed = null;
  save(); return 'Avance guardado.' + extra;
}
async function readAdv(pfx, t) { const a = { f: $('#' + pfx + 'fecha').value || today(), txt: $('#' + pfx + 'txt').value.trim(), p: +$('#' + pfx + 'pct').value, estado: $('#' + pfx + 'estado').value };
  const file = $('#' + pfx + 'ev') && $('#' + pfx + 'ev').files[0]; if (file) { if (file.size > 1048576) { toast('La evidencia pesa más de 1 MB. Elige un archivo más liviano.'); return null; } toast('Subiendo la evidencia…'); try { await flush(); const path = `${t.id}/${newId()}-${file.name.replace(/[^\w.\-]+/g, '_').slice(-80)}`; const { error } = await sb.storage.from('evidencias').upload(path, file, { contentType: file.type || 'application/octet-stream' }); if (error) throw error; a.ev = path; } catch (e) { toast('No se pudo subir la evidencia: ' + errTxt(e)); return null; } a.evName = file.name; if (!a.txt) a.txt = 'Se adjuntó evidencia: ' + file.name; }
  if (!a.txt) { toast('Escribe qué se avanzó, o pulsa Sin avance.'); return null; } return a; }

/* ---------- REPORTES ---------- */
function reportRows() { let ts = applyF(visTasks()); if (ui.repBoard) ts = ts.filter(t => t.board === ui.repBoard); return ts.filter(t => !isOpen(t) === ui.repDone).sort((a, b) => (a.vence || '9').localeCompare(b.vence || '9')); }
function vReportes() { const rows = reportRows(), f = ui.f;
  return head('Reportes', 'Tareas pendientes o realizadas, con su cierre real y si se cumplieron a tiempo.') +
  `<div class="stack"><section class="card"><div class="row"><button class="btn ${ui.repDone ? '' : 'pri'}" data-act="repMode" data-id="0" aria-pressed="${!ui.repDone}">Pendientes</button><button class="btn ${ui.repDone ? 'pri' : ''}" data-act="repMode" data-id="1" aria-pressed="${ui.repDone}">Realizadas</button><span style="flex:1"></span><button class="btn" data-act="repXlsx">Descargar Excel</button><button class="btn" data-act="repPdf">Descargar PDF</button></div>
  <div class="fgrid" style="margin-top:.8rem">${admin() ? `<label class="f">Subgerencia<select id="rDept" data-ch="flt" data-k="dept">${deptOptions(f.dept, 'Todas')}</select></label>` : ''}<label class="f">Tablero<select id="rBoard" data-ch="repBoard"><option value="">Todos</option>${visBoards().map(b => `<option value="${b.id}" ${b.id === ui.repBoard ? 'selected' : ''}>${esc(b.name)}</option>`).join('')}</select></label><label class="f">Prioridad<select id="rPrio" data-ch="flt" data-k="prio"><option value="">Todas</option>${options(['Alta', 'Media', 'Baja'], f.prio)}</select></label><label class="f">Vence desde<input type="date" id="rFrom" data-ch="flt" data-k="from" value="${f.from}"></label><label class="f">Vence hasta<input type="date" id="rTo" data-ch="flt" data-k="to" value="${f.to}"></label></div><label class="c" style="margin-top:.6rem"><input type="checkbox" id="ckDashR" data-ch="dash" ${ui.dash !== false ? 'checked' : ''}>Incluir una pestaña Dashboard con gráfico de barras, porcentaje de avance y gráfico circular</label></section>
  <section class="card"><div class="rephead"><img src="${LOGO}" alt=""><div><h2>CRE R.L. · Reporte de tareas ${ui.repDone ? 'realizadas' : 'pendientes'}</h2><p class="muted small">${rows.length} registros · ${fmt(today())}${f.dept ? ' · ' + esc(deptName(f.dept)) : ''}</p></div></div>
  <div class="scroll"><table class="t"><thead><tr><th>Tarea / origen</th><th>Subgerencia / responsable</th><th>Prioridad</th><th>Vencimiento</th><th>Avance</th><th>Estado</th><th>Cierre real</th><th>Cumplimiento</th></tr></thead><tbody>${rows.map(t => { const m = t.meeting && meeting(t.meeting); return `<tr><td><button class="link" data-act="open" data-id="${t.id}" style="text-align:left">${esc(t.title)}</button><br><small class="muted">${esc(m ? m.titulo : (board(t.board) || {}).name || '')}</small></td><td>${esc(t.dept)}<br><small>${esc(t.responsable)}</small></td><td>${esc(t.prioridad)}</td><td>${fmt(t.vence)}<br>${light(t)}</td><td>${t.avance}%</td><td>${esc(stLabel(t))}</td><td>${t.closed ? fmt(t.closed) : '—'}</td><td>${cumpl(t) || '—'}</td></tr>`; }).join('') || '<tr><td colspan="8">No hay tareas con esos filtros.</td></tr>'}</tbody></table></div></section></div>`;
}
async function pdfReport() { toast('Preparando el PDF…');
  try { await loadScript(JSPDF_URL, 'jspdf'); const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' }), rows = reportRows(), W = 297, M = 12;
    const cols = [['Tarea', 88], ['Subg.', 14], ['Responsable', 38], ['Prioridad', 18], ['Vence', 22], ['Avance', 16], ['Estado', 26], ['Cierre', 22], ['Cumplimiento', 29]];
    const top = () => { try { doc.addImage(LOGO, 'JPEG', M, 7, 13, 13.6); } catch (e) { } doc.setTextColor(30); doc.setFont('helvetica', 'bold'); doc.setFontSize(13); doc.text('CRE R.L. · Gerencia de Gestión Comercial', M + 17, 13); doc.setFont('helvetica', 'normal'); doc.setFontSize(10); doc.text(`Reporte de tareas ${ui.repDone ? 'realizadas' : 'pendientes'} · ${rows.length} registros · ${fmt(today())}`, M + 17, 19);
      let y = 25; doc.setFillColor(23, 102, 94); doc.rect(M, y, W - 2 * M, 7, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); let x = M; cols.forEach(c => { doc.text(c[0], x + 1.5, y + 4.8); x += c[1]; }); doc.setTextColor(30); doc.setFont('helvetica', 'normal'); return y + 7; };
    let y = top();
    rows.forEach(t => { const cells = [t.title, t.dept, t.responsable, t.prioridad, t.vence ? fmt(t.vence) : '-', t.avance + '%', stLabel(t), t.closed ? fmt(t.closed) : '-', cumpl(t) || '-'];
      const lines = cells.map((v, i) => doc.splitTextToSize(String(v || '').replace(/\s+/g, ' '), cols[i][1] - 3)), h = Math.max(...lines.map(l => l.length)) * 3.7 + 2.6;
      if (y + h > 198) { doc.addPage(); y = top(); } let x = M; lines.forEach((l, i) => { doc.text(l, x + 1.5, y + 4); x += cols[i][1]; }); doc.setDrawColor(215); doc.line(M, y + h, W - M, y + h); y += h; });
    toast(await saveFile(`CRE-tareas-${ui.repDone ? 'realizadas' : 'pendientes'}-${today()}.pdf`, doc.output('blob')));
  } catch (e) { toast(e.message || 'No se pudo generar el PDF.'); } }

/* ---------- COMUNICACIÓN ---------- */
const TIPO = { confirmacion: ['Confirmó', 'hecho'], licencia: ['Pidió licencia', 'pausa'], mensaje: ['Envió mensaje', 'curso'] };
function vCom() { const ger = admin(), me = user.dept, ks = Object.keys(S.depts);
  const an = S.anuncios.filter(a => ger || a.para.includes(me)).sort((a, b) => b.fecha.localeCompare(a.fecha));
  return head('Comunicación interna', ger ? 'Envía anuncios a las subgerencias y mira quién respondió.' : 'Anuncios de la Gerencia. Responde con una confirmación, una licencia o un mensaje.') +
  `<div class="stack"><section class="card"><div class="org" aria-label="Organigrama"><span class="n ${ger ? 'me' : ''}">Gerencia de Gestión Comercial (GC)</span><span class="arrow"></span><div class="lv">${ks.map(k => `<span class="n ${k === me ? 'me' : ''}" title="${esc(S.depts[k])}">${k}<br><small style="font-weight:400">${esc(S.depts[k])}</small></span>`).join('')}</div></div></section>
  ${ger ? `<section class="card"><h2>Nuevo anuncio</h2><div class="stack" style="gap:.7rem"><label class="f">Título<input type="text" id="anTit"></label><label class="f">Mensaje<textarea id="anTxt"></textarea></label><fieldset style="border:0;padding:0;margin:0"><legend style="font-weight:700;font-size:.92rem;padding:0">Enviar a</legend><div class="row" style="gap:.2rem 1.2rem">${ks.map((k, i) => `<label class="c"><input type="checkbox" id="anA${i}" checked>${k}</label>`).join('')}</div></fieldset><label class="c"><input type="checkbox" id="anConf" checked>Pedir confirmación de lectura</label><div><button class="btn pri" data-act="anSend">Enviar anuncio</button></div></div></section>` : ''}
  ${an.map(a => { const mine = a.resp.find(r => r.area === me);
    return `<section class="card"><h2>${esc(a.titulo)}<span class="muted small" style="font-family:var(--body);font-weight:400">Gerencia · ${fmtD(a.fecha)}</span></h2><p style="white-space:pre-wrap;max-width:65ch">${esc(a.texto)}</p>
    ${ger ? `<div class="resp" style="margin-top:.9rem">${a.para.map(ar => { const r = a.resp.find(x => x.area === ar); return `<div><b>${esc(ar)}</b>${r ? `<span class="pill ${TIPO[r.tipo][1]}">${TIPO[r.tipo][0]}</span>${r.texto ? `<div style="margin-top:.3rem">${esc(r.texto)}</div>` : ''}` : '<span class="pill pend">Sin respuesta</span>'}</div>`; }).join('')}</div>`
      : mine ? `<p class="note" style="margin-top:.8rem"><b>Tu respuesta: ${TIPO[mine.tipo][0].toLowerCase()}.</b> ${esc(mine.texto)}</p>`
      : ui.reply && ui.reply.id === a.id ? `<div class="stack" style="gap:.6rem;margin-top:.8rem"><label class="f">${ui.reply.tipo === 'licencia' ? 'Motivo de la licencia' : 'Tu mensaje'}<textarea id="rTxt" placeholder="${ui.reply.tipo === 'licencia' ? 'Ejemplo: el subgerente estará de viaje; asiste su interino' : ''}"></textarea></label><div class="row"><button class="btn pri" data-act="rSend">Enviar</button><button class="btn quiet" data-act="rCancel">Cancelar</button></div></div>`
      : `<div class="row" style="margin-top:.9rem"><button class="btn pri" data-act="rConf" data-id="${a.id}">Confirmar</button><button class="btn" data-act="rOpen" data-id="${a.id}" data-tipo="licencia">Pedir licencia</button><button class="btn" data-act="rOpen" data-id="${a.id}" data-tipo="mensaje">Enviar mensaje</button></div>`}</section>`; }).join('') || `<p class="card">${ger ? 'Todavía no enviaste anuncios.' : 'No hay anuncios para tu subgerencia.'}</p>`}
  <section class="card"><h2>Chatbot de CRE <span class="pill neutral">Próximamente</span></h2><p style="max-width:65ch">Cuando se conecte el chatbot de CRE, los anuncios y los recordatorios también saldrán por ahí y las respuestas volverán a esta pantalla.</p></section></div>`;
}

/* ---------- RECORDATORIOS ---------- */
function vRec() { const d = P().dias, prox = proximas(14), ve = vencidas(), t0 = today();
  const txt = t => `Hola ${t.responsable || 'equipo'}: la tarea «${t.title}» vence el ${fmtD(t.vence)}. Avance actual: ${t.avance}%.`;
  return head('Recordatorios', `Aviso ${d} ${d === 1 ? 'día' : 'días'} antes del vencimiento, por ${canalTxt()}.`, '<a class="btn quiet sm" href="#configuracion">Cambiar canales o días</a>') +
  `<div class="stack"><section class="card"><h2>Próximos 14 días</h2>${prox.map(t => { const av = addDays(t.vence, -d); const estado = av <= t0 ? `<span class="pill venc">Aviso enviado</span>` : `<span class="pill neutral">Aviso el ${fmtD(av)}</span>`;
    return `<div class="mini" style="cursor:default"><span class="mini-t"><button class="link" data-act="open" data-id="${t.id}" style="text-align:left">${esc(t.title)}</button><small>Vence ${fmtD(t.vence)} · ${esc(t.dept)} · ${esc(t.responsable || 'Sin responsable')} · ${t.avance}%</small></span><span class="row">${light(t)}${estado}<button class="btn sm quiet" data-act="verAviso" data-msg="${esc(txt(t))}">Ver aviso</button></span></div>`; }).join('') || '<p class="muted">Ninguna tarea abierta vence en los próximos 14 días.</p>'}</section>
  <section class="card"><h2>Vencidas sin terminar <span class="pill venc">${ve.length}</span></h2><p class="muted small">Tareas abiertas cuya fecha de vencimiento ya pasó.</p>${(ui.showVenc ? ve : ve.slice(0, 5)).map(t => miniTask(t, `${light(t)} · ${esc(t.responsable || 'Sin responsable')} · ${esc((board(t.board) || {}).name)}`)).join('')}${ve.length > 5 ? `<p style="margin-top:.6rem"><button class="link" data-act="toggleVenc">${ui.showVenc ? 'Mostrar menos' : 'Mostrar las ' + ve.length}</button></p>` : ''}</section>
  <p class="note sim">En este prototipo los avisos se muestran aquí y en el Dashboard. Los avisos por correo se activan al conectar la base de datos. WhatsApp y el chatbot de CRE estarán disponibles próximamente.</p></div>`;
}

/* ---------- EXCEL ---------- */
function vExcel() { const I = ui.imp; let imp = '';
  if (I && I.analysis) { const tot = I.analysis.reduce((a, s) => a + (s.recognized ? s.count : 0), 0);
    imp = `<div class="stack" style="margin-top:1rem"><p><b>${esc(I.name)}</b>: se reconocieron ${tot} tareas en ${I.analysis.filter(s => s.recognized).length} hojas. Revisa cómo se leyó cada columna y corrige si hace falta.</p>
    ${I.analysis.map((s, si) => s.recognized ? `<details class="card" ${si === 0 ? 'open' : ''}><summary style="cursor:pointer;font-weight:700">Hoja ${esc(s.name)} · ${s.count} tareas · ${s.cols.filter(c => c.field === 'extra').length} columnas adicionales conservadas</summary><div class="scroll" style="margin-top:.6rem"><table class="t"><thead><tr><th>Columna del Excel</th><th>Se usa como</th></tr></thead><tbody>${s.cols.map((c, ci) => `<tr><td>${esc(c.header)}</td><td><select id="map${si}_${ci}" data-ch="map" data-s="${si}" data-c="${ci}" style="min-height:2.2rem">${Object.entries(FIELD_LABELS).map(([k, l]) => `<option value="${k}" ${c.field === k ? 'selected' : ''}>${l}</option>`).join('')}</select></td></tr>`).join('')}</tbody></table></div></details>` : `<p class="note">Hoja ${esc(s.name)}: no es una lista de tareas. Se conserva tal cual al exportar.</p>`).join('')}
    <div class="fgrid">${admin() ? `<label class="f">Subgerencia de estas tareas<select id="impArea">${deptOptions(Object.keys(S.depts)[0])}</select></label>` : `<p>Las tareas se cargan en ${esc(deptName(user.dept))}.</p>`}</div>
    <fieldset style="border:0;padding:0;margin:0"><legend style="font-weight:700;padding:0">¿Qué hacer con lo que ya está en la app?</legend><label class="c"><input type="radio" name="impMode" id="impM1" value="merge" checked>Actualizar: lo que cambió en el Excel se agrega al historial</label><label class="c"><input type="radio" name="impMode" id="impM2" value="replace">Reemplazar los tableros que esa subgerencia importó antes</label></fieldset>
    <div class="row"><button class="btn pri" data-act="impDo">Importar ${tot} tareas</button><button class="btn quiet" data-act="impCancel">Cancelar</button></div></div>`; }
  return head('Excel', 'Trae tu archivo a la app o descárgalo actualizado. Puedes seguir trabajando en Excel cuando quieras.') +
  `<div class="stack"><section class="card"><h2>Importar un Excel</h2><p style="max-width:65ch">El lector reconoce solo las columnas de cada hoja (tarea, estado, responsable, fechas, avance). Las columnas que no conoce no se pierden: se guardan como datos adicionales de cada tarea.</p>
  ${canImport() ? '<p style="margin-top:.8rem"><label class="btn pri" for="file">Elegir archivo .xlsx</label><input type="file" id="file" accept=".xlsx" data-ch="file" style="position:absolute;opacity:0;width:1px;height:1px"></p>' : '<p class="note" style="margin-top:.8rem">Gerencia desactivó la importación para las subgerencias.</p>'}${ui.msg ? `<p class="note" style="margin-top:.7rem" role="status">${esc(ui.msg)}</p>` : ''}${imp}</section>
  <section class="card"><h2>Exportar a Excel</h2><p style="max-width:65ch">Si importaste un archivo, se descarga ese mismo archivo con sus hojas, colores, listas y fórmulas, y solo cambian las celdas que se tocaron en la app. Si no, se descarga un listado de tus tareas. En ambos casos se agrega la hoja Historial (app) con todos los avances.</p>
  <label class="c" style="margin-top:.6rem"><input type="checkbox" id="ckDash" data-ch="dash" ${ui.dash !== false ? 'checked' : ''}>Incluir una pestaña Dashboard con gráfico de barras, porcentaje de avance y gráfico circular</label><div class="row" style="margin-top:.6rem"><button class="btn pri" data-act="expOrig">Descargar Excel</button><a class="btn" href="#reportes">Ir a Reportes</a></div>
  <p class="muted small" style="margin-top:.7rem">Archivo base: ${S.tplSource === 'import' ? 'el último Excel importado en este equipo' : 'ninguno todavía; se descarga un listado simple'}.</p></section></div>`;
}

/* ---------- pestaña Dashboard del Excel exportado ---------- */
function dashGroups(tasks) { const byDept = admin(), m = new Map();
  tasks.forEach(t => { const k = byDept ? (t.dept || 'Sin subgerencia') : ((board(t.board) || {}).name || 'Sin tablero'); if (!m.has(k)) m.set(k, { name: k, n: 0, done: 0, late: 0, sum: 0 }); const g = m.get(k); g.n++; g.sum += t.avance; if (!isOpen(t)) g.done++; else if (isLate(t)) g.late++; });
  return { label: byDept ? 'Subgerencia' : 'Tablero', rows: [...m.values()].map(g => ({ ...g, pend: g.n - g.done - g.late, av: g.n ? Math.round(g.sum / g.n) : 0 })) }; }
function chartPNG(kind, G, tot) { const W = 900, H = 440, cv = document.createElement('canvas'); cv.width = W; cv.height = H; const x = cv.getContext('2d'), C = { done: '#17665e', pend: '#a9c1bd', late: '#c74d48', ink: '#1f3539', mut: '#55696c', grid: '#dce6e3' };
  x.fillStyle = '#fff'; x.fillRect(0, 0, W, H); x.fillStyle = C.ink; x.font = 'bold 24px Arial, sans-serif'; x.textBaseline = 'middle';
  const leg = (items, y) => { let lx = 30; x.font = '17px Arial, sans-serif'; items.forEach(([l, c]) => { x.fillStyle = c; x.fillRect(lx, y - 8, 16, 16); x.fillStyle = C.ink; x.fillText(l, lx + 23, y); lx += 23 + x.measureText(l).width + 28; }); };
  const cut = (t, w) => { t = String(t); if (x.measureText(t).width <= w) return t; while (t.length > 1 && x.measureText(t + '…').width > w) t = t.slice(0, -1); return t + '…'; };
  if (kind === 'pie') { x.fillText('Distribución de tareas', 30, 34); const parts = [['Realizadas', tot.done, C.done], ['Pendientes', tot.pend, C.pend], ['Vencidas', tot.late, C.late]], n = tot.n || 1; let a = -Math.PI / 2; const cx = 250, cy = 245, r = 160;
    if (!tot.n) { x.fillStyle = C.grid; x.beginPath(); x.arc(cx, cy, r, 0, 2 * Math.PI); x.fill(); }
    parts.forEach(([l, v, c]) => { if (!v) return; const b = a + v / n * 2 * Math.PI; x.fillStyle = c; x.beginPath(); x.moveTo(cx, cy); x.arc(cx, cy, r, a, b); x.closePath(); x.fill(); x.strokeStyle = '#fff'; x.lineWidth = 3; x.stroke(); a = b; });
    x.font = '21px Arial, sans-serif'; parts.forEach(([l, v, c], i) => { const y = 170 + i * 58; x.fillStyle = c; x.fillRect(500, y - 13, 26, 26); x.fillStyle = C.ink; x.font = 'bold 24px Arial, sans-serif'; x.fillText(`${v}`, 540, y); const w = x.measureText(`${v}`).width; x.font = '21px Arial, sans-serif'; x.fillText(`${l.toLowerCase()} · ${Math.round(v / n * 100)}%`, 550 + w, y); });
    x.fillStyle = C.mut; x.font = '18px Arial, sans-serif'; x.fillText(`Total: ${tot.n} tareas`, 500, 360); return cv.toDataURL('image/png'); }
  const rows = G.rows.slice(0, 10), top = 92, rh = Math.min(44, (H - top - 40) / Math.max(1, rows.length)), x0 = 230, bw = W - x0 - 90;
  if (kind === 'bars') { x.fillText(`Tareas por ${G.label.toLowerCase()}`, 30, 34); leg([['Realizadas', C.done], ['Pendientes', C.pend], ['Vencidas', C.late]], 66); const mx = Math.max(1, ...rows.map(g => g.n));
    rows.forEach((g, i) => { const y = top + i * rh + rh / 2; x.font = '18px Arial, sans-serif'; x.fillStyle = C.ink; x.fillText(cut(g.name, x0 - 45), 30, y); let px = x0; [[g.done, C.done], [g.pend, C.pend], [g.late, C.late]].forEach(([v, c]) => { const w = v / mx * bw; x.fillStyle = c; x.fillRect(px, y - rh * .32, w, rh * .64); px += w; }); x.fillStyle = C.ink; x.font = 'bold 18px Arial, sans-serif'; x.fillText(String(g.n), px + 10, y); }); }
  else { x.fillText(`Porcentaje de avance por ${G.label.toLowerCase()}`, 30, 34); x.font = '17px Arial, sans-serif'; x.fillStyle = C.mut; x.fillText(`Promedio del avance de las tareas · general ${tot.av}%`, 30, 66);
    [0, 50, 100].forEach(v => { const gx = x0 + v / 100 * bw; x.strokeStyle = C.grid; x.lineWidth = 1; x.beginPath(); x.moveTo(gx, top - 6); x.lineTo(gx, top + rows.length * rh); x.stroke(); x.fillStyle = C.mut; x.font = '14px Arial, sans-serif'; x.fillText(v + '%', gx - 12, top + rows.length * rh + 16); });
    rows.forEach((g, i) => { const y = top + i * rh + rh / 2; x.font = '18px Arial, sans-serif'; x.fillStyle = C.ink; x.fillText(cut(g.name, x0 - 45), 30, y); x.fillStyle = '#e1e9e7'; x.fillRect(x0, y - rh * .3, bw, rh * .6); x.fillStyle = C.done; x.fillRect(x0, y - rh * .3, g.av / 100 * bw, rh * .6); x.fillStyle = C.ink; x.font = 'bold 18px Arial, sans-serif'; x.fillText(g.av + '%', x0 + bw + 10, y); }); }
  if (!rows.length) { x.fillStyle = C.mut; x.font = '20px Arial, sans-serif'; x.fillText('Sin tareas todavía', 30, 140); }
  return cv.toDataURL('image/png'); }
function addDashboardSheet(wb, tasks, titulo) { const name = 'Dashboard (app)', old = wb.getWorksheet(name); if (old) wb.removeWorksheet(old.id); const ws = wb.addWorksheet(name), G = dashGroups(tasks);
  const tot = { n: tasks.length, done: tasks.filter(t => !isOpen(t)).length, late: tasks.filter(isLate).length, av: avg(tasks) }; tot.pend = tot.n - tot.done - tot.late;
  const hd = c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF17665E' } }; c.alignment = { wrapText: true, vertical: 'middle' }; };
  [26, 11, 12, 12, 11, 14, 15].forEach((w, i) => ws.getColumn(i + 1).width = w);
  ws.getCell('A1').value = titulo; ws.getCell('A1').font = { bold: true, size: 15 }; ws.getCell('A2').value = `Generado el ${fmt(today())} por ${user.nombre}`; ws.getCell('A2').font = { color: { argb: 'FF55696C' } };
  [['Tareas', tot.n], ['Realizadas', tot.done], ['Pendientes', tot.pend], ['Vencidas', tot.late], ['Cumplimiento', tot.n ? tot.done / tot.n : 0], ['Avance promedio', tot.av / 100]].forEach(([l, v], i) => { const a = ws.getRow(4).getCell(i + 1), b = ws.getRow(5).getCell(i + 1); a.value = l; hd(a); b.value = v; b.font = { bold: true, size: 16 }; if (i > 3) b.numFmt = '0%'; });
  [G.label, 'Tareas', 'Realizadas', 'Pendientes', 'Vencidas', '% de avance', '% cumplimiento'].forEach((h, i) => { const c = ws.getRow(7).getCell(i + 1); c.value = h; hd(c); });
  G.rows.forEach((g, i) => { const r = ws.getRow(8 + i); [g.name, g.n, g.done, g.pend, g.late, g.av / 100, g.n ? g.done / g.n : 0].forEach((v, j) => r.getCell(j + 1).value = v); r.getCell(6).numFmt = '0%'; r.getCell(7).numFmt = '0%'; });
  const img = k => wb.addImage({ base64: chartPNG(k, G, tot), extension: 'png' });
  ws.addImage(img('bars'), { tl: { col: 8, row: 0.5 }, ext: { width: 585, height: 286 } });
  ws.addImage(img('avance'), { tl: { col: 8, row: 16 }, ext: { width: 585, height: 286 } });
  ws.addImage(img('pie'), { tl: { col: 8, row: 31.5 }, ext: { width: 585, height: 286 } }); }
const loading = {};
function loadScript(url, glob) { if (window[glob]) return Promise.resolve(window[glob]); if (!loading[url]) loading[url] = new Promise((res, rej) => { const s = document.createElement('script'); s.src = url; s.onload = () => res(window[glob]); s.onerror = () => { delete loading[url]; rej(new Error('No se pudo cargar una pieza del programa. Revisa la conexión a internet.')); }; document.head.appendChild(s); }); return loading[url]; }
const loadExcelJS = () => loadScript(EXCELJS_URL, 'ExcelJS');
const b64ToBuf = b64 => { const bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u.buffer; };
const bufToB64 = buf => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
async function getTemplate() {
  if (S.tplSource === 'import') { if (tplBuf) return tplBuf.slice(0); const b = get(LS_TPL); return b ? b64ToBuf(b) : null; }
  return null; }
async function saveFile(filename, data) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  let dl = null; try { if (window.claude && window.claude.use) dl = await window.claude.use('downloads'); } catch (e) { }
  if (dl) { try { await dl.save({ filename, data: blob }); return 'Archivo descargado: ' + filename; } catch (e) { return e && e.code === 'declined' ? 'Descarga cancelada.' : e && e.code === 'rejected_extension' ? 'Este tipo de archivo no se puede descargar desde aquí.' : 'No se pudo descargar aquí. Abre la página en un navegador de computadora e inténtalo de nuevo.'; } }
  try { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click(); a.remove(); return 'Archivo generado: ' + filename; } catch (e) { return 'Este visor no permite descargas.'; } }
async function exportar(orig) { toast('Preparando el Excel…');
  try { const X = await loadExcelJS(); const st = JSON.parse(JSON.stringify(S)); let wb, nota = '';
    const tpl = orig ? await getTemplate() : null;
    if (orig && tpl) { wb = new X.Workbook(); await wb.xlsx.load(tpl); if (!admin()) { const ids = new Set(visTasks().map(t => t.id)); st.tasks = st.tasks.filter(t => ids.has(t.id)); st.boards = st.boards.filter(b => st.tasks.some(t => t.board === b.id)); } patchWorkbook(wb, st); }
    else { const rows = orig ? visTasks() : reportRows(); const ids = new Set(rows.map(t => t.id)); wb = buildSimpleWorkbook(X, st, st.tasks.filter(t => ids.has(t.id)), `CRE R.L. - Gerencia de Gestión Comercial - Tareas ${orig ? '' : ui.repDone ? 'realizadas' : 'pendientes'}`, today()); }
    if (ui.dash !== false) { const ids = new Set((orig ? visTasks() : reportRows()).map(t => t.id)); addDashboardSheet(wb, S.tasks.filter(t => ids.has(t.id)), orig ? 'Dashboard · todas las tareas' : `Dashboard · tareas ${ui.repDone ? 'realizadas' : 'pendientes'}`); }
    const buf = await wb.xlsx.writeBuffer(); toast(await saveFile(orig ? `Seguimiento_tareas_${today()}.xlsx` : `CRE-tareas-${ui.repDone ? 'realizadas' : 'pendientes'}-${today()}.xlsx`, buf) + nota);
  } catch (e) { toast(e.message || 'No se pudo generar el Excel.'); } }
async function onFile(file) { if (!file) return; ui.msg = 'Leyendo ' + file.name + '…'; ui.imp = null; render();
  try { const X = await loadExcelJS(); const buf = await file.arrayBuffer(); const wb = new X.Workbook(); await wb.xlsx.load(buf.slice(0));
    const analysis = analyzeWorkbook(wb); if (!analysis.some(a => a.recognized)) { ui.msg = 'No se encontró ninguna hoja con una columna de tareas. Revisa que la fila de títulos tenga una columna llamada Tarea o Título de la tarea.'; render(); return; }
    ui.imp = { name: file.name, buf, wb, analysis }; ui.msg = ''; render();
  } catch (e) { ui.msg = 'No se pudo leer el archivo. Debe ser un Excel .xlsx. ' + (e.message || ''); render(); } }
function fixIds(inc) { const map = {}; inc.boards.forEach(b => { if (!isUUID(b.id)) { map[b.id] = newId(); b.id = map[b.id]; } }); inc.tasks.forEach(t => { if (map[t.board]) t.board = map[t.board]; if (!isUUID(t.id)) t.id = newId(); }); return inc; }
function importar() { const I = ui.imp, area = admin() ? $('#impArea').value : user.dept, replace = $('#impM2').checked;
  const inc = fixIds(buildFromWorkbook(I.wb, I.analysis, area)); inc.tasks.forEach(t => Object.assign(t, { dept: area, meeting: '', closed: null, transversal: false, origin: admin() ? 'ger' : 'sub' })); let msg;
  if (replace) { const out = new Set(S.boards.filter(b => b.sheet && b.area === area).map(b => b.id)); S.boards = S.boards.filter(b => !out.has(b.id)).concat(inc.boards); S.tasks = S.tasks.filter(t => !out.has(t.board)).concat(inc.tasks); msg = `Se importaron ${inc.tasks.length} tareas en ${inc.boards.length} tableros.`; }
  else { const r = mergeImport(S, inc, today(), t => !admin() && t.origin === 'ger'); msg = `Importación lista: ${r.nuevos} tareas nuevas y ${r.cambios} con cambios que quedaron en el historial.`; }
  S.tplSource = 'import'; tplBuf = I.buf; try { localStorage.setItem(LS_TPL, bufToB64(I.buf)); } catch (e) { }
  save(); ui.imp = null; ui.msg = msg; ui.board = 'todos'; render(); }

/* ---------- CONFIGURACIÓN ---------- */
const chk = (id, on, act, extra, label) => `<label class="c"><input type="checkbox" id="${id}" data-ch="${act}" ${extra} ${on ? 'checked' : ''}>${label}</label>`;
function optBtns(group, opts, val) { return `<div class="opts">${opts.map(o => `<button class="opt" data-act="opt" data-g="${group}" data-v="${o[0]}" aria-pressed="${String(val) === String(o[0])}">${o[2] || ''}<span>${o[1]}</span>${o[3] ? `<small>${o[3]}</small>` : ''}</button>`).join('')}</div>`; }
const CHART_OPTS = () => [['circulo', 'Círculo', prog(65, 'm', 'circulo')], ['barra', 'Barra', prog(65, 'm', 'barra')], ['linea', 'Línea', prog(65, 'm', 'linea')]];
const CANAL_OPTS = [['app', 'Interno', 'Aviso dentro de la aplicación'], ['correo', 'Correo', 'Un correo por cada vencimiento'], ['whatsapp', 'WhatsApp', 'Próximamente'], ['chatbot', 'Chatbot de CRE', 'Próximamente']];
const correoOK = v => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
const canalBtns = () => `<div class="opts">${CANAL_OPTS.map(o => PRONTO[o[0]] ? `<button class="opt" data-act="canal" data-v="${o[0]}" aria-disabled="true" style="opacity:.55;cursor:not-allowed"><span>${o[1]}</span><small><span class="pill neutral">${o[2]}</span></small></button>` : `<button class="opt" data-act="canal" data-v="${o[0]}" aria-pressed="${!!P().canales[o[0]]}"><span>${P().canales[o[0]] ? '✓ ' : ''}${o[1]}</span><small>${o[2]}</small></button>`).join('')}</div>${P().canales.correo ? `<label class="f" style="margin-top:.9rem;max-width:26rem">Tu correo para los avisos<input type="email" id="pCorreo" data-ch="correo" value="${esc(P().correo || '')}" placeholder="nombre@empresa.com" autocomplete="email" style="background:var(--surface);border:2px solid var(--line);border-radius:8px;padding:.5rem .65rem;min-height:2.7rem;width:100%"></label>${P().correo ? '' : '<p class="note" style="margin-top:.5rem;max-width:26rem">Escribe tu correo para recibir los avisos.</p>'}` : ''}`;
const SIZE_OPTS = [['normal', 'Normal', '<span style="font-size:17px">Aa</span>'], ['grande', 'Grande', '<span style="font-size:21px">Aa</span>'], ['muygrande', 'Muy grande', '<span style="font-size:26px">Aa</span>']];
function vConfig() { const p = P(), pw = 'style="background:var(--surface);border:2px solid var(--line);border-radius:8px;padding:.5rem .65rem;min-height:2.7rem;width:100%"';
  const BL = [['kpis', 'Indicadores principales'], ['subg', 'Tareas por subgerencia'], ['tableros', 'Avance por tablero'], ['dist', 'Distribución general'], ['evol', 'Evolución mensual'], ['reunion', 'Pendientes de la última reunión'], ['venc', 'Vencimientos'], ['com', 'Comunicación interna'], ['grupos', 'Tareas agrupadas (responsable, prioridad u otra columna)'], ['datos', 'Revisión de datos del Excel']];
  return head('Configuración', 'Tus preferencias se guardan al instante y son solo tuyas.', '<button class="btn" data-act="redo">Repetir el cuestionario</button>') +
  `<div class="stack"><section class="card"><h2>Cómo ver el avance</h2>${optBtns('chart', CHART_OPTS(), p.chart)}</section>
  <section class="card"><h2>Tamaño de letra</h2>${optBtns('size', SIZE_OPTS, p.size)}</section>
  <section class="card"><h2>Canales de comunicación</h2><p class="muted small" style="margin-bottom:.6rem">Elige uno o varios. Por ahí llegan los recordatorios y los anuncios.</p>${canalBtns()}<div class="fgrid" style="margin-top:.9rem"><label class="f">Avisar con cuántos días de anticipación<select id="pDias" data-ch="dias">${[1, 2, 3, 5, 7].map(n => `<option value="${n}" ${p.dias === n ? 'selected' : ''}>${n} ${n === 1 ? 'día' : 'días'} antes</option>`).join('')}</select></label></div></section>
  <div class="grid2"><section class="card"><h2>Bloques del Dashboard</h2>${BL.map(b => chk('bl_' + b[0], p.bloques[b[0]], 'bloque', `data-k="${b[0]}"`, b[1])).join('')}</section>
  <section class="card"><h2>Datos en la lista de tareas</h2>${chk('co_resp', p.cols.resp, 'col', 'data-k="resp"', 'Responsable')}${chk('co_vence', p.cols.vence, 'col', 'data-k="vence"', 'Fecha de vencimiento')}${chk('co_prio', p.cols.prio, 'col', 'data-k="prio"', 'Prioridad')}<h3 style="margin:.9rem 0 .3rem">Secciones del menú</h3>${chk('nv_rep', p.nav.reportes, 'navt', 'data-k="reportes"', 'Reportes')}${chk('nv_com', p.nav.comunicacion, 'navt', 'data-k="comunicacion"', 'Comunicación')}${chk('nv_rec', p.nav.recordatorios, 'navt', 'data-k="recordatorios"', 'Recordatorios')}</section></div>
  <section class="card"><h2>Cambiar mi contraseña</h2><div class="fgrid"><label class="f">Contraseña actual<input type="password" id="pwOld" autocomplete="current-password" ${pw}></label><label class="f">Nueva (mínimo 8 caracteres)<input type="password" id="pwNew" autocomplete="new-password" ${pw}></label><label class="f">Repetir la nueva<input type="password" id="pwNew2" autocomplete="new-password" ${pw}></label></div><p style="margin-top:.7rem"><button class="btn" data-act="pwSave">Guardar contraseña</button></p></section>
  ${admin() ? `<section class="card"><h2>Maestro de subgerencias</h2><div class="scroll"><table class="t"><thead><tr><th>Sigla</th><th>Nombre</th></tr></thead><tbody>${Object.entries(S.depts).map(([k, n]) => `<tr><td><b>${k}</b></td><td><input type="text" id="dn_${k}" data-ch="dname" data-id="${k}" value="${esc(n)}" aria-label="Nombre de ${k}"></td></tr>`).join('')}</tbody></table></div></section>
  <section class="card"><h2>Roles y permisos</h2><dl class="kv" style="margin-bottom:.8rem"><dt>Gerente</dt><dd>Ve todo y tiene control total: reuniones, tareas de cualquier subgerencia, anuncios, usuarios y configuración.</dd><dt>Subgerente</dt><dd>Ve las tareas de su subgerencia y las transversales. Las tareas asignadas por Gerencia quedan protegidas: no puede cambiar su descripción, fechas, prioridad ni responsable.</dd></dl><h3 style="margin-bottom:.3rem">Lo que puede hacer un subgerente</h3>${chk('pm_crear', S.perms.crear, 'perm', 'data-k="crear"', 'Crear tareas propias en su subgerencia')}${chk('pm_editar', S.perms.editar, 'perm', 'data-k="editar"', 'Modificar las tareas que creó su subgerencia')}${chk('pm_imp', S.perms.importar, 'perm', 'data-k="importar"', 'Importar su propio Excel')}${chk('pm_av', S.perms.avanceGer, 'perm', 'data-k="avanceGer"', 'Registrar avances en las tareas asignadas por Gerencia')}</section>
  ${S.solicitudes.length ? `<section class="card" id="solicitudes"><h2>Solicitudes de acceso</h2><p class="muted small" style="margin-bottom:.5rem">Estas personas crearon su cuenta y esperan tu aprobación. Revisa el rol antes de aprobar.</p><div class="scroll"><table class="t"><thead><tr><th>Nombre</th><th>Correo</th><th>Rol</th><th></th></tr></thead><tbody>${S.solicitudes.map((r, i) => `<tr><td><b>${esc(r.nombre)}</b></td><td>${esc(r.email)}</td><td><select id="so${i}" aria-label="Rol">${rolOpts({ rol: 'subgerente', subgerencia: r.subgerencia || Object.keys(S.depts)[0] })}</select></td><td class="row" style="gap:.3rem"><button class="btn sm pri" data-act="solOk" data-id="${r.id}" data-i="${i}">Aprobar</button><button class="btn sm quiet" data-act="solNo" data-id="${r.id}">${ui.confirmNo === r.id ? 'Sí, rechazar' : 'Rechazar'}</button></td></tr>`).join('')}</tbody></table></div></section>` : ''}
  <section class="card"><h2>Correos autorizados</h2><p class="muted small" style="margin-bottom:.5rem">Personas con acceso y su rol. Si autorizas un correo antes de que la persona cree su cuenta, entra directo sin esperar aprobación. Quitar un correo le quita el acceso.</p><div class="scroll"><table class="t"><thead><tr><th>Correo</th><th>Nombre</th><th>Rol</th><th>Cuenta</th><th></th></tr></thead><tbody>${S.autorizados.map((a, i) => { const acc = S.users.some(u => u.email.toLowerCase() === a.email.toLowerCase()), yo = a.email.toLowerCase() === user.email.toLowerCase(); return `<tr><td><b>${esc(a.email)}</b></td><td><input type="text" id="an${i}" data-ch="aname" data-id="${esc(a.email)}" value="${esc(a.nombre)}" aria-label="Nombre"></td><td><select id="ar${i}" data-ch="arol" data-id="${esc(a.email)}" aria-label="Rol" ${yo ? 'disabled title="No puedes cambiar tu propio rol"' : ''}>${rolOpts(a)}</select></td><td>${acc ? '<span class="pill hecho">Creada</span>' : '<span class="pill neutral">Sin crear</span>'}</td><td class="row" style="gap:.3rem">${acc ? `<button class="btn sm quiet" data-act="pwReset" data-id="${esc(a.email)}">Enviar enlace de contraseña</button>` : ''}${yo ? '' : `<button class="btn sm quiet" data-act="aDel" data-id="${esc(a.email)}">${ui.confirmDel === a.email ? 'Sí, quitar' : 'Quitar'}</button>`}</td></tr>`; }).join('')}</tbody></table></div>
  <h3 style="margin:.9rem 0 .3rem">Autorizar un correo</h3><div class="fgrid"><label class="f">Correo<input type="email" id="naEmail" style="background:var(--surface);border:2px solid var(--line);border-radius:8px;padding:.5rem .65rem;min-height:2.7rem;width:100%"></label><label class="f">Nombre<input type="text" id="naNombre"></label><label class="f">Rol<select id="naRol">${rolOpts({ rol: 'subgerente', subgerencia: Object.keys(S.depts)[0] })}</select></label></div><p style="margin-top:.7rem"><button class="btn" data-act="aAdd">Autorizar correo</button></p></section>
  <section class="card"><h2>Tableros</h2><p class="muted small" style="margin-bottom:.5rem">Cada tablero es una hoja del Excel o un grupo de tareas. La subgerencia se aplica a las tareas nuevas del tablero.</p><div class="scroll"><table class="t"><thead><tr><th>Nombre</th><th>Subgerencia</th><th>Visible</th></tr></thead><tbody>${S.boards.map((b, i) => `<tr><td><input type="text" id="bn${i}" data-ch="bname" data-id="${b.id}" value="${esc(b.name)}" aria-label="Nombre del tablero"></td><td><select id="ba${i}" data-ch="barea" data-id="${b.id}" aria-label="Subgerencia"><option value="">Varias</option>${Object.keys(S.depts).map(k => `<option ${k === b.area ? 'selected' : ''}>${k}</option>`).join('')}</select></td><td><input type="checkbox" id="bv${i}" data-ch="bvis" data-id="${b.id}" ${b.hidden ? '' : 'checked'} aria-label="Visible"></td></tr>`).join('')}</tbody></table></div></section>
  <section class="card"><h2>Borrar todos los datos</h2><p style="max-width:65ch">Deja la aplicación vacía para todos: se borran tareas, tableros, reuniones y anuncios. Los correos autorizados, las cuentas y las preferencias se mantienen.</p><p style="margin-top:.7rem"><button class="btn" data-act="reset">${ui.confirmReset ? 'Sí, borrar todo ahora' : 'Borrar todos los datos'}</button></p></section>` : ''}</div>`;
}

/* ---------- GUÍA ---------- */
function vGuia() {
  const sec = [
    ['g1', 'Qué es esta aplicación', `<p>Un organizador de reuniones y tareas para la Gerencia de Gestión Comercial y sus subgerencias. Guarda cada avance con su fecha, avisa antes de los vencimientos y se entiende con Excel en los dos sentidos.</p>`],
    ['g2', 'Entrar', `<ol><li>La primera vez pulsa <b>Crear mi cuenta</b>, escribe tu nombre, elige tu subgerencia, escribe tu correo y una contraseña. La primera cuenta que se crea queda como gerente. Las demás esperan a que Gerencia las apruebe en <b>Configuración</b>, bloque <b>Solicitudes de acceso</b>.</li><li>Las siguientes veces escribe tu <b>Correo</b> y tu <b>Contraseña</b> y pulsa <b>Iniciar sesión</b>. Si la olvidaste, pulsa <b>Olvidé mi contraseña</b> y te llega un enlace.</li><li>Los gerentes ven todo y tienen control total. Cada subgerente ve las tareas de su subgerencia y las transversales, puede crear las suyas y registrar avances. Las tareas asignadas por Gerencia no las puede modificar.</li><li>Para cambiar de usuario pulsa <b>Salir</b>, debajo del menú.</li><li>La contraseña se cambia en <b>Configuración</b>, bloque <b>Cambiar mi contraseña</b>.</li></ol>`],
    ['g3', 'Dashboard', `<p>Muestra los indicadores principales, las tareas por subgerencia, la distribución general, la evolución mensual y lo pendiente de la última reunión. En <b>Configuración</b>, bloque <b>Bloques del Dashboard</b>, eliges qué aparece.</p>`],
    ['g4', 'Calendario y reuniones', `<ol><li>En <b>Calendario</b> elige la vista: Mes, Semana, Día o Agenda.</li><li>Gerencia crea reuniones con <b>Nueva reunión</b>: título, fecha, modalidad, enlace, subgerencias convocadas y agenda.</li><li>Haz clic en una reunión para abrirla. Con <b>Derivar tarea</b> se crea una tarea ligada a esa reunión.</li><li>Con <b>Empezar revisión</b> la app recorre las tareas abiertas una por una: <b>Guardar y siguiente</b>, <b>Sin avance</b> o <b>Saltar</b>.</li><li>Al terminar aparece el acta. Con <b>Copiar acta</b> se pega en un correo o en WhatsApp.</li></ol>`],
    ['g5', 'Tareas', `<p>La lista muestra solo lo último de cada tarea. El semáforo dice cuántos días faltan o cuántos lleva de retraso.</p><div class="demo">${prog(65, 'm', 'circulo')}${prog(65, 'm', 'barra')}${prog(65, 'm', 'linea')}<span class="pill ok">6 días</span><span class="pill amber">2 días</span><span class="pill amber">Vence hoy</span><span class="pill venc">3 días de retraso</span><span class="pill ok">Cerrada</span></div><ol><li>Con <b>Ver como pizarra</b> las tareas se ordenan en columnas: Pendiente, En proceso, En revisión, Realizada y Vencida.</li><li>Haz clic en una tarea. Se abre un panel con sus datos.</li><li>En <b>Registrar avance</b> escribe qué se hizo, mueve el porcentaje, adjunta una evidencia si quieres y pulsa <b>Guardar avance</b>.</li><li>Al marcarla como realizada se guarda la fecha de cierre real y si fue a tiempo.</li><li>En <b>Más datos del Excel</b> están las columnas propias de cada hoja.</li></ol>`],
    ['g6', 'Reportes', `<ol><li>Elige <b>Pendientes</b> o <b>Realizadas</b> y los filtros.</li><li><b>Descargar Excel</b> baja la tabla con cierre real, días de retraso y cumplimiento. Si dejas marcada la casilla <b>Incluir una pestaña Dashboard</b>, el archivo trae una hoja con gráfico de barras, porcentaje de avance y gráfico circular.</li><li><b>Descargar PDF</b> baja el mismo reporte con el logo, listo para imprimir.</li></ol>`],
    ['g7', 'Comunicación interna', `<p>Gerencia envía anuncios a las subgerencias que elija. Cada una responde con una de tres opciones:</p><div class="demo"><span class="pill hecho">Confirmó</span><span class="pill pausa">Pidió licencia</span><span class="pill curso">Envió mensaje</span></div>`],
    ['g8', 'Recordatorios', `<p>Dos días antes del vencimiento de una tarea abierta se genera un aviso. Los días y los canales se cambian en <b>Configuración</b>, bloque <b>Canales de comunicación</b>. Hoy están disponibles <b>Interno</b> y <b>Correo</b>; si eliges Correo, escribe tu dirección en el campo <b>Tu correo para los avisos</b>. WhatsApp y el chatbot de CRE estarán disponibles próximamente.</p>`],
    ['g9', 'Importar y exportar Excel', `<ol><li>La aplicación empieza vacía. Cada subgerencia trae su propio archivo: en <b>Excel</b> pulsa <b>Elegir archivo .xlsx</b>.</li><li>La app muestra cómo leyó cada columna. Si algo quedó mal, cámbialo en la lista <b>Se usa como</b>.</li><li>Elige <b>Actualizar</b> para que los cambios del Excel entren al historial, o <b>Reemplazar</b>.</li><li>Cada hoja del archivo se vuelve un tablero de tu subgerencia. Las demás subgerencias no lo ven.</li><li>Para sacar los datos pulsa <b>Descargar Excel</b>. El archivo conserva hojas, colores, listas y fórmulas, y puede incluir la pestaña Dashboard.</li></ol>`],
    ['g10', 'Qué es real y qué está simulado', `<ul><li><b>Funciona de verdad:</b> tareas, historial, evidencias, calendario, reuniones, actas, reportes, importar y exportar Excel, personalización.</li><li><b>Pendiente de conexión:</b> el envío de avisos por correo. <b>Próximamente:</b> WhatsApp y el chatbot de CRE.</li><li><b>Usuarios y datos:</b> se guardan en una base de datos compartida. Cada persona entra con su correo y contraseña, y solo ve lo que su rol permite. Los cambios de otros aparecen solos en unos segundos.</li></ul>`]];
  const glos = [['Tarea', 'Un trabajo asignado a una subgerencia, con responsable, vencimiento y avance. Antes se llamaba compromiso.'], ['Subgerencia', 'Cada una de las seis áreas de la Gerencia: GCS, GCA, GCN, GCR, GCC y GCT.'], ['Tablero', 'Un grupo de tareas. Al importar un Excel, cada hoja se vuelve un tablero.'], ['Gerente', 'Usuario de la Gerencia de Gestión Comercial. Ve todo y tiene control total.'], ['Subgerente', 'Usuario de una subgerencia. Crea y actualiza sus tareas; no modifica las asignadas por Gerencia.'], ['Tarea transversal', 'Tarea que ven todas las subgerencias, aunque solo la suya puede cambiarla.'], ['Derivar tarea', 'Crear una tarea a partir de un acuerdo tomado en una reunión.'], ['Avance', 'Lo que se hizo desde la última vez, con su fecha y su porcentaje.'], ['Evidencia', 'Archivo adjunto a un avance: una carta, un informe, una foto.'], ['Cierre real', 'La fecha en que la tarea quedó realizada. Se compara con el vencimiento para saber si fue a tiempo.'], ['Vencida crítica', 'Tarea vencida de prioridad alta.'], ['Acta', 'El resumen de lo registrado en una reunión.'], ['Licencia', 'Respuesta de una subgerencia para avisar que no podrá asistir o cumplir, con su motivo. Por ejemplo, que asistirá un interino.']];
  return head('Guía de uso', 'Lectura de cinco minutos. Cada parte dice dónde hacer clic.') +
  `<div class="stack guide"><section class="card"><h2>Índice</h2><div class="idx">${sec.map((s, i) => `<button class="link" data-act="jump" data-id="${s[0]}">${i + 1}. ${s[1]}</button>`).join('')}<button class="link" data-act="jump" data-id="glos">Glosario</button></div></section>
  ${sec.map((s, i) => `<section class="card stack" id="${s[0]}" style="gap:.6rem"><h2>${i + 1}. ${s[1]}</h2>${s[2]}</section>`).join('')}
  <section class="card" id="glos"><h2>Glosario</h2><dl class="glos">${glos.map(g => `<div><dt>${g[0]}</dt><dd>${g[1]}</dd></div>`).join('')}</dl></section></div>`;
}

/* ---------- acciones ---------- */
function defBoard(area) { const name = area ? 'Tareas ' + area : 'Tareas asignadas por Gerencia'; let b = S.boards.find(x => !x.sheet && x.area === area && x.auto); if (!b) { b = { id: uid('b'), name, sheet: null, area, auto: true, estados: ['Pendiente', 'En Proceso', 'En Revisión', 'Realizada'], prioridades: ['Alta', 'Media', 'Baja'], responsables: S.users.map(u => u.nombre), hidden: false }; S.boards.push(b); } return b; }
function newTask(mid) { if (!canCreate()) return toast('Gerencia desactivó la creación de tareas para las subgerencias.'); const mt = mid && meeting(mid); const sel = !mid && ui.board !== 'todos' ? board(ui.board) : null;
  const b = sel && (admin() || sel.area === user.dept) ? sel : defBoard(admin() ? '' : user.dept);
  const dept = admin() ? (mt && mt.conv[0]) || b.area || Object.keys(S.depts)[0] : user.dept;
  const t = { id: uid('t'), board: b.id, title: 'Nueva tarea', estado: b.estados[0] || 'Pendiente', prioridad: b.prioridades[1] || '', responsable: '', dept, inicio: today(), vence: null, avance: 0, detalle: '', comentario: '', extra: {}, hist: [{ f: today(), p: 0, t: mt ? 'Tarea derivada de la reunión ' + mt.titulo : admin() ? 'Tarea asignada por Gerencia' : 'Tarea creada', by: user.nombre }], src: null, dirty: {}, meeting: mid || '', closed: null, transversal: false, origin: admin() ? 'ger' : 'sub' };
  S.tasks.unshift(t); save(); ui.panel = { type: 'task', id: t.id }; ui.edit = true; render(); const x = $('#eTit'); if (x) { x.focus(); x.select(); } }
const A = {
  open(el) { ui.panel = { type: 'task', id: el.dataset.id }; ui.edit = false; renderLayer(); },
  openMeet(el) { ui.panel = { type: 'meet', id: el.dataset.id }; renderLayer(); },
  newMeet() { ui.panel = { type: 'meet', id: null }; renderLayer(); },
  close() { ui.panel = null; render(); },
  closeOvl(el, e) { if (e.target === el) A.close(); },
  async logout() { try { await flush(); } catch (e) { } try { await sb.auth.signOut(); } catch (e) { } leave(); },
  async lgRetry() { ui.msg = ''; await enter(); if (ui.login === 'espera') toast('Todavía está en espera. Prueba más tarde.'); },
  lgMode(el) { if (el.dataset.id === 'salir') { sb.auth.signOut().catch(() => { }); ui.espera = null; } ui.login = el.dataset.id === 'salir' ? 'entrar' : el.dataset.id; ui.msg = ''; ui.ok = ''; render(); const f = $('#lgEmail') || $('#lgPass'); if (f) f.focus(); },
  board(el) { ui.board = el.dataset.id; ui.filtro = 'todas'; location.hash = 'tareas'; },
  subg(el) { if (admin()) ui.f.dept = el.dataset.id; ui.board = 'todos'; ui.filtro = 'todas'; location.hash = 'tareas'; },
  dueDay(el) { ui.f.from = ui.f.to = el.dataset.id; ui.board = 'todos'; ui.filtro = 'abiertas'; location.hash = 'tareas'; },
  tab(el) { ui.board = el.dataset.id; render(); },
  toggleKanban() { ui.kanban = !ui.kanban; if (ui.kanban && ui.filtro === 'abiertas') ui.filtro = 'todas'; render(); },
  fltClear() { ui.f = { dept: '', prio: '', from: '', to: '' }; render(); },
  editar() { ui.edit = !ui.edit; renderLayer(); },
  nueva() { newTask(); },
  derivar(el) { newTask(el.dataset.id); },
  async guardarAv() { const t = S.tasks.find(x => x.id === ui.panel.id), a = await readAdv('a', t); if (!a) return; const m = registrar(t, a); render(); toast(m); },
  sinAv() { const t = S.tasks.find(x => x.id === ui.panel.id); const m = registrar(t, { f: $('#afecha').value || today(), sin: true }); render(); toast(m); },
  async evGet(el) { const { data: b, error } = await sb.storage.from('evidencias').download(el.dataset.id); if (error || !b) return toast('No se pudo descargar la evidencia: ' + errTxt(error)); toast(await saveFile(el.dataset.name, b)); },
  calMove(el) { const n = +el.dataset.id, c = ui.cursor; if (ui.calMode === 'Mes' || ui.calMode === 'Agenda') ui.cursor = toISO(new Date(Date.UTC(+c.slice(0, 4), +c.slice(5, 7) - 1 + n, 1))); else ui.cursor = addDays(c, n * (ui.calMode === 'Semana' ? 7 : 1)); render(); },
  calToday() { ui.cursor = today(); render(); },
  meetSave() { const titulo = $('#mpTit').value.trim(), hora = $('#mpHora').value.trim(); if (!titulo) return toast('Falta el título de la reunión.'); if (!/^\d{1,2}:\d{2}$/.test(hora)) return toast('Escribe la hora como 09:00.');
    const v = { titulo, fecha: $('#mpFecha').value || today(), hora: hora.padStart(5, '0'), modalidad: $('#mpMod').value, estado: $('#mpEst').value, link: $('#mpLink').value.trim(), agenda: $('#mpAg').value.trim(), conv: Object.keys(S.depts).filter((k, i) => $('#mpC' + i).checked) };
    if (!v.conv.length) return toast('Elige al menos una subgerencia convocada.');
    let m = ui.panel.id && meeting(ui.panel.id); if (m) Object.assign(m, v); else { m = { id: uid('R'), ...v }; S.meetings.push(m); ui.panel.id = m.id; } ui.cursor = m.fecha; save(); render(); toast('Reunión guardada.'); },
  meetStart(el) { const m = meeting(el.dataset.id), b = $('#mpBoard').value, ds = admin() ? m.conv : [user.dept], queue = S.tasks.filter(t => t.board === b && isOpen(t) && canAdvance(t) && (!ds.length || ds.includes(t.dept))).map(t => t.id); if (!queue.length) return toast('Ese tablero no tiene tareas abiertas.');
    if (admin() && m.estado === 'Programada') { m.estado = 'En curso'; save(); } ui.meet = { id: m.id, titulo: m.titulo, fecha: m.fecha, queue, i: 0 }; ui.panel = null; ui.actaId = null; if (route !== 'calendario') { route = 'calendario'; history.replaceState(null, '', '#calendario'); } render(); window.scrollTo(0, 0); },
  meetNext() { const M = ui.meet; if (M.i >= M.queue.length - 1) return A.meetEnd(); M.i++; render(); window.scrollTo(0, 0); },
  async meetSave2() { const M = ui.meet, t = S.tasks.find(x => x.id === M.queue[M.i]), a = await readAdv('m', t); if (!a) return; registrar(t, { ...a, f: M.fecha, m: M.id }); A.meetNext(); },
  meetNone() { const M = ui.meet, t = S.tasks.find(x => x.id === M.queue[M.i]); registrar(t, { f: M.fecha, m: M.id, sin: true }); A.meetNext(); },
  meetSkip() { A.meetNext(); },
  meetEnd() { const m = meeting(ui.meet.id); if (admin() && m && m.estado === 'En curso') { m.estado = 'Finalizada'; save(); } ui.meet.acta = true; render(); window.scrollTo(0, 0); },
  meetClose() { ui.actaId = null; ui.meet = null; render(); },
  acta(el) { ui.panel = null; ui.actaId = el.dataset.id; if (route !== 'calendario') { route = 'calendario'; history.replaceState(null, '', '#calendario'); } render(); const a = $('#acta'); if (a) a.scrollIntoView({ block: 'nearest' }); },
  async copyActa(el) { try { await navigator.clipboard.writeText(actaTexto(el.dataset.id)); toast('Acta copiada. Ya puedes pegarla en un correo o en WhatsApp.'); } catch (e) { toast('No se pudo copiar aquí. Selecciona la tabla y cópiala a mano.'); } },
  repMode(el) { ui.repDone = el.dataset.id === '1'; render(); },
  repXlsx() { exportar(false); }, repPdf() { pdfReport(); },
  anSend() { const titulo = $('#anTit').value.trim(), texto = $('#anTxt').value.trim(), para = Object.keys(S.depts).filter((k, i) => $('#anA' + i).checked); if (!titulo || !texto) return toast('Falta el título o el mensaje.'); if (!para.length) return toast('Elige al menos una subgerencia.');
    S.anuncios.push({ id: uid('a'), de: 'GC', fecha: today(), titulo, texto, para, confirmar: $('#anConf').checked, resp: [] }); save(); render(); toast('Anuncio publicado. Las subgerencias convocadas lo ven al entrar.'); },
  rConf(el) { const a = S.anuncios.find(x => x.id === el.dataset.id); a.resp.push({ area: user.dept, tipo: 'confirmacion', texto: '', fecha: today() }); save(); render(); toast('Confirmación registrada.'); },
  rOpen(el) { ui.reply = { id: el.dataset.id, tipo: el.dataset.tipo }; render(); const x = $('#rTxt'); if (x) x.focus(); },
  rCancel() { ui.reply = null; render(); },
  rSend() { const txt = $('#rTxt').value.trim(); if (!txt) return toast('Escribe el texto antes de enviar.'); const a = S.anuncios.find(x => x.id === ui.reply.id); a.resp.push({ area: user.dept, tipo: ui.reply.tipo, texto: txt, fecha: today() }); ui.reply = null; save(); render(); toast('Respuesta registrada.'); },
  verAviso(el) { toast(el.dataset.msg); },
  toggleVenc() { ui.showVenc = !ui.showVenc; render(); },
  impDo() { importar(); }, impCancel() { ui.imp = null; ui.msg = ''; render(); },
  expOrig() { exportar(true); },
  opt(el) { P()[el.dataset.g] = el.dataset.v; save(); render(); },
  canal(el) { const c = P().canales, k = el.dataset.v; if (PRONTO[k]) return toast(`${k === 'whatsapp' ? 'WhatsApp' : 'El chatbot de CRE'} estará disponible próximamente.`); if (c[k] && Object.keys(c).filter(x => c[x] && !PRONTO[x]).length === 1) return toast('Debe quedar al menos un canal elegido.'); c[k] = !c[k]; save(); render(); if (k === 'correo' && c[k]) { const x = $('#pCorreo'); if (x) x.focus(); } },
  redo() { P().done = false; ui.ob = { step: 0 }; save(); render(); },
  async pwSave() { const o = $('#pwOld').value, n = $('#pwNew').value, n2 = $('#pwNew2').value; if (n.length < 8) return toast('La nueva contraseña debe tener al menos 8 caracteres.'); if (n !== n2) return toast('Las dos contraseñas nuevas no son iguales.');
    const r1 = await sb.auth.signInWithPassword({ email: user.email, password: o }); if (r1.error) return toast('La contraseña actual no coincide.'); const { error } = await sb.auth.updateUser({ password: n }); if (error) return toast(authTxt(error, 'nueva')); ['#pwOld', '#pwNew', '#pwNew2'].forEach(x => { $(x).value = ''; }); toast('Contraseña cambiada.'); },
  async pwReset(el) { const { error } = await sb.auth.resetPasswordForEmail(el.dataset.id, { redirectTo: location.origin + location.pathname }); toast(error ? authTxt(error, 'olvido') : `Se envió a ${el.dataset.id} un enlace para crear una contraseña nueva.`); },
  reset() { if (!ui.confirmReset) { ui.confirmReset = true; return render(); } ui.confirmReset = false; S.boards = []; S.tasks = []; S.meetings = []; S.anuncios = []; S.tplSource = 'none'; tplBuf = null; del(LS_TPL); save(); render(); toast('Se borraron tareas, tableros, reuniones y anuncios.'); },
  async solOk(el) { const r = S.solicitudes.find(x => x.id === el.dataset.id), v = $('#so' + el.dataset.i).value;
    if (!S.autorizados.some(a => a.email.toLowerCase() === r.email.toLowerCase())) S.autorizados.push({ email: r.email.toLowerCase(), nombre: r.nombre, rol: v === 'gerente' ? 'gerente' : 'subgerente', subgerencia: v === 'gerente' ? '' : v });
    save(); await flush(); await reloadAll(); render(); toast(`${r.nombre} ya puede entrar.`); },
  async solNo(el) { const id = el.dataset.id; if (ui.confirmNo !== id) { ui.confirmNo = id; return render(); } ui.confirmNo = null; const r = S.solicitudes.find(x => x.id === id);
    const { error } = await sb.rpc('rechazar_solicitud', { p: id }); if (error) return toast('No se pudo rechazar: ' + errTxt(error)); await reloadAll(); render(); toast(`Se rechazó la solicitud de ${r.nombre}.`); },
  async aAdd() { const email = $('#naEmail').value.trim().toLowerCase(), nombre = $('#naNombre').value.trim(), v = $('#naRol').value;
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return toast('Escribe un correo válido.'); if (!nombre) return toast('Escribe el nombre.'); if (S.autorizados.some(a => a.email.toLowerCase() === email)) return toast('Ese correo ya está autorizado.');
    S.autorizados.push({ email, nombre, rol: v === 'gerente' ? 'gerente' : 'subgerente', subgerencia: v === 'gerente' ? '' : v }); save(); await flush(); await reloadAll(); render(); toast(`Listo. ${email} entra directo al crear su cuenta.`); },
  async aDel(el) { const e = el.dataset.id; if (ui.confirmDel !== e) { ui.confirmDel = e; return render(); } ui.confirmDel = null; const a = S.autorizados.find(x => x.email === e);
    if (a.rol === 'gerente' && S.autorizados.filter(x => x.rol === 'gerente').length === 1) return toast('Debe quedar al menos un gerente.'); S.autorizados = S.autorizados.filter(x => x !== a); save(); await flush(); await reloadAll(); render(); toast(`Se quitó el acceso de ${e}.`); },
  obNext() { if (ui.ob.step >= 2) { P().done = true; ui.ob = null; save(); return render(); } ui.ob.step++; renderLayer(); },
  obBack() { ui.ob.step--; renderLayer(); },
  obSkip() { P().done = true; ui.ob = null; save(); render(); },
  jump(el) { const x = document.getElementById(el.dataset.id); if (x) x.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
};
const CH = {
  filtro(el) { ui.filtro = el.value; render(); },
  dash(el) { ui.dash = el.checked; },
  flt(el) { ui.f[el.dataset.k] = el.value; render(); },
  repBoard(el) { ui.repBoard = el.value; render(); },
  calMode(el) { ui.calMode = el.value; render(); },
  grupo(el) { P().grupo = el.value; save(); render(); },
  dias(el) { P().dias = +el.value; save(); render(); },
  bloque(el) { P().bloques[el.dataset.k] = el.checked; save(); },
  col(el) { P().cols[el.dataset.k] = el.checked; save(); },
  navt(el) { P().nav[el.dataset.k] = el.checked; save(); renderNav(); },
  correo(el) { const v = el.value.trim(); if (v && !correoOK(v)) { toast('Ese correo no parece válido. Revisa que tenga @ y un punto, por ejemplo nombre@empresa.com.'); return; } P().correo = v; save(); render(); if (v) toast('Correo guardado para los avisos.'); },
  perm(el) { S.perms[el.dataset.k] = el.checked; save(); },
  async arol(el) { const a = S.autorizados.find(x => x.email === el.dataset.id), v = el.value; if (v !== 'gerente' && a.rol === 'gerente' && S.autorizados.filter(x => x.rol === 'gerente').length === 1) { toast('Debe quedar al menos un gerente.'); return render(); }
    if (v === 'gerente') { a.rol = 'gerente'; a.subgerencia = ''; } else { a.rol = 'subgerente'; a.subgerencia = v; } save(); await flush(); await reloadAll(); render(); },
  dname(el) { if (el.value.trim()) { S.depts[el.dataset.id] = el.value.trim(); save(); } },
  async aname(el) { const a = S.autorizados.find(x => x.email === el.dataset.id); if (!el.value.trim()) return render(); a.nombre = el.value.trim(); save(); await flush(); await reloadAll(); renderNav(); },
  bname(el) { const b = board(el.dataset.id); if (el.value.trim()) { b.name = el.value.trim(); save(); } },
  barea(el) { board(el.dataset.id).area = el.value; save(); },
  bvis(el) { board(el.dataset.id).hidden = !el.checked; save(); },
  tf(el) { const t = S.tasks.find(x => x.id === ui.panel.id), f = el.dataset.f, v = el.value; if (f === 'title' && !v.trim()) return;
    if ((f === 'vence' && v && t.inicio && v < t.inicio) || (f === 'inicio' && v && t.vence && t.vence < v)) { toast('El vencimiento no puede ser anterior al inicio.'); return renderLayer(); }
    t[f] = v || (f === 'inicio' || f === 'vence' ? null : ''); t.dirty = t.dirty || {}; t.dirty[f] = 1; save(); render(); },
  ttrans(el) { const t = S.tasks.find(x => x.id === ui.panel.id); t.transversal = el.checked; save(); render(); },
  map(el) { ui.imp.analysis[+el.dataset.s].cols[+el.dataset.c].field = el.value; },
  file(el) { onFile(el.files[0]); }
};
document.addEventListener('click', e => { const el = e.target.closest('[data-act]'); if (el && A[el.dataset.act]) A[el.dataset.act](el, e); });
document.addEventListener('change', e => { const el = e.target.closest('[data-ch]'); if (el && CH[el.dataset.ch]) CH[el.dataset.ch](el, e); });
document.addEventListener('input', e => { const el = e.target; if (el.dataset.in === 'pct') { const o = document.getElementById(el.dataset.out); if (o) o.textContent = el.value + '%'; }
  if (el.dataset.in === 'q') { ui.q = el.value; const ts = filteredTasks(); $('#tlist').innerHTML = listHTML(ts); $('#cuenta').textContent = ts.length + (ts.length === 1 ? ' tarea' : ' tareas'); } });
document.addEventListener('submit', async e => { e.preventDefault(); if (e.target.id !== 'loginForm' || !sb) return; const m = ui.login || 'entrar', v = id => ($(id) || {}).value || '';
  const em = v('#lgEmail').trim().toLowerCase(), nom = v('#lgNombre').trim(), sub = v('#lgSub'), pw = v('#lgPass'), pw2 = v('#lgPass2'), back = location.origin + location.pathname, btn = e.target.querySelector('button[type=submit]');
  const say = (msg, ok) => { ui.msg = ok ? '' : msg; ui.ok = ok ? msg : ''; render(); };
  if ((m === 'crear' || m === 'nueva') && pw.length < 8) return say('La contraseña debe tener al menos 8 caracteres.');
  if ((m === 'crear' || m === 'nueva') && pw !== pw2) return say('Las dos contraseñas no son iguales.');
  if (m === 'crear' && !nom) return say('Escribe tu nombre.');
  if (m === 'crear' && !sub) return say('Elige tu subgerencia.');
  if (btn) btn.disabled = true;
  try {
    if (m === 'entrar') { const { error } = await sb.auth.signInWithPassword({ email: em, password: pw }); if (error) throw error; }
    else if (m === 'crear') { const { data, error } = await sb.auth.signUp({ email: em, password: pw, options: { emailRedirectTo: back, data: { nombre: nom, subgerencia: sub } } }); if (error) throw error;
      if (data.user && Array.isArray(data.user.identities) && !data.user.identities.length) throw new Error('already registered');
      if (!data.session) { ui.login = 'entrar'; say('Cuenta creada. Te llegó un correo para confirmarla: ábrelo y luego inicia sesión aquí. Si no eres la primera cuenta, Gerencia tiene que aprobarte.', true); } }
    else if (m === 'olvido') { const { error } = await sb.auth.resetPasswordForEmail(em, { redirectTo: back }); if (error) throw error; ui.login = 'entrar'; say('Si el correo está autorizado, te llegó un enlace para crear una contraseña nueva.', true); }
    else if (m === 'nueva') { const { error } = await sb.auth.updateUser({ password: pw }); if (error) throw error; recovering = false; history.replaceState(null, '', location.pathname + '#dashboard'); toast('Contraseña guardada.'); await enter(); }
  } catch (err) { say(authTxt(err, m)); } finally { if (btn && btn.isConnected) btn.disabled = false; } });
document.addEventListener('keydown', e => { if (e.key === 'Escape' && ui.panel) A.close(); });
window.addEventListener('hashchange', go);
boot();
