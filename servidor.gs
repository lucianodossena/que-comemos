/** @OnlyCurrentDoc */
// ¿Qué comemos? Servidor de la app. Guarda cada familia en su hoja y las propuestas de la comunidad en otra.
// La primera familia que se crea es la que revisa las propuestas (columna «revisa» de la hoja Familias).
function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const que = { crear: crear, proponer: proponer, comunidad: comunidad, pendientes: pendientes, resolver: resolver };
    return salida((que[q.a] || sincronizar)(q));
  } catch (x) { return salida({ error: String((x && x.message) || x) }); }
}
function salida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const memo = () => CacheService.getScriptCache();
const huella = t => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t));
const azar = n => { let s = ''; while (s.length < n) s += Utilities.getUuid().replace(/-/g, ''); return s.slice(0, n); };
function hoja(n, cols) {
  const l = SpreadsheetApp.getActiveSpreadsheet(); let h = l.getSheetByName(n);
  if (!h && cols) { h = l.insertSheet(n); h.getRange('A:H').setNumberFormat('@'); h.getRange(1, 1, 1, cols.length).setValues([cols]); }
  return h;
}
function filas(h, n) { const c = h ? h.getLastRow() - 1 : 0; return c > 0 ? h.getRange(2, 1, c, n).getValues().map(f => f.map(String)) : []; }
function trancado(f) { const c = LockService.getScriptLock(); c.waitLock(25000); try { return f(); } finally { c.releaseLock(); } }
function tope(n, max) { const k = 'tope-' + n, v = Number(memo().get(k) || 0) + 1; if (v > max) throw Error('muchas'); memo().put(k, String(v), 21600); }

/* ---- familias ---- */
const FAM = ['id', 'huella', 'creada', 'revisa'];
function crear() {
  tope('crear', 40);
  return trancado(() => {
    const h = hoja('Familias', FAM), l = filas(h, 4), id = azar(6), k = id + '-' + azar(18);
    h.getRange(l.length + 2, 1, 1, 4).setNumberFormat('@').setValues([[id, huella(k), new Date().toISOString().slice(0, 10), l.length ? '' : 'si']]);
    return { k: k, c: [] };
  });
}
function familia(k) {
  k = String(k); const id = k.split('-')[0], g = memo().get('fam-' + id); let f = g && JSON.parse(g);
  if (!f) { const x = filas(hoja('Familias', FAM), 4).find(y => y[0] === id); if (!x) throw Error('clave'); f = { h: x[1], rev: x[3] === 'si' }; memo().put('fam-' + id, JSON.stringify(f), 600); }
  if (f.h !== huella(k)) throw Error('clave');
  return { id: id, rev: f.rev };
}
function sincronizar(q) {
  const f = familia(q.k), n = 'f-' + f.id, extra = f.rev ? { rev: 1, pen: cuantas() } : {};
  const r0 = memo().get('r-' + f.id);
  if (!q.c.length) {
    if (r0 !== null && Number(r0) <= q.d) return Object.assign({ r: Number(r0), c: [] }, extra);
    const l = filas(hoja(n), 4), r = l.reduce((m, x) => Math.max(m, Number(x[2])), 0);
    if (r0 === null) memo().put('r-' + f.id, String(r), 21600);
    return Object.assign({ r: r, c: l.filter(x => Number(x[2]) > q.d).map(x => [x[0], Number(x[1]), x[3]]) }, extra);
  }
  return trancado(() => {
    const h = hoja(n, ['dato', 'hora', 'vuelta', 'valor']), l = filas(h, 4), donde = {}, mios = {}; let r = 0, cambio = false;
    l.forEach((x, i) => { donde[x[0]] = i; r = Math.max(r, Number(x[2])); }); r++;
    q.c.forEach(c => {
      const i = donde[c[0]], x = [String(c[0]), String(c[1]), String(r), String(c[2])];
      if (x[3].length > 45000) return;
      if (i === undefined) { donde[c[0]] = l.length; l.push(x); }
      else if (Number(l[i][1]) < c[1]) l[i] = x;
      else return;
      mios[c[0]] = 1; cambio = true;
    });
    if (l.length > 6000) throw Error('lleno');
    if (cambio) { h.getRange(2, 1, l.length, 4).setNumberFormat('@').setValues(l); memo().put('r-' + f.id, String(r), 21600); } else r--;
    return Object.assign({ r: r, c: l.filter(x => Number(x[2]) > q.d && !mios[x[0]]).map(x => [x[0], Number(x[1]), x[3]]) }, extra);
  });
}

/* ---- comunidad ---- */
const PRO = ['id', 'estado', 'fecha', 'tipo', 'nombre', 'vuelta', 'dato'];
const lasPro = () => filas(hoja('Propuestas', PRO), 7);
function cuantas() { const g = memo().get('pen'); if (g !== null) return Number(g); const n = lasPro().filter(x => x[1] === 'pendiente').length; memo().put('pen', String(n), 600); return n; }
function proponer(q) {
  const dato = String(q.j); if ((q.t !== 'plato' && q.t !== 'precio') || dato.length > 8000) throw Error('dato'); JSON.parse(dato);
  tope('proponer', 150);
  return trancado(() => {
    const h = hoja('Propuestas', PRO), l = lasPro(); if (l.filter(x => x[1] === 'pendiente').length >= 500) throw Error('muchas');
    const id = 'c' + azar(9);
    h.getRange(l.length + 2, 1, 1, 7).setNumberFormat('@').setValues([[id, 'pendiente', new Date().toISOString().slice(0, 10), q.t, String(q.n).slice(0, 60), '0', dato]]);
    memo().remove('pen'); return { id: id, c: [] };
  });
}
function comunidad(q) {
  const g = memo().get('com'); if (g !== null && Number(g) <= q.d) return { r: Number(g), l: [], c: [] };
  const l = lasPro(), r = l.reduce((m, x) => Math.max(m, Number(x[5])), 0); memo().put('com', String(r), 600);
  return { r: r, c: [], l: l.filter(x => Number(x[5]) > q.d).map(x => [x[0], x[3], x[1] === 'sumada' ? x[6] : '', x[2]]) };
}
function pendientes(q) {
  if (!familia(q.k).rev) throw Error('permiso');
  return { c: [], l: lasPro().filter(x => x[1] === 'pendiente').map(x => [x[0], x[3], x[6], x[2]]) };
}
function resolver(q) {
  if (!familia(q.k).rev) throw Error('permiso');
  return trancado(() => {
    const h = hoja('Propuestas', PRO), l = lasPro(), i = l.findIndex(x => x[0] === q.id); if (i < 0) throw Error('dato');
    l[i][1] = q.ok ? 'sumada' : 'descartada'; l[i][5] = String(l.reduce((m, x) => Math.max(m, Number(x[5])), 0) + 1);
    h.getRange(i + 2, 1, 1, 7).setNumberFormat('@').setValues([l[i]]);
    memo().remove('com'); memo().remove('pen'); return { c: [] };
  });
}
