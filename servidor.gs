/** @OnlyCurrentDoc */
// ¿Qué comemos? Servidor de la app. Guarda cada familia en su hoja y las propuestas de la comunidad en otra.
// La primera familia que se crea es la que revisa las propuestas (columna «revisa» de la hoja Familias).
function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const que = { crear: crear, proponer: proponer, comunidad: comunidad, pendientes: pendientes, resolver: resolver, precios: precios, app: app, admClave: admClave, admPoner: admPoner, admPrecio: admPrecio, admHistoria: admHistoria, admCambio: admCambio, admDeshacer: admDeshacer, admResumen: admResumen, admRescate: admRescate, admRecuperar: admRecuperar, decidir: decidir, avisosClave: avisosClave, avisar: avisar };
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
function crear(q) {
  tope('crear', 40);
  return trancado(() => {
    const h = hoja('Familias', FAM), l = filas(h, 4), id = azar(6), k = id + '-' + azar(18);
    h.getRange(l.length + 2, 1, 1, 4).setNumberFormat('@').setValues([[id, huella(k), hoy(), l.length ? '' : 'si']]);
    if (!q || !q.con) return { k: k, c: [] };
    const de = azar(18); ponerDecide(id, de);
    return { k: k, de: de, c: [] };
  });
}

/* ---- quién decide: cada familia tiene una clave que solo tienen los aparatos de quienes deciden ----
   Sin ella no se puede reemplazar todo con una copia, cambiar quién decide ni sacar integrantes.
   Si una familia la pierde, se borra su fila de la hoja «Deciden» y se habilita de nuevo desde la app. */
const DEC = ['familia', 'huella'];
function claveDecide(id) {
  const g = memo().get('dec-' + id); if (g !== null) return g === 'no' ? '' : g;
  const x = filas(hoja('Deciden'), 2).find(y => y[0] === id), h = x ? x[1] : ''; memo().put('dec-' + id, h || 'no', 600); return h;
}
function ponerDecide(id, de) {
  const h = hoja('Deciden', DEC), n = filas(h, 2).length;
  h.getRange(n + 2, 1, 1, 2).setNumberFormat('@').setValues([[id, huella(id + '|' + de)]]); memo().remove('dec-' + id);
}
function decidir(q) {
  const f = familia(q.k), de = String(q.de || ''); if (!/^[a-f0-9]{18}$/.test(de)) throw Error('dato');
  return trancado(() => {
    const x = filas(hoja('Deciden', DEC), 2).find(y => y[0] === f.id);
    if (!x) ponerDecide(f.id, de); else if (x[1] !== huella(f.id + '|' + de)) throw Error('decide');
    return { c: [], ok: 1 };
  });
}
/* ¿el cambio en la lista de integrantes toca quién decide o saca a alguien? */
function tocaDecision(antes, ahora) {
  let a, b; try { a = JSON.parse(antes); } catch (x) { return false; }
  if (!Array.isArray(a) || !a.length) return false;
  try { b = JSON.parse(ahora); } catch (x) { return true; }
  if (!Array.isArray(b)) return true;
  const ids = l => l.map(p => String(p && p.id)), deciden = l => ids(l.length === 1 ? l : l.filter(p => p && p.adm)).sort().join(), hay = ids(b);
  return ids(a).some(i => hay.indexOf(i) < 0) || deciden(a) !== deciden(b);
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
  const clave = claveDecide(f.id), puede = !!clave && !!q.de && clave === huella(f.id + '|' + String(q.de));
  extra.dk = clave ? 1 : 0; extra.dec = puede ? 1 : 0;
  if (clave && !puede && q.rem && q.c.length) throw Error('decide');
  if (!q.c.length) {
    if (r0 !== null && Number(r0) <= q.d) return Object.assign({ r: Number(r0), c: [] }, extra);
    const l = filas(hoja(n), 4), r = l.reduce((m, x) => Math.max(m, Number(x[2])), 0);
    if (r0 === null) memo().put('r-' + f.id, String(r), 21600);
    return Object.assign({ r: r, c: l.filter(x => Number(x[2]) > q.d).map(x => [x[0], Number(x[1]), x[3]]) }, extra);
  }
  return trancado(() => {
    const h = hoja(n, ['dato', 'hora', 'vuelta', 'valor']), l = filas(h, 4), donde = {}, mios = {}; let r = 0, cambio = false;
    l.forEach((x, i) => { donde[x[0]] = i; r = Math.max(r, Number(x[2])); }); r++;
    const no = [];
    q.c.forEach(c => {
      const i = donde[c[0]], x = [String(c[0]), String(c[1]), String(r), String(c[2])];
      if (x[3].length > 45000) return;
      if (clave && !puede && x[0] === 'fam' && i !== undefined && tocaDecision(l[i][3], x[3])) { no.push(x[0]); return; }
      if (i === undefined) { donde[c[0]] = l.length; l.push(x); }
      else if (Number(l[i][1]) < c[1]) l[i] = x;
      else return;
      mios[c[0]] = 1; cambio = true;
    });
    if (l.length > 6000) throw Error('lleno');
    if (cambio) { h.getRange(2, 1, l.length, 4).setNumberFormat('@').setValues(l); memo().put('r-' + f.id, String(r), 21600); } else r--;
    /* lo rechazado vuelve como está guardado, para que el aparato lo deje como estaba */
    return Object.assign({ r: r, no: no, c: l.filter(x => no.indexOf(x[0]) >= 0 || (Number(x[2]) > q.d && !mios[x[0]])).map(x => [x[0], Number(x[1]), x[3]]) }, extra);
  });
}

/* ---- avisos al celular ----
   La app manda cada aviso ya cifrado para el aparato que lo recibe: acá solo se firma y se reparte.
   La firma (ES256) no está en Apps Script, por eso está escrita acá. La llave se crea sola la primera vez y no sale del servidor. */
const AVD = /^https:\/\/([\w-]+\.)*(google|googleapis|push\.apple|push\.services\.mozilla|notify\.windows)\.com\/[^\s<>"'`]{1,900}$/;
const hx = s => BigInt('0x' + s), CP = hx('ffffffff00000001000000000000000000000000ffffffffffffffffffffffff'), CN = hx('ffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  CG = [hx('6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), hx('4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')], C0 = BigInt(0), C1 = BigInt(1), C2 = BigInt(2), C3 = BigInt(3), C8 = BigInt(8);
const mod = (a, m) => { const r = a % m; return r < C0 ? r + m : r; };
function inverso(a, m) { let x = mod(a, m), y = m, u = C1, v = C0; while (x > C1) { const c = y / x; [y, x] = [x, y - c * x]; [v, u] = [u, v - c * u]; } return mod(u, m); }
/* k veces el punto base de la curva P-256 */
function porBase(k) {
  let X = C0, Y = C1, Z = C0; const x2 = CG[0], y2 = CG[1], b = k.toString(2), M = a => mod(a, CP);
  for (let i = 0; i < b.length; i++) {
    if (Z !== C0) { const d = M(Z * Z), g = M(Y * Y), be = M(X * g), al = M(C3 * (X - d) * (X + d)), x3 = M(al * al - C8 * be); Z = M(C2 * Y * Z); Y = M(al * (C2 * C2 * be - x3) - C8 * g * g); X = x3; }
    if (b[i] === '1') {
      if (Z === C0) { X = x2; Y = y2; Z = C1; }
      else { const z = M(Z * Z), h = M(x2 * z - X), r = M(y2 * z * Z - Y), h2 = M(h * h), h3 = M(h * h2), v = M(X * h2), x3 = M(r * r - h3 - C2 * v); Y = M(r * (v - x3) - Y * h3); X = x3; Z = M(Z * h); }
    }
  }
  const i = inverso(Z, CP), i2 = M(i * i); return [M(X * i2), M(Y * i2 * i)];
}
const hexa = l => l.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
const deHexa = s => s.match(/../g).map(x => { const n = parseInt(x, 16); return n > 127 ? n - 256 : n; });
const a32 = n => n.toString(16).padStart(64, '0');
const web64 = x => Utilities.base64EncodeWebSafe(x).replace(/=+$/, '');
const resumen = t => hexa(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t));
const alAzar = t => mod(hx(resumen(t + '|' + azar(64)) + resumen(azar(64) + '|' + t)), CN - C1) + C1;
function llaveAvisos() {
  const P = PropertiesService.getScriptProperties(), lee = () => JSON.parse(P.getProperty('avisos') || 'null');
  return lee() || trancado(() => { let l = lee(); if (!l) { const d = alAzar('llave'), p = porBase(d); l = { d: a32(d), p: web64(deHexa('04' + a32(p[0]) + a32(p[1]))) }; P.setProperty('avisos', JSON.stringify(l)); } return l; });
}
function firmar(texto, d) {
  const e = hx(resumen(texto)); let r = C0, s = C0;
  while (r === C0 || s === C0) { const k = alAzar(d + texto); r = mod(porBase(k)[0], CN); s = mod(inverso(k, CN) * (e + r * hx(d)), CN); }
  return web64(deHexa(a32(r) + a32(s)));
}
function permisoAviso(origen, l) {
  const c = 'jwt-' + huella(origen + l.p), g = memo().get(c); if (g) return g;
  const t = web64('{"typ":"JWT","alg":"ES256"}') + '.' + web64(JSON.stringify({ aud: origen, exp: Math.floor(Date.now() / 1000) + 43200, sub: 'https://lucianodossena.github.io/que-comemos/' }));
  const v = 'vapid t=' + t + '.' + firmar(t, l.d) + ', k=' + l.p; memo().put(c, v, 18000); return v;
}
function avisosClave(q) { familia(q.k); return { c: [], p: llaveAvisos().p }; }
function avisar(q) {
  const f = familia(q.k); if (!Array.isArray(q.l) || !q.l.length || q.l.length > 40) throw Error('dato');
  q.l.forEach(x => { if (!Array.isArray(x) || !AVD.test(String(x[0])) || !/^[A-Za-z0-9+\/=]{100,5400}$/.test(String(x[1]))) throw Error('dato'); });
  tope('av-' + f.id, 200);
  const l = llaveAvisos(), pide = q.l.map(x => ({ url: x[0], method: 'post', contentType: 'application/octet-stream', payload: Utilities.base64Decode(x[1]), muteHttpExceptions: true, followRedirects: false,
    headers: { Authorization: permisoAviso(x[0].match(/^https:\/\/[^\/]+/)[0], l), 'Content-Encoding': 'aes128gcm', TTL: '21600', Urgency: 'high' } }));
  let res; try { res = UrlFetchApp.fetchAll(pide).map(x => x.getResponseCode()); }
  catch (x) { res = pide.map(p => { try { return UrlFetchApp.fetch(p.url, p).getResponseCode(); } catch (y) { return 0; } }); }
  /* m: aparatos que ya no existen, para que la app los saque de su lista */
  return { c: [], e: res, m: res.map((x, i) => x === 404 || x === 410 || x === 403 ? i : -1).filter(i => i >= 0) };
}
/* se corre una vez desde el editor, para dar el permiso de conectarse a internet */
function darPermiso() { UrlFetchApp.fetch('https://lucianodossena.github.io/que-comemos/version.json'); return llaveAvisos().p; }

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
    h.getRange(l.length + 2, 1, 1, 7).setNumberFormat('@').setValues([[id, 'pendiente', hoy(), q.t, String(q.n).slice(0, 60), '0', dato]]);
    memo().remove('pen'); return { id: id, c: [] };
  });
}
function comunidad(q) {
  const g = memo().get('com'); if (g !== null && Number(g) <= q.d) return { r: Number(g), l: [], c: [] };
  const l = lasPro(), r = l.reduce((m, x) => Math.max(m, Number(x[5])), 0); memo().put('com', String(r), 600);
  return { r: r, c: [], l: l.filter(x => Number(x[5]) > q.d).map(x => [x[0], x[3], x[1] === 'sumada' ? x[6] : '', x[2]]) };
}
function pendientes(q) {
  admin(q);
  return { c: [], l: lasPro().filter(x => x[1] === 'pendiente').map(x => [x[0], x[3], x[6], x[2]]) };
}
function resolver(q) {
  admin(q);
  return trancado(() => {
    const h = hoja('Propuestas', PRO), l = lasPro(), i = l.findIndex(x => x[0] === q.id); if (i < 0) throw Error('dato');
    l[i][1] = q.ok ? 'sumada' : 'descartada'; l[i][5] = String(l.reduce((m, x) => Math.max(m, Number(x[5])), 0) + 1);
    h.getRange(i + 2, 1, 1, 7).setNumberFormat('@').setValues([l[i]]);
    if (q.ok && l[i][3] === 'precio') sumarPrecio(JSON.parse(l[i][6]), l[i][2]);
    memo().remove('com'); memo().remove('pen'); return { c: [] };
  });
}

/* ---- administrar la app: lo que se guarda acá les llega a todas las familias ----
   Solo entra la familia que revisa (la primera que se creó) y con su clave. Si se olvidan la clave,
   se borra la fila de la hoja «Administrar» y la app pide una nueva. */
const ADM = ['familia', 'huella', 'rescate'], APP = ['clave', 'vuelta', 'valor'], CAM = ['id', 'fecha', 'quien', 'clave', 'antes'];
function claveDe(id) { const x = filas(hoja('Administrar'), 2).find(y => y[0] === id); return x ? x[1] : ''; }
function admin(q) {
  const f = familia(q.k); if (!f.rev) throw Error('permiso');
  const h = claveDe(f.id), m = 'mal-' + f.id; if (!h) throw Error('sinclave');
  if (Number(memo().get(m) || 0) >= 8) throw Error('espera');
  if (h !== huella(f.id + '|' + String(q.ad || ''))) { memo().put(m, String(Number(memo().get(m) || 0) + 1), 900); throw Error('claveadm'); }
  return f;
}
function admClave(q) {
  const f = familia(q.k); if (!f.rev) throw Error('permiso'); const hay = claveDe(f.id);
  if (!q.nueva) { if (!hay) return { c: [], falta: 1 }; admin(q); return { c: [], ok: 1 }; }
  if (hay) admin(q); if (String(q.nueva).length < 4) throw Error('corta');
  return trancado(() => { const h = hoja('Administrar', ADM), l = filas(h, 2), i = l.findIndex(x => x[0] === f.id);
    h.getRange((i < 0 ? l.length : i) + 2, 1, 1, 2).setNumberFormat('@').setValues([[f.id, huella(f.id + '|' + String(q.nueva))]]); return { c: [], ok: 1 }; });
}
/* ---- código de rescate: lo genera quien ya entra (con su clave) y se muestra una sola vez; sirve una vez para elegir otra clave ---- */
const normRes = t => String(t || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
function admRescate(q) {
  const f = admin(q), cod = azar(10).toUpperCase();
  return trancado(() => { const h = hoja('Administrar', ADM), l = filas(h, 2), i = l.findIndex(x => x[0] === f.id);
    if (i < 0) throw Error('sinclave'); h.getRange(1, 3).setValue('rescate'); h.getRange(i + 2, 3).setNumberFormat('@').setValue(huella(f.id + '|r|' + cod));
    return { c: [], r: cod.slice(0, 5) + '-' + cod.slice(5) }; });
}
function admRecuperar(q) {
  const f = familia(q.k); if (!f.rev) throw Error('permiso');
  const m = 'malr-' + f.id; if (Number(memo().get(m) || 0) >= 5) throw Error('espera');
  if (String(q.nueva || '').length < 4) throw Error('corta');
  return trancado(() => { const h = hoja('Administrar', ADM), l = h ? h.getLastRow() - 1 : 0, v = l > 0 ? h.getRange(2, 1, l, 3).getValues().map(x => x.map(String)) : [], i = v.findIndex(x => x[0] === f.id);
    if (i < 0 || !v[i][2]) throw Error('sinrescate');
    if (v[i][2] !== huella(f.id + '|r|' + normRes(q.cod))) { memo().put(m, String(Number(memo().get(m) || 0) + 1), 900); throw Error('rescate'); }
    h.getRange(i + 2, 2, 1, 2).setNumberFormat('@').setValues([[huella(f.id + '|' + String(q.nueva)), '']]); memo().remove('mal-' + f.id); memo().remove(m);
    return { c: [], ok: 1 }; });
}
function app(q) {
  const g = memo().get('app'); if (g !== null && Number(g) <= q.d) return { r: Number(g), l: [], c: [] };
  const l = filas(hoja('App'), 3), r = l.reduce((m, x) => Math.max(m, Number(x[1])), 0); memo().put('app', String(r), 600);
  /* las fotos pesan: si es mucho, va en tandas */
  const t = l.filter(x => Number(x[1]) > q.d).sort((a, b) => a[1] - b[1]); let n = 0, tam = 0;
  while (n < t.length && (tam < 1200000 || t[n][1] === t[n - 1][1])) tam += t[n++][2].length;
  return { r: n < t.length ? Number(t[n - 1][1]) : r, mas: n < t.length ? 1 : 0, c: [], l: t.slice(0, n).map(x => [x[0], x[2]]) };
}
function anotarCambio(quien, clave, antes) {
  const h = hoja('Cambios', CAM), n = Math.max(0, h.getLastRow() - 1);
  h.getRange(n + 2, 1, 1, 5).setNumberFormat('@').setValues([['h' + azar(8), new Date().toISOString(), String(quien || '').slice(0, 20), clave, antes]]);
}
/* devuelve lo que había */
function ponerApp(pares) {
  const h = hoja('App', APP), l = filas(h, 3), r = l.reduce((m, x) => Math.max(m, Number(x[1])), 0) + 1, antes = [];
  pares.forEach(p => { const c = String(p[0]), v = String(p[1]); if (!/^(pl|fo|sm|av)\/[a-z0-9]{1,24}$/i.test(c) || v.length > 45000) throw Error('dato'); if (v) { if (c.slice(0, 3) !== 'fo/') JSON.parse(v); else if (!/^data:image\/(jpeg|png|webp);base64,[\w+\/=]+$/.test(v)) throw Error('dato'); }
    let i = l.findIndex(x => x[0] === c); antes.push(i < 0 ? '' : l[i][2]); if (i < 0) { i = l.length; l.push([]); } l[i] = [c, String(r), v];
    h.getRange(i + 2, 1, 1, 3).setNumberFormat('@').setValues([l[i]]); });
  memo().remove('app'); return antes;
}
function admPoner(q) {
  admin(q); return trancado(() => { const p = q.l.slice(0, 40), a = ponerApp(p); p.forEach((x, i) => { if (a[i] !== String(x[1])) anotarCambio(q.w, String(x[0]), a[i]); }); return { c: [] }; });
}
function filaPrecio(clave) {
  const h = hojaPrecios(), n = h.getLastRow() - 1, c = clave.split('|'), t = n > 0 ? h.getRange(2, 1, n, 8).getValues() : [];
  const i = t.findIndex(f => String(f[0]).trim().toLowerCase() === c[0] && String(f[1]).trim().toLowerCase() === c[1]); return { h: h, n: n, i: i, f: i < 0 ? null : t[i] };
}
function escribirPrecio(clave, f) {
  const x = filaPrecio(clave), a = x.f ? JSON.stringify(x.f.map((v, i) => i === 7 ? fecha(v) : v)) : '', i = x.i < 0 ? x.n : x.i, c = clave.split('|');
  const v = f || [x.f ? x.f[0] : c[0], c[1], '', '', '', '', '', '']; if (x.f) v[0] = x.f[0];
  x.h.getRange(i + 2, 1, 1, 8).setValues([v]); memo().remove('precios'); return a;
}
function admPrecio(q) {
  admin(q); const p = q.p, k = String(p.k); if (!/^[^|<>]{1,40}\|[a-z]{1,8}$/.test(k)) throw Error('dato');
  const v = Number(p.v) || 0, m = Number(p.m) || v, tx = (t, n) => String(t || '').replace(/[<>]/g, '').trim().slice(0, n);
  return trancado(() => { const a = escribirPrecio(k, v ? [tx(p.n, 40), k.split('|')[1], v, Math.min(m, v), tx(p.l, 80), tx(p.d, 90), tx(p.d2 || p.d, 90), hoy()] : null); anotarCambio(q.w, 'pr/' + k, a); return { c: [] }; });
}
function admHistoria(q) {
  admin(q); const l = filas(hoja('Cambios'), 5); return { c: [], l: l.slice(-30).reverse().map(x => [x[0], x[1], x[2], x[3]]) };
}
function admCambio(q) { admin(q); const x = filas(hoja('Cambios'), 5).find(y => y[0] === q.id); if (!x) throw Error('dato'); return { c: [], k: x[3], v: x[4] }; }
function admDeshacer(q) {
  admin(q); return trancado(() => { const x = filas(hoja('Cambios'), 5).find(y => y[0] === q.id); if (!x) throw Error('dato'); let a;
    if (x[3].slice(0, 3) === 'pr/') a = escribirPrecio(x[3].slice(3), x[4] ? JSON.parse(x[4]) : null); else a = ponerApp([[x[3], x[4]]])[0];
    anotarCambio(q.w, x[3], a); return { c: [] }; });
}
function admResumen(q) { admin(q); return { c: [], fam: filas(hoja('Familias', FAM), 4).length, pen: cuantas() }; }

/* ---- precios: se cambian a mano en la hoja «Precios»; las familias reciben el aviso y eligen si los toman ---- */
const PRE = ['Ingrediente', 'Por', 'Promedio', 'Más barato', 'Producto', 'De dónde sale el promedio', 'Dónde está más barato', 'Fecha'];
function hojaPrecios() {
  const l = SpreadsheetApp.getActiveSpreadsheet(); let h = l.getSheetByName('Precios');
  if (h) return h;
  return trancado(() => {
    h = l.getSheetByName('Precios'); if (h) return h;
    h = l.insertSheet('Precios', 0); const n = INICIO.length;
    h.getRange(1, 1, 1, 8).setValues([PRE]).setFontWeight('bold'); h.setFrozenRows(1); h.getRange(2, 8, 998, 1).setNumberFormat('@');
    h.getRange(2, 1, n, 8).setValues(INICIO); h.setColumnWidth(1, 210); h.setColumnWidth(5, 260); h.setColumnWidth(6, 290); h.setColumnWidth(7, 290);
    return h;
  });
}
const numero = v => typeof v === 'number' ? v : Number(String(v).replace(/[^\d.,]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.')) || 0;
const fecha = v => v instanceof Date ? Utilities.formatDate(v, 'America/Montevideo', 'yyyy-MM-dd') : String(v).replace(/^(\d\d?)\/(\d\d?)\/(\d{4})$/, (x, d, m, a) => a + '-' + m.padStart(2, '0') + '-' + d.padStart(2, '0'));
const hoy = () => Utilities.formatDate(new Date(), 'America/Montevideo', 'yyyy-MM-dd');
function precios(q) {
  let g = memo().get('precios'); 
  if (!g) {
    const h = hojaPrecios(), n = h.getLastRow() - 1;
    const l = n > 0 ? h.getRange(2, 1, n, 8).getValues().filter(f => f[0] && f[1] && (numero(f[2]) || numero(f[3])))
      .map(f => [String(f[0]).trim().toLowerCase() + '|' + String(f[1]).trim().toLowerCase(), numero(f[2]), numero(f[3]), String(f[4]), String(f[5]), String(f[6]), fecha(f[7])]) : [];
    g = JSON.stringify({ h: huella(JSON.stringify(l)).slice(0, 12), l: l }); if (g.length < 45000) memo().put('precios', g, 300);
  }
  const o = JSON.parse(g); return q.h === o.h ? { h: o.h, c: [] } : { h: o.h, l: o.l, c: [] };
}
function sumarPrecio(j, dia) {
  const h = hojaPrecios(), n = h.getLastRow() - 1, c = String(j.k).split('|'), t = n > 0 ? h.getRange(2, 1, n, 2).getValues() : [];
  let i = t.findIndex(f => String(f[0]).trim().toLowerCase() === c[0] && String(f[1]).trim().toLowerCase() === c[1]); if (i < 0) i = n;
  const de = String(j.c).slice(0, 30) + ', propuesto por la comunidad';
  h.getRange(i + 2, 1, 1, 8).setValues([[t[i] ? t[i][0] : String(j.n).slice(0, 40), c[1], Number(j.v), Number(j.v), String(j.m || j.n).slice(0, 60), de, de, String(j.f || dia)]]);
  memo().remove('precios');
}
/* al cambiar un precio a mano, pone la fecha de hoy y de dónde salió */
function onEdit(e) {
  const r = e.range, h = r.getSheet(); if (h.getName() !== 'Precios') return;
  try { memo().remove('precios'); } catch (x) {}
  const a = r.getColumn(), b = a + r.getNumColumns() - 1, f = Math.max(2, r.getRow()), n = r.getRow() + r.getNumRows() - f; if (n < 1 || b < 3 || a > 4) return;
  h.getRange(f, 8, n, 1).setNumberFormat('@').setValue(hoy());
  if (a <= 3) h.getRange(f, 6, n, 1).setValue('cargado a mano');
  if (b >= 4) h.getRange(f, 7, n, 1).setValue('cargado a mano');
}
const INICIO = [["Aceite de canola","l",107.22,98.89,"Óptimo 900 ml","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant y El Dorado","2026-12-24"],
["Aceite de girasol","l",132.5,132,"Natura 1,5 l","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Aceite de oliva","l",1232,1210,"Colinas de Garzón extra virgen 500 ml","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Aceitunas","kg",497.5,497.5,"Emigrante sin carozo 400 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Acelga","atado",69,69,"Acelga","El Dorado","El Dorado","2026-12-24"],
["Acelga o espinaca","atado",69,69,"Acelga","El Dorado","El Dorado","2026-12-24"],
["Adobo","sobre",99,99,"Monte Cudine 50 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Ajo en escamas","sobre",89,89,"Monte Cudine 25 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Ajo molido","sobre",163,161,"Dani 55 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Ajo y perejil","sobre",42,42,"Hidalgo 30 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Albahaca","atado",79,79,"Albahaca","El Dorado","El Dorado","2026-12-24"],
["Alcaparras","u",124.9,124.9,"Emigrante 60 g","El Dorado","El Dorado","2026-12-24"],
["Alitas de pollo","kg",109,109,"Alitas","TuCompraUY","TuCompraUY","2026-12-24"],
["Almidón de maíz","kg",159.38,150,"Río de la Plata 400 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Ananá en almíbar","lata",129,129,"Cosecha Dorada 850 g","Quesur","Quesur","2026-12-24"],
["Arroz","kg",75,75,"Saman blanco","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Arvejas","lata",43,43,"Río de la Plata 300 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Arvejas partidas","kg",100,100,"Arvejas secas 1 kg","El Molino","El Molino","2026-12-24"],
["Asado de tira","kg",402.75,399,"Asado de tira de novillo","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Atún","lata",140,109,"Emigrante lomitos en aceite 170 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto y Disco","2026-12-24"],
["Azúcar","kg",52,52,"Bella Unión","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco, Géant y El Dorado","2026-12-24"],
["Bacalao","kg",342,342,"Eladio","El Dorado","El Dorado","2026-12-24"],
["Banana","u",23.8,23.8,"Banana Ecuador","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Bastones de pescado","kg",293.33,293.33,"Ártico 750 g","Glacial","Glacial","2026-12-24"],
["Berenjena","u",35.4,35.4,"Berenjena de 300 g","El Dorado","El Dorado","2026-12-24"],
["Bifes","kg",586.8,586.8,"Bife ancho","TuCompraUY","TuCompraUY","2026-12-24"],
["Bolsa para horno","u","","","","","",""],
["Bondiola de cerdo","kg",179,179,"Bondiola de cerdo","TuCompraUY","TuCompraUY","2026-12-24"],
["Bondiola en fetas","kg",979,979,"Centenario","El Dorado","El Dorado","2026-12-24"],
["Boniato","kg",154,139,"Boniato zanahoria","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Cabello de ángel","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Caldo de carne","u",9.89,9.83,"Knorr 12 cubos","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Caldo de gallina","u",9.89,9.83,"Knorr 12 cubos","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Caldo de verduras","u",9.89,9.83,"Knorr 12 cubos","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Camarones","kg",1032.22,996.67,"Mar Austral, pulpa, 300 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Canela molida","sobre",112,112,"Monte Cudine 25 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Capeletis","kg",589.8,589.8,"El Dorado 500 g","El Dorado","El Dorado","2026-12-24"],
["Carne de cerdo","kg",294,294,"Carré de cerdo","TuCompraUY","TuCompraUY","2026-12-24"],
["Carne o pollo","kg",499,499,"Suprema Avícolas del Oeste","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Carne para guiso","kg",411,399,"Paleta de novillo sin hueso","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Carne para horno","kg",411,399,"Paleta de novillo sin hueso","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Carne para milanesas","kg",599,599,"Nalga tiernizada para milanesa","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Carne para puchero","kg",399,399,"Ossobuco","El Dorado","El Dorado","2026-12-24"],
["Carne picada","kg",379,379,"Carne picada","SIPC","SIPC","2026-12-24"],
["Carne tierna","kg",550.8,550.8,"Nalga en trozo","TuCompraUY","TuCompraUY","2026-12-24"],
["Cebolla","u",13.35,13.35,"Cebolla de 150 g","El Dorado","El Dorado","2026-12-24"],
["Cebolla de verdeo","atado",15,15,"Cebolla de verdeo","El Dorado","El Dorado","2026-12-24"],
["Champiñones","kg",244.57,244.57,"Sunset en lata 184 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Chinchulines","kg",280.85,280.85,"Chinchulín","TuCompraUY","TuCompraUY","2026-12-24"],
["Choclo","lata",69,69,"Emigrante en grano 280 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Choclo cremoso","lata",55,55,"Oderich, crema de choclo, 350 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Choclo fresco","u",64,64,"Choclo dulce 2 unidades","El Dorado","El Dorado","2026-12-24"],
["Chorizo","u",81,81,"Sarubbi Angus 4 unidades","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Chorizo colorado","u",48.29,48.29,"Gerascoff, 110 g","Carnicería Modelo","Carnicería Modelo","2026-12-24"],
["Churrascos","kg",610.8,610.8,"Churrascos de cuadril","TuCompraUY","TuCompraUY","2026-12-24"],
["Churrasquitos de lomo","kg",1450,1450,"Lomo","El Novillo Alegre","El Novillo Alegre","2026-12-24"],
["Churrasquitos finos","kg",520,520,"Bola de lomo feteada","TuCompraUY","TuCompraUY","2026-12-24"],
["Clavo de olor","sobre",77,77,"La Manchega 10 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Colita de cuadril","kg",694,589,"Colita de cuadril al vacío","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Comino molido","sobre",77,77,"La Manchega 25 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Costillas de cerdo","kg",336.5,309,"Costilla de cerdo","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Crema de leche","l",291.45,289.8,"Conaprole 500 ml","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Cuadril sin hueso","kg",579,579,"Cuadril sin hueso","El Dorado","El Dorado","2026-12-24"],
["Cúrcuma","sobre",234.9,234.9,"Terra 100 g","El Dorado","El Dorado","2026-12-24"],
["Curry","sobre",83.67,83,"La Manchega 25 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Dulce de leche","kg",310.05,287.63,"Conaprole 970 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Dulce de membrillo","kg",207.5,207.5,"Los Nietitos 400 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco, Géant y El Dorado","2026-12-24"],
["Durazno","kg",118.75,118,"Durazno","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Esencia de vainilla","u",235,233,"Monte Cudine 120 ml","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Espinaca","kg",224.33,167,"Polar Food congelada","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Espinaca o acelga","atado",58,58,"Espinaca","El Dorado","El Dorado","2026-12-24"],
["Fettuccine","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Fideos","kg",132,132,"Adria semolados 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Fideos caracoles","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Fideos codos","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Fideos ñoquis","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Fideos para sopa","kg",182,182,"Adria dedales al huevo 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Filetes de merluza","kg",469,469,"Merluza fresca 1 kg","Puerto Fresco","Puerto Fresco","2026-12-24"],
["Filetes de pescado","kg",469,469,"Merluza fresca 1 kg","Puerto Fresco","Puerto Fresco","2026-12-24"],
["Foratti","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Frankfurters","u",51.17,48.62,"Schneck largos 8 unidades","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Fruta de estación","kg",119,119,"Manzana roja","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Frutilla","kg",198,198,"Frutilla","El Dorado","El Dorado","2026-12-24"],
["Garbanzos","kg",214.81,213.33,"La Abundancia 450 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Gelatina","sobre",120.67,120,"Royal de cereza 170 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Granola","kg",694.67,684,"De la Tierra tradicional 250 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Grasa vacuna","kg",117.5,117.5,"Uruguay 400 g","El Dorado","El Dorado","2026-12-24"],
["Harina","kg",58.67,58,"Adria 0000","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Harina de garbanzo","kg",324,260,"El Trigal, harina para fainá, 250 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Helado","l",256,256,"Conaprole triple 1 l","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Huevos","u",17.9,16.8,"Prodhin 15 unidades","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Húngaras","u",56.12,53.12,"Schneck al vacío 8 unidades","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Jamón","kg",756.75,690,"Schneck cocido","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Ketchup","u",149,149,"Hellmann's 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Laurel","sobre",65.33,65,"Campoclaro 8 g","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Leche","l",45.19,45.19,"Conaprole fresca entera 1 l","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Lechuga","u",59,59,"Mantecosa en bolsa","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Lengua vacuna","kg",299,299,"Lengua","TuCompraUY","TuCompraUY","2026-12-24"],
["Lentejas","kg",222,220,"La Abundancia","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Leña o carbón","bolsa",149,149,"Carbón 3 kg","El Dorado","El Dorado","2026-12-24"],
["Levadura","sobre",36.75,33,"Fleischmann instantánea 10 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Limón","u",12.9,12.9,"Limón importado","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Macarrones","kg",182,182,"Adria mostacholes 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Maíz blanco","kg","","","","","",""],
["Maní","kg",351,351,"Río de la Plata tostado sin sal","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Manteca","kg",535,535,"Conaprole sin sal 200 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco, Géant y El Dorado","2026-12-24"],
["Manzana","kg",119,119,"Manzana roja","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Mariscos surtidos","kg",467,467,"Mix de mariscos 1 kg","Glacial","Glacial","2026-12-24"],
["Masa para canelones","u","","","","","",""],
["Masa para lasaña","kg",574.5,574.5,"Las Acacias 200 g","El Dorado","El Dorado","2026-12-24"],
["Matambre","kg",299,299,"Matambre de novillo","El Dorado","El Dorado","2026-12-24"],
["Mayonesa","kg",198,198,"Hellmann's 500 ml","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Merengue","u",211.33,210,"La Mallorquina 150 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Mini croquetas de jamón y queso","bolsa",190,190,"Ártico, 300 g","Tienda Ártico","Tienda Ártico","2026-12-24"],
["Mollejas","kg",680.88,680.88,"Molleja","TuCompraUY","TuCompraUY","2026-12-24"],
["Mondongo","kg",306.6,306.6,"Mondongo porcionado","TuCompraUY","TuCompraUY","2026-12-24"],
["Moñas","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Moñitas","kg",132,132,"Adria semoladas 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Morcilla","u",79.42,78.75,"Cattivelli salada","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Morrón","u",47.7,47.7,"Morrón rojo de 300 g","El Dorado","El Dorado","2026-12-24"],
["Mostacholes","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Mostaza","u",194.47,193,"Savora 200 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Muzzarella","kg",540,500,"Conaprole","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Naranja","u",12.25,12.25,"Naranja Valencia","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Nueces","kg",1970,1970,"La Abundancia peladas 100 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Nuez moscada molida","sobre",62,62,"Monte Cudine 5 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Nuggets de pollo","kg",273.89,265.56,"Sadia 900 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Ñoquis","kg",379.8,379.8,"La Especialista 500 g","El Dorado","El Dorado","2026-12-24"],
["Orégano","sobre",69,69,"Monte Cudine 25 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Orejones de durazno","kg",990,990,"Orejones 1 kg","El Naranjo","El Naranjo","2026-12-24"],
["Palta","u",59,59,"Palta Hass","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Pamplona de cerdo","kg",542.5,542.5,"Pamplona","TuCompraUY","TuCompraUY","2026-12-24"],
["Pan árabe","u",36.67,36.67,"Pan pita, 3 unidades","TuCompraUY","TuCompraUY","2026-12-24"],
["Pan de flauta","u",99,99,"Flauta familiar Pagnifique","Disco","Disco","2026-12-24"],
["Pan de hamburguesa","u",22.28,22.17,"Bimbo tortuga con sésamo 6 unidades","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Pan de molde","u",159.9,159.9,"Bimbo lacteado grande 540 g","El Dorado","El Dorado","2026-12-24"],
["Pan de pancho","u",16.15,15.88,"Los Sorchantes 8 unidades","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Pan de sándwich","u",184.67,184,"Bimbo lactal sin sal 330 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Pan rallado","kg",231.88,211.25,"Los Sorchantes 800 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto y Disco","2026-12-24"],
["Pan tortuga","u",22.28,22.17,"Bimbo con sésamo 6 unidades","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Panceta","kg",823.25,743,"Camposur ahumada","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Papa","kg",109,109,"Papa blanca","SIPC","SIPC","2026-12-24"],
["Papas Pay","kg",1207.92,1207.92,"Manolo 240 g","El Dorado","El Dorado","2026-12-24"],
["Pasta de sésamo","u",430,430,"Al Arz tahini 453 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Peceto","kg",526.8,526.8,"Peceto en trozo","TuCompraUY","TuCompraUY","2026-12-24"],
["Pechuga de pollo","kg",499,499,"Suprema Avícolas del Oeste","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Penne","kg",176.67,158,"Las Acacias trigo duro 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Peperoni","kg",574.52,574.52,"Sarubbi, precio mayorista","Tu Mayorista","Tu Mayorista","2026-12-24"],
["Pepino","u",11.25,11.25,"Pepino de 250 g","El Dorado","El Dorado","2026-12-24"],
["Perejil","atado",35.25,34,"Perejil","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Pimentón","sobre",68,68,"Monte Cudine 25 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Pimienta blanca molida","sobre","","","","","",""],
["Pimienta negra en grano","sobre",77,77,"Monte Cudine 25 g","El Dorado","El Dorado","2026-12-24"],
["Pimienta negra molida","sobre","","","","","",""],
["Pizza muzzarella comprada","u",329.5,321,"Sibarita muzzarella 2 unidades","Devoto","el más bajo de 6 comercios en Cabacua","2026-12-24"],
["Polenta","kg",126,126,"Arcor Prestopronta 500 g","promedio de Devoto y Géant","más barato en Devoto y Géant","2026-12-24"],
["Pollo","kg",189,189,"Pollo entero","SIPC","SIPC","2026-12-24"],
["Polvo de hornear","sobre",70.47,69.9,"Royal 100 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Porotos","kg",286,282,"La Abundancia, frutilla, 500 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Porotos negros","kg",212,208,"La Abundancia 500 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Provolone","kg",1035,1035,"Farming 200 g","El Dorado","El Dorado","2026-12-24"],
["Puerro","u",35,35,"Puerro","El Dorado","El Dorado","2026-12-24"],
["Queso","kg",620,620,"Dambo Colonial","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Queso azul","kg","","","","","",""],
["Queso cheddar","kg",660,660,"Conaprole 250 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Queso en fetas","kg",537.5,530,"Conaprole de sándwich","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Queso rallado","kg",1599.69,1561.25,"Conaprole 80 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Quesos para fondue","kg","","","","","",""],
["Quesos surtidos","kg","","","","","",""],
["Rabas","kg",430,430,"Rabas 1 kg","Glacial","Glacial","2026-12-24"],
["Rapiditas","u",16.67,15.9,"Bimbo clásicas 10 unidades","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Ravioles","kg",533,498,"La Especialista 4 quesos 500 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Remolacha","kg","","","","","",""],
["Ricota","kg",175,175,"Don Santi","Quesur","Quesur","2026-12-24"],
["Romero","sobre","","","","","",""],
["Saborizador para horno","sobre","","","","","",""],
["Sal fina","kg",132,132,"Sek 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Sal gruesa","kg",133.95,132,"Sek 500 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Salame","kg",779.75,719,"Camposur Milán","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Salchichas","u",51.17,48.62,"Schneck largos 8 unidades","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Salmón","kg",1678.33,1650,"Mar Austral, porciones congeladas, 400 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Salsa barbacoa","u",151,149,"Hellmann's 250 g","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Salsa blanca en polvo","sobre",95.5,95,"Royarina 75 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Salsa de soja","u",158.5,139,"Sakura 500 ml","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Salsa de tomate","kg",93.85,83.5,"Pulpa Conaprole 1,030 kg","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Salsa golf","u",101.25,85,"Natura 250 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Sandía","kg",49,49,"Sandía","El Dorado","El Dorado","2026-12-24"],
["Sardinas","lata",74.9,74.9,"Coqueiro 125 g","El Dorado","El Dorado","2026-12-24"],
["Solomillo de cerdo","kg",198,198,"Solomillo","TuCompraUY","TuCompraUY","2026-12-24"],
["Sorrentinos","kg",684.5,680,"La Especialista jamón y queso 500 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco y Géant","2026-12-24"],
["Suprema de pollo","kg",499,499,"Suprema Avícolas del Oeste","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Tallarines","kg",182,182,"Adria nido 1 500 g","promedio de Devoto, Disco y Géant","más barato en Devoto, Disco y Géant","2026-12-24"],
["Tapas de empanada","u",9.95,9.95,"La Especialista 20 unidades","El Dorado","El Dorado","2026-12-24"],
["Tapas de tarta","u","","","","","",""],
["Tequeños","u",44,44,"Zona 058, 12 unidades","Cold Market","Cold Market","2026-12-24"],
["Tirabuzones","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Tirabuzones de espinaca","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Tirabuzones multicolor","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Tomate","kg",169,169,"Tomate perita","SIPC","SIPC","2026-12-24"],
["Tomate cherry","kg",238,178,"Pecan 500 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Tomillo","sobre","","","","","",""],
["Tortillas para tacos","u",18.11,18.11,"Mission de maíz, 8 un.","El Dorado","El Dorado","2026-12-24"],
["Tripolino","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Uvas","kg","","","","","",""],
["Vainillas","u",134.47,133,"Bimbo 148 g","promedio de Devoto, Disco, Géant y El Dorado","más barato en Géant","2026-12-24"],
["Vermicelli","kg",182,182,"Adria al huevo 500 g","El Dorado","El Dorado","2026-12-24"],
["Vinagre","u",48.33,45,"Gamberoni de alcohol 500 ml","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Vinagre balsámico","u",276,249,"Monari Federzoni 500 ml","promedio de Devoto, Disco y Géant","más barato en Devoto y Disco","2026-12-24"],
["Vinagre de manzana","u",90.67,90,"Gamberoni 500 ml","promedio de Devoto, Disco y Géant","más barato en Géant","2026-12-24"],
["Vino blanco","l",139,139,"Santa Teresa 1 l","promedio de Devoto, Disco, Géant y El Dorado","más barato en Devoto, Disco, Géant y El Dorado","2026-12-24"],
["Yogur","l",73.12,70,"Conaprole Bio Top 1,2 l","promedio de Devoto, Disco, Géant y El Dorado","más barato en El Dorado","2026-12-24"],
["Zanahoria","kg",59,59,"Zanahoria","El Dorado","El Dorado","2026-12-24"],
["Zapallitos","u",15.6,15.6,"Zapallito de 200 g","El Dorado","El Dorado","2026-12-24"],
["Zapallo","kg",73,73,"Zapallo criollo","SIPC","SIPC","2026-12-24"]];
