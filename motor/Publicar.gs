/**
 * NT Resultados — cifrado y publicación del tablero en GitHub Pages.
 * Cifrado: PBKDF2-HMAC-SHA256 (RIF+código) -> AES-256-CTR + HMAC-SHA256 (encrypt-then-MAC).
 * El navegador del cliente lo descifra con WebCrypto. En GitHub solo queda texto cifrado.
 */
var PUB = {
  REPO: 'navisapp/resultados',
  ITER: 40000
};

var Cifra = (function () {
  // ---------- AES (solo cifrado de bloque; CTR no necesita descifrar) ----------
  var SBOX = [], RCON = [0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36];
  (function () {
    var p = 1, q = 1, i;
    SBOX[0] = 0x63;
    do {
      p = p ^ ((p << 1) & 0xff) ^ (p & 0x80 ? 0x1b : 0);
      q ^= q << 1; q ^= q << 2; q ^= q << 4; q &= 0xff; if (q & 0x80) q ^= 0x09;
      var x = q ^ ((q << 1) | (q >> 7)) ^ ((q << 2) | (q >> 6)) ^ ((q << 3) | (q >> 5)) ^ ((q << 4) | (q >> 4));
      SBOX[p] = (x ^ 0x63) & 0xff;
    } while (p !== 1);
    for (i = 0; i < 256; i++) SBOX[i] &= 0xff;
  })();
  function xt(a) { return ((a << 1) ^ (a & 0x80 ? 0x1b : 0)) & 0xff; }
  function expandKey(key) { // 32 bytes -> 240 bytes
    var w = key.slice(0), i = 32, r = 0, t;
    while (w.length < 240) {
      t = w.slice(w.length - 4);
      if (i % 32 === 0) { t = [SBOX[t[1]] ^ RCON[r++], SBOX[t[2]], SBOX[t[3]], SBOX[t[0]]]; }
      else if (i % 32 === 16) { t = [SBOX[t[0]], SBOX[t[1]], SBOX[t[2]], SBOX[t[3]]]; }
      for (var j = 0; j < 4; j++) w.push(w[w.length - 32] ^ t[j]);
      i += 4;
    }
    return w;
  }
  function encBlock(rk, inp) {
    var s = inp.slice(0), r, c, i, a0, a1, a2, a3;
    for (i = 0; i < 16; i++) s[i] ^= rk[i];
    for (r = 1; r <= 14; r++) {
      for (i = 0; i < 16; i++) s[i] = SBOX[s[i]];
      var t = s.slice(0);
      for (c = 0; c < 4; c++) for (i = 0; i < 4; i++) s[c * 4 + i] = t[((c + i) % 4) * 4 + i];
      if (r !== 14) {
        for (c = 0; c < 4; c++) {
          a0 = s[c * 4]; a1 = s[c * 4 + 1]; a2 = s[c * 4 + 2]; a3 = s[c * 4 + 3];
          var all = a0 ^ a1 ^ a2 ^ a3;
          s[c * 4] ^= all ^ xt(a0 ^ a1); s[c * 4 + 1] ^= all ^ xt(a1 ^ a2);
          s[c * 4 + 2] ^= all ^ xt(a2 ^ a3); s[c * 4 + 3] ^= all ^ xt(a3 ^ a0);
        }
      }
      for (i = 0; i < 16; i++) s[i] ^= rk[r * 16 + i];
    }
    return s;
  }
  function ctr(key, iv, data) {
    var rk = expandKey(key), out = new Array(data.length), cnt = iv.slice(0);
    for (var off = 0; off < data.length; off += 16) {
      var ks = encBlock(rk, cnt);
      for (var j = 0; j < 16 && off + j < data.length; j++) out[off + j] = (data[off + j] ^ ks[j]) & 0xff;
      for (var k = 15; k >= 0; k--) { cnt[k] = (cnt[k] + 1) & 0xff; if (cnt[k] !== 0) break; }
    }
    return out;
  }
  // ---------- HMAC / PBKDF2 (usa el HMAC nativo de Google) ----------
  function u8(a) { return a.map(function (b) { return b & 0xff; }); }
  function s8(a) { return a.map(function (b) { return b > 127 ? b - 256 : b; }); }
  function hmac(key, msg) { return u8(Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, s8(msg), s8(key))); }
  function pbkdf2(pw, salt, iter, nbytes) {
    var out = [], ALG = Utilities.MacAlgorithm.HMAC_SHA_256, pws = s8(pw);
    for (var b = 1; out.length < nbytes; b++) {
      var u = Utilities.computeHmacSignature(ALG, s8(salt.concat([(b >>> 24) & 0xff, (b >>> 16) & 0xff, (b >>> 8) & 0xff, b & 0xff])), pws), t = u.slice(0);
      for (var i = 1; i < iter; i++) { u = Utilities.computeHmacSignature(ALG, u, pws); for (var j = 0; j < 32; j++) t[j] ^= u[j]; }
      out = out.concat(u8(t));
    }
    return out.slice(0, nbytes);
  }
  function rnd(n) { return bytesSeguros_(n); }  // azar seguro (ver Codigo.gs); nunca Math.random
  function b64(a) { return Utilities.base64Encode(s8(a)); }
  function utf8(str) { return u8(Utilities.newBlob(str).getBytes()); }

  /** Devuelve el JSON del paquete cifrado {v:2,...} */
  function cifrar(texto, clave, iter) {
    var gz = u8(Utilities.gzip(Utilities.newBlob(texto, 'application/json')).getBytes());
    var salt = rnd(16), iv = rnd(16);
    var k = pbkdf2(utf8(clave), salt, iter, 64);
    var ct = ctr(k.slice(0, 32), iv, gz);
    var mac = hmac(k.slice(32), iv.concat(ct));
    return JSON.stringify({ v: 2, it: iter, s: b64(salt), iv: b64(iv), ct: b64(ct), mac: b64(mac) });
  }
  return { cifrar: cifrar, _ctr: ctr, _pbkdf2: pbkdf2, _hmac: hmac };
})();

/** Política de seguridad de la página: el tablero no puede enviar datos a ningún servidor ni cargar código de otro sitio */
var CSP = "default-src 'none'; script-src 'unsafe-inline' https://cdnjs.cloudflare.com; style-src 'unsafe-inline' https://fonts.googleapis.com; " +
  "font-src https://fonts.gstatic.com; img-src data: blob:; connect-src 'none'; form-action 'none'; base-uri 'none'";

/** Arma la página cifrada (title genérico: el nombre del cliente solo aparece después de entrar) */
function paginaTablero_(clave, pkg) {
  var enc = Cifra.cifrar(JSON.stringify(pkg), clave, PUB.ITER);
  var body = HtmlService.createHtmlOutputFromFile('Tablero').getContent()
    .replace('__TITLE__', 'Tablero de resultados').replace('__EMPRESA__', 'Tablero de resultados').replace('__PKG__', function () { return enc; });
  return '<!doctype html>\n<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">' +
    '<meta http-equiv="Content-Security-Policy" content="' + CSP + '"><meta name="referrer" content="no-referrer">' +
    '<style>body{margin:0}</style></head><body>\n' + body + '\n</body></html>';
}
function claveDe_(a, b) { return (String(a) + String(b)).toUpperCase().replace(/[^A-Z0-9]/g, ''); }

/** Publica el tablero del cliente. Con PRUEBA de inventario, el cliente recibe el paquete SIN la proyección
 *  y NT recibe una copia aparte en <clave>/prueba/, cifrada con RIF + CLAVE_PRUEBA. */
function publicarTablero_(slug, rif, codigo, pkg, clavePrueba) {
  var cambios = {}, cliente = pkg;
  if (pkg.inv && pkg.inv.oculto) { cliente = JSON.parse(JSON.stringify(pkg)); cliente.inv = null; }
  cambios[slug + '/index.html'] = paginaTablero_(claveDe_(rif, codigo), cliente);
  cambios[slug + '/prueba/index.html'] = clavePrueba ? paginaTablero_(claveDe_(rif, clavePrueba), pkg) : null;
  publicarCambios_(cambios, 'Actualiza tablero');
}

/* ===================== GitHub ===================== */
/* Cada publicación reemplaza el historial por UN solo commit (sin padres) y mueve main a la fuerza.
 * Así el repositorio público nunca guarda versiones viejas de los tableros. */
function gh_(metodo, ruta, cuerpo) {
  var token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('Falta la llave de GitHub (GITHUB_TOKEN) en la configuración del programa.');
  var op = { method: metodo, muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (cuerpo) { op.contentType = 'application/json'; op.payload = JSON.stringify(cuerpo); }
  var r = UrlFetchApp.fetch('https://api.github.com/repos/' + PUB.REPO + ruta, op);
  if (r.getResponseCode() >= 300) throw new Error('GitHub respondió ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200));
  return r.getContentText() ? JSON.parse(r.getContentText()) : {};
}
function arbolActual_() {
  var ref = gh_('get', '/git/ref/heads/main');
  var tree = gh_('get', '/git/commits/' + ref.object.sha).tree.sha;
  return { tree: tree, paths: gh_('get', '/git/trees/' + tree + '?recursive=1').tree.filter(function (x) { return x.type === 'blob'; }).map(function (x) { return x.path; }) };
}
/** Lista de archivos publicados en el sitio */
function listarSitio_() { return arbolActual_().paths; }

/** cambios = { 'ruta/archivo': contenido (texto) | null para borrar } */
function publicarCambios_(cambios, mensaje) {
  var lock = LockService.getScriptLock();  // dos ejecuciones a la vez se pisarían el commit
  lock.waitLock(60000);
  try { publicarCambiosSinLock_(cambios, mensaje); } finally { lock.releaseLock(); }
}
function publicarCambiosSinLock_(cambios, mensaje) {
  var a = arbolActual_(), hay = {}, entradas = [];
  a.paths.forEach(function (p) { hay[p] = 1; });
  Object.keys(cambios).forEach(function (p) {
    if (cambios[p] === null) { if (hay[p]) entradas.push({ path: p, mode: '100644', type: 'blob', sha: null }); }
    else entradas.push({ path: p, mode: '100644', type: 'blob', content: cambios[p] });
  });
  if (!entradas.length) return;
  var tree = gh_('post', '/git/trees', { base_tree: a.tree, tree: entradas }).sha;
  var commit = gh_('post', '/git/commits', { message: mensaje, tree: tree, parents: [],
    author: { name: 'NT Resultados', email: 'resultados@users.noreply.github.com', date: new Date().toISOString() } }).sha;
  gh_('patch', '/git/refs/heads/main', { sha: commit, force: true });
}

/** Deja el repositorio con un solo commit (sin historial), sin cambiar ningún archivo. Ejecútalo desde el editor. */
function limpiarHistorial() {
  var a = arbolActual_();
  var commit = gh_('post', '/git/commits', { message: 'Sitio publicado (sin historial)', tree: a.tree, parents: [],
    author: { name: 'NT Resultados', email: 'resultados@users.noreply.github.com', date: new Date().toISOString() } }).sha;
  gh_('patch', '/git/refs/heads/main', { sha: commit, force: true });
  Logger.log('Listo: el historial quedó en un solo commit.');
}

/** Prueba de la llave: ejecútala desde el editor después de guardar GITHUB_TOKEN */
function probarGithub() {
  // "permissions" del repo muestra los permisos del usuario, no los de la llave: hay que probar escribiendo.
  // Crear un blob suelto no cambia el sitio ni el historial.
  try { gh_('post', '/git/blobs', { content: 'prueba', encoding: 'utf-8' }); Logger.log('Llave OK: puede publicar en ' + PUB.REPO + '.'); }
  catch (e) { Logger.log('La llave NO puede publicar en ' + PUB.REPO + ': ' + e.message + '\nEn GitHub, edita la llave y dale a este repo el permiso Contents: Read and write.'); }
}
