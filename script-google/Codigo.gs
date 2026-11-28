/**
 * KIT DEL ADSCRITO · Servidor del centro (Google Apps Script)
 *
 *  - Usuarios: cada adscrito entra con su usuario y contraseña. El administrador crea los usuarios desde la app.
 *  - Cada mañana mira la sección "Del Prelado" de opusdei.org y guarda los textos nuevos del Padre.
 *  - Lee las efemérides del calendario "Aniversarios OD".
 *  - Sirve las preces, el guion de la charla fraterna y un aviso, que se escriben en la hoja "Kit del adscrito · contenido".
 *  - Las notas personales NO pasan nunca por aquí: se quedan en el móvil de cada uno.
 *
 * Instalación (una sola vez): ejecuta  instalar  y acepta los permisos. Después: Implementar → Aplicación web.
 */

const AJUSTES = {
  ADMIN_INICIAL: 'nacho',
  CALENDARIO_EFEMERIDES: '3vd99gunofva0k3dgi9qpg2rdg@group.calendar.google.com', // "Aniversarios OD"
  WEB_PRELADO: 'https://opusdei.org/es-es/section/del-prelado/',
  FEEDS: ['https://opusdei.org/es-es/lastarticles.xml', 'https://opusdei.org/es-es/section/del-prelado/lastarticles.xml'],
  // Textos recientes para que la lista no empiece vacía
  SEMILLA: [
    ['https://opusdei.org/es-es/article/mensaje-prelado-17-noviembre-2026/', 'Mensaje del Prelado (17 noviembre 2026)', '17/11/2026'],
    ['https://opusdei.org/es-es/article/carta-prelado-opus-dei-contemplacion/', 'Carta del Prelado (16 octubre 2026) | Contemplación', '16/10/2026'],
    ['https://opusdei.org/es-es/article/video-mensaje-prelado-2-octubre-2026-contemplativos/', 'Vídeo del Prelado (2 octubre 2026)', '02/10/2026']
  ],
  FILTRO_PADRE: /prelad|padre|ocariz|ocáriz|carta-del|mensaje-del|homil/i,
  DIAS_EFEMERIDES: 7,
  MAX_NOVEDADES: 40,
  HORA_REVISION: 7,
  DIAS_SESION: 180,       // cuánto dura la sesión en el móvil
  MIN_CLAVE: 6
};

const PROPS = PropertiesService.getScriptProperties();
const COL = { usuario: 0, nombre: 1, rol: 2, estado: 3, hash: 4, sal: 5, version: 6, debeCambiar: 7, creado: 8, ultimoAcceso: 9 };
const CABECERA_USUARIOS = ['usuario', 'nombre', 'rol', 'estado', 'hash (no tocar)', 'sal (no tocar)', 'versión', 'debe cambiar contraseña', 'creado', 'último acceso'];

/* ================== INSTALACIÓN ================== */

function instalar() {
  const ss = hoja_();
  if (!PROPS.getProperty('SECRETO')) PROPS.setProperty('SECRETO', Utilities.getUuid() + Utilities.getUuid());
  // Administrador inicial, sin contraseña: la elige él la primera vez que entra
  if (!buscarUsuario_(AJUSTES.ADMIN_INICIAL)) {
    hojaUsuarios_().appendRow([AJUSTES.ADMIN_INICIAL, 'Nacho', 'admin', 'activo', '', '', 1, 'sí', fechaCorta_(new Date()), '']);
  }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'revisarNovedades').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('revisarNovedades').timeBased().everyDays(1).atHour(AJUSTES.HORA_REVISION).inTimezone('Europe/Madrid').create();
  revisarNovedades();
  const cal = CalendarApp.getCalendarById(AJUSTES.CALENDARIO_EFEMERIDES);
  Logger.log(cal ? 'Calendario de efemérides: OK (' + cal.getName() + ')' : 'ATENCIÓN: no encuentro el calendario de efemérides.');
  Logger.log('Hoja de contenido y usuarios: ' + ss.getUrl());
}

/** Por si un día se olvida la contraseña del administrador: la deja en blanco para elegir otra al entrar. */
function reiniciarClaveAdmin() {
  const u = buscarUsuario_(AJUSTES.ADMIN_INICIAL);
  if (!u) return Logger.log('No existe el usuario ' + AJUSTES.ADMIN_INICIAL);
  escribir_(u.fila, { hash: '', sal: '', version: Number(u.datos[COL.version] || 1) + 1, debeCambiar: 'sí', estado: 'activo' });
  Logger.log('Listo: entra en la app con "' + AJUSTES.ADMIN_INICIAL + '" y elige una contraseña nueva.');
}

function hoja_() {
  const id = PROPS.getProperty('HOJA_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { } }
  const ss = SpreadsheetApp.create('Kit del adscrito · contenido');
  const c = ss.getSheets()[0].setName('Contenido');
  c.getRange(1, 1, 1, 3).setValues([['clave (no tocar)', 'texto', 'qué es']]).setFontWeight('bold');
  c.getRange(2, 1, 4, 3).setValues([
    ['preces_es', '', 'Pega aquí las Preces en español. Puedes empezar las líneas con "V." y "R."'],
    ['preces_la', '', 'Pega aquí las Preces en latín'],
    ['guion_charla_fraterna', GUION_, 'Guion breve para la charla fraterna. Cámbialo a tu gusto'],
    ['aviso_del_centro', '', 'Opcional: un aviso que verán todos arriba en "Hoy". Déjalo vacío para quitarlo']
  ]);
  c.setColumnWidth(1, 190); c.setColumnWidth(2, 520); c.setColumnWidth(3, 320);
  c.getRange('B:B').setWrap(true).setVerticalAlignment('top');
  c.setFrozenRows(1);
  const n = ss.insertSheet('Novedades');
  n.getRange(1, 1, 1, 4).setValues([['url', 'título', 'publicado', 'detectado']]).setFontWeight('bold');
  n.setFrozenRows(1);
  PROPS.setProperty('HOJA_ID', ss.getId());
  return ss;
}

function hojaUsuarios_() {
  const ss = hoja_();
  let sh = ss.getSheetByName('Usuarios');
  if (!sh) {
    sh = ss.insertSheet('Usuarios');
    sh.getRange(1, 1, 1, CABECERA_USUARIOS.length).setValues([CABECERA_USUARIOS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideColumns(COL.hash + 1, 2);
  }
  return sh;
}

const GUION_ = [
  '1. Empieza en presencia de Dios, con una breve oración.',
  '2. Vida de piedad: cómo han ido el plan de vida, la oración y la Misa. Qué te ha costado más.',
  '3. Trabajo o estudio: si lo ofreces, si lo haces bien y con orden.',
  '4. Apostolado: los amigos que estás acercando a Dios. Algo concreto para esta semana.',
  '5. Familia y vida en el centro.',
  '6. Carácter y virtudes: tu lucha concreta de estos días.',
  '7. Formación: qué te ha llegado de los medios de la semana.',
  '8. Termina con uno o dos propósitos concretos hasta la próxima charla.'
].join('\n');

/* ================== USUARIOS Y SESIONES ================== */

function normUsuario_(u) { return String(u || '').trim().toLowerCase(); }

function buscarUsuario_(usuario) {
  const sh = hojaUsuarios_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const filas = sh.getRange(2, 1, n, CABECERA_USUARIOS.length).getValues();
  const u = normUsuario_(usuario);
  for (let i = 0; i < filas.length; i++) if (normUsuario_(filas[i][COL.usuario]) === u) return { fila: i + 2, datos: filas[i] };
  return null;
}

function escribir_(fila, cambios) {
  const sh = hojaUsuarios_();
  Object.keys(cambios).forEach(k => sh.getRange(fila, COL[k] + 1).setValue(cambios[k]));
}

function hashClave_(clave, sal) {
  let h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + ':' + clave, Utilities.Charset.UTF_8));
  for (let i = 0; i < 2000; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + sal));
  return h;
}

function firmar_(texto) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(texto, PROPS.getProperty('SECRETO')));
}

function crearToken_(usuario, version) {
  const caduca = Date.now() + AJUSTES.DIAS_SESION * 86400000;
  const cuerpo = Utilities.base64EncodeWebSafe(JSON.stringify({ u: usuario, v: version, c: caduca }));
  return cuerpo + '.' + firmar_(cuerpo);
}

/** Devuelve el usuario si el token es válido; si no, lanza un error. */
function verificar_(token) {
  const partes = String(token || '').split('.');
  if (partes.length !== 2 || firmar_(partes[0]) !== partes[1]) throw new Error('SESION');
  const d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(partes[0])).getDataAsString());
  if (d.c < Date.now()) throw new Error('SESION');
  const u = buscarUsuario_(d.u);
  if (!u || u.datos[COL.estado] !== 'activo' || Number(u.datos[COL.version]) !== Number(d.v)) throw new Error('SESION');
  return u;
}

function perfil_(u) {
  return { usuario: u.datos[COL.usuario], nombre: u.datos[COL.nombre], rol: u.datos[COL.rol], debeCambiar: u.datos[COL.debeCambiar] === 'sí' };
}

function demasiadosIntentos_(usuario) {
  const c = CacheService.getScriptCache(); const k = 'fallos_' + normUsuario_(usuario);
  return Number(c.get(k) || 0) >= 6;
}
function apuntarFallo_(usuario) {
  const c = CacheService.getScriptCache(); const k = 'fallos_' + normUsuario_(usuario);
  c.put(k, String(Number(c.get(k) || 0) + 1), 900);
}

function validarClave_(clave) {
  if (String(clave || '').length < AJUSTES.MIN_CLAVE) throw new Error('La contraseña debe tener al menos ' + AJUSTES.MIN_CLAVE + ' caracteres.');
}

/* ---------- acciones ---------- */

const ACCIONES = {
  // Entrar. Si el usuario aún no tiene contraseña (administrador recién instalado), la que escriba queda como suya.
  entrar(p) {
    const usuario = normUsuario_(p.usuario);
    if (demasiadosIntentos_(usuario)) throw new Error('Demasiados intentos. Espera 15 minutos.');
    const u = buscarUsuario_(usuario);
    if (!u || u.datos[COL.estado] !== 'activo') { apuntarFallo_(usuario); throw new Error('Usuario o contraseña incorrectos.'); }
    if (!u.datos[COL.hash]) {
      if (!p.nueva) return { primeraVez: true };
      validarClave_(p.nueva);
      const sal = Utilities.getUuid();
      escribir_(u.fila, { hash: hashClave_(p.nueva, sal), sal, debeCambiar: 'no' });
      u.datos[COL.debeCambiar] = 'no';
    } else if (hashClave_(p.clave, u.datos[COL.sal]) !== u.datos[COL.hash]) {
      apuntarFallo_(usuario); throw new Error('Usuario o contraseña incorrectos.');
    }
    escribir_(u.fila, { ultimoAcceso: fechaCorta_(new Date()) });
    return { token: crearToken_(u.datos[COL.usuario], u.datos[COL.version]), perfil: perfil_(u) };
  },

  cambiarClave(p, u) {
    if (hashClave_(p.actual, u.datos[COL.sal]) !== u.datos[COL.hash]) throw new Error('La contraseña actual no es correcta.');
    validarClave_(p.nueva);
    const sal = Utilities.getUuid(); const version = Number(u.datos[COL.version]) + 1;
    escribir_(u.fila, { hash: hashClave_(p.nueva, sal), sal, version, debeCambiar: 'no' });
    u.datos[COL.version] = version; u.datos[COL.debeCambiar] = 'no';
    return { token: crearToken_(u.datos[COL.usuario], version), perfil: perfil_(u) };
  },

  datos(p, u) {
    let desde = new Date();
    if (/^\d{4}-\d{2}-\d{2}$/.test(p.hoy || '')) { const [y, m, d] = p.hoy.split('-').map(Number); desde = new Date(y, m - 1, d, 12); }
    return { perfil: perfil_(u), contenido: contenido_(), novedades: novedades_(), efemerides: efemerides_(desde) };
  },

  // Efemérides de una semana a partir de una fecha (para ir a otros días)
  efemerides(p) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(p.desde || '')) throw new Error('Fecha no válida');
    const [y, m, d] = p.desde.split('-').map(Number);
    return { efemerides: efemerides_(new Date(y, m - 1, d, 12)) };
  },

  /* --- solo administrador --- */
  listarUsuarios(p, u) {
    soloAdmin_(u);
    const sh = hojaUsuarios_(); const n = sh.getLastRow() - 1;
    const filas = n > 0 ? sh.getRange(2, 1, n, CABECERA_USUARIOS.length).getDisplayValues() : [];
    return { usuarios: filas.filter(f => f[COL.usuario]).map(f => ({
      usuario: f[COL.usuario], nombre: f[COL.nombre], rol: f[COL.rol], estado: f[COL.estado],
      debeCambiar: f[COL.debeCambiar] === 'sí', ultimoAcceso: f[COL.ultimoAcceso] })) };
  },

  crearUsuario(p, u) {
    soloAdmin_(u);
    const usuario = normUsuario_(p.usuario);
    if (!/^[a-z0-9._-]{3,30}$/.test(usuario)) throw new Error('El usuario solo puede llevar letras sin tildes, números, punto o guion (3 a 30).');
    if (buscarUsuario_(usuario)) throw new Error('Ya existe el usuario "' + usuario + '".');
    validarClave_(p.clave);
    const sal = Utilities.getUuid();
    const rol = p.rol === 'admin' ? 'admin' : 'adscrito';
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      hojaUsuarios_().appendRow([usuario, String(p.nombre || '').trim(), rol, 'activo', hashClave_(p.clave, sal), sal, 1, 'sí', fechaCorta_(new Date()), '']);
    } finally { lock.releaseLock(); }
    return { ok: true };
  },

  // Pone una contraseña provisional (el adscrito la cambiará al entrar) y cierra sus sesiones abiertas
  reiniciarClave(p, u) {
    soloAdmin_(u);
    const v = buscarUsuario_(p.usuario); if (!v) throw new Error('No existe ese usuario.');
    validarClave_(p.clave);
    const sal = Utilities.getUuid();
    escribir_(v.fila, { hash: hashClave_(p.clave, sal), sal, version: Number(v.datos[COL.version]) + 1, debeCambiar: 'sí' });
    return { ok: true };
  },

  cambiarEstado(p, u) {
    soloAdmin_(u);
    const v = buscarUsuario_(p.usuario); if (!v) throw new Error('No existe ese usuario.');
    if (normUsuario_(p.usuario) === normUsuario_(u.datos[COL.usuario])) throw new Error('No puedes darte de baja a ti mismo.');
    escribir_(v.fila, { estado: p.activo ? 'activo' : 'baja', version: Number(v.datos[COL.version]) + 1 });
    return { ok: true };
  }
};

function soloAdmin_(u) { if (u.datos[COL.rol] !== 'admin') throw new Error('Solo el administrador puede hacer esto.'); }

/* ================== ENTRADA DE LA APP ================== */

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Petición no válida' }); }
  const fn = ACCIONES[p.accion];
  if (!fn) return json_({ ok: false, error: 'Acción desconocida' });
  try {
    let u = null;
    if (p.accion !== 'entrar') u = verificar_(p.token);
    return json_(Object.assign({ ok: true }, fn(p, u)));
  } catch (err) {
    const m = String(err && err.message || err);
    return json_(m === 'SESION' ? { ok: false, sesion: false, error: 'Tu sesión ha caducado. Vuelve a entrar.' } : { ok: false, error: m });
  }
}

function doGet() {
  return ContentService.createTextOutput('Kit del adscrito: servidor funcionando.');
}

/* ================== NOVEDADES DEL PADRE (cada día) ================== */

function revisarNovedades() {
  const encontrados = {};
  AJUSTES.FEEDS.forEach(feed => {
    try {
      const xml = UrlFetchApp.fetch(feed, { muteHttpExceptions: true }).getContentText();
      const esSeccion = feed.indexOf('del-prelado') >= 0;
      xml.split(/<(?:item|entry)[\s>]/i).slice(1).forEach(it => {
        const titulo = limpiar_(sacar_(it, 'title'));
        const lk = it.match(/<link[^>]*href="([^"]+)"/i);
        const url = (lk ? lk[1] : limpiar_(sacar_(it, 'link'))).trim();
        const fecha = sacar_(it, 'published') || sacar_(it, 'pubDate') || sacar_(it, 'updated');
        if (url && /\/article\//.test(url) && (esSeccion || AJUSTES.FILTRO_PADRE.test(titulo) || AJUSTES.FILTRO_PADRE.test(url))) {
          encontrados[normUrl_(url)] = { titulo, publicado: fechaDeTitulo_(titulo) || (fecha ? fechaCorta_(new Date(fecha)) : '') };
        }
      });
    } catch (e) { Logger.log('Canal no disponible: ' + feed + ' ' + e); }
  });

  try {
    const html = UrlFetchApp.fetch(AJUSTES.WEB_PRELADO, { muteHttpExceptions: true }).getContentText();
    const cuerpo = html.split(/<main[\s>]/i)[1] || html;
    const re = /<a[^>]+href="((?:https:\/\/opusdei\.org)?\/es-es\/article\/[^"#?]+)"[^>]*>([\s\S]*?)<\/a>/gi;
    let m;
    while ((m = re.exec(cuerpo))) {
      const url = normUrl_(m[1].startsWith('http') ? m[1] : 'https://opusdei.org' + m[1]);
      const titulo = limpiar_(m[2]);
      if (!titulo || titulo.length < 8) continue;
      const prev = encontrados[url];
      if (!prev) encontrados[url] = { titulo, publicado: fechaDeTitulo_(titulo) };
      else if (titulo.length > prev.titulo.length && !prev.publicado) prev.titulo = titulo;
    }
  } catch (e) { Logger.log('Página del Prelado no disponible: ' + e); }

  AJUSTES.SEMILLA.forEach(([u, t, f]) => { if (!encontrados[normUrl_(u)]) encontrados[normUrl_(u)] = { titulo: t, publicado: f }; });
  const sh = hoja_().getSheetByName('Novedades');
  const filas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
  const yaEstan = new Set(filas.map(f => normUrl_(String(f[0]))));
  const hoy = fechaCorta_(new Date());
  const nuevos = Object.keys(encontrados).filter(u => !yaEstan.has(u)).map(u => [u, encontrados[u].titulo, encontrados[u].publicado, hoy]);
  if (nuevos.length) sh.getRange(sh.getLastRow() + 1, 1, nuevos.length, 4).setValues(nuevos);
  const total = sh.getLastRow() - 1;
  if (total > 150) sh.deleteRows(2, total - 150);
  CacheService.getScriptCache().remove('novedades');
  Logger.log('Novedades nuevas: ' + nuevos.length);
}

function sacar_(txt, tag) {
  const m = txt.match(new RegExp('<' + tag + '[^>]*>([\\s\\S]*?)</' + tag + '>', 'i'));
  return m ? m[1].replace(/^<!\[CDATA\[|\]\]>$/g, '') : '';
}
function limpiar_(s) {
  return String(s).replace(/<br\s*\/?>/gi, '\n').replace(/<\/p>/gi, '\n').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(n))
    .replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function normUrl_(u) { u = String(u).trim(); return u.endsWith('/') ? u : u + '/'; }
function fechaCorta_(d) { return isNaN(d) ? '' : Utilities.formatDate(d, 'Europe/Madrid', 'dd/MM/yyyy'); }
function fechaDeTitulo_(t) {
  const M = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  const m = t.match(/\((\d{1,2}) (\w+) (\d{4})\)/);
  if (!m) return '';
  const mes = M.indexOf(m[2].toLowerCase());
  return mes < 0 ? '' : ('0' + m[1]).slice(-2) + '/' + ('0' + (mes + 1)).slice(-2) + '/' + m[3];
}

/* ================== EFEMÉRIDES ================== */

function efemerides_(desde) {
  const cache = CacheService.getScriptCache();
  const k = 'efem_' + Utilities.formatDate(desde, 'Europe/Madrid', 'yyyy-MM-dd');
  const c = cache.get(k);
  if (c) return JSON.parse(c);
  const cal = CalendarApp.getCalendarById(AJUSTES.CALENDARIO_EFEMERIDES);
  const res = {};
  if (cal) {
    for (let i = 0; i < AJUSTES.DIAS_EFEMERIDES; i++) {
      const d = new Date(desde.getTime()); d.setDate(d.getDate() + i);
      const clave = Utilities.formatDate(d, 'Europe/Madrid', 'yyyy-MM-dd');
      res[clave] = cal.getEventsForDay(d).map(ev => ({ titulo: ev.getTitle(), texto: limpiar_(ev.getDescription() || '') }));
    }
  }
  const json = JSON.stringify(res);
  if (json.length < 95000) cache.put(k, json, 6 * 3600);
  return res;
}

/* ================== CONTENIDO ================== */

function contenido_() {
  const sh = hoja_().getSheetByName('Contenido');
  const filas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  const res = {};
  filas.forEach(f => { if (f[0]) res[String(f[0]).trim()] = String(f[1] || '').trim(); });
  return res;
}

function novedades_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('novedades');
  if (c) return JSON.parse(c);
  const sh = hoja_().getSheetByName('Novedades');
  const filas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues() : [];
  const aOrden = s => { const m = String(s).match(/(\d{2})\/(\d{2})\/(\d{4})/); return m ? m[3] + m[2] + m[1] : ''; };
  const lista = filas.map(f => ({ url: f[0], titulo: f[1], fecha: f[2] || '', orden: aOrden(f[2]) || aOrden(f[3]) }))
    .sort((a, b) => b.orden.localeCompare(a.orden))
    .slice(0, AJUSTES.MAX_NOVEDADES)
    .map(({ url, titulo, fecha }) => ({ url, titulo, fecha }));
  cache.put('novedades', JSON.stringify(lista), 3600);
  return lista;
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
