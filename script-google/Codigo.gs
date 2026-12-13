/**
 * KIT DEL ADSCRITO · Servidor del centro (Google Apps Script)
 *
 *  - Usuarios: cada adscrito entra con su usuario y contraseña. El administrador crea los usuarios desde la app.
 *  - Cada mañana mira la sección "Del Prelado" de opusdei.org y guarda los textos nuevos del Padre.
 *  - Lee las efemérides del calendario "Aniversarios OD".
 *  - Sirve las preces, el guion de la charla fraterna y un aviso, que se escriben en la hoja "Kit del adscrito · contenido".
 *  - Las notas personales NO pasan nunca por aquí: se quedan en el móvil de cada uno.
 *  - Enlace abierto (sin usuario): la acción "abierto" da solo lo común (contenido, Padre, efemérides,
 *    Evangelio, meditación). Nunca intenciones, usuarios ni copias. Su uso se cuenta todo junto.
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
  // Solo textos del Prelado. Ojo: "Padre" a secas también coge noticias del Santo Padre (el Papa)
  FILTRO_PADRE: /prelad|ocariz|oc\u00e1riz/i,
  DIAS_EFEMERIDES: 7,
  MAX_NOVEDADES: 40,
  HORA_REVISION: 7,
  DIAS_SESION: 180,       // cuánto dura la sesión en el móvil
  MIN_CLAVE: 6
};

const PROPS = PropertiesService.getScriptProperties();
const COL = { usuario: 0, nombre: 1, rol: 2, estado: 3, hash: 4, sal: 5, version: 6, debeCambiar: 7, creado: 8, ultimoAcceso: 9, invHash: 10, invCaduca: 11, comida: 12 };
const CABECERA_USUARIOS = ['usuario', 'nombre', 'rol', 'estado', 'hash (no tocar)', 'sal (no tocar)', 'versión', 'debe cambiar contraseña', 'creado', 'último acceso', 'invitación (no tocar)', 'invitación caduca', 'pide comida'];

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
  if (sh.getLastColumn() < CABECERA_USUARIOS.length) {
    sh.getRange(1, 1, 1, CABECERA_USUARIOS.length).setValues([CABECERA_USUARIOS]).setFontWeight('bold');
    sh.hideColumns(COL.invHash + 1, 1);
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
  return { usuario: u.datos[COL.usuario], nombre: u.datos[COL.nombre], rol: u.datos[COL.rol],
    debeCambiar: u.datos[COL.debeCambiar] === 'sí', comida: String(u.datos[COL.comida] || '').toLowerCase() === 'sí' };
}
function sha_(t) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)); }
function hojaDe_(nombre, cabecera) {
  const ss = hoja_(); let sh = ss.getSheetByName(nombre);
  if (!sh) { sh = ss.insertSheet(nombre); sh.getRange(1, 1, 1, cabecera.length).setValues([cabecera]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
const hoyISO_ = () => Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd');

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
  entrar(p) {
    const usuario = normUsuario_(p.usuario);
    if (demasiadosIntentos_(usuario)) throw new Error('Demasiados intentos. Espera 15 minutos.');
    const u = buscarUsuario_(usuario);
    if (!u || u.datos[COL.estado] !== 'activo') { apuntarFallo_(usuario); throw new Error('Usuario o contraseña incorrectos.'); }
    if (!u.datos[COL.hash]) {
      // Solo el administrador inicial puede estrenar su usuario sin invitación (instalación o reinicio)
      if (normUsuario_(usuario) !== AJUSTES.ADMIN_INICIAL) throw new Error('Este usuario aún no está activado. Pide al director tu enlace de invitación.');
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

  // El adscrito abre su enlace de invitación y elige su contraseña
  aceptarInvitacion(p) {
    const usuario = normUsuario_(p.usuario);
    if (demasiadosIntentos_(usuario)) throw new Error('Demasiados intentos. Espera 15 minutos.');
    const u = buscarUsuario_(usuario);
    const ok = u && u.datos[COL.estado] === 'activo' && u.datos[COL.invHash] && sha_(p.codigo) === u.datos[COL.invHash]
      && Number(u.datos[COL.invCaduca] || 0) > Date.now();
    if (!ok) { apuntarFallo_(usuario); throw new Error('Este enlace no es válido o ha caducado. Pide uno nuevo al director.'); }
    validarClave_(p.nueva);
    const sal = Utilities.getUuid(), version = Number(u.datos[COL.version] || 1) + 1;
    escribir_(u.fila, { hash: hashClave_(p.nueva, sal), sal, version, debeCambiar: 'no', invHash: '', invCaduca: '', ultimoAcceso: fechaCorta_(new Date()) });
    u.datos[COL.version] = version; u.datos[COL.debeCambiar] = 'no';
    return { token: crearToken_(u.datos[COL.usuario], version), perfil: perfil_(u) };
  },

  cambiarClave(p, u) {
    if (hashClave_(p.actual, u.datos[COL.sal]) !== u.datos[COL.hash]) throw new Error('La contraseña actual no es correcta.');
    validarClave_(p.nueva);
    const sal = Utilities.getUuid(); const version = Number(u.datos[COL.version]) + 1;
    escribir_(u.fila, { hash: hashClave_(p.nueva, sal), sal, version, debeCambiar: 'no' });
    u.datos[COL.version] = version; u.datos[COL.debeCambiar] = 'no';
    return { token: crearToken_(u.datos[COL.usuario], version), perfil: perfil_(u) };
  },

  // Enlace abierto: lo mismo que "datos", pero sin usuario y sin intenciones
  abierto(p) {
    let desde = new Date();
    if (/^\d{4}-\d{2}-\d{2}$/.test(p.hoy || '')) { const [y, m, d] = p.hoy.split('-').map(Number); desde = new Date(y, m - 1, d, 12); }
    try { apuntarUso_(USO_ABIERTO, p.uso); } catch (e) { }
    const contenido = contenido_(); delete contenido.aviso_del_centro; // nada propio del centro: es para cualquiera
    return { contenido, novedades: novedades_(), efemerides: efemerides_(desde),
      evangelio: evangelio_(), meditacion: meditacion_() };
  },

  datos(p, u) {
    let desde = new Date();
    if (/^\d{4}-\d{2}-\d{2}$/.test(p.hoy || '')) { const [y, m, d] = p.hoy.split('-').map(Number); desde = new Date(y, m - 1, d, 12); }
    try { apuntarUso_(u.datos[COL.usuario], p.uso); } catch (e) { }
    escribir_(u.fila, { ultimoAcceso: fechaCorta_(new Date()) });
    return { perfil: perfil_(u), contenido: contenido_(), novedades: novedades_(), efemerides: efemerides_(desde),
      evangelio: evangelio_(), meditacion: meditacion_(), intenciones: intenciones_(u) };
  },

  efemerides(p) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(p.desde || '')) throw new Error('Fecha no válida');
    const [y, m, d] = p.desde.split('-').map(Number);
    return { efemerides: efemerides_(new Date(y, m - 1, d, 12)) };
  },

  /* --- intenciones para encomendar --- */
  intenciones(p, u) { return { intenciones: intenciones_(u) }; },
  crearIntencion(p, u) {
    const texto = String(p.texto || '').trim().slice(0, 300);
    if (texto.length < 3) throw new Error('Escribe la intención.');
    const plazo = ['hoy', 'semana', 'mes'].indexOf(p.plazo) >= 0 ? p.plazo : 'semana';
    const fin = new Date();
    if (plazo === 'hoy') { const f = hoyISO_().split('-').map(Number); fin.setTime(new Date(f[0], f[1] - 1, f[2], 23, 59, 59).getTime()); }
    else fin.setDate(fin.getDate() + (plazo === 'semana' ? 7 : 30));
    hojaDe_('Intenciones', CAB_INT_).appendRow([Utilities.getUuid().slice(0, 8), new Date().toISOString(), u.datos[COL.usuario], p.anonima ? 'sí' : 'no', texto, plazo, fin.toISOString(), '']);
    return { intenciones: intenciones_(u) };
  },
  rezarIntencion(p, u) {
    const sh = hojaDe_('Intenciones', CAB_INT_), f = filaIntencion_(sh, p.id); if (!f) throw new Error('Esa intención ya no está.');
    const yo = u.datos[COL.usuario], lista = String(sh.getRange(f, 8).getValue() || '').split(',').filter(Boolean);
    const i = lista.indexOf(yo); if (i >= 0) lista.splice(i, 1); else lista.push(yo);
    sh.getRange(f, 8).setValue(lista.join(','));
    return { intenciones: intenciones_(u) };
  },
  borrarIntencion(p, u) {
    const sh = hojaDe_('Intenciones', CAB_INT_), f = filaIntencion_(sh, p.id); if (!f) return { intenciones: intenciones_(u) };
    if (sh.getRange(f, 3).getValue() !== u.datos[COL.usuario] && u.datos[COL.rol] !== 'admin') throw new Error('Solo puede quitarla quien la puso.');
    sh.deleteRow(f);
    return { intenciones: intenciones_(u) };
  },

  /* --- copia de seguridad cifrada (el servidor solo guarda texto cifrado con el PIN del usuario) --- */
  guardarCopia(p, u) {
    const t = String(p.cifrado || '');
    if (!t || t.length > 2000000) throw new Error('Copia no válida.');
    const sh = hojaDe_('Copias', ['usuario', 'actualizada', 'datos cifrados →']);
    const partes = t.match(/[\s\S]{1,45000}/g);
    const f = filaUsuario_(sh, u.datos[COL.usuario]) || sh.getLastRow() + 1;
    sh.getRange(f, 1, 1, Math.max(sh.getLastColumn(), partes.length + 2)).clearContent();
    sh.getRange(f, 1, 1, partes.length + 2).setValues([[u.datos[COL.usuario], new Date().toISOString()].concat(partes)]);
    return { fecha: new Date().toISOString() };
  },
  leerCopia(p, u) {
    const sh = hojaDe_('Copias', ['usuario', 'actualizada', 'datos cifrados →']), f = filaUsuario_(sh, u.datos[COL.usuario]);
    if (!f) return { cifrado: null };
    const fila = sh.getRange(f, 1, 1, sh.getLastColumn()).getValues()[0];
    return { cifrado: fila.slice(2).join(''), fecha: fila[1] };
  },
  borrarCopia(p, u) {
    const sh = hojaDe_('Copias', ['usuario', 'actualizada', 'datos cifrados →']), f = filaUsuario_(sh, u.datos[COL.usuario]);
    if (f) sh.deleteRow(f);
    return {};
  },

  /* --- solo administrador --- */
  listarUsuarios(p, u) {
    soloAdmin_(u);
    const sh = hojaUsuarios_(); const n = sh.getLastRow() - 1;
    const filas = n > 0 ? sh.getRange(2, 1, n, CABECERA_USUARIOS.length).getValues() : [];
    return { usuarios: filas.filter(f => f[COL.usuario]).map(f => ({
      usuario: f[COL.usuario], nombre: f[COL.nombre], rol: f[COL.rol], estado: f[COL.estado],
      activado: !!f[COL.hash], invitacionPendiente: !!f[COL.invHash] && Number(f[COL.invCaduca] || 0) > Date.now(),
      comida: String(f[COL.comida] || '').toLowerCase() === 'sí', ultimoAcceso: fechaTexto_(f[COL.ultimoAcceso]) })) };
  },

  crearUsuario(p, u) {
    soloAdmin_(u);
    const usuario = normUsuario_(p.usuario);
    if (!/^[a-z0-9._-]{3,30}$/.test(usuario)) throw new Error('El usuario solo puede llevar letras sin tildes, números, punto o guion (3 a 30).');
    if (buscarUsuario_(usuario)) throw new Error('Ya existe el usuario "' + usuario + '".');
    const rol = p.rol === 'admin' ? 'admin' : 'adscrito';
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      hojaUsuarios_().appendRow([usuario, String(p.nombre || '').trim(), rol, 'activo', '', '', 1, 'no', fechaCorta_(new Date()), '', '', '', p.comida ? 'sí' : 'no']);
    } finally { lock.releaseLock(); }
    return ACCIONES.invitar({ usuario }, u);
  },

  // Genera un enlace de invitación (vale 14 días). Al usarlo, el adscrito elige su contraseña.
  invitar(p, u) {
    soloAdmin_(u);
    const v = buscarUsuario_(p.usuario); if (!v) throw new Error('No existe ese usuario.');
    const codigo = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    escribir_(v.fila, { invHash: sha_(codigo), invCaduca: Date.now() + 14 * 86400000 });
    return { usuario: v.datos[COL.usuario], nombre: v.datos[COL.nombre], codigo };
  },

  cambiarComida(p, u) {
    soloAdmin_(u);
    const v = buscarUsuario_(p.usuario); if (!v) throw new Error('No existe ese usuario.');
    escribir_(v.fila, { comida: p.valor ? 'sí' : 'no' });
    return {};
  },

  cambiarEstado(p, u) {
    soloAdmin_(u);
    const v = buscarUsuario_(p.usuario); if (!v) throw new Error('No existe ese usuario.');
    if (normUsuario_(p.usuario) === normUsuario_(u.datos[COL.usuario])) throw new Error('No puedes darte de baja a ti mismo.');
    escribir_(v.fila, { estado: p.activo ? 'activo' : 'baja', version: Number(v.datos[COL.version]) + 1 });
    return {};
  },

  estadisticas(p, u) {
    soloAdmin_(u);
    const sh = hojaDe_('Uso', CAB_USO_), n = sh.getLastRow() - 1;
    const filas = n > 0 ? sh.getRange(2, 1, n, CAB_USO_.length).getValues() : [];
    const hoy = new Date(hoyISO_() + 'T12:00:00'), dias = d => Math.round((hoy - new Date(String(d) + 'T12:00:00')) / 86400000);
    const porUsuario = {}, secciones = {}, porDia = {}, abierto = { aperturas30: 0, dias30: 0, dias7: 0 };
    filas.forEach(f => {
      const fecha = typeof f[0] === 'string' ? f[0] : Utilities.formatDate(f[0], 'Europe/Madrid', 'yyyy-MM-dd');
      const hace = dias(fecha); if (hace > 30) return;
      // El enlace abierto se cuenta aparte, para no mezclarlo con los adscritos
      if (f[1] === USO_ABIERTO) { abierto.aperturas30 += Number(f[2] || 0); abierto.dias30++; if (hace < 7) abierto.dias7++; return; }
      const x = porUsuario[f[1]] = porUsuario[f[1]] || { aperturas30: 0, dias30: 0, dias7: 0 };
      x.aperturas30 += Number(f[2] || 0); x.dias30++; if (hace < 7) x.dias7++;
      if (hace < 14) porDia[fecha] = (porDia[fecha] || 0) + 1;
      CAB_USO_.slice(3).forEach((s, i) => secciones[s] = (secciones[s] || 0) + Number(f[3 + i] || 0));
    });
    return { porUsuario, secciones, porDia, abierto };
  }
};

/* ---------- uso, intenciones y utilidades ---------- */
const USO_ABIERTO = '(enlace abierto)';
const CAB_USO_ = ['fecha', 'usuario', 'aperturas', 'hoy', 'rezar', 'formacion', 'notas', 'mas', 'rosario', 'charla'];
function apuntarUso_(usuario, uso) {
  const sh = hojaDe_('Uso', CAB_USO_), fecha = hoyISO_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const n = sh.getLastRow() - 1, desde = Math.max(2, sh.getLastRow() - 300);
    const filas = n > 0 ? sh.getRange(desde, 1, sh.getLastRow() - desde + 1, CAB_USO_.length).getValues() : [];
    let f = -1;
    filas.forEach((r, i) => { const d = typeof r[0] === 'string' ? r[0] : Utilities.formatDate(r[0], 'Europe/Madrid', 'yyyy-MM-dd'); if (d === fecha && r[1] === usuario) f = i; });
    const fila = f >= 0 ? filas[f] : [fecha, usuario, 0].concat(CAB_USO_.slice(3).map(() => 0));
    fila[0] = fecha; fila[2] = Number(fila[2] || 0) + 1;
    CAB_USO_.slice(3).forEach((s, i) => { fila[3 + i] = Number(fila[3 + i] || 0) + Math.min(50, Number((uso || {})[s] || 0)); });
    if (f >= 0) sh.getRange(desde + f, 1, 1, CAB_USO_.length).setValues([fila]);
    else { sh.appendRow(fila); sh.getRange(sh.getLastRow(), 1).setNumberFormat('@').setValue(fecha); }
  } finally { lock.releaseLock(); }
}
const CAB_INT_ = ['id', 'creada', 'usuario', 'anónima', 'intención', 'plazo', 'caduca', 'rezan'];
function filaIntencion_(sh, id) { const n = sh.getLastRow() - 1; if (n < 1) return 0; const ids = sh.getRange(2, 1, n, 1).getValues(); for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2; return 0; }
function filaUsuario_(sh, usuario) { const n = sh.getLastRow() - 1; if (n < 1) return 0; const us = sh.getRange(2, 1, n, 1).getValues(); for (let i = 0; i < us.length; i++) if (us[i][0] === usuario) return i + 2; return 0; }
function intenciones_(u) {
  const sh = hojaDe_('Intenciones', CAB_INT_), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const filas = sh.getRange(2, 1, n, CAB_INT_.length).getValues(), ahora = Date.now(), yo = u.datos[COL.usuario];
  const nombres = {}; const su = hojaUsuarios_(); if (su.getLastRow() > 1) su.getRange(2, 1, su.getLastRow() - 1, 2).getValues().forEach(r => nombres[r[0]] = r[1] || r[0]);
  // Limpia las caducadas (de abajo arriba)
  for (let i = filas.length - 1; i >= 0; i--) if (new Date(filas[i][6]).getTime() < ahora - 86400000) sh.deleteRow(i + 2);
  return filas.filter(f => new Date(f[6]).getTime() >= ahora).map(f => {
    const rezan = String(f[7] || '').split(',').filter(Boolean);
    return { id: String(f[0]), texto: f[4], plazo: f[5], creada: f[1], autor: f[3] === 'sí' ? '' : (nombres[f[2]] || f[2]),
      mia: f[2] === yo, rezan: rezan.length, yoRezo: rezan.indexOf(yo) >= 0 };
  }).reverse();
}
function fechaTexto_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Europe/Madrid', 'dd/MM/yyyy') : String(v || ''); }

/* ---------- Evangelio del día (opusdei.org) ---------- */
function evangelio_() {
  const c = CacheService.getScriptCache(), k = 'evangelio_' + hoyISO_(), g = c.get(k);
  if (g) return JSON.parse(g);
  const DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const hoy = DIAS[Number(Utilities.formatDate(new Date(), 'Europe/Madrid', 'u')) % 7];
  let res = null;
  ['https://opusdei.org/es-es/gospel/lastarticles.xml', 'https://opusdei.org/es/gospel/lastarticles.xml', 'https://opusdei.org/es-es/lastarticles.xml'].some(feed => {
    try {
      const r = UrlFetchApp.fetch(feed, { muteHttpExceptions: true }); if (r.getResponseCode() !== 200) return false;
      const items = r.getContentText().split(/<(?:item|entry)[\s>]/i).slice(1).map(it => {
        const lk = it.match(/<link[^>]*href="([^"]+)"/i);
        return { titulo: limpiar_(sacar_(it, 'title')), url: (lk ? lk[1] : limpiar_(sacar_(it, 'link'))).trim(),
          fecha: new Date(sacar_(it, 'published') || sacar_(it, 'pubDate') || sacar_(it, 'updated')) };
      }).filter(x => /\/gospel\//.test(x.url) && (Date.now() - x.fecha) < 9 * 86400000);
      const delDia = items.find(x => x.titulo.toLowerCase().indexOf('del ' + hoy) >= 0);
      if (delDia) { res = { titulo: delDia.titulo, url: delDia.url }; return true; }
    } catch (e) { }
    return false;
  });
  c.put(k, JSON.stringify(res), 3 * 3600);
  return res;
}

/* ---------- Meditación del día (opusdei.org y Hablar con Dios) ---------- */
// Solo se guardan el título y el enlace: el texto se lee en cada web.
function meditacion_() {
  const fecha = hoyISO_(), c = CacheService.getScriptCache(), k = 'meditacion_' + fecha, g = c.get(k);
  if (g) return JSON.parse(g);
  const bajar = url => { const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true }); return r.getResponseCode() === 200 ? r.getContentText() : ''; };
  const res = { fecha, opus: { url: 'https://opusdei.org/es-es/meditation/' + fecha + '/', titulo: '' }, hcd: { url: 'https://hablarcondios.org/meditacion-diaria/', titulo: '', dia: '' } };
  try {
    const html = bajar(res.opus.url);
    const m = html.match(/<meta[^>]+property="og:title"[^>]+content="([^"]+)"/i) || html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
    if (m) res.opus.titulo = limpiar_(m[1]).replace(/\s*[|\-–]\s*Opus Dei\s*$/i, '').replace(/^Meditaciones:\s*/i, '');
  } catch (e) { }
  try {
    const html = bajar(res.hcd.url);
    const cuerpo = html.split(/<main[\s>]|<article[\s>]/i)[1] || html;
    const lineas = limpiar_(cuerpo.replace(/<(script|style)[\s\S]*?<\/\1>/gi, '').replace(/<\/(h\d|p|div|li|strong|b)>|<br\s*\/?>/gi, '\n')).split('\n').map(x => x.trim()).filter(Boolean);
    // El título va en mayúsculas ("LA ALEGRÍA DEL ADVIENTO") y justo antes, el día litúrgico ("Adviento. Tercer domingo")
    const i = lineas.findIndex(x => x.length >= 6 && x.length <= 90 && /[A-ZÁÉÍÓÚÑ]{3}/.test(x) && x === x.toUpperCase() && !/MEDITACI[OÓ]N DIARIA/i.test(x));
    if (i >= 0) {
      res.hcd.titulo = lineas[i].charAt(0) + lineas[i].slice(1).toLowerCase();
      if (i > 0 && lineas[i - 1].length <= 80 && !/meditaci[oó]n diaria/i.test(lineas[i - 1])) res.hcd.dia = lineas[i - 1];
    }
  } catch (e) { }
  c.put(k, JSON.stringify(res), (res.opus.titulo && res.hcd.titulo ? 6 : 1) * 3600);
  return res;
}

function soloAdmin_(u) { if (u.datos[COL.rol] !== 'admin') throw new Error('Solo el administrador puede hacer esto.'); }

/* ================== ENTRADA DE LA APP ================== */

// Acciones que no piden usuario. Todo lo demás exige sesión.
const SIN_USUARIO_ = ['entrar', 'aceptarInvitacion', 'abierto', 'efemerides'];

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Petición no válida' }); }
  const fn = ACCIONES[p.accion];
  if (!fn) return json_({ ok: false, error: 'Acción desconocida' });
  try {
    let u = null;
    if (SIN_USUARIO_.indexOf(p.accion) < 0) u = verificar_(p.token);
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
