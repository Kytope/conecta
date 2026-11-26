/**
 * ==================================================================
 *  MELÓN CONECTA — Planificamos juntos. Construimos mejor.
 *  Archivo: Code.gs (servidor)
 * ==================================================================
 *  Costo cero: solo Google Apps Script, Google Sheets, Google Drive
 *  y Google Docs. Sin servidores externos, sin APIs de pago.
 *
 *  Funciones que puedes ejecutar desde el editor (botón ▶ Ejecutar):
 *    setup()             → crea la base de datos, la carpeta privada,
 *                          la clave de administrador y la obra DEMO.
 *    mostrarAccesos()    → muestra la dirección de la aplicación y el
 *                          código de cada obra (menú Registro).
 *    cambiarClaveAdmin() → genera una nueva contraseña de administrador.
 *    crearObraDemo()     → crea otra obra de prueba de 10.000 m³.
 * ==================================================================
 */

const ZONA = 'America/Santiago';
const CICLO_DIAS = 14;
const MAX_MB = 10;
const HORARIOS = ['AM', 'PM', 'AM y PM', 'Por definir'];
const TIPOS_OBS = ['Observación', 'Contingencia operacional', 'Aviso'];
const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const MES_C = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

const TABLAS = {
  Obras: ['id', 'nombre', 'cliente', 'fechaInicio', 'fechaTermino', 'codigo', 'claveHash', 'accesoActivo', 'ultimaConfirmacion', 'creado', 'actualizado'],
  OrdenesCompra: ['id', 'obraId', 'numero', 'cliente', 'obraNombre', 'fecha', 'archivoId', 'archivoNombre', 'creado'],
  Productos: ['id', 'ocId', 'obraId', 'producto', 'm3', 'precio'],
  Despachos: ['id', 'obraId', 'fecha', 'producto', 'm3', 'observacion', 'creado'],
  Planificacion: ['id', 'obraId', 'version', 'periodo', 'm3', 'horario', 'm3AM', 'm3PM', 'horaInicio', 'observacion', 'creado'],
  Versiones: ['id', 'obraId', 'version', 'tipo', 'autor', 'fecha', 'comentario'],
  Historial: ['id', 'obraId', 'fecha', 'actor', 'accion', 'detalle'],
  Observaciones: ['id', 'obraId', 'fecha', 'tipo', 'texto', 'creado']
};

let _c = {}; // caché por ejecución

/* ==================================================================
 *  1. PUNTO DE ENTRADA WEB
 * ================================================================== */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const t = HtmlService.createTemplateFromFile('Index');
  t.obra = String(p.obra || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 12);
  return t.evaluate()
    .setTitle('Melón Conecta')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ==================================================================
 *  2. CONFIGURACIÓN INICIAL (ejecutar desde el editor)
 * ================================================================== */

function setup() {
  soloEditor_();
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SS_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Melón Conecta – Base de datos (PRIVADA)');
    props.setProperty('SS_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(ZONA);

  let folder = null;
  const fid = props.getProperty('FOLDER_ID');
  if (fid) { try { folder = DriveApp.getFolderById(fid); } catch (e) { folder = null; } }
  if (!folder) {
    folder = DriveApp.createFolder('Melón Conecta (PRIVADO)');
    props.setProperty('FOLDER_ID', folder.getId());
    try { DriveApp.getFileById(ss.getId()).moveTo(folder); } catch (e) { /* opcional */ }
  }

  Object.keys(TABLAS).forEach(function (n) {
    let sh = ss.getSheetByName(n);
    if (!sh) sh = ss.insertSheet(n);
    const h = TABLAS[n];
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h])
      .setFontWeight('bold').setBackground('#0E4D3A').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  });
  ['Hoja 1', 'Hoja1', 'Sheet1'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh && ss.getSheets().length > 1 && sh.getLastRow() === 0) ss.deleteSheet(sh);
  });

  _c = { ss: ss };
  Logger.log('✅ Configuración lista. Base de datos: ' + ss.getUrl());
  if (!props.getProperty('ADMIN_HASH')) {
    const clave = nuevaClave_();
    guardarClaveAdmin_(clave);
    Logger.log('🔐 CONTRASEÑA DE ADMINISTRADOR (anótala, no se vuelve a mostrar): ' + clave);
  }
  if (leer_('Obras').length === 0) {
    const demo = crearDemo_();
    Logger.log('👷 Obra DEMO → Código: ' + demo.codigo + '   Contraseña cliente: ' + demo.clave + '  (anótala)');
  }
  mostrarAccesos();
}

function mostrarAccesos() {
  soloEditor_();
  const url = urlApp_();
  if (!url) Logger.log('⚠️ Aún no publicas la aplicación (Implementar → Nueva implementación). Cuando la publiques, vuelve a ejecutar mostrarAccesos().');
  else Logger.log('🌐 DIRECCIÓN DE LA APLICACIÓN (para ti y tus clientes): ' + url);
  leer_('Obras').forEach(function (o) {
    Logger.log('👷 ' + o.nombre + ' → Código: ' + o.codigo + (o.accesoActivo === 'SI' ? '' : '   (ACCESO DESACTIVADO)'));
  });
  Logger.log('Las contraseñas no se guardan a la vista. Si olvidaste una, genera una nueva desde el panel (pestaña "Acceso cliente") o con cambiarClaveAdmin().');
}

function cambiarClaveAdmin() {
  soloEditor_();
  const clave = nuevaClave_();
  guardarClaveAdmin_(clave);
  Logger.log('🔐 NUEVA CONTRASEÑA DE ADMINISTRADOR: ' + clave + '  (la anterior ya no funciona)');
}

function crearObraDemo() {
  soloEditor_();
  const demo = crearDemo_();
  Logger.log('👷 Obra DEMO → Código: ' + demo.codigo + '   Contraseña cliente: ' + demo.clave);
}

/* ==================================================================
 *  3. INICIO DE SESIÓN Y API DEL CLIENTE
 * ================================================================== */

/** Cliente: código de obra + contraseña. Devuelve una sesión temporal. */
function loginCliente(codigo, clave) {
  codigo = String(codigo || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 12);
  clave = String(clave || '');
  limiteIntentos_('c_' + codigo);
  const o = leer_('Obras').filter(function (x) { return x.codigo === codigo; })[0];
  if (!o || !verificarClave_(clave, o.claveHash)) {
    registrarFallo_('c_' + codigo);
    throw new Error('Código de obra o contraseña incorrectos.');
  }
  if (o.accesoActivo !== 'SI') throw new Error('El acceso a esta obra está desactivado. Contacta a tu ejecutivo Melón.');
  limpiarFallos_('c_' + codigo);
  return { sesion: crearSesion_({ r: 'c', o: o.id, v: o.claveHash.slice(-10) }), rol: 'cliente' };
}

/** Administrador Melón: contraseña de administrador. */
function loginAdmin(clave) {
  limiteIntentos_('admin');
  const h = PropertiesService.getScriptProperties().getProperty('ADMIN_HASH');
  if (!h || !verificarClave_(String(clave || ''), h)) {
    registrarFallo_('admin');
    throw new Error('Contraseña incorrecta.');
  }
  limpiarFallos_('admin');
  return { sesion: crearSesion_({ r: 'a', v: h.slice(-10) }), rol: 'admin' };
}

function cerrarSesion(sesion) {
  try { CacheService.getScriptCache().remove('s_' + String(sesion || '')); } catch (e) { /* nada */ }
  return true;
}

function clienteDatos(sesion) {
  const obra = obraPorSesion_(sesion);
  return construir_(obra, false);
}

function clienteConfirmar(sesion) {
  return conBloqueo_(function () {
    const obra = obraPorSesion_(sesion);
    return confirmar_(obra, 'Cliente');
  });
}

function clienteGuardarPlan(sesion, filas, comentario) {
  return conBloqueo_(function () {
    const obra = obraPorSesion_(sesion);
    return guardarPlan_(obra, filas, comentario, 'Cliente');
  });
}

/* ==================================================================
 *  4. API DEL ADMINISTRADOR (validada con la sesión de administrador)
 * ================================================================== */

function adminListarObras(key) {
  esAdmin_(key);
  return leer_('Obras').map(function (o) {
    const d = construir_(o, true);
    return {
      id: o.id, nombre: o.nombre, cliente: o.cliente, accesoActivo: o.accesoActivo,
      contratado: d.totales.contratado, despachado: d.totales.despachado, avance: d.totales.avance,
      alertas: d.alertas.filter(function (a) { return a.nivel === 'atencion'; }).length,
      planAlDia: d.planAlDia, proximaRevision: d.obra.proximaRevision, versionActual: d.versionActual
    };
  }).sort(function (a, b) { return a.nombre.localeCompare(b.nombre); });
}

function adminObra(key, obraId) {
  esAdmin_(key);
  return construir_(obraPorId_(obraId), true);
}

function adminCrearObra(key, o) {
  esAdmin_(key);
  return conBloqueo_(function () {
    const nombre = txt_(o && o.nombre, 120);
    if (!nombre) throw new Error('Ingresa el nombre de la obra.');
    const ini = fechaValida_(o.fechaInicio, 'Fecha de inicio');
    const fin = fechaValida_(o.fechaTermino, 'Fecha de término');
    if (fin < ini) throw new Error('La fecha de término debe ser posterior al inicio.');
    const id = uid_(), codigo = nuevoCodigo_(), clave = nuevaClave_();
    insertar_('Obras', [{
      id: id, nombre: nombre, cliente: txt_(o.cliente, 120), fechaInicio: ini, fechaTermino: fin,
      codigo: codigo, claveHash: hashClave_(clave), accesoActivo: 'SI', ultimaConfirmacion: '', creado: ahora_(), actualizado: ahora_()
    }]);
    log_(id, 'Melón', 'Obra creada', nombre);
    return { id: id, codigo: codigo, clave: clave, url: urlApp_() };
  });
}

function adminActualizarObra(key, obraId, o) {
  esAdmin_(key);
  return conBloqueo_(function () {
    obraPorId_(obraId);
    const nombre = txt_(o.nombre, 120);
    if (!nombre) throw new Error('Ingresa el nombre de la obra.');
    const ini = fechaValida_(o.fechaInicio, 'Fecha de inicio');
    const fin = fechaValida_(o.fechaTermino, 'Fecha de término');
    if (fin < ini) throw new Error('La fecha de término debe ser posterior al inicio.');
    actualizar_('Obras', obraId, { nombre: nombre, cliente: txt_(o.cliente, 120), fechaInicio: ini, fechaTermino: fin, actualizado: ahora_() });
    log_(obraId, 'Melón', 'Datos de la obra actualizados', fd_(ini) + ' → ' + fd_(fin));
    return true;
  });
}

/** Recibe un PDF / Excel / CSV en base64, lo guarda en Drive (privado) e intenta leerlo. */
function adminSubirOC(key, obraId, nombre, mime, b64) {
  esAdmin_(key);
  const obra = obraPorId_(obraId);
  nombre = txt_(nombre, 150) || 'orden_de_compra';
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length > MAX_MB * 1024 * 1024) throw new Error('El archivo supera ' + MAX_MB + ' MB.');
  const blob = Utilities.newBlob(bytes, mime || 'application/octet-stream', nombre);
  const file = carpeta_().createFile(blob).setName(obra.nombre + ' – ' + nombre);

  let texto = '', filas = null, aviso = '';
  try {
    if (/pdf/i.test(mime) || /\.pdf$/i.test(nombre)) {
      texto = textoPDF_(file);
    } else if (/\.csv$/i.test(nombre) || /csv/i.test(mime)) {
      filas = Utilities.parseCsv(blob.getDataAsString());
      texto = filas.map(function (r) { return r.join(' | '); }).join('\n');
    } else if (/\.(xlsx|xls)$/i.test(nombre) || /sheet|excel/i.test(mime)) {
      filas = filasExcel_(file);
      texto = filas.map(function (r) { return r.join(' | '); }).join('\n');
    } else {
      aviso = 'Formato no reconocido. Ingresa los datos manualmente.';
    }
  } catch (err) {
    aviso = 'No fue posible leer el documento automáticamente (' + err.message + '). ' +
      'El archivo quedó guardado; ingresa o completa los datos manualmente.';
  }
  const ext = extraerOC_(texto, filas);
  if (!aviso && !ext.numero && !ext.productos.length) {
    aviso = 'El documento se leyó, pero no se reconocieron datos con seguridad. Revisa el texto leído y completa manualmente.';
  }
  return { archivoId: file.getId(), archivoNombre: nombre, extraido: ext, texto: String(texto).slice(0, 6000), aviso: aviso };
}

function adminGuardarOC(key, obraId, oc) {
  esAdmin_(key);
  return conBloqueo_(function () {
    obraPorId_(obraId);
    const numero = txt_(oc.numero, 60);
    if (!numero) throw new Error('Ingresa el número de OC.');
    const fecha = oc.fecha ? fechaValida_(oc.fecha, 'Fecha OC') : '';
    const prods = (oc.productos || []).map(function (p) {
      return { producto: txt_(p.producto, 150), m3: num_(p.m3), precio: p.precio === '' || p.precio == null ? '' : num_(p.precio) };
    }).filter(function (p) { return p.producto || p.m3; });
    if (!prods.length) throw new Error('Agrega al menos un producto con sus m³.');
    prods.forEach(function (p) {
      if (!p.producto) throw new Error('Hay un producto sin nombre.');
      if (!(p.m3 > 0)) throw new Error('Revisa los m³ de "' + p.producto + '".');
      if (p.precio !== '' && !(p.precio >= 0)) throw new Error('Revisa el precio de "' + p.producto + '".');
    });
    const existentes = leer_('OrdenesCompra').filter(function (x) { return x.obraId === obraId; });
    let id = oc.id;
    const datos = { numero: numero, cliente: txt_(oc.cliente, 150), obraNombre: txt_(oc.obraNombre, 150), fecha: fecha };
    if (id) {
      if (!existentes.some(function (x) { return x.id === id; })) throw new Error('OC no encontrada en esta obra.');
      actualizar_('OrdenesCompra', id, datos);
      eliminar_('Productos', function (p) { return p.ocId === id; });
    } else {
      if (existentes.some(function (x) { return x.numero.toLowerCase() === numero.toLowerCase(); })) {
        throw new Error('La OC ' + numero + ' ya existe en esta obra. Usa "Editar" para modificarla.');
      }
      id = uid_();
      insertar_('OrdenesCompra', [Object.assign({ id: id, obraId: obraId, archivoId: txt_(oc.archivoId, 80), archivoNombre: txt_(oc.archivoNombre, 150), creado: ahora_() }, datos)]);
    }
    insertar_('Productos', prods.map(function (p) {
      return { id: uid_(), ocId: id, obraId: obraId, producto: p.producto, m3: r1_(p.m3), precio: p.precio };
    }));
    const total = prods.reduce(function (s, p) { return s + p.m3; }, 0);
    touch_(obraId);
    log_(obraId, 'Melón', oc.id ? 'OC actualizada' : 'OC incorporada', 'OC ' + numero + ': ' + fmt_(total) + ' m³');
    return id;
  });
}

function adminEliminarOC(key, obraId, ocId) {
  esAdmin_(key);
  return conBloqueo_(function () {
    const oc = leer_('OrdenesCompra').filter(function (x) { return x.id === ocId && x.obraId === obraId; })[0];
    if (!oc) throw new Error('OC no encontrada.');
    eliminar_('OrdenesCompra', function (x) { return x.id === ocId; });
    eliminar_('Productos', function (p) { return p.ocId === ocId; });
    touch_(obraId);
    log_(obraId, 'Melón', 'OC eliminada', 'OC ' + oc.numero + ' (el archivo se conserva en Drive)');
    return true;
  });
}

function adminRegistrarDespacho(key, obraId, d) {
  esAdmin_(key);
  return conBloqueo_(function () {
    obraPorId_(obraId);
    const fecha = fechaValida_(d.fecha, 'Fecha');
    const m3 = num_(d.m3);
    if (!(m3 > 0) || m3 > 20000) throw new Error('Ingresa los m³ despachados (mayor a 0).');
    insertar_('Despachos', [{ id: uid_(), obraId: obraId, fecha: fecha, producto: txt_(d.producto, 150), m3: r1_(m3), observacion: txt_(d.observacion, 300), creado: ahora_() }]);
    touch_(obraId);
    log_(obraId, 'Melón', 'Despacho registrado', fd_(fecha) + ': ' + fmt_(m3) + ' m³');
    return true;
  });
}

function adminEliminarDespacho(key, obraId, id) {
  esAdmin_(key);
  return conBloqueo_(function () {
    const n = eliminar_('Despachos', function (x) { return x.id === id && x.obraId === obraId; });
    if (!n) throw new Error('Despacho no encontrado.');
    touch_(obraId);
    log_(obraId, 'Melón', 'Despacho eliminado', '');
    return true;
  });
}

function adminAgregarObservacion(key, obraId, o) {
  esAdmin_(key);
  return conBloqueo_(function () {
    obraPorId_(obraId);
    const texto = txt_(o.texto, 600);
    if (!texto) throw new Error('Escribe la observación.');
    const tipo = TIPOS_OBS.indexOf(o.tipo) >= 0 ? o.tipo : TIPOS_OBS[0];
    const fecha = o.fecha ? fechaValida_(o.fecha, 'Fecha') : hoy_();
    insertar_('Observaciones', [{ id: uid_(), obraId: obraId, fecha: fecha, tipo: tipo, texto: texto, creado: ahora_() }]);
    touch_(obraId);
    log_(obraId, 'Melón', tipo + ' informada', texto.slice(0, 120));
    return true;
  });
}

function adminEliminarObservacion(key, obraId, id) {
  esAdmin_(key);
  return conBloqueo_(function () {
    eliminar_('Observaciones', function (x) { return x.id === id && x.obraId === obraId; });
    return true;
  });
}

/** accion: 'clave' (nueva contraseña; opcional 'nueva' definida por ti) | 'desactivar' | 'activar' */
function adminAcceso(key, obraId, accion, nueva) {
  esAdmin_(key);
  return conBloqueo_(function () {
    obraPorId_(obraId);
    if (accion === 'clave') {
      const clave = nueva ? String(nueva).trim() : nuevaClave_();
      if (clave.length < 8) throw new Error('La contraseña debe tener al menos 8 caracteres.');
      actualizar_('Obras', obraId, { claveHash: hashClave_(clave), accesoActivo: 'SI' });
      log_(obraId, 'Melón', 'Nueva contraseña de cliente', 'Las sesiones anteriores quedaron cerradas.');
      return { clave: clave };
    } else if (accion === 'desactivar') {
      actualizar_('Obras', obraId, { accesoActivo: 'NO' });
      log_(obraId, 'Melón', 'Acceso del cliente desactivado', '');
    } else if (accion === 'activar') {
      actualizar_('Obras', obraId, { accesoActivo: 'SI' });
      log_(obraId, 'Melón', 'Acceso del cliente activado', '');
    } else throw new Error('Acción no válida.');
    return true;
  });
}

/* ==================================================================
 *  5. LÓGICA DE NEGOCIO
 * ================================================================== */

function construir_(obra, admin) {
  const hoy = hoy_();
  const id = obra.id;
  const porObra = function (n) { return leer_(n).filter(function (x) { return x.obraId === id; }); };
  const ocs = porObra('OrdenesCompra');
  const prods = porObra('Productos');
  const desp = porObra('Despachos').sort(function (a, b) { return (b.fecha + b.creado).localeCompare(a.fecha + a.creado); });
  const obs = porObra('Observaciones').sort(function (a, b) { return (b.fecha + b.creado).localeCompare(a.fecha + a.creado); });
  const plan = porObra('Planificacion');
  const vers = porObra('Versiones').sort(function (a, b) { return num_(a.version) - num_(b.version); });
  const hist = porObra('Historial').sort(function (a, b) { return b.fecha.localeCompare(a.fecha); });

  // --- Órdenes de compra y productos
  const ocList = ocs.map(function (o) {
    const ps = prods.filter(function (p) { return p.ocId === o.id; }).map(function (p) {
      return { producto: p.producto, m3: num_(p.m3), precio: p.precio === '' ? '' : num_(p.precio) };
    });
    const r = { id: o.id, numero: o.numero, cliente: o.cliente, obraNombre: o.obraNombre, fecha: o.fecha, archivoNombre: o.archivoNombre, productos: ps, m3: r1_(suma_(ps, 'm3')) };
    if (admin) { r.archivoId = o.archivoId; r.archivoUrl = o.archivoId ? 'https://drive.google.com/file/d/' + o.archivoId + '/view' : ''; }
    else { r.productos = ps.map(function (p) { return { producto: p.producto, m3: p.m3 }; }); }
    return r;
  }).sort(function (a, b) { return (a.fecha || '').localeCompare(b.fecha || ''); });

  const agg = {};
  prods.forEach(function (p) {
    const k = p.producto || 'Sin nombre';
    agg[k] = agg[k] || { producto: k, contratado: 0, despachado: 0 };
    agg[k].contratado += num_(p.m3);
  });
  let despSinProd = 0;
  desp.forEach(function (d) { if (d.producto && agg[d.producto]) agg[d.producto].despachado += num_(d.m3); else despSinProd += num_(d.m3); });
  const productos = Object.keys(agg).map(function (k) { const a = agg[k]; return { producto: a.producto, contratado: r1_(a.contratado), despachado: r1_(a.despachado) }; });

  const contratado = suma_(prods, 'm3');
  const despachado = suma_(desp, 'm3');
  const saldo = contratado - despachado;

  // --- Planificación (versiones)
  const vMax = plan.reduce(function (m, x) { return Math.max(m, num_(x.version)); }, 0);
  const mapa = function (v) {
    const m = {};
    plan.filter(function (x) { return num_(x.version) === v; }).forEach(function (x) {
      m[x.periodo] = {
        m3: num_(x.m3), horario: HORARIOS.indexOf(x.horario) >= 0 ? x.horario : 'Por definir',
        m3AM: x.m3AM === '' ? '' : num_(x.m3AM), m3PM: x.m3PM === '' ? '' : num_(x.m3PM),
        horaInicio: x.horaInicio || '', observacion: x.observacion || ''
      };
    });
    return m;
  };
  const pIni = vMax ? mapa(1) : {};
  const pAct = vMax ? mapa(vMax) : {};
  const pAnt = vMax > 1 ? mapa(vMax - 1) : null;

  // --- Rango de períodos
  let ini = obra.fechaInicio || hoy;
  let fin = obra.fechaTermino || sumarDias_(ini, 180);
  if (fin < ini) fin = ini;
  desp.forEach(function (d) { if (d.fecha && d.fecha < ini) ini = d.fecha; if (d.fecha > fin) fin = d.fecha; });
  plan.forEach(function (x) { const ds = desdePeriodo_(x.periodo); if (ds && num_(x.m3) > 0) { if (ds < ini) ini = ds; if (ds > fin) fin = ds; } });

  const despPer = {};
  desp.forEach(function (d) { const k = periodoDe_(d.fecha); despPer[k] = (despPer[k] || 0) + num_(d.m3); });

  const filas = periodos_(ini, fin).map(function (p) {
    const dias = diasEntre_(p.hasta, p.desde) + 1;
    let f;
    if (hoy > p.hasta) f = 1; else if (hoy < p.desde) f = 0; else f = (diasEntre_(hoy, p.desde) + 1) / dias;
    const a = pAct[p.periodo] || null;
    const i = pIni[p.periodo] || null;
    return Object.assign(p, {
      estado: f === 1 ? 'cerrado' : (f === 0 ? 'futuro' : 'en curso'), factor: Math.round(f * 1000) / 1000,
      inicial: i ? i.m3 : 0, actual: a ? a.m3 : 0, real: r1_(despPer[p.periodo] || 0), plan: a
    });
  });

  // --- Meses (consolidación de quincenas, sin duplicar)
  const meses = [], mm = {};
  filas.forEach(function (f) {
    let m = mm[f.mes];
    if (!m) {
      const y = +f.mes.slice(0, 4), mo = +f.mes.slice(5, 7);
      m = mm[f.mes] = { mes: f.mes, label: MES_C[mo - 1] + ' ' + String(y).slice(2), labelLargo: cap_(MESES[mo - 1]) + ' ' + y,
        inicial: 0, actual: 0, real: 0, proyComp: 0, proyCompIni: 0, realComp: 0, comparable: false, am: 0, pm: 0, ambos: 0, pd: 0 };
      meses.push(m);
    }
    m.inicial += f.inicial; m.actual += f.actual; m.real += f.real;
    if (f.factor > 0 && vMax) {
      m.comparable = true;
      m.proyComp += f.actual * f.factor;
      m.proyCompIni += f.inicial * f.factor;
      m.realComp += f.real;
    }
    const p = f.plan;
    if (p && p.m3 > 0) {
      if (p.horario === 'AM') m.am += p.m3;
      else if (p.horario === 'PM') m.pm += p.m3;
      else if (p.horario === 'AM y PM') {
        if (p.m3AM !== '' && p.m3PM !== '') { m.am += p.m3AM; m.pm += p.m3PM; } else m.ambos += p.m3;
      } else m.pd += p.m3;
    }
  });
  meses.forEach(function (m) {
    ['inicial', 'actual', 'real', 'proyComp', 'proyCompIni', 'realComp', 'am', 'pm', 'ambos', 'pd'].forEach(function (k) { m[k] = r1_(m[k]); });
    m.desv = m.comparable ? r1_(m.realComp - m.proyComp) : null;
    m.desvIni = m.comparable ? r1_(m.realComp - m.proyCompIni) : null;
  });

  const pendiente = filas.reduce(function (s, f) { return s + f.actual * (1 - f.factor); }, 0);
  const proyectadoTotal = filas.reduce(function (s, f) { return s + f.actual; }, 0);
  const ultimaConf = obra.ultimaConfirmacion || '';
  const diasConf = ultimaConf ? diasEntre_(hoy, ultimaConf) : null;
  const proxima = ultimaConf ? sumarDias_(ultimaConf, CICLO_DIAS) : hoy;
  const planAlDia = !!vMax && diasConf !== null && diasConf <= CICLO_DIAS;

  const totales = {
    contratado: r1_(contratado), despachado: r1_(despachado), saldo: r1_(saldo),
    avance: contratado > 0 ? r1_(despachado / contratado * 100) : 0,
    pendienteProyectado: r1_(pendiente), proyectadoTotal: r1_(proyectadoTotal), despachoSinProducto: r1_(despSinProd)
  };

  const ctx = { obra: obra, hoy: hoy, totales: totales, filas: filas, pAct: pAct, pAnt: pAnt, vMax: vMax, meses: meses, diasConf: diasConf, obs: obs };
  const data = {
    hoy: hoy, admin: !!admin,
    obra: {
      id: obra.id, nombre: obra.nombre, cliente: obra.cliente, fechaInicio: obra.fechaInicio, fechaTermino: obra.fechaTermino,
      ultimaConfirmacion: ultimaConf, proximaRevision: proxima, actualizado: obra.actualizado, accesoActivo: obra.accesoActivo
    },
    totales: totales, ocs: ocList, productos: productos, filas: filas, meses: meses,
    versionActual: vMax, planAlDia: planAlDia, diasDesdeConfirmacion: diasConf,
    versiones: vers.map(function (v) { return { version: num_(v.version), tipo: v.tipo, autor: v.autor, fecha: v.fecha, comentario: v.comentario }; }).reverse(),
    historial: hist.slice(0, admin ? 100 : 30).map(function (h) { return { fecha: h.fecha, actor: h.actor, accion: h.accion, detalle: h.detalle }; }),
    despachos: desp.slice(0, admin ? 500 : 15).map(function (d) { return { id: d.id, fecha: d.fecha, producto: d.producto, m3: num_(d.m3), observacion: d.observacion }; }),
    observaciones: obs.slice(0, admin ? 200 : 20).map(function (o) { return { id: o.id, fecha: o.fecha, tipo: o.tipo, texto: o.texto }; }),
    alertas: alertas_(ctx, admin),
    horarios: HORARIOS, tiposObs: TIPOS_OBS, ciclo: CICLO_DIAS
  };
  if (admin) { data.obra.codigo = obra.codigo; data.appUrl = urlApp_(); }
  return data;
}

function alertas_(c, admin) {
  const A = [];
  const T = c.totales;
  const add = function (nivel, titulo, tCliente, tAdmin) { A.push({ nivel: nivel, titulo: titulo, texto: admin ? tAdmin : tCliente }); };

  // 1. Planificación pendiente o sin actualizar
  if (!c.vMax) {
    add('atencion', 'Planificación pendiente',
      'Aún no registras tu curva estimada de consumo. Con tu carta Gantt a mano toma solo unos minutos, y nos ayuda a coordinar planta y flota contigo.',
      'El cliente aún no registra su curva estimada. Sugerimos acompañarlo en el primer ingreso.');
  } else if (c.diasConf !== null && c.diasConf > CICLO_DIAS) {
    add('atencion', 'Es momento de revisar la planificación',
      'Han pasado ' + c.diasConf + ' días desde tu última revisión. Si nada cambió, basta con presionar “Confirmar sin cambios”.',
      'La última confirmación del cliente fue hace ' + c.diasConf + ' días. Un contacto cercano puede ayudar a mantener la curva al día.');
  } else if (c.diasConf !== null && c.diasConf >= CICLO_DIAS - 2) {
    add('info', 'Revisión quincenal próxima',
      'En ' + (CICLO_DIAS - c.diasConf) + ' día(s) corresponde revisar tu planificación. ¡Gracias por mantenerla al día!',
      'En ' + (CICLO_DIAS - c.diasConf) + ' día(s) corresponde la revisión quincenal del cliente.');
  }

  // 2. Aumentos de demanda y cambios de horario (versión actual vs. anterior)
  if (c.pAnt) {
    const sube = [], hor = [];
    c.filas.forEach(function (f) {
      if (f.estado === 'cerrado') return;
      const a = c.pAct[f.periodo], b = c.pAnt[f.periodo];
      const va = a ? a.m3 : 0, vb = b ? b.m3 : 0, d = va - vb;
      if (d >= 50 && d >= 0.2 * vb) sube.push(f.label + ' (+' + fmt_(d) + ' m³)');
      if (a && b && a.m3 > 0 && a.horario !== b.horario) hor.push(f.label + ': ' + b.horario + ' → ' + a.horario);
    });
    if (sube.length) add('info', 'Aumento de demanda estimada',
      'Registramos un aumento de demanda en ' + sube.slice(0, 4).join(', ') + '. ¡Gracias por anticiparlo! Nos permite coordinar planta y flota con tiempo.',
      'El cliente informó mayor demanda en ' + sube.slice(0, 4).join(', ') + '. Recomendamos revisar capacidad de planta y flota.');
    if (hor.length) add('info', 'Cambio de horario preferente',
      'Actualizaste el horario preferente en ' + hor.slice(0, 4).join('; ') + '. Lo consideraremos en la coordinación de despachos.',
      'El cliente cambió el horario preferente en ' + hor.slice(0, 4).join('; ') + '.');
  }

  // 3. Desviación real vs. proyectado (períodos equivalentes, últimos 2 meses con datos)
  c.meses.filter(function (m) { return m.comparable && m.proyComp > 0; }).slice(-2).forEach(function (m) {
    const dif = m.realComp - m.proyComp;
    const pct = dif / m.proyComp * 100;
    if (Math.abs(pct) >= 20 && Math.abs(dif) >= 50) {
      const dir = pct < 0 ? 'bajo' : 'sobre';
      add('info', 'Diferencia entre lo proyectado y lo despachado',
        'En ' + m.labelLargo + ' el consumo va ' + fmt_(Math.abs(pct)) + '% ' + dir + ' lo proyectado para el mismo período (' + fmt_(m.realComp) + ' de ' + fmt_(m.proyComp) + ' m³). Es normal en obra; si cambió tu programa, actualizar la curva nos ayuda a acompañarte mejor.',
        'En ' + m.labelLargo + ' el despacho real va ' + fmt_(Math.abs(pct)) + '% ' + dir + ' lo proyectado para el mismo período (' + fmt_(m.realComp) + ' de ' + fmt_(m.proyComp) + ' m³). Sugerimos conversar con el cliente para ajustar la curva.');
    }
  });

  // 4. Validación contra el saldo de las OC
  if (c.vMax && T.contratado > 0) {
    const exceso = T.pendienteProyectado - T.saldo;
    const libre = T.saldo - T.pendienteProyectado;
    if (exceso > 1) {
      add('atencion', 'La proyección supera el saldo de las OC',
        'Tu planificación pendiente (' + fmt_(T.pendienteProyectado) + ' m³) supera en ' + fmt_(exceso) + ' m³ el saldo de tus órdenes de compra (' + fmt_(T.saldo) + ' m³). Conversemos para gestionar a tiempo una ampliación.',
        'La planificación pendiente del cliente supera en ' + fmt_(exceso) + ' m³ el saldo de OC. Oportunidad para gestionar una ampliación.');
    } else if (libre > Math.max(100, 0.05 * T.contratado)) {
      add('info', 'Saldo sin proyectar',
        'Quedan ' + fmt_(libre) + ' m³ de saldo de tus OC sin asignar en la curva. Cuando tengas claridad, puedes incorporarlos.',
        'Quedan ' + fmt_(libre) + ' m³ de saldo de OC sin proyectar por el cliente.');
    }
  }

  // 5. Avance alto
  if (T.contratado > 0 && T.avance >= 90) {
    add('info', 'Suministro cerca de completarse',
      'El suministro alcanza ' + fmt_(T.avance) + '% de tus órdenes de compra. Si la obra requerirá más volumen, avísanos con anticipación.',
      'La obra alcanza ' + fmt_(T.avance) + '% de avance del suministro contratado.');
  }

  // 6. Contingencias operacionales recientes informadas por Melón
  c.obs.filter(function (o) { return o.tipo === 'Contingencia operacional' && diasEntre_(c.hoy, o.fecha) <= CICLO_DIAS && diasEntre_(c.hoy, o.fecha) >= -30; })
    .slice(0, 2).forEach(function (o) {
      add('info', 'Contingencia operacional (' + fd_(o.fecha) + ')', o.texto, o.texto);
    });
  return A;
}

function confirmar_(obra, actor) {
  const tiene = leer_('Planificacion').some(function (x) { return x.obraId === obra.id; });
  if (!tiene) throw new Error('Primero registra tu planificación y presiona “Modificar y guardar planificación”.');
  const hoy = hoy_();
  actualizar_('Obras', obra.id, { ultimaConfirmacion: hoy, actualizado: ahora_() });
  log_(obra.id, actor, 'Planificación confirmada sin cambios', 'Próxima revisión: ' + fd_(sumarDias_(hoy, CICLO_DIAS)));
  return { ok: true, mensaje: '¡Gracias! Confirmaste tu planificación. Próxima revisión: ' + fd_(sumarDias_(hoy, CICLO_DIAS)) + '.' };
}

function guardarPlan_(obra, filas, comentario, actor) {
  if (!Array.isArray(filas)) throw new Error('Datos de planificación no válidos.');
  const data = construir_(obra, false);
  const plan = leer_('Planificacion').filter(function (x) { return x.obraId === obra.id; });
  const vMax = plan.reduce(function (m, x) { return Math.max(m, num_(x.version)); }, 0);
  const prev = {};
  plan.filter(function (x) { return num_(x.version) === vMax; }).forEach(function (x) { prev[x.periodo] = x; });
  const entrada = {};
  filas.forEach(function (f) { if (f && f.periodo) entrada[String(f.periodo)] = f; });

  const nv = vMax + 1, creado = ahora_(), hoy = hoy_();
  let cambios = 0;
  const out = [];
  data.filas.forEach(function (p) {
    let r;
    const x = prev[p.periodo];
    if (vMax > 0 && p.estado === 'cerrado') {
      // Períodos cerrados: se conservan tal como estaban (integridad del historial)
      r = x ? { m3: x.m3, horario: x.horario, m3AM: x.m3AM, m3PM: x.m3PM, horaInicio: x.horaInicio, observacion: x.observacion }
            : { m3: '0', horario: 'Por definir', m3AM: '', m3PM: '', horaInicio: '', observacion: '' };
    } else {
      r = limpiarFila_(entrada[p.periodo] || {}, p.label);
    }
    if (vMax > 0 && (!x ? num_(r.m3) > 0 : (num_(x.m3) !== num_(r.m3) || x.horario !== r.horario || String(x.m3AM) !== String(r.m3AM) ||
        String(x.m3PM) !== String(r.m3PM) || x.horaInicio !== r.horaInicio || x.observacion !== r.observacion))) cambios++;
    out.push(Object.assign({ id: uid_(), obraId: obra.id, version: nv, periodo: p.periodo, creado: creado }, r));
  });

  if (vMax > 0 && cambios === 0) {
    const c = confirmar_(obra, actor);
    c.mensaje = 'No detectamos cambios, así que registramos tu confirmación. ' + c.mensaje.replace('¡Gracias! Confirmaste tu planificación. ', '');
    return c;
  }
  const total = out.reduce(function (s, r) { return s + num_(r.m3); }, 0);
  if (!(total > 0)) throw new Error('Ingresa al menos un período con m³ estimados.');

  insertar_('Planificacion', out);
  insertar_('Versiones', [{ id: uid_(), obraId: obra.id, version: nv, tipo: nv === 1 ? 'Original' : 'Actualización', autor: actor, fecha: creado, comentario: txt_(comentario, 300) }]);
  actualizar_('Obras', obra.id, { ultimaConfirmacion: hoy, actualizado: creado });
  log_(obra.id, actor, nv === 1 ? 'Planificación original registrada' : 'Planificación modificada',
    'Versión ' + nv + ': ' + fmt_(total) + ' m³ proyectados' + (nv > 1 ? '; ' + cambios + ' período(s) modificado(s)' : '') + '.');

  let pendiente = 0;
  data.filas.forEach(function (p, i) { pendiente += num_(out[i].m3) * (1 - p.factor); });
  const saldo = data.totales.saldo;
  let msg = nv === 1 ? '¡Gracias! Registramos tu planificación original.' : '¡Gracias! Guardamos la versión ' + nv + ' de tu planificación.';
  if (pendiente > saldo + 1) msg += ' Ojo: la proyección pendiente supera en ' + fmt_(pendiente - saldo) + ' m³ el saldo de tus OC; te contactaremos para coordinarlo.';
  return { ok: true, version: nv, mensaje: msg };
}

function limpiarFila_(f, label) {
  const vacio = function (v) { return v === '' || v === null || v === undefined; };
  const m3 = vacio(f.m3) ? 0 : num_(f.m3);
  if (!(m3 >= 0) || m3 > 50000) throw new Error('Revisa los m³ de ' + label + '.');
  const h = HORARIOS.indexOf(f.horario) >= 0 ? f.horario : 'Por definir';
  let am = vacio(f.m3AM) ? '' : num_(f.m3AM);
  let pm = vacio(f.m3PM) ? '' : num_(f.m3PM);
  if (h === 'AM') { am = m3; pm = 0; }
  else if (h === 'PM') { am = 0; pm = m3; }
  else if (h === 'AM y PM') {
    if (am !== '' && !(am >= 0)) throw new Error('Revisa los m³ AM de ' + label + '.');
    if (pm !== '' && !(pm >= 0)) throw new Error('Revisa los m³ PM de ' + label + '.');
    if (am !== '' && pm === '') pm = Math.max(0, m3 - am);
    if (pm !== '' && am === '') am = Math.max(0, m3 - pm);
    if (am !== '' && Math.abs(am + pm - m3) > 0.5) throw new Error(label + ': la suma AM + PM (' + fmt_(am + pm) + ') debe ser igual a ' + fmt_(m3) + ' m³.');
  } else { am = ''; pm = ''; }
  const hora = String(f.horaInicio || '').trim();
  if (hora && !/^([01]?\d|2[0-3]):[0-5]\d$/.test(hora)) throw new Error('Hora no válida en ' + label + '.');
  return {
    m3: String(r1_(m3)), horario: h,
    m3AM: am === '' ? '' : String(r1_(am)), m3PM: pm === '' ? '' : String(r1_(pm)),
    horaInicio: hora, observacion: txt_(f.observacion, 300)
  };
}

/* ==================================================================
 *  6. LECTURA AUTOMÁTICA DE ÓRDENES DE COMPRA (gratuita)
 *     PDF  → Google Drive lo convierte a Google Docs (con OCR)
 *     Excel→ Google Drive lo convierte a Google Sheets
 * ================================================================== */

function textoPDF_(file) {
  if (typeof Drive === 'undefined') throw new Error('falta activar el servicio "Drive API" en el editor');
  let docId;
  const nombre = 'tmp_lectura_' + file.getName();
  if (Drive.Files.create) { // Drive API v3
    docId = Drive.Files.create({ name: nombre, mimeType: 'application/vnd.google-apps.document', parents: [carpeta_().getId()] }, file.getBlob(), { ocrLanguage: 'es' }).id;
  } else { // Drive API v2
    docId = Drive.Files.insert({ title: nombre, mimeType: 'application/vnd.google-apps.document', parents: [{ id: carpeta_().getId() }] }, file.getBlob(), { ocr: true, ocrLanguage: 'es' }).id;
  }
  try { return DocumentApp.openById(docId).getBody().getText(); }
  finally { try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) { /* nada */ } }
}

function filasExcel_(file) {
  if (typeof Drive === 'undefined') throw new Error('falta activar el servicio "Drive API" en el editor');
  let sid;
  const nombre = 'tmp_lectura_' + file.getName();
  if (Drive.Files.create) {
    sid = Drive.Files.create({ name: nombre, mimeType: 'application/vnd.google-apps.spreadsheet', parents: [carpeta_().getId()] }, file.getBlob()).id;
  } else {
    sid = Drive.Files.insert({ title: nombre, mimeType: 'application/vnd.google-apps.spreadsheet', parents: [{ id: carpeta_().getId() }] }, file.getBlob(), { convert: true }).id;
  }
  try {
    const out = [];
    SpreadsheetApp.openById(sid).getSheets().forEach(function (sh) {
      const lr = sh.getLastRow(), lc = sh.getLastColumn();
      if (!lr || !lc) return;
      sh.getRange(1, 1, Math.min(lr, 400), Math.min(lc, 30)).getValues().forEach(function (r) {
        out.push(r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, ZONA, 'dd/MM/yyyy') : String(v).trim(); }));
      });
    });
    return out;
  } finally { try { DriveApp.getFileById(sid).setTrashed(true); } catch (e) { /* nada */ } }
}

function extraerOC_(texto, filas) {
  const t = String(texto || '');
  const r = { numero: '', cliente: '', obraNombre: '', fecha: '', productos: [] };
  const SEP = '\\s*(?:[:|\\-–]\\s*)+';

  let m = t.match(/(?:orden\s+de\s+compra|\bO\.?\s?C\b\.?)\s*(?:N\s*[°º.o]\s*|n[uú]m(?:ero)?\.?\s*|#\s*)?[:|\-]?\s*([A-Z]{0,4}[\-\s]?\d[\d\-\/.]{2,})/i);
  if (m) r.numero = m[1].replace(/[.\-\/]+$/, '').trim();

  const reCli = new RegExp('(?:raz[oó]n\\s+social|se[ñn]or(?:es)?|comprador|cliente|empresa)' + SEP + '([^\\n|]{3,90})', 'gi');
  let x;
  while ((x = reCli.exec(t)) !== null) {
    const v = x[1].trim();
    if (!/mel[oó]n/i.test(v)) { r.cliente = v; break; }
  }
  m = t.match(new RegExp('(?:nombre\\s+(?:de\\s+la\\s+)?obra|(?:^|\\n|\\|)\\s*obra|proyecto|lugar\\s+de\\s+entrega|direcci[oó]n\\s+(?:de\\s+)?(?:obra|despacho|entrega))' + SEP + '([^\\n|]{3,100})', 'i'));
  if (m) r.obraNombre = m[1].trim();

  m = t.match(/fecha[^\n|\d]{0,25}(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/i) || t.match(/\b(\d{1,2})[\/\-.](\d{1,2})[\/\-.](20\d{2})\b/);
  if (m) {
    let y = +m[3]; if (y < 100) y += 2000;
    const mo = +m[2], d = +m[1];
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) r.fecha = y + '-' + pad_(mo) + '-' + pad_(d);
  }

  r.productos = (filas && filas.length) ? productosDeFilas_(filas) : [];
  if (!r.productos.length) r.productos = productosDeTexto_(t);
  return r;
}

function productosDeFilas_(filas) {
  const busca = function (row, regs) {
    for (let k = 0; k < regs.length; k++) for (let j = 0; j < row.length; j++) if (regs[k].test(row[j])) return j;
    return -1;
  };
  let hi = -1, cD = -1, cQ = -1, cP = -1;
  for (let i = 0; i < Math.min(filas.length, 80); i++) {
    const row = filas[i].map(function (c) { return String(c).toLowerCase(); });
    const d = busca(row, [/descrip|producto|detalle|glosa|material|art[ií]culo/, /[ií]tem/]);
    const q = busca(row, [/cant/]);
    if (d >= 0 && q >= 0 && d !== q) {
      hi = i; cD = d; cQ = q;
      cP = busca(row, [/p(?:recio|\.)\s*unit|valor\s*unit|unitario/, /precio|valor|tarifa/]);
      if (cP >= 0 && /total/.test(row[cP])) cP = -1;
      break;
    }
  }
  if (hi < 0) return [];
  const out = [];
  let vacias = 0;
  for (let i = hi + 1; i < filas.length; i++) {
    const row = filas[i];
    const desc = String(row[cD] || '').trim();
    const q = parseNum_(row[cQ]);
    if (!desc && !(q > 0)) { if (++vacias > 3) break; continue; }
    vacias = 0;
    if (/\b(sub\s?total|total|neto|iva)\b/i.test(desc) && !/hormig/i.test(desc)) continue;
    if (desc && q > 0) out.push({ producto: desc.slice(0, 150), m3: q, precio: cP >= 0 && parseNum_(row[cP]) > 0 ? parseNum_(row[cP]) : '' });
  }
  return out;
}

function productosDeTexto_(t) {
  const out = [];
  String(t).split(/\r?\n/).forEach(function (line) {
    let L = line.replace(/(\d)(m3|m³|mt3|mts3)\b/gi, '$1 $2').trim();
    if (L.length < 4) return;
    if (!/hormig|mortero|shotcrete|relleno\s+fluido|\b[GH]\s?-?\d{2}\b|\bm3\b|m³|\bmt3\b/i.test(L)) return;
    if (/\b(sub\s?total|total|neto|iva|impuesto)\b/i.test(L) && !/hormig/i.test(L)) return;
    const parts = L.split(/\s+|\|/).filter(Boolean);
    const nums = [];
    let iu = -1;
    parts.forEach(function (p, i) {
      if (/^(m3|m³|mt3|mts3)$/i.test(p)) iu = i;
      else if (/^\$?\d[\d.,]*$/.test(p)) { const v = parseNum_(p); if (v > 0) nums.push({ i: i, v: v }); }
    });
    if (!nums.length) return;
    let q = null, pr = null;
    // a) Cantidad × precio ≈ total (se elige el total más alto de la línea)
    let mejor = 0;
    for (let a = 0; a < nums.length; a++) for (let b = a + 1; b < nums.length; b++) for (let k = 0; k < nums.length; k++) {
      if (k === a || k === b) continue;
      const tot = nums[k].v;
      if (tot >= 1000 && tot > mejor && Math.abs(nums[a].v * nums[b].v - tot) / tot < 0.015) {
        const lo = nums[a].v <= nums[b].v ? nums[a] : nums[b];
        q = lo; pr = lo === nums[a] ? nums[b] : nums[a]; mejor = tot;
      }
    }
    // b) Número junto a la unidad m³
    if (!q && iu >= 0) {
      q = nums.filter(function (n) { return n.i === iu - 1; })[0] || nums.filter(function (n) { return n.i === iu + 1; })[0] || null;
      if (q) pr = nums.filter(function (n) { return n !== q && n.v >= 1000; }).sort(function (a, b) { return a.v - b.v; })[0] || null;
    }
    // c) Dos números: cantidad y precio
    if (!q && nums.length >= 2) {
      const big = nums.filter(function (n) { return n.v >= 1000; });
      if (big.length) { pr = big[0]; q = nums.filter(function (n) { return n !== pr && n.v < 1000; }).pop() || null; }
    }
    if (!q || !(q.v > 0)) return;
    const usados = [q.i, pr ? pr.i : -1];
    let nombre = parts.filter(function (p, i) {
      if (usados.indexOf(i) >= 0 || i === iu) return false;
      if (/^\$/.test(p)) return false;
      const v = parseNum_(p);
      return !(v >= 1000 && /^\d[\d.,]*$/.test(p));
    }).join(' ');
    nombre = nombre.replace(/^\d{1,3}[.)\-]?\s+/, '').replace(/\s{2,}/g, ' ').trim().slice(0, 150);
    if (!nombre) nombre = 'Hormigón';
    out.push({ producto: nombre, m3: q.v, precio: pr ? pr.v : '' });
  });
  return out.slice(0, 30);
}

function parseNum_(s) {
  if (typeof s === 'number') return s;
  s = String(s == null ? '' : s).trim().replace(/[$\s]/g, '').replace(/^CLP/i, '');
  if (!s) return NaN;
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
  else s = s.replace(',', '.');
  const n = Number(s);
  return isFinite(n) ? n : NaN;
}

/* ==================================================================
 *  7. OBRA DEMO (10.000 m³, 6 meses)
 * ================================================================== */

function crearDemo_() {
  const hoy = hoy_();
  let y = +hoy.slice(0, 4), m = +hoy.slice(5, 7) - 3;
  while (m < 1) { m += 12; y--; }
  const ini = y + '-' + pad_(m) + '-03';
  let y2 = y, m2 = m + 6;
  while (m2 > 12) { m2 -= 12; y2++; }
  const fin = y2 + '-' + pad_(m2) + '-02';
  const fechaV1 = sumarDias_(ini, -5), fechaV2 = sumarDias_(hoy, -16);

  const obraId = uid_();
  const usados = leer_('Obras').map(function (o) { return o.codigo; });
  const codigoDemo = usados.indexOf('DEMO01') < 0 ? 'DEMO01' : nuevoCodigo_();
  const claveDemo = nuevaClave_();
  insertar_('Obras', [{
    id: obraId, nombre: 'Edificio Mirador Los Andes (DEMO)', cliente: 'Constructora Ejemplo SpA',
    fechaInicio: ini, fechaTermino: fin, codigo: codigoDemo, claveHash: hashClave_(claveDemo), accesoActivo: 'SI',
    ultimaConfirmacion: fechaV2, creado: fechaV1 + ' 09:00', actualizado: ahora_()
  }]);

  const oc1 = uid_(), oc2 = uid_();
  insertar_('OrdenesCompra', [
    { id: oc1, obraId: obraId, numero: 'OC-4500123', cliente: 'Constructora Ejemplo SpA', obraNombre: 'Edificio Mirador Los Andes', fecha: sumarDias_(ini, -20), archivoId: '', archivoNombre: '', creado: sumarDias_(ini, -20) + ' 10:00' },
    { id: oc2, obraId: obraId, numero: 'OC-4500187', cliente: 'Constructora Ejemplo SpA', obraNombre: 'Edificio Mirador Los Andes', fecha: sumarDias_(ini, 25), archivoId: '', archivoNombre: '', creado: sumarDias_(ini, 25) + ' 10:00' }
  ]);
  const P = ['Hormigón G25 (90) 20 10', 'Hormigón G30 (90) 20 10', 'Hormigón G20 (60) 40 10 radier', 'Hormigón G35 (120) 20 10 bombeable'];
  insertar_('Productos', [
    { id: uid_(), ocId: oc1, obraId: obraId, producto: P[0], m3: '4500', precio: '89500' },
    { id: uid_(), ocId: oc1, obraId: obraId, producto: P[1], m3: '2500', precio: '94200' },
    { id: uid_(), ocId: oc2, obraId: obraId, producto: P[2], m3: '2000', precio: '84000' },
    { id: uid_(), ocId: oc2, obraId: obraId, producto: P[3], m3: '1000', precio: '103500' }
  ]);

  // Curva original en "S" que suma 10.000 m³
  const pers = periodos_(ini, fin).filter(function (p) { return p.hasta >= ini && p.desde <= fin; });
  const n = pers.length;
  const w = pers.map(function (p, i) { return Math.sin(Math.PI * (i + 0.5) / n); });
  const sw = w.reduce(function (a, b) { return a + b; }, 0);
  const v1 = w.map(function (x) { return Math.round(10000 * x / sw / 10) * 10; });
  v1[Math.floor(n / 2)] += 10000 - v1.reduce(function (a, b) { return a + b; }, 0);
  const h1 = pers.map(function (p, i) { return i < n / 3 ? 'AM' : (i < 2 * n / 3 ? 'AM y PM' : 'Por definir'); });

  // Versión actualizada hace 16 días: más demanda en las 2 quincenas siguientes y cambio de horario
  const v2 = v1.slice(), h2 = h1.slice();
  let k0 = -1;
  pers.forEach(function (p, i) { if (k0 < 0 && p.desde > fechaV2) k0 = i; });
  if (k0 >= 0 && k0 + 3 < n) {
    v2[k0] = Math.round(v1[k0] * 1.3 / 10) * 10;
    v2[k0 + 1] = Math.round(v1[k0 + 1] * 1.2 / 10) * 10;
    const extra = (v2[k0] - v1[k0]) + (v2[k0 + 1] - v1[k0 + 1]);
    v2[n - 1] = Math.max(0, v2[n - 1] - Math.round(extra / 2));
    v2[n - 2] = Math.max(0, v2[n - 2] - (extra - Math.round(extra / 2)));
    h2[k0 + 1] = h1[k0 + 1] === 'PM' ? 'AM' : 'PM';
  }
  const filaPlan = function (v, i, vol, hor, creado) {
    const am = hor === 'AM' ? vol : (hor === 'PM' ? 0 : (hor === 'AM y PM' ? Math.round(vol * 0.6) : ''));
    const pm = hor === 'AM' ? 0 : (hor === 'PM' ? vol : (hor === 'AM y PM' ? vol - Math.round(vol * 0.6) : ''));
    return { id: uid_(), obraId: obraId, version: v, periodo: pers[i].periodo, m3: String(vol), horario: hor,
      m3AM: String(am), m3PM: String(pm), horaInicio: hor === 'PM' ? '14:00' : (hor === 'Por definir' ? '' : '08:00'),
      observacion: i === 0 ? 'Fundaciones y radier' : '', creado: creado };
  };
  insertar_('Planificacion', pers.map(function (p, i) { return filaPlan(1, i, v1[i], h1[i], fechaV1 + ' 11:00'); })
    .concat(pers.map(function (p, i) { return filaPlan(2, i, v2[i], h2[i], fechaV2 + ' 09:30'); })));
  insertar_('Versiones', [
    { id: uid_(), obraId: obraId, version: 1, tipo: 'Original', autor: 'Cliente', fecha: fechaV1 + ' 11:00', comentario: 'Curva inicial según carta Gantt' },
    { id: uid_(), obraId: obraId, version: 2, tipo: 'Actualización', autor: 'Cliente', fecha: fechaV2 + ' 09:30', comentario: 'Se adelanta hormigonado de losas' }
  ]);

  // Despachos reales (variación realista respecto de lo proyectado)
  const fac = [0.92, 1.05, 0.9, 1.08, 0.97, 0.95, 0.72, 0.78, 1.0, 0.9];
  const desp = [];
  pers.forEach(function (p, i) {
    if (p.desde > hoy) return;
    const dias = diasEntre_(p.hasta, p.desde) + 1;
    let base = v2[i] * fac[i % fac.length];
    if (p.hasta >= hoy) base *= (diasEntre_(hoy, p.desde) + 1) / dias;
    const fechas = [];
    for (let d = 1; d < dias; d += 3) { const f = sumarDias_(p.desde, d); if (f <= hoy && f <= p.hasta) fechas.push(f); }
    if (!fechas.length) fechas.push(p.desde);
    const tot = Math.round(base);
    fechas.forEach(function (f, j) {
      const vol = j === fechas.length - 1 ? tot - Math.round(tot / fechas.length) * (fechas.length - 1) : Math.round(tot / fechas.length);
      if (vol > 0) desp.push({ id: uid_(), obraId: obraId, fecha: f, producto: P[(i + j) % 4], m3: String(vol), observacion: '', creado: f + ' 18:00' });
    });
  });
  insertar_('Despachos', desp);

  insertar_('Observaciones', [
    { id: uid_(), obraId: obraId, fecha: sumarDias_(hoy, -4), tipo: 'Contingencia operacional',
      texto: 'Mantención programada en planta el ' + fd_(sumarDias_(hoy, 3)) + ': la jornada AM tendrá capacidad reducida. Si es posible, privilegiemos hormigonados PM ese día.', creado: ahora_() },
    { id: uid_(), obraId: obraId, fecha: sumarDias_(hoy, -20), tipo: 'Observación',
      texto: 'Se coordinó bomba telescópica para las losas de los pisos 6 al 8.', creado: ahora_() }
  ]);
  insertar_('Historial', [
    { id: uid_(), obraId: obraId, fecha: fechaV1 + ' 09:00', actor: 'Melón', accion: 'Obra creada', detalle: 'Obra demo' },
    { id: uid_(), obraId: obraId, fecha: fechaV1 + ' 11:00', actor: 'Cliente', accion: 'Planificación original registrada', detalle: 'Versión 1: 10.000 m³ proyectados.' },
    { id: uid_(), obraId: obraId, fecha: fechaV2 + ' 09:30', actor: 'Cliente', accion: 'Planificación modificada', detalle: 'Versión 2: adelanto de losas.' }
  ]);
  return { id: obraId, codigo: codigoDemo, clave: claveDemo };
}

/* ==================================================================
 *  8. SEGURIDAD
 * ================================================================== */

const SESION_SEG = 21600; // 6 horas (máximo gratuito de CacheService)

function esAdmin_(sesion) {
  const x = leerSesion_(sesion);
  const h = PropertiesService.getScriptProperties().getProperty('ADMIN_HASH') || '';
  if (!x || x.r !== 'a' || x.v !== h.slice(-10)) throw new Error('SESION: Tu sesión expiró. Ingresa nuevamente.');
}

function obraPorSesion_(sesion) {
  const x = leerSesion_(sesion);
  if (!x || x.r !== 'c') throw new Error('SESION: Tu sesión expiró. Ingresa nuevamente.');
  const o = leer_('Obras').filter(function (y) { return y.id === x.o; })[0];
  if (!o || o.accesoActivo !== 'SI' || o.claveHash.slice(-10) !== x.v) throw new Error('SESION: Tu acceso cambió. Ingresa nuevamente con tu contraseña.');
  return o;
}

function crearSesion_(datos) {
  const id = nuevoToken_(48);
  CacheService.getScriptCache().put('s_' + id, JSON.stringify(datos), SESION_SEG);
  return id;
}

function leerSesion_(sesion) {
  sesion = String(sesion || '');
  if (sesion.length < 40) return null;
  const v = CacheService.getScriptCache().get('s_' + sesion);
  if (!v) return null;
  CacheService.getScriptCache().put('s_' + sesion, v, SESION_SEG); // renueva mientras se use
  return JSON.parse(v);
}

/** Bloqueo de 15 minutos tras 5 intentos fallidos (protege contra adivinar contraseñas). */
function limiteIntentos_(k) {
  const n = +(CacheService.getScriptCache().get('f_' + k) || 0);
  if (n >= 5) throw new Error('Demasiados intentos fallidos. Espera 15 minutos e inténtalo nuevamente.');
}
function registrarFallo_(k) {
  const c = CacheService.getScriptCache();
  c.put('f_' + k, String(+(c.get('f_' + k) || 0) + 1), 900);
  Utilities.sleep(800);
}
function limpiarFallos_(k) { CacheService.getScriptCache().remove('f_' + k); }

/** Las contraseñas se guardan cifradas (SHA-256 con sal), nunca a la vista. */
function hashClave_(clave, sal) {
  sal = sal || nuevoToken_(16);
  let h = sal + '|' + clave;
  for (let i = 0; i < 300; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + sal, Utilities.Charset.UTF_8));
  }
  return sal + ':' + h;
}
function verificarClave_(clave, guardado) {
  guardado = String(guardado || '');
  const i = guardado.indexOf(':');
  if (i < 0 || !clave) return false;
  return hashClave_(clave, guardado.slice(0, i)) === guardado;
}
function guardarClaveAdmin_(clave) {
  PropertiesService.getScriptProperties().setProperty('ADMIN_HASH', hashClave_(clave));
}

const ALFA = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
function aleatorio_(n, alfabeto) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  let s = '';
  for (let i = 0; i < n; i++) s += alfabeto.charAt(((bytes[i] % 256) + 256) % alfabeto.length);
  return s;
}
/** Contraseña legible, p. ej. "Kp7m-Rt4x-W9" */
function nuevaClave_() {
  const a = aleatorio_(10, 'abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789');
  return a.slice(0, 4) + '-' + a.slice(4, 8) + '-' + a.slice(8);
}
function nuevoCodigo_() {
  const usados = leer_('Obras').map(function (o) { return o.codigo; });
  let c;
  do { c = aleatorio_(6, ALFA); } while (usados.indexOf(c) >= 0);
  return c;
}

function obraPorId_(id) {
  const o = leer_('Obras').filter(function (x) { return x.id === id; })[0];
  if (!o) throw new Error('Obra no encontrada.');
  return o;
}

/** Impide que estas funciones se ejecuten desde la web: solo desde el editor por el dueño. */
function soloEditor_() {
  let a = '', ef = '';
  try { a = Session.getActiveUser().getEmail(); ef = Session.getEffectiveUser().getEmail(); } catch (e) { a = ''; }
  if (!a || a !== ef) throw new Error('Esta función solo puede ejecutarse desde el editor de Apps Script.');
}

function urlApp_() {
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  return url.replace(/\/dev$/, '/exec');
}

function nuevoToken_(n) {
  let s = '';
  while (s.length < n) s += Utilities.getUuid().replace(/-/g, '');
  return s.slice(0, n);
}

/* ==================================================================
 *  9. ACCESO A DATOS (Google Sheets)
 * ================================================================== */

function db_() {
  if (_c.ss) return _c.ss;
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw new Error('La aplicación aún no está configurada. Ejecuta la función "setup" desde el editor.');
  _c.ss = SpreadsheetApp.openById(id);
  return _c.ss;
}

function carpeta_() {
  if (_c.folder) return _c.folder;
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  _c.folder = id ? DriveApp.getFolderById(id) : DriveApp.getRootFolder();
  return _c.folder;
}

function hoja_(n) {
  const sh = db_().getSheetByName(n);
  if (!sh) throw new Error('Falta la hoja "' + n + '". Ejecuta nuevamente la función setup.');
  return sh;
}

function norm_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, ZONA, 'HH:mm') : Utilities.formatDate(v, ZONA, 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

function leer_(n) {
  const k = 't_' + n;
  if (_c[k]) return _c[k];
  const sh = hoja_(n), h = TABLAS[n], lr = sh.getLastRow();
  if (lr < 2) return (_c[k] = []);
  const v = sh.getRange(2, 1, lr - 1, h.length).getValues();
  _c[k] = v.filter(function (r) { return String(r[0]) !== ''; }).map(function (r) {
    const o = {};
    h.forEach(function (c, i) { o[c] = norm_(r[i]); });
    return o;
  });
  return _c[k];
}

function insertar_(n, objs) {
  if (!objs || !objs.length) return;
  const h = TABLAS[n], sh = hoja_(n);
  const rows = objs.map(function (o) { return h.map(function (c) { return o[c] === undefined || o[c] === null ? '' : String(o[c]); }); });
  const rng = sh.getRange(sh.getLastRow() + 1, 1, rows.length, h.length);
  rng.setNumberFormat('@');
  rng.setValues(rows);
  delete _c['t_' + n];
}

function actualizar_(n, id, patch) {
  const sh = hoja_(n), h = TABLAS[n], lr = sh.getLastRow();
  if (lr >= 2) {
    const ids = sh.getRange(2, 1, lr - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (norm_(ids[i][0]) === id) {
        const row = sh.getRange(i + 2, 1, 1, h.length);
        const vals = row.getValues()[0].map(norm_);
        h.forEach(function (c, j) { if (patch[c] !== undefined) vals[j] = String(patch[c]); });
        row.setNumberFormat('@');
        row.setValues([vals]);
        delete _c['t_' + n];
        return;
      }
    }
  }
  throw new Error('Registro no encontrado.');
}

function eliminar_(n, pred) {
  const sh = hoja_(n), h = TABLAS[n], lr = sh.getLastRow();
  if (lr < 2) return 0;
  const v = sh.getRange(2, 1, lr - 1, h.length).getValues();
  let c = 0;
  for (let i = v.length - 1; i >= 0; i--) {
    const o = {};
    h.forEach(function (k, j) { o[k] = norm_(v[i][j]); });
    if (o[h[0]] !== '' && pred(o)) { sh.deleteRow(i + 2); c++; }
  }
  delete _c['t_' + n];
  return c;
}

function log_(obraId, actor, accion, detalle) {
  insertar_('Historial', [{ id: uid_(), obraId: obraId, fecha: ahora_(), actor: actor, accion: accion, detalle: detalle || '' }]);
}

function touch_(obraId) { actualizar_('Obras', obraId, { actualizado: ahora_() }); }

function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ==================================================================
 *  10. UTILIDADES
 * ================================================================== */

function uid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function hoy_() { return Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd'); }
function ahora_() { return Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd HH:mm'); }
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function cap_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }
function r1_(x) { return Math.round((Number(x) || 0) * 10) / 10; }
function num_(v) { if (v === '' || v === null || v === undefined) return 0; const n = typeof v === 'number' ? v : parseNum_(v); return isFinite(n) ? n : NaN; }
function suma_(arr, k) { return arr.reduce(function (s, x) { return s + (num_(x[k]) || 0); }, 0); }
function txt_(s, max) { return String(s == null ? '' : s).replace(/[\u0000-\u001F\u007F]/g, ' ').trim().slice(0, max || 200); }
function fmt_(n) { return Number(Math.round(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function fd_(s) { return s ? s.slice(8, 10) + '-' + s.slice(5, 7) + '-' + s.slice(0, 4) : ''; }
function msUTC_(s) { return Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)); }
function diasEntre_(a, b) { return Math.round((msUTC_(a) - msUTC_(b)) / 86400000); }
function sumarDias_(s, n) { return new Date(msUTC_(s) + n * 86400000).toISOString().slice(0, 10); }
function periodoDe_(f) { return f.slice(0, 7) + (+f.slice(8, 10) <= 15 ? '-Q1' : '-Q2'); }
function desdePeriodo_(p) { const m = /^(\d{4}-\d{2})-Q([12])$/.exec(p || ''); return m ? m[1] + (m[2] === '1' ? '-01' : '-16') : ''; }

function fechaValida_(s, campo) {
  s = String(s || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || isNaN(msUTC_(s)) || sumarDias_(s, 0) !== s) throw new Error(campo + ': fecha no válida.');
  return s;
}

/** Quincenas: Q1 = días 1 al 15; Q2 = día 16 a fin de mes. */
function periodos_(desde, hasta) {
  const out = [];
  let y = +desde.slice(0, 4), m = +desde.slice(5, 7);
  const ey = +hasta.slice(0, 4), em = +hasta.slice(5, 7);
  let guard = 0;
  while ((y < ey || (y === ey && m <= em)) && guard++ < 72) {
    const mes = y + '-' + pad_(m);
    const ult = new Date(Date.UTC(y, m, 0)).getUTCDate();
    const q1 = { periodo: mes + '-Q1', mes: mes, q: 1, desde: mes + '-01', hasta: mes + '-15', label: '1–15 ' + MES_C[m - 1] };
    const q2 = { periodo: mes + '-Q2', mes: mes, q: 2, desde: mes + '-16', hasta: mes + '-' + ult, label: '16–' + ult + ' ' + MES_C[m - 1] };
    if (q1.hasta >= desde && q1.desde <= hasta) out.push(q1);
    if (q2.hasta >= desde && q2.desde <= hasta) out.push(q2);
    m++; if (m > 12) { m = 1; y++; }
  }
  return out;
}
