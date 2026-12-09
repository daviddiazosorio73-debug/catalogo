/**
 * Tecno Log IA · Portal de proveedores (backend)
 *
 * Va como archivo NUEVO en el proyecto Apps Script «API Catálogo» (mismo /exec que el catálogo).
 * Página: https://daviddiazosorio73-debug.github.io/catalogo/proveedores/?k=CLAVE  (un enlace por proveedor)
 *
 * Instalación única: ejecutar `instalarProveedores` (crea hojas/columnas, carpeta en Drive y el aviso por hora).
 * Luego: Implementar → Gestionar implementaciones → editar → Nueva versión (la URL /exec no cambia).
 *
 * Flujo:
 *  1. Invitar: en la hoja «Vendemos por ti» escribe Proveedor + Correo (CONFIDENCIAL) y pon Estado = «Invitar».
 *     Cada hora (o al ejecutar `procesarProveedores`) se crea su ID, su clave, su carpeta y se le envía la invitación.
 *     Las solicitudes que llegan desde el portal entran con Estado «Solicitud»: cámbialo a «Invitar» para aprobarlas.
 *  2. El proveedor sube: catálogo con precios, imágenes, stock (archivo o Google Sheets automático) y sus datos.
 *  3. Todo queda en la base maestra:
 *       «Vendemos por ti»     ficha (privada: teléfonos y correos nunca salen al comprador)
 *       «Catálogo proveedores» productos y precios para Tecno Log IA → Estado «Por revisar» / «En catálogo» / «Aprobado»
 *       «Stock»                mismo formato que importarStock (Motor) → reporte diario de faltantes y Supabase
 *       «Cargas proveedores»   historial de cada envío
 *     y los archivos en Drive: «Tecno Log IA · Proveedores/<ID> <Proveedor>/{Catálogo, Imágenes, Stock, Otros}».
 *  Estados: Solicitud · Invitar · Invitado · Activo · Suspendido (Suspendido = sin acceso).
 */
const PV_PORTAL = 'https://daviddiazosorio73-debug.github.io/catalogo/proveedores/';
const PV_CARPETA = 'Tecno Log IA · Proveedores';
const PV_MAX_MB = 25;
const PV_COLS = ['ID', 'Proveedor', 'Estado', 'RUC', 'Contacto', 'Correo (CONFIDENCIAL)', 'Teléfono (CONFIDENCIAL)', 'Marcas',
  'Condiciones del proveedor', 'Modo stock', 'Hoja de stock (URL o ID)', 'Pestaña', 'Columna modelo', 'Columna disponible', 'Columna marca (opcional)',
  'Última importación', 'Último catálogo', 'Imágenes', 'Carpeta', 'Clave', 'Fecha alta', 'Notas'];
const PV_CAT = ['Fecha', 'ID proveedor', 'Proveedor', 'Modelo', 'Clave', 'Descripción', 'Marca', 'Categoría',
  'Precio Tecno Log IA', 'Moneda', 'IGV incluido', 'Stock', 'Estado', 'Notas'];
const PV_LOG = ['Fecha', 'ID proveedor', 'Proveedor', 'Tipo', 'Archivo / enlace', 'Filas', 'Detalle'];

const pvClave_ = s => String(s || '').toUpperCase().replace(/[^A-Z0-9.]/g, '');
const pvAhora_ = () => Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm');
const pvTxt_ = (s, n) => String(s == null ? '' : s).trim().slice(0, n || 200);

// ---------- hojas ----------
function pvHoja_(nombre, cols) {
  const b = SpreadsheetApp.openById(BASE_MAESTRA);
  let sh = b.getSheetByName(nombre);
  if (!sh) { sh = b.insertSheet(nombre); sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold'); sh.setFrozenRows(1); return sh; }
  const h = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String) : [];
  const faltan = cols.filter(c => h.indexOf(c) < 0);
  if (faltan.length) sh.getRange(1, h.length + 1, 1, faltan.length).setValues([faltan]).setFontWeight('bold');
  return sh;
}
/** lee una hoja como objetos {_fila, Col: valor} */
function pvLeer_(sh) {
  const n = sh.getLastRow(), m = sh.getLastColumn();
  if (n < 2) return { h: sh.getRange(1, 1, 1, m).getValues()[0].map(String), filas: [] };
  const v = sh.getRange(1, 1, n, m).getValues(), h = v[0].map(String);
  return { h: h, filas: v.slice(1).map((r, i) => { const o = { _fila: i + 2 }; h.forEach((c, j) => o[c] = r[j]); return o; }) };
}
function pvSet_(sh, h, fila, campos) {
  Object.keys(campos).forEach(c => { const j = h.indexOf(c); if (j >= 0) sh.getRange(fila, j + 1).setValue(campos[c]); });
}
function pvLog_(p, tipo, archivo, filas, detalle) {
  pvHoja_('Cargas proveedores', PV_LOG).appendRow([new Date(), p.ID, p.Proveedor, tipo, archivo || '', filas || '', detalle || '']);
}

/** proveedor por clave (solo Invitado/Activo) */
function pvAuth_(k) {
  k = String(k || '').trim();
  if (!/^[a-f0-9]{32}$/.test(k)) throw new Error('Enlace no válido');
  const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh);
  const p = t.filas.find(r => String(r.Clave) === k);
  if (!p || !/^(invitado|activo)$/i.test(String(p.Estado))) throw new Error('Acceso no habilitado. Escríbenos a ' + pvCorreoAdmin_());
  return { sh: sh, h: t.h, p: p };
}
function pvCorreoAdmin_() { try { const c = config_(); return c.correoResumen || c.correo || Session.getEffectiveUser().getEmail(); } catch (e) { return Session.getEffectiveUser().getEmail(); } }

function pvCarpeta_(p, sub) {
  const raiz = (() => { const it = DriveApp.getFoldersByName(PV_CARPETA); return it.hasNext() ? it.next() : DriveApp.createFolder(PV_CARPETA); })();
  let f;
  const id = (String(p.Carpeta || '').match(/[-\w]{25,}/) || [])[0];
  try { f = id ? DriveApp.getFolderById(id) : null; } catch (e) { f = null; }
  if (!f) f = raiz.createFolder(p.ID + ' ' + p.Proveedor);
  if (!sub) return f;
  const it = f.getFoldersByName(sub);
  return it.hasNext() ? it.next() : f.createFolder(sub);
}

// ---------- API (llamada desde doGet/doPost de API_Catalogo.gs) ----------
function portalProveedores_(d) {
  const a = String(d.accion || '');
  if (a === 'prov_solicitud') return pvSolicitud_(d);
  if (a === 'prov_pdf') return lpPortal_(pvAuth_(d.k), d);       // Lector_PDF.gs (fuera del bloqueo: la IA tarda 1-2 min)
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const x = pvAuth_(d.k);
    if (a === 'prov_perfil') return pvPerfil_(x);
    if (a === 'prov_datos') return pvDatos_(x, d);
    if (a === 'prov_archivo') return pvArchivo_(x, d);
    if (a === 'prov_filas') return pvFilas_(x, d);
    if (a === 'prov_enlace') return pvEnlace_(x, d);
    return { ok: false, error: 'Acción no válida' };
  } finally { lock.releaseLock(); }
}

function pvSolicitud_(d) {
  const emp = pvTxt_(d.empresa, 120), correo = pvTxt_(d.correo, 120);
  if (!emp || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correo)) return { ok: false, error: 'Falta la empresa o un correo válido' };
  if (String(d.web || '')) return { ok: true }; // trampa anti-bots
  const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh);
  if (t.filas.some(r => String(r['Correo (CONFIDENCIAL)']).toLowerCase() === correo.toLowerCase())) return { ok: true, msg: 'Ya tenemos tu solicitud; te escribiremos pronto.' };
  const fila = PV_COLS.map(() => '');
  const v = { 'Proveedor': emp, 'Estado': 'Solicitud', 'RUC': "'" + pvTxt_(d.ruc, 11).replace(/\D/g, ''), 'Contacto': pvTxt_(d.contacto, 80),
    'Correo (CONFIDENCIAL)': correo, 'Teléfono (CONFIDENCIAL)': "'" + pvTxt_(d.telefono, 20), 'Marcas': pvTxt_(d.rubro, 300), 'Fecha alta': new Date(), 'Notas': 'Solicitud desde el portal' };
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const r = h.map(c => v[c] !== undefined ? v[c] : '');
  sh.appendRow(r);
  try {
    MailApp.sendEmail({ to: pvCorreoAdmin_(), subject: 'Nueva solicitud de proveedor: ' + emp,
      htmlBody: '<p><b>' + emp + '</b> (RUC ' + (v.RUC.slice(1) || '—') + ') pidió acceso al portal de proveedores.</p><p>Rubro / marcas: ' + v['Marcas'] +
        '</p><p>Para aprobar: hoja «Vendemos por ti» → Estado = <b>Invitar</b>.</p>' });
  } catch (e) { /* */ }
  return { ok: true, msg: 'Solicitud recibida. Te enviaremos tu enlace de acceso por correo.' };
}

function pvPerfil_(x) {
  const p = x.p, log = pvHoja_('Cargas proveedores', PV_LOG);
  const n = log.getLastRow();
  const ult = n > 1 ? log.getRange(Math.max(2, n - 199), 1, Math.min(199, n - 1), PV_LOG.length).getValues()
    .filter(r => r[1] === p.ID).slice(-15).reverse()
    .map(r => ({ fecha: Utilities.formatDate(new Date(r[0]), ZONA, 'dd/MM/yyyy HH:mm'), tipo: r[3], archivo: String(r[4]).slice(0, 80), filas: r[5], detalle: String(r[6]).slice(0, 120) })) : [];
  if (/invitado/i.test(p.Estado)) pvSet_(x.sh, x.h, p._fila, { 'Estado': 'Activo' });
  return { ok: true, id: p.ID, proveedor: p.Proveedor, contacto: p.Contacto, correo: p['Correo (CONFIDENCIAL)'], telefono: String(p['Teléfono (CONFIDENCIAL)']).replace(/^'/, ''),
    ruc: String(p.RUC).replace(/^'/, ''), rubro: p['Marcas'], condiciones: p['Condiciones del proveedor'], modoStock: p['Modo stock'] || '',
    hojaStock: p['Hoja de stock (URL o ID)'] || '', ultImport: String(p['Última importación'] || ''), ultCatalogo: String(p['Último catálogo'] || ''),
    imagenes: p['Imágenes'] || 0, cuentaLectura: Session.getEffectiveUser().getEmail(), maxMB: PV_MAX_MB, cargas: ult };
}

function pvDatos_(x, d) {
  pvSet_(x.sh, x.h, x.p._fila, { 'Contacto': pvTxt_(d.contacto, 80), 'Correo (CONFIDENCIAL)': pvTxt_(d.correo, 120), 'Teléfono (CONFIDENCIAL)': "'" + pvTxt_(d.telefono, 20),
    'RUC': "'" + pvTxt_(d.ruc, 11).replace(/\D/g, ''), 'Marcas': pvTxt_(d.rubro, 300), 'Condiciones del proveedor': pvTxt_(d.condiciones, 500) });
  pvLog_(x.p, 'Datos', '', '', 'Actualizó datos de contacto y condiciones');
  return { ok: true, msg: 'Datos guardados' };
}

const PV_SUB = { catalogo: 'Catálogo', imagen: 'Imágenes', stock: 'Stock', otro: 'Otros' };
function pvArchivo_(x, d) {
  const sub = PV_SUB[d.tipo]; if (!sub) return { ok: false, error: 'Tipo no válido' };
  const bytes = Utilities.base64Decode(String(d.b64 || ''));
  if (!bytes.length) return { ok: false, error: 'Archivo vacío' };
  if (bytes.length > PV_MAX_MB * 1048576) return { ok: false, error: 'Máximo ' + PV_MAX_MB + ' MB por archivo' };
  const nombre = pvTxt_(d.nombre, 120).replace(/[\\/:*?"<>|]/g, '_') || ('archivo-' + Date.now());
  const carpeta = pvCarpeta_(x.p, sub);
  if (!x.p.Carpeta) pvSet_(x.sh, x.h, x.p._fila, { 'Carpeta': pvCarpeta_(x.p).getUrl() });
  if (d.tipo === 'imagen') { const ex = carpeta.getFilesByName(nombre); while (ex.hasNext()) ex.next().setTrashed(true); } // misma foto → reemplaza
  const f = carpeta.createFile(Utilities.newBlob(bytes, pvTxt_(d.mime, 100) || 'application/octet-stream', nombre));
  if (d.tipo === 'imagen') pvSet_(x.sh, x.h, x.p._fila, { 'Imágenes': (Number(x.p['Imágenes']) || 0) + 1 });
  else pvLog_(x.p, sub, f.getUrl(), '', nombre);
  if (d.tipo === 'catalogo') pvSet_(x.sh, x.h, x.p._fila, { 'Último catálogo': pvAhora_() + ' · ' + nombre });
  return { ok: true, id: f.getId() };
}

/** filas ya normalizadas en el navegador: catálogo → «Catálogo proveedores»; stock → «Stock» */
function pvFilas_(x, d) {
  const filas = Array.isArray(d.filas) ? d.filas.slice(0, 20000) : [];
  if (!filas.length) return { ok: false, error: 'No hay filas' };
  const p = x.p, ahora = pvAhora_();
  if (d.tipo === 'stock') {
    const st = SpreadsheetApp.openById(BASE_MAESTRA).getSheetByName('Stock');
    const nuevas = filas.filter(r => pvTxt_(r.modelo)).map(r => [p.Proveedor, pvTxt_(r.marca, 60), '', pvTxt_(r.modelo, 80), pvClave_(r.modelo),
      Math.max(0, parseInt(String(r.disp).replace(/[^\d-]/g, ''), 10) || 0), '', '', '', '', '', ahora]);
    const todo = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 12).getValues() : [];
    const quedan = todo.filter(r => String(r[0]) !== String(p.Proveedor)).concat(nuevas);
    if (st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 12).clearContent();
    if (quedan.length) st.getRange(2, 1, quedan.length, 12).setValues(quedan);
    // carga manual: apaga la importación automática para que no la pise
    pvSet_(x.sh, x.h, p._fila, { 'Modo stock': 'Archivo', 'Hoja de stock (URL o ID)': '', 'Última importación': ahora + ' · ' + nuevas.length + ' modelos (portal)' });
    pvLog_(p, 'Stock', pvTxt_(d.archivo, 120), nuevas.length, 'Reemplazó su stock');
    return { ok: true, msg: nuevas.length + ' modelos de stock actualizados' };
  }
  if (d.tipo === 'catalogo') {
    const sh = pvHoja_('Catálogo proveedores', PV_CAT), t = pvLeer_(sh), H = t.h;
    // claves ya publicadas en el catálogo (Productos col B = código)
    const pr = SpreadsheetApp.openById(BASE_MAESTRA).getSheetByName('Productos');
    const enCat = new Set(pr.getLastRow() > 1 ? pr.getRange(2, 2, pr.getLastRow() - 1, 1).getValues().map(r => pvClave_(r[0])) : []);
    const previo = {}; t.filas.forEach(r => { if (r['ID proveedor'] === p.ID) previo[r.Clave] = r; });
    const mon = /usd|\$|dolar/i.test(d.moneda) ? 'USD' : 'PEN', igv = d.igv === false ? 'No' : 'Sí';
    const nuevas = filas.filter(r => pvTxt_(r.modelo)).map(r => {
      const k = pvClave_(r.modelo), ant = previo[k] || {};
      const precio = Number(String(r.precio).replace(/[^\d.,-]/g, '').replace(/,(?=\d{3}\b)/g, '').replace(',', '.')) || '';
      const est = /aprobado/i.test(ant.Estado) ? 'Aprobado' : (enCat.has(k) ? 'En catálogo' : 'Por revisar');
      const v = { 'Fecha': new Date(), 'ID proveedor': p.ID, 'Proveedor': p.Proveedor, 'Modelo': pvTxt_(r.modelo, 80), 'Clave': k,
        'Descripción': pvTxt_(r.descripcion, 300), 'Marca': pvTxt_(r.marca, 60), 'Categoría': pvTxt_(r.categoria, 80), 'Precio Tecno Log IA': precio,
        'Moneda': mon, 'IGV incluido': igv, 'Stock': r.stock === '' || r.stock == null ? '' : (parseInt(String(r.stock).replace(/[^\d-]/g, ''), 10) || 0),
        'Estado': est, 'Notas': ant.Notas || '' };
      return H.map(c => v[c] !== undefined ? v[c] : '');
    });
    const resto = t.filas.filter(r => r['ID proveedor'] !== p.ID).map(r => H.map(c => r[c]));
    const todas = resto.concat(nuevas);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, H.length).clearContent();
    if (todas.length) sh.getRange(2, 1, todas.length, H.length).setValues(todas);
    const nuevos = nuevas.filter(r => r[H.indexOf('Estado')] === 'Por revisar').length;
    pvSet_(x.sh, x.h, p._fila, { 'Último catálogo': ahora + ' · ' + nuevas.length + ' productos (' + nuevos + ' nuevos)' });
    pvLog_(p, 'Catálogo', pvTxt_(d.archivo, 120), nuevas.length, nuevos + ' por revisar · ' + mon + ' · IGV ' + igv);
    try { MailApp.sendEmail(pvCorreoAdmin_(), 'Catálogo de proveedor: ' + p.Proveedor, nuevas.length + ' productos cargados, ' + nuevos + ' nuevos por revisar (hoja «Catálogo proveedores»).'); } catch (e) { /* */ }
    return { ok: true, msg: nuevas.length + ' productos recibidos (' + nuevos + ' nuevos para revisión)' };
  }
  return { ok: false, error: 'Tipo no válido' };
}

function pvEnlace_(x, d) {
  const url = pvTxt_(d.url, 400), p = x.p;
  if (!/^https:\/\/(docs|drive)\.google\.com\//.test(url) && d.tipo !== 'web') return { ok: false, error: 'Pega un enlace de Google Drive o Google Sheets' };
  if (d.tipo === 'stock_auto') {
    const id = (url.match(/[-\w]{25,}/) || [])[0];
    try { SpreadsheetApp.openById(id).getSheets(); }
    catch (e) { return { ok: false, error: 'No puedo abrir esa hoja. Compártela (Lector) con ' + Session.getEffectiveUser().getEmail() }; }
    pvSet_(x.sh, x.h, p._fila, { 'Modo stock': 'Automático', 'Hoja de stock (URL o ID)': url, 'Pestaña': pvTxt_(d.pestana, 60),
      'Columna modelo': pvTxt_(d.colModelo, 60) || 'modelo', 'Columna disponible': pvTxt_(d.colDisponible, 60) || 'disponible', 'Columna marca (opcional)': pvTxt_(d.colMarca, 60) });
    pvLog_(p, 'Stock automático', url, '', 'Se importará cada hora (7 a. m. – 8 p. m.)');
    return { ok: true, msg: 'Listo: leeremos tu stock cada hora, de 7 a. m. a 8 p. m.' };
  }
  const tipo = { imagenes: 'Imágenes (Drive)', catalogo: 'Catálogo (Drive)', otro: 'Otros (Drive)' }[d.tipo];
  if (!tipo) return { ok: false, error: 'Tipo no válido' };
  pvLog_(p, tipo, url, '', 'Enlace compartido');
  return { ok: true, msg: 'Enlace recibido' };
}

// ---------- administración (las ejecuta el Fundador) ----------
/** Ejecutar una vez. */
function instalarProveedores() {
  pvHoja_('Vendemos por ti', PV_COLS); pvHoja_('Catálogo proveedores', PV_CAT); pvHoja_('Cargas proveedores', PV_LOG);
  const it = DriveApp.getFoldersByName(PV_CARPETA); if (!it.hasNext()) DriveApp.createFolder(PV_CARPETA);
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'procesarProveedores').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('procesarProveedores').timeBased().everyHours(1).create();
  procesarProveedores();
}

/** Estado «Invitar» → crea ID, clave y carpeta, y envía la invitación con su enlace. */
function procesarProveedores() {
  const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh);
  let n = t.filas.reduce((m, r) => Math.max(m, parseInt(String(r.ID).replace(/\D/g, ''), 10) || 0), 0);
  t.filas.forEach(p => {
    if (!p.Proveedor) return;
    const cambios = {};
    if (!p.ID) { p.ID = 'PRV-' + ('00' + (++n)).slice(-3); cambios.ID = p.ID; }
    if (!/^invitar$/i.test(String(p.Estado).trim())) { if (Object.keys(cambios).length) pvSet_(sh, t.h, p._fila, cambios); return; }
    const correo = String(p['Correo (CONFIDENCIAL)'] || '').trim();
    if (!correo) { pvSet_(sh, t.h, p._fila, Object.assign(cambios, { 'Notas': 'Falta «Correo (CONFIDENCIAL)» para invitar' })); return; }
    if (!/^[a-f0-9]{32}$/.test(String(p.Clave))) { p.Clave = Utilities.getUuid().replace(/-/g, ''); cambios.Clave = p.Clave; }
    cambios.Carpeta = pvCarpeta_(p).getUrl();
    if (!p['Fecha alta']) cambios['Fecha alta'] = new Date();
    const link = PV_PORTAL + '?k=' + p.Clave;
    MailApp.sendEmail({ to: correo, name: 'Portal de proveedores', replyTo: pvCorreoAdmin_(),
      subject: 'Obtenga mayor margen con nosotros: su acceso al portal de proveedores',
      htmlBody: '<p>Estimado(a) ' + (p.Contacto || 'equipo de ' + p.Proveedor) + ':</p>' +
        '<p>Gracias por sumarse. <b>Obtenga mayor margen con nosotros</b>: publicamos su catálogo en nuestros canales de venta digitales y le enviamos pedidos de todo el Perú.</p>' +
        '<p>Este es su enlace privado (no lo comparta):<br><a href="' + link + '" style="font-size:16px"><b>Entrar al portal de proveedores</b></a></p>' +
        '<p>Ahí puede subir, arrastrando y soltando: su catálogo con precios (hay una plantilla Excel), las imágenes de sus productos, ' +
        'su stock (archivo diario o una hoja de Google que leemos cada hora) y su correo de ventas. Luego acordamos con usted precios y condiciones antes de publicar.</p>' +
        '<p>Atentamente,<br>Portal de proveedores</p>' });
    cambios.Estado = 'Invitado'; cambios.Notas = 'Invitación enviada ' + pvAhora_();
    pvSet_(sh, t.h, p._fila, cambios);
  });
}

/** Enlace de un proveedor (para enviarlo tú por WhatsApp): ver registro de ejecución. */
function enlaceProveedor(id) {
  const p = pvLeer_(pvHoja_('Vendemos por ti', PV_COLS)).filas.find(r => r.ID === (id || 'PRV-001'));
  Logger.log(p && p.Clave ? PV_PORTAL + '?k=' + p.Clave : 'Sin clave: pon Estado «Invitar» y ejecuta procesarProveedores');
}
