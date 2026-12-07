/**
 * ETAPA 2b · Flujo de pedidos por proveedor (proyecto «Motor de ventas»). Archivo NUEVO.
 * Usa funciones de Motor_de_Ventas.gs (hoja_, base_, cfgMap_, correo_, fmt_, aFecha_, claveM_, colsClientes_, diaSemana_, ID_HOJA, ZONA)
 * y de Agente_Seguimiento.gs (agHoja_, agWa_, AG_HOJA, AG_ENC).
 *
 * Flujo: pedido anotado en «Pedidos» → hoja «Órdenes» (una fila por pedido × proveedor) → TÚ apruebas con la casilla
 * «Aprobar» → se envía al proveedor según su «Modo de pedido» → el proveedor factura y despacha → tú (o el agente)
 * avanzas el «Estado» → cada cambio queda en «Historial», actualiza «Pedidos» y prepara el aviso al cliente en «Agente».
 *
 * Estados: Por aprobar → Aprobado → Enviado al proveedor (o «Cálculo de puntos pendiente» en Miyagui) → Aceptado →
 *          Facturado → Despachado → Entregado → Postventa → Pagado/Comisión. Otros: Falta proveedor, Anulado.
 *
 * Información separada por actor (nunca se mezcla):
 *  · Proveedor: SOLO su orden (razón social, RUC y dirección de entrega del cliente; NUNCA teléfono ni correo del cliente;
 *    nada de stock, recompras ni mapa de demanda).
 *  · Cliente: WhatsApp de plantilla en «Agente» (confirmado, despachado, entregado, postventa) para que tú lo envíes.
 *  · Nosotros: correo diario (lun-vie 8:10) con órdenes por aprobar, atrasadas, sin proveedor o sin correo.
 *
 * Proveedor por marca: columna «Marcas» de «Vendemos por ti» (base maestra) ↔ «Empresa» de «Pedidos».
 * «Modo de pedido» (columna nueva en «Vendemos por ti», se crea sola):
 *    «Correo» (Oster y por defecto) · «Correo + cálculo de puntos (Miyagui)» (queda en «Cálculo de puntos pendiente»
 *    hasta tener su Excel de puntos y su plantilla).
 * Precios en la orden = los del PROVEEDOR (sin nuestro margen si su «Modo de precio» es «Margen %»).
 * Config (hoja «Config» del CRM, opcional): «Precios en la orden al proveedor» = Sí / No (por defecto Sí).
 *
 * Instalar: ejecuta instalarPedidos() UNA vez (no borra los disparadores del Motor ni del Agente).
 * Ojo: instalar() del Motor borra TODOS → luego ejecutar instalarAgente() e instalarPedidos().
 */
const PF_HOJA = 'Órdenes';
const PF_ENC = ['N° orden', 'Fecha', 'N° pedido', 'ID cliente', 'Razón social', 'RUC', 'Dirección de entrega', 'Zona', 'ID proveedor',
  'Proveedor', 'Modo de pedido', 'Detalle', 'Total con IGV', 'Aprobar', 'Estado', 'Fecha estado', 'Avisos', 'Notas', 'Clave', 'Marcas', 'Historial'];
const PF = {}; PF_ENC.forEach((c, i) => { PF[c] = i + 1; });
const PF_ESTADOS = ['Por aprobar', 'Aprobado', 'Enviado al proveedor', 'Cálculo de puntos pendiente', 'Aceptado', 'Facturado', 'Despachado',
  'Entregado', 'Postventa', 'Pagado/Comisión', 'Falta proveedor', 'Anulado'];
const PF_MODOS = ['Correo', 'Correo + cálculo de puntos (Miyagui)'];
const PF_ATRASO = { 'Por aprobar': 1, 'Aprobado': 1, 'Falta proveedor': 1, 'Enviado al proveedor': 2, 'Cálculo de puntos pendiente': 2,
  'Aceptado': 3, 'Facturado': 3, 'Despachado': 5 }; // días en el mismo estado antes de marcarla atrasada
const PF_A_PEDIDOS = { 'Por aprobar': 'Nuevo', 'Falta proveedor': 'Nuevo', 'Aprobado': 'Confirmado', 'Enviado al proveedor': 'Confirmado',
  'Cálculo de puntos pendiente': 'Confirmado', 'Aceptado': 'Confirmado', 'Facturado': 'Facturado', 'Despachado': 'Despachado',
  'Entregado': 'Entregado', 'Postventa': 'Entregado', 'Pagado/Comisión': 'Pagado', 'Anulado': 'Anulado' };
const PF_DIAS_POSTVENTA = 7;
const PF_DISPARADORES = ['pfAlEditar', 'pedidosCadaHora', 'pedidosDiario'];

// =====================================================================
//  Instalación
// =====================================================================
function instalarPedidos() {
  ScriptApp.getProjectTriggers().forEach(t => { if (PF_DISPARADORES.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  pfHoja_(hoja_());
  pfProveedores_(); // crea «Modo de pedido» y lo completa por defecto
  ScriptApp.newTrigger('pfAlEditar').forSpreadsheet(ID_HOJA).onEdit().create();
  ScriptApp.newTrigger('pedidosCadaHora').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('pedidosDiario').timeBased().everyDays(1).atHour(8).nearMinute(10).inTimezone(ZONA).create();
  const n = crearOrdenes();
  Logger.log('Flujo de pedidos instalado. Órdenes nuevas: ' + n);
  return n;
}

/** Prueba sin enviar nada: crea las órdenes que falten y muestra el conteo por estado. */
function probarPedidos() {
  const n = crearOrdenes(), cuenta = {};
  pfLeer_(pfHoja_(hoja_())).forEach(o => { cuenta[o['Estado']] = (cuenta[o['Estado']] || 0) + 1; });
  Logger.log('Órdenes nuevas: ' + n + ' · por estado: ' + JSON.stringify(cuenta));
}

function pfHoja_(ss) {
  let sh = ss.getSheetByName(PF_HOJA);
  if (!sh) sh = ss.insertSheet(PF_HOJA);
  if (String(sh.getRange(1, 1).getValue()) !== PF_ENC[0]) {
    sh.getRange(1, 1, 1, PF_ENC.length).setValues([PF_ENC]).setFontWeight('bold').setBackground('#002172').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setColumnWidth(PF['Detalle'], 360); sh.setColumnWidth(PF['Notas'], 280); sh.setColumnWidth(PF['Historial'], 300);
    sh.hideColumns(PF['Clave'], 2); // Clave y Marcas: uso interno
  }
  return sh;
}

function pfLeer_(sh) {
  const n = sh.getLastRow() - 1; if (n < 1) return [];
  return sh.getRange(2, 1, n, PF_ENC.length).getValues().map((r, i) => { const o = { _fila: i + 2 }; PF_ENC.forEach((c, j) => { o[c] = r[j]; }); return o; });
}
function pfFila_(sh, f) {
  const r = sh.getRange(f, 1, 1, PF_ENC.length).getValues()[0], o = { _fila: f };
  PF_ENC.forEach((c, j) => { o[c] = r[j]; }); return o;
}
function pfNota_(sh, o, txt) {
  if (String(o['Notas']).indexOf(txt) >= 0) return;
  o['Notas'] = (o['Notas'] ? o['Notas'] + ' ' : '') + txt;
  sh.getRange(o._fila, PF['Notas']).setValue(o['Notas']);
}
function pfAviso_(sh, o, txt) {
  o['Avisos'] = (o['Avisos'] ? o['Avisos'] + '\n' : '') + txt;
  sh.getRange(o._fila, PF['Avisos']).setValue(o['Avisos']);
}

// =====================================================================
//  Proveedores y clientes
// =====================================================================
/** Lee «Vendemos por ti» (base maestra). Crea y completa «Modo de pedido» si falta. Correo/teléfono no salen de aquí. */
function pfProveedores_() {
  const sh = base_().getSheetByName('Vendemos por ti');
  if (!sh) throw new Error('Falta la hoja «Vendemos por ti» en la base maestra');
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
  if (h.indexOf('Modo de pedido') < 0) { sh.getRange(1, h.length + 1).setValue('Modo de pedido').setFontWeight('bold'); h.push('Modo de pedido'); }
  const n = sh.getLastRow() - 1; if (n < 1) return [];
  const iModo = h.indexOf('Modo de pedido');
  sh.getRange(2, iModo + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PF_MODOS, true).build());
  const v = sh.getRange(2, 1, n, h.length).getValues(), g = (r, c) => { const i = h.indexOf(c); return i < 0 ? '' : r[i]; };
  const out = [];
  v.forEach((r, i) => {
    const nombre = String(g(r, 'Proveedor')).trim();
    if (!g(r, 'ID') || !nombre || /prueb|pruev|test/i.test(nombre) || /baja|inactiv|rechaz/i.test(String(g(r, 'Estado')))) return;
    let modo = String(g(r, 'Modo de pedido')).trim();
    if (!modo) { modo = /miyag/i.test(nombre + ' ' + g(r, 'Razón social')) ? PF_MODOS[1] : PF_MODOS[0]; sh.getRange(i + 2, iModo + 1).setValue(modo); }
    out.push({
      id: String(g(r, 'ID')).trim(), nombre, correo: String(g(r, 'Correo (CONFIDENCIAL)')).trim(), modo,
      marcas: String(g(r, 'Marcas')).split(/[,;\/|\n]/).map(claveM_).filter(Boolean),
      margen: pfMargen_(g(r, 'Modo de precio'), g(r, 'Margen %')),
    });
  });
  return out;
}

/** Margen % que Tecno Log IA suma al precio del proveedor (0 si «Margen incluido»), igual que ppPrecio_ de Publicar_Proveedores. */
function pfMargen_(modo, margen) {
  modo = String(modo || '').toLowerCase();
  if (/incluido/.test(modo) || !/%|margen/.test(modo)) return 0;
  const m = Number(String(margen).replace(',', '.').replace(/[^\d.]/g, ''));
  return m > 0 ? m : 0;
}

function pfClientes_(ss) {
  const cl = ss.getSheetByName('Clientes'), C = colsClientes_(cl), m = {};
  const n = cl.getLastRow() - 1; if (n < 1) return m;
  const g = (r, i) => (i ? String(r[i - 1] || '').trim() : '');
  cl.getRange(2, 1, n, cl.getLastColumn()).getValues().forEach(r => {
    if (!r[0]) return;
    const dir = [g(r, C.dir), g(r, C.distrito), g(r, C.provincia), g(r, C.depto)].filter(Boolean).join(', ');
    m[r[0]] = { razon: g(r, C.razon), ruc: g(r, C.ruc), dir, zona: g(r, C.zona), wa: agWa_(r[C.wa - 1]) };
  });
  return m;
}

function pfSeq_(sh) {
  const pr = PropertiesService.getScriptProperties();
  let s = Number(pr.getProperty('PF_SEQ') || 0);
  if (!s) s = Math.max(0, sh.getLastRow() - 1);
  pr.setProperty('PF_SEQ', String(++s));
  return s;
}

// =====================================================================
//  1) Crear órdenes desde «Pedidos»
// =====================================================================
/** Agrupa las líneas nuevas de «Pedidos» por N° pedido × proveedor. Solo líneas en estado vacío o «Nuevo». */
function crearOrdenes() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return 0;
  try {
    const ss = hoja_(), sh = pfHoja_(ss), ped = ss.getSheetByName('Pedidos');
    const provs = pfProveedores_(), porMarca = {}; provs.forEach(p => p.marcas.forEach(m => { porMarca[m] = p; }));
    const ords = pfLeer_(sh);
    // órdenes «Falta proveedor» que ya tienen proveedor (agregaste la marca en «Vendemos por ti»)
    ords.filter(o => o['Estado'] === 'Falta proveedor').forEach(o => {
      const p = porMarca[claveM_(String(o['Marcas']).split(',')[0])]; if (!p) return;
      o['Clave'] = o['N° pedido'] + '|' + p.id;
      sh.getRange(o._fila, PF['ID proveedor'], 1, 3).setValues([[p.id, p.nombre, p.modo]]);
      sh.getRange(o._fila, PF['Clave']).setValue(o['Clave']);
      pfCambio_(sh, o, 'Por aprobar', 'proveedor asignado');
    });
    const ya = new Set(ords.map(o => String(o['Clave'])));
    const n = ped.getLastRow() - 1; if (n < 1) return 0;
    const cli = pfClientes_(ss), grupos = {};
    ped.getRange(2, 1, n, 14).getValues().forEach(r => {
      const num = String(r[1] || '').trim(), est = String(r[10] || '').trim();
      if (!num || (est && est !== 'Nuevo') || /anul|cancel|prueba|perdid/i.test(r[12])) return;
      const marca = String(r[13] || '').trim(), p = porMarca[claveM_(marca)];
      const pid = p ? p.id : 'SIN-PROVEEDOR', k = num + '|' + pid;
      if (ya.has(k)) return;
      const g = grupos[k] = grupos[k] || { k, num, fecha: aFecha_(r[0]), id: r[2], razon: r[3], zona: r[4], p, marcas: new Set(), det: [], total: 0 };
      g.marcas.add(marca || '(sin marca)');
      g.det.push(r[5] + ' × ' + r[7] + (r[6] ? ' · ' + r[6] : ''));
      g.total += Number(r[9]) || 0;
    });
    const ahora = new Date();
    const filas = Object.values(grupos).map(g => {
      const c = cli[g.id] || {}, est = g.p ? 'Por aprobar' : 'Falta proveedor';
      const notas = (g.id ? '' : '⚠️ Cliente no registrado. ') + (c.ruc ? '' : '⚠️ Falta RUC. ') + (c.dir ? '' : '⚠️ Falta dirección. ') +
        (g.p && !g.p.correo ? '⚠️ Falta correo del proveedor. ' : '');
      return ['OC-' + fmt_(ahora, 'yyyy') + '-' + ('000' + pfSeq_(sh)).slice(-4), g.fecha || ahora, g.num, g.id || '', g.razon || c.razon || '',
        c.ruc || '', c.dir || '', g.zona || c.zona || '', g.p ? g.p.id : '', g.p ? g.p.nombre : '⚠️ Sin proveedor: ' + [...g.marcas].join(', '),
        g.p ? g.p.modo : '', g.det.join('\n'), Math.round(g.total * 100) / 100, false, est, ahora, '', notas.trim(),
        g.k, [...g.marcas].join(', '), fmt_(ahora, 'dd/MM HH:mm') + ' Anotado → ' + est];
    });
    if (filas.length) {
      const f = sh.getLastRow() + 1, k = filas.length;
      sh.getRange(f, 1, k, PF_ENC.length).setValues(filas);
      sh.getRange(f, PF['Aprobar'], k, 1).insertCheckboxes();
      sh.getRange(f, PF['Estado'], k, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PF_ESTADOS, true).build());
      sh.getRange(f, PF['Fecha'], k, 1).setNumberFormat('dd/mm/yyyy hh:mm');
      sh.getRange(f, PF['Fecha estado'], k, 1).setNumberFormat('dd/mm/yyyy hh:mm');
      sh.getRange(f, PF['Detalle'], k, 1).setWrap(true);
    }
    return filas.length;
  } finally { lock.releaseLock(); }
}

// =====================================================================
//  2) Aprobación y cambios de estado (al editar la hoja)
// =====================================================================
function pfAlEditar(e) {
  const sh = e.range.getSheet(); if (sh.getName() !== PF_HOJA || e.range.getLastRow() < 2) return;
  const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
  const aprobar = c1 <= PF['Aprobar'] && c2 >= PF['Aprobar'], estado = c1 <= PF['Estado'] && c2 >= PF['Estado'];
  if (!aprobar && !estado) return;
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    for (let f = Math.max(2, e.range.getRow()); f <= e.range.getLastRow(); f++) {
      const o = pfFila_(sh, f); if (!o['N° orden']) continue;
      if (aprobar && o['Aprobar'] === true && o['Estado'] === 'Por aprobar') pfAprobar_(sh, o);
      else if (estado && !aprobar && PF_ESTADOS.indexOf(o['Estado']) >= 0) pfCambio_(sh, o, o['Estado'], 'manual');
    }
  } finally { lock.releaseLock(); }
}

function pfAprobar_(sh, o) {
  if (!o['ID proveedor']) { sh.getRange(o._fila, PF['Aprobar']).setValue(false); pfNota_(sh, o, '⚠️ Sin proveedor: agrega la marca en «Vendemos por ti».'); return; }
  pfCambio_(sh, o, 'Aprobado', 'aprobado por el Fundador');
  pfEnviar_(sh, o);
}

/** Cambia el estado: fecha, historial, «Pedidos» y aviso al cliente. */
function pfCambio_(sh, o, estado, origen) {
  const ahora = new Date();
  o['Historial'] = (o['Historial'] ? o['Historial'] + '\n' : '') + fmt_(ahora, 'dd/MM HH:mm') + ' ' + estado + (origen ? ' (' + origen + ')' : '');
  sh.getRange(o._fila, PF['Estado']).setValue(estado);
  sh.getRange(o._fila, PF['Fecha estado']).setValue(ahora);
  sh.getRange(o._fila, PF['Historial']).setValue(o['Historial']);
  o['Estado'] = estado; o['Fecha estado'] = ahora;
  pfSyncPedidos_(o, estado);
  if (PF_MSJ[estado]) pfAvisoCliente_(sh, o, estado);
}

function pfSyncPedidos_(o, estado) {
  const v = PF_A_PEDIDOS[estado]; if (!v || !o['ID proveedor']) return;
  const ped = hoja_().getSheetByName('Pedidos'), n = ped.getLastRow() - 1; if (n < 1) return;
  const marcas = new Set(String(o['Marcas']).split(',').map(claveM_));
  ped.getRange(2, 1, n, 14).getValues().forEach((r, i) => {
    if (String(r[1]).trim() === String(o['N° pedido']) && marcas.has(claveM_(r[13] || '(sin marca)')) && r[10] !== v) ped.getRange(i + 2, 11).setValue(v);
  });
}

// =====================================================================
//  3) Envío al proveedor (adaptadores por «Modo de pedido»)
// =====================================================================
function pfLineas_(o) {
  const ped = hoja_().getSheetByName('Pedidos'), n = ped.getLastRow() - 1; if (n < 1) return [];
  const marcas = new Set(String(o['Marcas']).split(',').map(claveM_));
  return ped.getRange(2, 1, n, 14).getValues()
    .filter(r => String(r[1]).trim() === String(o['N° pedido']) && marcas.has(claveM_(r[13] || '(sin marca)')))
    .map(r => ({ cod: r[5], prod: r[6], q: r[7], pu: r[8], tot: r[9] }));
}

function pfEnviar_(sh, o) {
  const p = pfProveedores_().filter(x => x.id === String(o['ID proveedor']))[0];
  if (!p) { pfNota_(sh, o, '⚠️ Proveedor no encontrado o inactivo en «Vendemos por ti».'); return false; }
  if (!/@/.test(p.correo)) { pfNota_(sh, o, '⚠️ Falta correo del proveedor en «Vendemos por ti»: se reintenta cada hora.'); return false; }
  const lineas = pfLineas_(o); if (!lineas.length) { pfNota_(sh, o, '⚠️ Sin líneas en «Pedidos» para esta orden.'); return false; }
  // precio del PROVEEDOR (el que él nos entrega): se quita nuestro margen si su «Modo de precio» es «Margen %»
  const red = n => Math.round(n * 100) / 100;
  let totalProv = 0;
  lineas.forEach(l => {
    if (l.pu !== '' && !isNaN(Number(l.pu))) { l.pu = red(Number(l.pu) / (1 + p.margen / 100)); l.tot = red(l.pu * (Number(l.q) || 0)); totalProv += l.tot; }
    else { l.pu = ''; l.tot = ''; }
  });
  totalProv = red(totalProv);
  let precios = true; try { precios = !/^no/i.test(String(cfgMap_(hoja_())['Precios en la orden al proveedor'] || 'Sí')); } catch (e) { /* */ }
  const td = 'style="border:1px solid #ccc;padding:4px 8px"';
  const tabla = '<table style="border-collapse:collapse"><tr><th ' + td + '>Código</th><th ' + td + '>Producto</th><th ' + td + '>Cantidad</th>' +
    (precios ? '<th ' + td + '>Su precio unit. con IGV</th><th ' + td + '>Subtotal con IGV</th>' : '') + '</tr>' +
    lineas.map(l => '<tr><td ' + td + '>' + l.cod + '</td><td ' + td + '>' + (l.prod || '') + '</td><td ' + td + '>' + l.q + '</td>' +
      (precios ? '<td ' + td + '>' + (l.pu === '' ? '' : 'S/ ' + l.pu) + '</td><td ' + td + '>' + (l.tot === '' ? '' : 'S/ ' + l.tot) + '</td>' : '') + '</tr>').join('') +
    (precios ? '<tr><td ' + td + ' colspan="4"><b>Total con IGV</b></td><td ' + td + '><b>S/ ' + totalProv + '</b></td></tr>' : '') + '</table>';
  const html = '<p>Estimados ' + p.nombre + ':</p><p>Les enviamos la orden <b>' + o['N° orden'] + '</b> (pedido ' + o['N° pedido'] + ') de Tecno Log IA. ' +
    'Por favor, <b>facturen y despachen directamente al cliente</b>:</p>' +
    '<p><b>Razón social:</b> ' + o['Razón social'] + '<br><b>RUC:</b> ' + (o['RUC'] || '—') + '<br><b>Dirección de entrega:</b> ' + (o['Dirección de entrega'] || '—') + '</p>' +
    tabla + '<p>Respondan este correo confirmando la aceptación y, luego, el N° de factura y de guía de despacho.</p>' +
    (p.modo === PF_MODOS[1] ? '<p>Incluyan, por favor, el cálculo de puntos / % por producto de esta orden.</p>' : '') +
    '<p>Gracias,<br>Tecno Log IA</p>';
  MailApp.sendEmail({ to: p.correo, replyTo: correo_(), subject: 'Orden ' + o['N° orden'] + ' · Tecno Log IA · ' + o['Razón social'], htmlBody: html, name: 'Tecno Log IA · Órdenes' });
  pfAviso_(sh, o, 'Proveedor ✉️ ' + fmt_(new Date(), 'dd/MM HH:mm'));
  pfCambio_(sh, o, p.modo === PF_MODOS[1] ? 'Cálculo de puntos pendiente' : 'Enviado al proveedor', p.modo);
  return true;
}

/** Marca en «Notas» las órdenes a las que el proveedor ya respondió (tú revisas y cambias el estado). */
function pfRespuestas_(sh, ords) {
  ords.filter(o => /^(Enviado al proveedor|Cálculo de puntos pendiente)$/.test(o['Estado']) && String(o['Notas']).indexOf('📩') < 0).forEach(o => {
    try {
      if (GmailApp.search('subject:"' + o['N° orden'] + '" -from:me newer_than:60d', 0, 1).length)
        pfNota_(sh, o, '📩 Respondió el proveedor ' + fmt_(new Date(), 'dd/MM') + ' (revisa el correo y cambia el estado).');
    } catch (e) { Logger.log('Gmail: ' + e.message); }
  });
}

// =====================================================================
//  4) Avisos al cliente (WhatsApp de plantilla en «Agente», tú lo envías)
// =====================================================================
const PF_MSJ = {
  'Aprobado': o => 'Hola, ' + o['Razón social'] + '. Le saluda Tecno Log IA. Confirmamos su pedido ' + o['N° pedido'] + ': ' +
    String(o['Detalle']).split('\n').join('; ') + '. La factura y el despacho le llegarán directamente del proveedor de la marca. Le avisaremos cuando salga. ¡Gracias por su compra!',
  'Despachado': o => 'Hola, ' + o['Razón social'] + '. Su pedido ' + o['N° pedido'] + ' ya fue despachado' +
    (o['Dirección de entrega'] ? ' a ' + o['Dirección de entrega'] : '') + '. Cualquier consulta, escríbanos por aquí.',
  'Entregado': o => 'Hola, ' + o['Razón social'] + '. Nos confirman la entrega de su pedido ' + o['N° pedido'] + '. ¿Llegó todo conforme? Su opinión nos ayuda a mejorar.',
  'Postventa': o => 'Hola, ' + o['Razón social'] + '. ¿Cómo va la venta de los productos de su pedido ' + o['N° pedido'] +
    '? Si necesita reponer, le preparamos su pedido con el stock disponible en el catálogo.',
};

function pfAvisoCliente_(sh, o, estado) {
  const ss = hoja_(), c = pfClientes_(ss)[o['ID cliente']] || {};
  if (!c.wa) { pfAviso_(sh, o, 'Cliente ' + estado + ': sin WhatsApp válido'); return; }
  const ag = agHoja_(ss, AG_HOJA, AG_ENC), f = ag.getLastRow() + 1;
  ag.getRange(f, 1, 1, 12).setValues([[new Date(), o['ID cliente'], o['Razón social'], c.wa, o['Zona'], 'Pedido ' + o['N° pedido'] + ' · ' + estado, '',
    PF_MSJ[estado](o), '', false, 'Listo', 'Aviso de pedido (plantilla)']]);
  ag.getRange(f, 9).setFormula('=IF(H' + f + '="","",HYPERLINK("https://wa.me/"&D' + f + '&"?text="&ENCODEURL(H' + f + '),"📲 Enviar"))');
  ag.getRange(f, 10).insertCheckboxes();
  ag.getRange(f, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  pfAviso_(sh, o, 'Cliente ' + estado + ' 📲 en «Agente» ' + fmt_(new Date(), 'dd/MM HH:mm'));
}

// =====================================================================
//  5) Corridas automáticas
// =====================================================================
/** Cada hora: crea órdenes nuevas, reintenta envíos sin correo y detecta respuestas de proveedores. */
function pedidosCadaHora() {
  crearOrdenes();
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    const sh = pfHoja_(hoja_()), ords = pfLeer_(sh);
    ords.filter(o => o['Estado'] === 'Aprobado').forEach(o => { try { pfEnviar_(sh, o); } catch (e) { pfNota_(sh, o, '⚠️ Envío: ' + e.message); } });
    pfRespuestas_(sh, ords);
  } finally { lock.releaseLock(); }
}

/** Lun-vie 8:10: postventa automática y resumen para nosotros (abiertas, atrasadas, por aprobar). */
function pedidosDiario(forzar) {
  if (forzar !== true && diaSemana_() > 5) return;
  crearOrdenes();
  const ss = hoja_(), sh = pfHoja_(ss), hoy = new Date();
  const dias = o => { const f = aFecha_(o['Fecha estado']); return f ? Math.floor((hoy - f) / 86400000) : 0; };
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  let ords;
  try {
    ords = pfLeer_(sh);
    ords.filter(o => o['Estado'] === 'Entregado' && dias(o) >= PF_DIAS_POSTVENTA).forEach(o => pfCambio_(sh, o, 'Postventa', 'automático'));
  } finally { lock.releaseLock(); }
  const abiertas = ords.filter(o => ['Postventa', 'Pagado/Comisión', 'Anulado'].indexOf(o['Estado']) < 0);
  if (!abiertas.length) return;
  const atrasadas = abiertas.filter(o => PF_ATRASO[o['Estado']] !== undefined && dias(o) >= PF_ATRASO[o['Estado']]);
  const porEstado = {}; abiertas.forEach(o => { porEstado[o['Estado']] = (porEstado[o['Estado']] || 0) + 1; });
  const url = 'https://docs.google.com/spreadsheets/d/' + ID_HOJA + '/edit#gid=' + sh.getSheetId();
  const li = o => '<li><b>' + o['N° orden'] + '</b> · ' + o['Razón social'] + ' · ' + o['Proveedor'] + ' · S/ ' + o['Total con IGV'] + ' · ' +
    o['Estado'] + ' (' + dias(o) + ' d)' + (o['Notas'] ? ' · <i>' + o['Notas'] + '</i>' : '') + '</li>';
  const sec = (t, a) => a.length ? '<h3>' + t + ' (' + a.length + ')</h3><ul>' + a.map(li).join('') + '</ul>' : '';
  const html = '<p><a href="' + url + '">Abrir «Órdenes»</a> · abiertas: ' + abiertas.length + ' · ' +
    Object.keys(porEstado).map(k => k + ' ' + porEstado[k]).join(' · ') + '</p>' +
    sec('Por aprobar (marca la casilla «Aprobar»)', abiertas.filter(o => o['Estado'] === 'Por aprobar')) +
    sec('Sin proveedor (agrega la marca en «Vendemos por ti»)', abiertas.filter(o => o['Estado'] === 'Falta proveedor')) +
    sec('Atrasadas', atrasadas.filter(o => ['Por aprobar', 'Falta proveedor'].indexOf(o['Estado']) < 0)) +
    sec('Con respuesta del proveedor', abiertas.filter(o => String(o['Notas']).indexOf('📩') >= 0 && /^(Enviado al proveedor|Cálculo de puntos pendiente)$/.test(o['Estado'])));
  MailApp.sendEmail({ to: correo_(), subject: 'Órdenes · ' + abiertas.length + ' abiertas, ' + atrasadas.length + ' atrasadas', htmlBody: html, name: 'Tecno Log IA · Órdenes' });
}
