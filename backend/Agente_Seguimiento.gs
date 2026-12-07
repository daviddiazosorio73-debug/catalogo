/**
 * ETAPA 2 · Agente de seguimiento + reposición predictiva (proyecto «Motor de ventas»).
 * Archivo NUEVO: usa funciones de Motor_de_Ventas.gs (panelDatos, panelRegistrar, gemini_, stockMapa_…).
 *
 * Qué hace solo (lun-jue, 7:40 a. m., después de armar la lista del día):
 *  1) Reposición: con la hoja «Pedidos» calcula cuándo recompra cada cliente, qué productos y cuántos,
 *     y si hay stock del proveedor. Resultado en la hoja «Reposición».
 *  2) Seguimiento: redacta con IA un WhatsApp personalizado para cada cliente de la lista del día
 *     (en recompra, ofrece sus productos habituales con stock). Resultado en la hoja «Agente».
 *  3) Te envía un correo con los mensajes listos (botón «Enviar» = abre WhatsApp con el texto).
 * Tú apruebas: revisas/editas el texto, tocas «Enviar» y marcas «Enviado ✔». Al marcarlo, el contacto
 * queda registrado en «Llamadas» (canal WhatsApp) y la ficha del cliente se actualiza sola.
 *
 * Instalar: ejecutar «instalarAgente» una vez. (Si vuelves a ejecutar «instalar» del Motor, que borra
 * todos los disparadores, vuelve a ejecutar «instalarAgente».)
 */

const AG_HOJA = 'Agente';
const AG_REPO = 'Reposición';
const AG_DIAS_HORIZONTE = 14; // reposición: compras previstas en los próximos 14 días
const AG_LIMITE_MS = 270000;  // margen bajo el límite de 6 min de Apps Script
const AG_ENC = ['Fecha', 'ID cliente', 'Razón social', 'WhatsApp', 'Zona', 'Motivo', 'Puntaje', 'Mensaje IA (puedes editarlo)', 'Enviar', 'Enviado ✔', 'Estado', 'Nota'];
const AG_ENC_REPO = ['Calculado', 'ID cliente', 'Razón social', 'Zona', 'Última compra', 'Ciclo (días)', 'Próxima compra', 'Días que faltan', 'Código', 'Producto', 'Cantidad habitual', 'Stock disponible', 'Proveedor', 'Alerta'];

// =====================================================================
//  Instalación
// =====================================================================
function instalarAgente() {
  const ss = hoja_();
  agHoja_(ss, AG_HOJA, AG_ENC);
  agHoja_(ss, AG_REPO, AG_ENC_REPO);
  const mios = ['agenteDiario', 'agenteContinuar', 'agenteAlEditar'];
  ScriptApp.getProjectTriggers().forEach(t => { if (mios.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('agenteDiario').timeBased().everyDays(1).atHour(7).nearMinute(40).inTimezone(ZONA).create();
  ScriptApp.newTrigger('agenteAlEditar').forSpreadsheet(ID_HOJA).onEdit().create();
  Logger.log('Agente instalado: lun-jue 7:40 a. m. · IA: ' + (clave_() ? 'con clave' : 'FALTA GEMINI_API_KEY'));
  agenteDiario(true); // primera corrida de prueba (hoy)
}

function agHoja_(ss, nombre, enc) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (String(sh.getRange(1, 1).getValue()) !== enc[0]) {
    sh.getRange(1, 1, 1, enc.length).setValues([enc]).setFontWeight('bold').setBackground('#002172').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  if (nombre === AG_HOJA) { sh.setColumnWidth(8, 420); sh.getRange('H:H').setWrap(true); }
  return sh;
}

// =====================================================================
//  Corrida diaria
// =====================================================================
function agenteDiario(forzar) {
  if (diaSemana_() > 4 && forzar !== true) return; // solo lun-jue
  agBorrarContinuar_();
  calcularReposicion();
  agRedactar_();
}

function agenteContinuar() { agBorrarContinuar_(); agRedactar_(); }

function agBorrarContinuar_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'agenteContinuar') ScriptApp.deleteTrigger(t); });
}

/** Redacta los mensajes de la lista del día que aún no estén en «Agente». Si se acaba el tiempo, sigue en 1 min. */
function agRedactar_() {
  const t0 = Date.now(), ss = hoja_(), sh = agHoja_(ss, AG_HOJA, AG_ENC);
  if (!clave_()) throw new Error('Falta GEMINI_API_KEY');
  const hoyK = fmt_(new Date(), 'yyyyMMdd');
  const ya = new Set();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
    if (r[0] instanceof Date && fmt_(r[0], 'yyyyMMdd') === hoyK) ya.add(String(r[1]));
  });
  const cola = panelDatos().cola.filter(c => c.wa && !ya.has(String(c.id)));
  const repo = agRepoPorCliente_(ss);
  let hechos = 0;
  for (const c of cola) {
    if (Date.now() - t0 > AG_LIMITE_MS) {
      ScriptApp.newTrigger('agenteContinuar').timeBased().after(60000).create();
      return;
    }
    let msg = '', nota = '';
    try { msg = agMensajeIA_(c, repo[c.id] || []); }
    catch (e) { nota = 'IA: ' + e.message; }
    const f = sh.getLastRow() + 1;
    sh.getRange(f, 1, 1, 12).setValues([[new Date(), c.id, c.razon, agWa_(c.wa), c.zona, c.motivo, c.puntaje, msg, '', false, msg ? 'Por aprobar' : 'Sin mensaje', nota]]);
    sh.getRange(f, 9).setFormula('=IF(H' + f + '="","",HYPERLINK("https://wa.me/"&D' + f + '&"?text="&ENCODEURL(H' + f + '),"📲 Enviar"))');
    sh.getRange(f, 10).insertCheckboxes();
    sh.getRange(f, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    hechos++;
  }
  SpreadsheetApp.flush();
  agCorreo_(ss);
}

/** 9 dígitos que empiezan en 9 → 51 + número (formato wa.me). */
function agWa_(n) {
  const d = String(n || '').replace(/\D/g, '');
  return /^9\d{8}$/.test(d) ? '51' + d : d;
}

function agMensajeIA_(c, habituales) {
  const datos = {
    negocio: c.razon, contacto: c.contacto || '', zona: c.zona, etapa: c.etapa, motivo_de_hoy: c.motivo, intento: c.intento,
    lineas_de_interes: c.lineas, proxima_accion: c.accion, historial: c.historial, compras: c.pedidos, catalogo_web: c.web, recompra: c.recompra,
    productos_que_suele_comprar: habituales.map(h => ({ producto: h.producto || h.codigo, cantidad_habitual: h.cant, hay_stock: h.disp >= h.cant })),
  };
  const prompt = 'Eres el mejor asesor de ventas B2B del Perú. Escribes por WhatsApp a nombre de David Díaz, de Tecno Log IA ' +
    '(multimarca: Oster, cocina, frío, panadería, etc.), que vende SOLO a distribuidores y mayoristas. Datos del cliente:\n' + JSON.stringify(datos) +
    '\nOFERTAS VIGENTES: ' + JSON.stringify(ofertas_()) +
    '\nReglas: no inventes precios, compras, stock ni datos que no estén arriba. Si el motivo es recompra, ofrece primero sus productos habituales que tienen stock. ' +
    'Si es reintento (no contestó), sé breve y propone hablar por aquí. Menciona el catálogo digital ' + CATALOGO_URL + ' . ' +
    'Máx. 350 caracteres, cordial, en español de Perú, termina con una pregunta concreta y firma «David Díaz · Tecno Log IA».' +
    '\nResponde en JSON: {"whatsapp":"..."}';
  return String(gemini_(prompt, true).whatsapp || '').trim().slice(0, 500);
}

function agCorreo_(ss) {
  const sh = ss.getSheetByName(AG_HOJA), hoyK = fmt_(new Date(), 'yyyyMMdd');
  if (sh.getLastRow() < 2) return;
  const filas = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues()
    .filter(r => r[0] instanceof Date && fmt_(r[0], 'yyyyMMdd') === hoyK && r[7] && r[9] !== true);
  const td = 'style="padding:6px;border-bottom:1px solid #ddd;vertical-align:top"';
  const enlace = r => 'https://wa.me/' + r[3] + '?text=' + encodeURIComponent(r[7]);
  const html = '<div style="font-family:Arial;font-size:14px"><h2 style="color:#002172">Agente de seguimiento · ' + filas.length + ' mensajes listos</h2>' +
    '<p>Revisa cada texto, toca <b>Enviar</b> (abre WhatsApp con el mensaje) y luego marca <b>Enviado ✔</b> en la hoja «' + AG_HOJA + '» para que quede registrado.</p>' +
    '<table style="border-collapse:collapse">' + filas.map(r => '<tr><td ' + td + '><b>' + r[2] + '</b><br><span style="color:#666">' + r[4] + ' · ' + r[5] + '</span><br>' +
      String(r[7]).replace(/</g, '&lt;') + '</td><td ' + td + '><a href="' + enlace(r) + '" style="background:#25d366;color:#fff;padding:8px 12px;border-radius:8px;text-decoration:none">Enviar</a></td></tr>').join('') +
    '</table>' + agResumenRepo_(ss) + '</div>';
  MailApp.sendEmail({ to: correo_(), subject: 'Agente · ' + filas.length + ' WhatsApp listos para aprobar', htmlBody: html, name: 'Tecno Log IA · Agente' });
}

// =====================================================================
//  Aprobación: «Enviado ✔» → registra el contacto (canal WhatsApp)
// =====================================================================
function agenteAlEditar(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== AG_HOJA || e.range.getRow() < 2 || e.range.getColumn() !== 10) return;
  for (let f = e.range.getRow(); f <= e.range.getLastRow(); f++) {
    const r = sh.getRange(f, 1, 1, 12).getValues()[0];
    if (r[9] !== true || /^Enviado/.test(String(r[10])) || !r[1]) continue;
    try {
      panelRegistrar({ id: r[1], resultado: 'WhatsApp', canal: 'WhatsApp', comentario: 'Mensaje del agente IA: ' + String(r[7]).slice(0, 300) });
      sh.getRange(f, 11).setValue('Enviado ' + fmt_(new Date(), 'dd/MM HH:mm'));
    } catch (err) { sh.getRange(f, 12).setValue('Registro: ' + err.message); }
  }
}

// =====================================================================
//  Reposición predictiva
// =====================================================================
/** Lee «Pedidos»: por cliente → ciclo, próxima compra y productos habituales; cruza con el stock. */
function calcularReposicion() {
  const ss = hoja_(), sh = agHoja_(ss, AG_REPO, AG_ENC_REPO);
  const cfg = cfgMap_(ss), diasDef = Number(cfg['Días para recompra']) || 30;
  const cl = ss.getSheetByName('Clientes'), C = colsClientes_(cl);
  const info = {};
  cl.getRange(2, 1, cl.getLastRow() - 1, cl.getLastColumn()).getValues().forEach(r => {
    if (r[0]) info[r[0]] = { razon: r[C.razon - 1], zona: r[C.zona - 1], etapa: r[C.etapa - 1] };
  });
  const p = ss.getSheetByName('Pedidos'), porCli = {};
  if (p.getLastRow() > 1) p.getRange(2, 1, p.getLastRow() - 1, 14).getValues().forEach(r => {
    const f = aFecha_(r[0]); if (!r[2] || !f || /anul|cancel/i.test(String(r[10]))) return;
    const x = porCli[r[2]] = porCli[r[2]] || { fechas: [], prods: {} };
    x.fechas.push(dia0_(f).getTime());
    const cod = String(r[5] || r[6] || '').replace(/^'/, '').trim(); if (!cod) return;
    const k = claveM_(cod);
    const q = x.prods[k] = x.prods[k] || { codigo: cod, producto: String(r[6] || ''), veces: 0, cant: 0 };
    q.veces++; q.cant += Number(r[7]) || 1;
  });
  let st = {}; try { st = stockMapa_(); } catch (e) { /* sin acceso a Stock */ }
  const hoy = hoyCero_().getTime(), DIA = 864e5, ahora = new Date(), filas = [];
  Object.keys(porCli).forEach(id => {
    const x = porCli[id], u = [...new Set(x.fechas)].sort((a, b) => a - b);
    const ult = u[u.length - 1];
    const ciclo = u.length >= 2 ? Math.round((ult - u[0]) / DIA / (u.length - 1)) : diasDef;
    const prox = ult + ciclo * DIA, faltan = Math.round((prox - hoy) / DIA);
    const ic = info[id] || {};
    if (/inactivo|no interesado/i.test(String(ic.etapa || ''))) return;
    Object.values(x.prods).forEach(q => {
      const cant = Math.max(1, Math.round(q.cant / q.veces));
      const s = st[claveM_(q.codigo)];
      const disp = s ? s.disp : '';
      let alerta = faltan < 0 ? '🔴 Recompra vencida' : faltan <= AG_DIAS_HORIZONTE ? '🟡 Recompra en ' + faltan + ' días' : '🟢 Al día';
      if (faltan <= AG_DIAS_HORIZONTE) alerta += !s ? ' · ⚠️ sin dato de stock' : disp >= cant ? ' · ✅ hay stock' : ' · ❌ falta stock (pedir al proveedor)';
      filas.push([ahora, id, ic.razon || '', ic.zona || '', new Date(ult), ciclo + (u.length < 2 ? ' (estimado)' : ''), new Date(prox), faltan,
        q.codigo, q.producto, cant, disp, s ? s.prov : '', alerta]);
    });
  });
  filas.sort((a, b) => a[7] - b[7]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, AG_ENC_REPO.length).clearContent();
  if (filas.length) {
    sh.getRange(2, 1, filas.length, AG_ENC_REPO.length).setValues(filas);
    sh.getRange(2, 5, filas.length, 1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2, 7, filas.length, 1).setNumberFormat('dd/mm/yyyy');
  }
  return filas.length;
}

/** ID cliente → productos habituales con recompra en el horizonte (para el mensaje IA). */
function agRepoPorCliente_(ss) {
  const sh = ss.getSheetByName(AG_REPO), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, AG_ENC_REPO.length).getValues().forEach(r => {
    if (!r[1] || Number(r[7]) > AG_DIAS_HORIZONTE) return;
    (m[r[1]] = m[r[1]] || []).push({ codigo: r[8], producto: r[9], cant: Number(r[10]) || 1, disp: Number(r[11]) || 0 });
  });
  return m;
}

/** Resumen para el correo: unidades a pedir a cada proveedor para cubrir las recompras previstas. */
function agResumenRepo_(ss) {
  const sh = ss.getSheetByName(AG_REPO);
  if (!sh || sh.getLastRow() < 2) return '<h3>Reposición</h3><p>Sin datos aún: registra cada venta en «Pedidos» para que el agente prediga las recompras.</p>';
  const dem = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, AG_ENC_REPO.length).getValues().forEach(r => {
    if (!r[1] || Number(r[7]) > AG_DIAS_HORIZONTE) return;
    const k = claveM_(r[8]), d = dem[k] = dem[k] || { cod: r[8], prod: r[9], prov: r[12] || '—', pide: 0, disp: r[11] === '' ? null : Number(r[11]) };
    d.pide += Number(r[10]) || 0;
  });
  const falt = Object.values(dem).filter(d => d.disp === null || d.disp < d.pide);
  const n = Object.keys(dem).length;
  return '<h3>Reposición · próximos ' + AG_DIAS_HORIZONTE + ' días</h3><p>' + n + ' producto(s) con recompra prevista · <b>' + falt.length + '</b> sin stock suficiente.</p>' +
    (falt.length ? '<ul>' + falt.map(d => '<li><b>' + d.cod + '</b> ' + d.prod + ' · se necesitan ' + d.pide + ' · disponible ' + (d.disp === null ? 'sin dato' : d.disp) + ' · proveedor ' + d.prov + '</li>').join('') + '</ul>' : '') +
    '<p style="color:#666">Detalle en la hoja «' + AG_REPO + '».</p>';
}
