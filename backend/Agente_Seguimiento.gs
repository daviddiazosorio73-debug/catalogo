/**
 * ETAPA 2 · Agente de seguimiento + reposición predictiva (proyecto «Motor de ventas»).
 * Archivo NUEVO: usa funciones de Motor_de_Ventas.gs (panelDatos, panelRegistrar, gemini_, stockMapa_…).
 *
 * Qué hace solo (lun-jue, 7:40 a. m., después de armar la lista del día):
 *  0) Ventas: anota sola en «Pedidos» las órdenes del catálogo web y las cotizaciones ganadas (todos los días).
 *  1) Recompra de NUESTROS clientes: con «Pedidos» calcula cuándo recompra cada cliente, qué y cuánto, y si
 *     está disponible en el stock publicado; si no, propone una alternativa con stock. Hoja «Reposición».
 *     Uso solo interno de venta: no se envía a proveedores ni influye en sus decisiones de stock
 *     (venden también directo y por otros canales; publicar en el marketplace es voluntario).
 *  2) Seguimiento: redacta con IA un WhatsApp personalizado para cada cliente de la lista del día
 *     (en recompra, ofrece sus productos habituales con stock). Resultado en la hoja «Agente».
 *  2b) Mapa de demanda: productos más pedidos vs stock publicado; oportunidades de abastecimiento propio (viernes).
 *  3) Te envía un correo con los mensajes listos (botón «Enviar» = abre WhatsApp con el texto) y las recompras.
 * Tú apruebas: revisas/editas el texto, tocas «Enviar» y marcas «Enviado ✔». Al marcarlo, el contacto
 * queda registrado en «Llamadas» (canal WhatsApp) y la ficha del cliente se actualiza sola.
 *
 * Instalar: ejecutar «instalarAgente» una vez. (Si vuelves a ejecutar «instalar» del Motor, que borra
 * todos los disparadores, vuelve a ejecutar «instalarAgente».)
 */

const AG_HOJA = 'Agente';
const AG_REPO = 'Reposición';
const AG_DIAS_HORIZONTE = 14; // reposición: compras previstas en los próximos 14 días
const AG_LIMITE_MS = 150000;  // se detiene a los 150 s y continúa sola (límite Apps Script: 6 min)
const AG_ENC = ['Fecha', 'ID cliente', 'Razón social', 'WhatsApp', 'Zona', 'Motivo', 'Puntaje', 'Mensaje IA (puedes editarlo)', 'Enviar', 'Enviado ✔', 'Estado', 'Nota'];
const AG_ENC_REPO = ['Calculado', 'ID cliente', 'Razón social', 'Zona', 'Última compra', 'Ciclo (días)', 'Próxima compra', 'Días que faltan', 'Código', 'Producto', 'Cantidad habitual', 'Stock publicado', 'Alternativa con stock', 'Alerta'];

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
  calcularReposicion();
  ScriptApp.newTrigger('agenteContinuar').timeBased().after(60000).create(); // primera corrida en ~1-2 min (fuera del editor)
  Logger.log('Primera corrida programada: en 1-2 min revisa la hoja «Agente» y tu correo.');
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
  try { importarVentas(); } catch (e) { Logger.log('Ventas: ' + e.message); } // todos los días
  try { mapaDemanda(); } catch (e) { Logger.log('Mapa: ' + e.message); }        // foto diaria; correo el viernes
  if (diaSemana_() > 4 && forzar !== true) return; // mensajes solo lun-jue
  agBorrarContinuar_();
  calcularReposicion();
  agRedactar_();
}

function agenteContinuar() { agBorrarContinuar_(); agRedactar_(); }

function agBorrarContinuar_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'agenteContinuar') ScriptApp.deleteTrigger(t); });
}

/**
 * 1) Escribe de una vez la lista del día en «Agente» (estado «Redactando…»).
 * 2) Redacta los mensajes pendientes; a los 150 s se detiene y continúa sola en 1 min (disparador).
 * 3) Cuando ya no queda ninguno pendiente, envía el correo.
 */
function agRedactar_() {
  const t0 = Date.now(), ss = hoja_(), sh = agHoja_(ss, AG_HOJA, AG_ENC);
  const log = m => Logger.log(Math.round((Date.now() - t0) / 1000) + ' s · ' + m);
  if (!clave_()) throw new Error('Falta GEMINI_API_KEY');
  const hoyK = fmt_(new Date(), 'yyyyMMdd');
  const deHoy = () => sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues()
    .map((r, i) => ({ r, f: i + 2 })).filter(x => x.r[0] instanceof Date && fmt_(x.r[0], 'yyyyMMdd') === hoyK);
  const ya = new Set(deHoy().map(x => String(x.r[1])));
  const cola = panelDatos().cola; log('lista del día: ' + cola.length);
  const datos = {}; cola.forEach(c => { datos[c.id] = c; });
  // sin WhatsApp a números marcados como equivocados ni a celdas sin celular válido
  const nuevos = cola.filter(c => agWa_(c.wa) && !/n[uú]mero correcto/i.test(c.motivo) && !ya.has(String(c.id)));
  if (nuevos.length) {
    const f = sh.getLastRow() + 1, n = nuevos.length;
    sh.getRange(f, 1, n, 12).setValues(nuevos.map(c => [new Date(), c.id, c.razon, agWa_(c.wa), c.zona, c.motivo, c.puntaje, '', '', false, 'Redactando…', '']));
    sh.getRange(f, 9, n, 1).setFormulas(nuevos.map((c, k) => { const x = f + k; return ['=IF(H' + x + '="","",HYPERLINK("https://wa.me/"&D' + x + '&"?text="&ENCODEURL(H' + x + '),"📲 Enviar"))']; }));
    sh.getRange(f, 10, n, 1).insertCheckboxes();
    sh.getRange(f, 1, n, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    SpreadsheetApp.flush(); log('filas nuevas: ' + n);
  }
  const repo = agRepoPorCliente_(ss); log('recompras leídas');
  agOfertas_(); log('ofertas leídas');
  const pend = deHoy().filter(x => x.r[10] === 'Redactando…' || (x.r[10] === 'Sin mensaje' && /^IA:/.test(String(x.r[11]))));
  const LOTE = 8;
  for (let k = 0; k < pend.length; k += LOTE) {
    if (Date.now() - t0 > AG_LIMITE_MS) {
      ScriptApp.newTrigger('agenteContinuar').timeBased().after(60000).create();
      log('pausa: ' + (pend.length - k) + ' pendientes, sigue en 1 min'); return;
    }
    const lote = pend.slice(k, k + LOTE).filter(x => {
      if (datos[x.r[1]]) return true;
      sh.getRange(x.f, 11).setValue('Fuera de la lista'); return false;
    });
    if (!lote.length) continue;
    if (k) Utilities.sleep(15000); // ritmo: evita el límite de consultas por minuto
    const res = agGeminiLote_(lote.map(x => agPrompt_(datos[x.r[1]], repo[x.r[1]] || [])), log);
    lote.forEach((x, n) => {
      const o = res[n];
      const msg = o && typeof o === 'object' ? agLimpiar_(o.whatsapp) : '';
      sh.getRange(x.f, 8).setValue(msg);
      sh.getRange(x.f, 11, 1, 2).setValues([[msg ? 'Por aprobar' : 'Sin mensaje', msg ? '' : 'IA: ' + String(o).slice(0, 150)]]);
    });
    SpreadsheetApp.flush(); log('lote ' + (k / LOTE + 1) + ': ' + lote.length + ' mensajes');
  }
  SpreadsheetApp.flush();
  agCorreo_(ss); log('correo enviado');
}

/**
 * Varias consultas a la vez (UrlFetchApp.fetchAll). Intentos en orden: lite «minimal» → lite sin thinking →
 * modelo de Config «minimal» → sin thinking. Solo reintenta las que fallaron. Devuelve objeto JSON o texto de error.
 */
function agGeminiLote_(prompts, log) {
  const principal = String(cfgMap_(hoja_())['Modelo IA'] || 'gemini-flash-latest');
  // lite «minimal» responde en 1-2 s; ante 429 (límite por minuto) se espera 30 s y se repite lite (2 veces).
  const LITE = 'gemini-flash-lite-latest', MIN = { thinkingLevel: 'minimal' };
  const pasos = [[LITE, MIN], [LITE, MIN, 30000], [LITE, MIN, 30000]];
  if (principal !== LITE) [MIN, { thinkingBudget: 0 }, null].forEach(tc => pasos.push([principal, tc]));
  const out = prompts.map(() => 'sin intento');
  let pend = prompts.map((_, i) => i);
  for (const [modelo, tc, espera] of pasos) {
    if (!pend.length) break;
    if (espera) {
      if (!pend.some(i => /\b(429|503)\b/.test(String(out[i])))) continue; // solo se espera si fue límite o saturación
      Utilities.sleep(espera);
    }
    const t = Date.now();
    const reqs = pend.map(i => {
      const gc = { temperature: 0.4, maxOutputTokens: 4096, responseMimeType: 'application/json' };
      if (tc) gc.thinkingConfig = tc;
      return { url: 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(modelo) + ':generateContent',
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': clave_() }, muteHttpExceptions: true,
        payload: JSON.stringify({ contents: [{ role: 'user', parts: [{ text: prompts[i] }] }], generationConfig: gc }) };
    });
    let resps;
    try { resps = UrlFetchApp.fetchAll(reqs); } catch (e) { pend.forEach(i => { out[i] = e.message; }); continue; }
    const quedan = [];
    resps.forEach((r, n) => {
      const i = pend[n], code = r.getResponseCode();
      try {
        if (code !== 200) throw new Error(modelo + ' ' + code + ': ' + r.getContentText().slice(0, 90));
        const c = (JSON.parse(r.getContentText()).candidates || [])[0];
        const tx = c && c.content ? (c.content.parts || []).filter(p => !p.thought).map(p => p.text || '').join('') : '';
        if (!tx) throw new Error('sin respuesta' + (c && c.finishReason ? ' (' + c.finishReason + ')' : ''));
        out[i] = JSON.parse(tx.slice(tx.indexOf('{'), tx.lastIndexOf('}') + 1));
      } catch (e) { out[i] = e.message; quedan.push(i); }
    });
    if (log) log('IA ' + modelo + ' ' + (tc ? JSON.stringify(tc) : 'normal') + ': ' + (pend.length - quedan.length) + '/' + pend.length + ' OK en ' + Math.round((Date.now() - t) / 1000) + ' s' + (quedan.length ? ' · ' + String(out[quedan[0]]).slice(0, 80) : ''));
    pend = quedan;
  }
  return out;
}

/** Una sola consulta (usa el lote). */
function agGemini_(prompt) {
  const o = agGeminiLote_([prompt], m => Logger.log(m))[0];
  if (o && typeof o === 'object') return o;
  throw new Error(String(o));
}

/** 9 dígitos que empiezan en 9 → 51 + número (formato wa.me). */
function agWa_(n) {
  // toma el PRIMER celular válido (hay celdas con dos números juntos)
  const m = String(n || '').replace(/\D/g, '').match(/^(?:51)?(9\d{8})/);
  return m ? '51' + m[1] : '';
}

function agMensajeIA_(c, habituales) { return agLimpiar_(agGemini_(agPrompt_(c, habituales)).whatsapp); }

/** Pone el enlace correcto del catálogo (la IA a veces lo escribe mal) y recorta. */
function agLimpiar_(t) {
  let m = String(t || '').trim().replace(/\{CATALOGO\}/g, CATALOGO_URL);
  m = m.replace(/https?:\/\/\S*catalogo\/?/gi, CATALOGO_URL); // cualquier variante → la URL real
  return m.slice(0, 500);
}

function agPrompt_(c, habituales) {
  const datos = {
    negocio: c.razon, contacto: c.contacto || '', zona: c.zona, etapa: c.etapa, motivo_de_hoy: c.motivo, intento: c.intento,
    lineas_de_interes: c.lineas, proxima_accion: c.accion, historial: c.historial, compras: c.pedidos, catalogo_web: c.web, recompra: c.recompra,
    productos_que_suele_comprar_con_stock: habituales.filter(h => h.disp >= h.cant).map(h => ({ producto: h.producto || h.codigo, cantidad_habitual: h.cant })),
    alternativas_con_stock: habituales.filter(h => h.disp < h.cant && h.alt).map(h => h.alt),
  };
  const prompt = 'Eres el mejor asesor de ventas B2B del Perú. Escribes por WhatsApp a nombre de David Díaz, de Tecno Log IA ' +
    '(multimarca: Oster, cocina, frío, panadería, etc.), que vende SOLO a distribuidores y mayoristas. Datos del cliente:\n' + JSON.stringify(datos) +
    '\nOFERTAS VIGENTES: ' + JSON.stringify(agOfertas_()) +
    '\nReglas: no inventes precios, compras, stock ni datos que no estén arriba. Si el motivo es recompra, ofrece primero sus productos habituales con stock y, si alguno no hay, su alternativa con stock; nunca ofrezcas algo sin stock. ' +
    'Si es reintento (no contestó), sé breve y propone hablar por aquí. Para el enlace del catálogo escribe exactamente {CATALOGO} (yo lo reemplazo). ' +
    'No afirmes nada que no esté en los datos: no digas que alguien te dio el número, no inventes rubros, conversaciones ni números equivocados; ' +
    'si el motivo es «Agendada: …», úsalo tal cual. ' +
    'Máx. 350 caracteres, cordial, en español de Perú, termina con una pregunta concreta y firma «David Díaz · Tecno Log IA».' +
    '\nResponde en JSON: {"whatsapp":"..."}';
  return prompt;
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
  // alternativas: misma categoría del catálogo, con stock publicado
  let cat = []; try { cat = panelProductos(); } catch (e) { /* */ }
  const porCod = {}; cat.forEach(x => { porCod[claveM_(x.c)] = x; });
  const alt = (cod, cant) => {
    const b = porCod[claveM_(cod)]; if (!b || !b.k) return '';
    const o = cat.filter(x => x.k === b.k && x.c !== b.c && x.s != null && x.s >= cant).slice(0, 2);
    return o.map(x => x.c + ' ' + x.n).join(' / ');
  };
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
      const disp = s ? s.disp : '', hay = s && disp >= cant;
      const a = hay ? '' : alt(q.codigo, cant);
      let alerta = faltan < 0 ? '🔴 Recompra vencida' : faltan <= AG_DIAS_HORIZONTE ? '🟡 Recompra en ' + faltan + ' días' : '🟢 Al día';
      if (faltan <= AG_DIAS_HORIZONTE) alerta += hay ? ' · ✅ ofrecer' : a ? ' · 🔁 ofrecer alternativa' : ' · ⏸ sin stock publicado: no ofrecer aún';
      filas.push([ahora, id, ic.razon || '', ic.zona || '', new Date(ult), ciclo + (u.length < 2 ? ' (estimado)' : ''), new Date(prox), faltan,
        q.codigo, q.producto, cant, disp, a, alerta]);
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
    (m[r[1]] = m[r[1]] || []).push({ codigo: r[8], producto: r[9], cant: Number(r[10]) || 1, disp: Number(r[11]) || 0, alt: String(r[12] || '') });
  });
  return m;
}

/** Resumen para el correo: oportunidades de recompra de nuestros clientes (uso interno de venta). */
function agResumenRepo_(ss) {
  const sh = ss.getSheetByName(AG_REPO);
  if (!sh || sh.getLastRow() < 2) return '<h3>Recompras</h3><p>Aún no hay ventas anotadas en «Pedidos».</p>';
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, AG_ENC_REPO.length).getValues().filter(r => r[1] && Number(r[7]) <= AG_DIAS_HORIZONTE);
  const cli = new Set(v.map(r => r[1]));
  const n = t => v.filter(r => String(r[13]).indexOf(t) >= 0).length;
  return '<h3>Recompras · próximos ' + AG_DIAS_HORIZONTE + ' días</h3><p>' + cli.size + ' cliente(s) · ' + n('✅') + ' producto(s) para ofrecer · ' +
    n('🔁') + ' con alternativa · ' + n('⏸') + ' sin stock publicado (no se ofrecen).</p><p style="color:#666">Detalle en la hoja «' + AG_REPO + '». Uso interno: no se comparte con proveedores.</p>';
}

// =====================================================================
//  Ventas: anotación automática en «Pedidos» (CRM)
// =====================================================================
/**
 * Copia a «Pedidos» las órdenes del catálogo web (base maestra «Pedidos») y las cotizaciones con estado
 * ganada / vendida / aceptada. No duplica (usa el N° de orden o cotización). Omite estados de prueba o anulados.
 * Precio por línea = precio del catálogo (distribuidor si existe); el total real de la orden queda en Notas.
 */
function importarVentas() {
  const ss = hoja_(), ped = ss.getSheetByName('Pedidos'), b = base_();
  const ya = new Set(ped.getLastRow() > 1 ? ped.getRange(2, 2, ped.getLastRow() - 1, 1).getValues().flat().map(String) : []);
  const cl = ss.getSheetByName('Clientes'), C = colsClientes_(cl);
  const porRuc = {}, zonaDe = {};
  cl.getRange(2, 1, cl.getLastRow() - 1, cl.getLastColumn()).getValues().forEach(r => {
    if (!r[0]) return; zonaDe[r[0]] = r[C.zona - 1];
    const k = String(r[C.ruc - 1]).replace(/\D/g, ''); if (k) porRuc[k] = r[0];
  });
  let cat = []; try { cat = panelProductos(); } catch (e) { /* */ }
  const pc = {}; cat.forEach(x => { pc[claveM_(x.c)] = x; });
  const fuera = s => /prueba|test|anul|cancel|rechaz|perdid/i.test(String(s));
  const nuevas = [], activos = new Set();
  const agregar = (num, fecha, ruc, razon, items, totalDoc, canal, notaDoc) => {
    let id = porRuc[String(ruc).replace(/\D/g, '')] || ((String(notaDoc).match(/C-\d{4,}/) || [])[0] || '');
    String(items).split('|').forEach(x => {
      const m = x.match(/(.+?)\s*×\s*(\d+)/); if (!m) return;
      const cod = m[1].trim(), q = +m[2], p = pc[claveM_(cod)];
      const pu = p ? (p.d > 0 ? p.d : p.p) : '';
      nuevas.push([fecha || new Date(), num, id, razon, zonaDe[id] || '', cod, p ? p.n : '', q, pu, pu === '' ? '' : Math.round(pu * q * 100) / 100,
        'Nuevo', canal, 'Anotado por el agente · total del documento: ' + totalDoc + (id ? '' : ' · ⚠️ cliente no registrado'), p ? p.m : '']);
    });
    if (id) activos.add(id);
  };
  try {
    const o = b.getSheetByName('Pedidos');
    if (o.getLastRow() > 1) o.getRange(2, 1, o.getLastRow() - 1, 14).getValues().forEach(r => {
      if (!r[0] || ya.has(String(r[0])) || fuera(r[12]) || fuera(r[13])) return;
      agregar(String(r[0]), aFecha_(r[1]), r[3], r[2], r[8], r[9], 'Catálogo web', r[13]);
    });
  } catch (e) { Logger.log('Órdenes web: ' + e.message); }
  try {
    const q = b.getSheetByName('Cotizaciones');
    if (q.getLastRow() > 1) q.getRange(2, 1, q.getLastRow() - 1, 10).getValues().forEach(r => {
      if (!r[1] || ya.has(String(r[1])) || !/ganad|vendid|aceptad/i.test(String(r[7]))) return;
      agregar(String(r[1]), aFecha_(r[0]), r[3], r[4], r[5], 'S/ ' + r[6], 'Cotización ' + r[2], r[9]);
    });
  } catch (e) { Logger.log('Cotizaciones: ' + e.message); }
  if (nuevas.length) {
    const f = ped.getLastRow() + 1;
    ped.getRange(f, 1, nuevas.length, 14).setValues(nuevas);
    ped.getRange(f, 1, nuevas.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    activos.forEach(id => marcarClienteActivo_(ss, id));
  }
  Logger.log('Ventas anotadas: ' + nuevas.length + ' línea(s)');
  return nuevas.length;
}

// =====================================================================
//  Mapa de demanda + oportunidades de abastecimiento PROPIO (uso interno)
// =====================================================================
/**
 * Hoja «Mapa de demanda» (CRM): productos más pedidos (90 días) vs stock publicado por TODOS los proveedores.
 * Guarda una foto diaria del stock («Historial stock») para ver caídas. Si un producto con demanda se queda
 * sin cobertura, sugiere una acción PROPIA: compra propia para venta directa, nuevo proveedor o productor directo.
 * No se comunica a los proveedores. Tú decides; el agente no compra nada.
 * Correo: viernes (revisión semanal).
 */
const AG_MAPA = 'Mapa de demanda', AG_HIST = 'Historial stock', AG_DIAS_DEM = 90;
const AG_ENC_MAPA = ['Calculado', 'Código', 'Producto', 'Categoría', 'Marca', 'Vendido 90 d (unid.)', 'Cotizado 90 d', 'En carritos 90 d', 'Clientes',
  'Zonas', 'Stock publicado', 'Proveedores con stock', 'Stock hace 7 d', 'Variación 7 d', 'Cobertura (meses)', 'Acción sugerida'];

function mapaDemanda(forzarCorreo) {
  const ss = hoja_(), b = base_(), DIA = 864e5, lim = Date.now() - AG_DIAS_DEM * DIA;
  const d = {}; // clave → acumulado
  const add = (cod, campo, q, id, zona) => {
    cod = String(cod || '').replace(/^'/, '').trim(); if (!cod || !(q > 0)) return;
    const k = claveM_(cod), x = d[k] = d[k] || { cod, v: 0, c: 0, w: 0, cli: new Set(), zon: new Set() };
    x[campo] += q; if (id) x.cli.add(id); if (zona) x.zon.add(zona);
  };
  const items = (s, f) => String(s).split('|').forEach(t => { const m = t.match(/(.+?)\s*×\s*(\d+)/); if (m) f(m[1], +m[2]); });
  const p = ss.getSheetByName('Pedidos');
  if (p.getLastRow() > 1) p.getRange(2, 1, p.getLastRow() - 1, 14).getValues().forEach(r => {
    const f = aFecha_(r[0]); if (!f || f < lim || /anul|cancel|prueba/i.test(String(r[10]))) return;
    add(r[5] || r[6], 'v', Number(r[7]) || 1, r[2], r[4]);
  });
  try { const q = b.getSheetByName('Cotizaciones'); if (q.getLastRow() > 1) q.getRange(2, 1, q.getLastRow() - 1, 8).getValues().forEach(r => {
    const f = aFecha_(r[0]); if (!f || f < lim || /ganad|vendid|aceptad/i.test(String(r[7]))) return; // las ganadas ya cuentan como venta
    items(r[5], (c, n) => add(c, 'c', n, String(r[3]), ''));
  }); } catch (e) { /* */ }
  try { const c = b.getSheetByName('Carritos'); if (c && c.getLastRow() > 1) c.getRange(2, 1, c.getLastRow() - 1, 8).getValues().forEach(r => {
    const f = aFecha_(r[0]); if (!f || f < lim || r[7] === 'Convertido') return;
    items(r[5], (cc, n) => add(cc, 'w', n, String(r[2]), ''));
  }); } catch (e) { /* */ }
  // stock publicado por todos los proveedores: total y N° de proveedores con stock
  const st = {}, sh = b.getSheetByName('Stock');
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
    const k = claveM_(r[4] || r[3]); if (!k) return;
    const x = st[k] = st[k] || { t: 0, prov: new Set() }; const n = Number(r[5]) || 0;
    x.t += n; if (n > 0) x.prov.add(String(r[0]));
  });
  // foto diaria del stock (solo productos con demanda) y valor de hace 7 días
  const hist = agHoja_(ss, AG_HIST, ['Fecha', 'Clave', 'Stock publicado', 'Proveedores con stock']);
  const hoyK = fmt_(new Date(), 'yyyyMMdd'), hace7 = fmt_(new Date(Date.now() - 7 * DIA), 'yyyyMMdd');
  const hv = hist.getLastRow() > 1 ? hist.getRange(2, 1, hist.getLastRow() - 1, 4).getValues() : [];
  const ant = {}; let fotoHoy = false;
  hv.forEach(r => { const f = r[0] instanceof Date ? fmt_(r[0], 'yyyyMMdd') : ''; if (f === hoyK) fotoHoy = true; if (f && f <= hace7) ant[r[1]] = r[2]; });
  const claves = Object.keys(d);
  if (!fotoHoy && claves.length) {
    const quedan = hv.filter(r => r[0] instanceof Date && r[0].getTime() > Date.now() - 60 * DIA);
    const nuevas = claves.map(k => [new Date(), k, st[k] ? st[k].t : 0, st[k] ? st[k].prov.size : 0]);
    if (hv.length) hist.getRange(2, 1, hv.length, 4).clearContent();
    const todo = quedan.concat(nuevas); hist.getRange(2, 1, todo.length, 4).setValues(todo);
  }
  let cat = []; try { cat = panelProductos(); } catch (e) { /* */ }
  const pc = {}; cat.forEach(x => { pc[claveM_(x.c)] = x; });
  const filas = claves.map(k => {
    const x = d[k], s = st[k] || { t: 0, prov: new Set() }, info = pc[k] || {};
    const mes = (x.v + 0.3 * x.c) / (AG_DIAS_DEM / 30); // demanda mensual estimada (ventas + 30 % de lo cotizado)
    const cob = mes > 0 ? Math.round(s.t / mes * 10) / 10 : '';
    const a7 = ant[k], vari = a7 > 0 ? Math.round((s.t - a7) / a7 * 100) + ' %' : '';
    let acc = '🟢 Cubierto';
    if (x.v > 0 && cob !== '' && cob < 1) {
      acc = s.prov.size === 0 ? '🔴 Sin oferta: buscar nuevo proveedor o productor directo'
        : s.prov.size === 1 ? '🟠 Un solo proveedor: buscar segundo proveedor o evaluar compra propia'
        : '🟡 Oferta corta en varios proveedores: evaluar compra propia para venta directa';
    } else if (!x.v && x.c + x.w > 0 && !s.t) acc = '🔵 Demanda sin oferta (cotizado/carrito): buscar proveedor';
    if (a7 > 0 && (s.t - a7) / a7 <= -0.5 && acc.charAt(0) === '🟢') acc = '🟡 Stock cayó ≥50 % en 7 días: vigilar';
    return [new Date(), x.cod, info.n || '', info.k || '', info.m || '', x.v, x.c, x.w, x.cli.size, [...x.zon].join(', '),
      s.t, s.prov.size, a7 == null ? '' : a7, vari, cob, acc];
  }).sort((a, b) => (b[5] + 0.3 * b[6] + 0.1 * b[7]) - (a[5] + 0.3 * a[6] + 0.1 * a[7]));
  const m = agHoja_(ss, AG_MAPA, AG_ENC_MAPA);
  if (m.getLastRow() > 1) m.getRange(2, 1, m.getLastRow() - 1, AG_ENC_MAPA.length).clearContent();
  if (filas.length) m.getRange(2, 1, filas.length, AG_ENC_MAPA.length).setValues(filas);
  if (diaSemana_() === 5 || forzarCorreo === true) {
    const op = filas.filter(r => !/^🟢/.test(r[15]));
    const html = '<div style="font-family:Arial;font-size:14px"><h2 style="color:#002172">Mapa de demanda · oportunidades propias</h2>' +
      '<p>' + filas.length + ' producto(s) con demanda en ' + AG_DIAS_DEM + ' días · <b>' + op.length + '</b> con oportunidad.</p>' +
      '<h3>Top 10 más pedidos</h3><ol>' + filas.slice(0, 10).map(r => '<li><b>' + r[1] + '</b> ' + r[2] + ' · vendido ' + r[5] + ' · cotizado ' + r[6] + ' · stock ' + r[10] + ' (' + r[11] + ' prov.)</li>').join('') + '</ol>' +
      (op.length ? '<h3>Oportunidades</h3><ul>' + op.map(r => '<li><b>' + r[1] + '</b> ' + r[2] + ' · ' + r[15] + ' · cobertura ' + (r[14] === '' ? '—' : r[14] + ' meses') + '</li>').join('') + '</ul>' : '') +
      '<p style="color:#666">Uso interno: no se comparte con proveedores. Detalle en la hoja «' + AG_MAPA + '».</p></div>';
    MailApp.sendEmail({ to: correo_(), subject: 'Mapa de demanda · ' + op.length + ' oportunidad(es)', htmlBody: html, name: 'Tecno Log IA · Agente' });
  }
  return filas.length;
}

/** Ofertas del catálogo (caché 1 h). Sin llamar a la web app: si la base maestra falla, sin ofertas. */
function agOfertas_() {
  const cache = CacheService.getScriptCache(), c = cache.get('ag_ofertas');
  if (c) return JSON.parse(c);
  let o = [];
  try {
    const sh = base_().getSheetByName('Productos');
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(x => String(x).trim());
    const i = n => h.findIndex(x => x.indexOf(n) === 0);
    const iN = i('Producto'), iM = i('Marca'), iO = i('Oferta'), iE = i('Estado'), iP = i('PVP'), iD = i('Precio distribuidor');
    if (iO >= 0) o = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues()
      .filter(r => r[iO] && r[iE] !== 'Oculto' && r[iE] !== 'Agotado').slice(0, 25)
      .map(r => r[iN] + ' (' + (r[iM] || '') + ', S/ ' + (iD >= 0 && Number(r[iD]) > 0 ? r[iD] + ' precio distribuidor' : r[iP]) + ', oferta ' + r[iO] + ')');
  } catch (e) { Logger.log('ofertas: ' + e.message); }
  cache.put('ag_ofertas', JSON.stringify(o), 3600);
  return o;
}

/** Diagnóstico: mide cada paso con UN cliente (ejecutar desde el editor). */
function probarAgente() {
  const t = Date.now(), L = m => Logger.log(Math.round((Date.now() - t) / 1000) + ' s · ' + m);
  const c = panelDatos().cola[0]; L('panelDatos OK · ' + (c ? c.id : 'sin cola'));
  CacheService.getScriptCache().remove('ag_ofertas');
  L('ofertas: ' + agOfertas_().length);
  L('IA simple: ' + JSON.stringify(agGemini_('Responde en JSON: {"ok":"IA conectada"}')));
  if (c) L('mensaje: ' + agMensajeIA_(c, []));
}
