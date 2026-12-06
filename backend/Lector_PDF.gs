/**
 * Tecno Log IA · Lector de catálogos y stock en PDF con IA (Gemini)
 *
 * Va como archivo NUEVO en el proyecto Apps Script «API Catálogo» (usa BASE_MAESTRA, ZONA, GEMINI_API_KEY,
 * pvHoja_, pvLeer_, pvSet_, pvLog_, pvCarpeta_ y pvFilas_ de los otros archivos).
 *
 * Qué hace (cada hora, 7 a. m. – 8 p. m.):
 *  1. Correo: busca en Gmail los PDF que envió cada proveedor (su «Correo (CONFIDENCIAL)» de «Vendemos por ti»)
 *     en los últimos 14 días y los guarda en su carpeta de Drive. Marca el correo con la etiqueta «TLI-leido».
 *  2. Drive: lee los PDF nuevos de las carpetas «Catálogo» y «Stock» de cada proveedor
 *     (los que sube el portal, los del correo o los que arrastras tú a mano).
 *  3. Gemini extrae las filas y las escribe con la misma lógica del portal:
 *       catálogo → «Catálogo proveedores» (Por revisar / En catálogo / Aprobado)
 *       stock    → «Stock» (reemplaza solo el stock de ese proveedor)
 *     y deja constancia en «Cargas proveedores». Si la IA no saca filas, NO borra nada.
 *
 * Portal: al subir un PDF de catálogo o stock, el proveedor recibe «Recibido» al instante y se lee en segundo plano
 *   (accion «prov_pdf» → cola → procesarColaPDF, ~1 min); el resultado sale en «Últimos envíos».
 *
 * Instalación única: ejecutar `instalarLectorPDF` (pide permiso de Gmail y Drive). Los PDF y correos que ya existen
 * quedan como «ya leídos»: desde ahí solo se procesa lo nuevo.
 * Prueba sin escribir nada: poner un ID de PDF en PRUEBA_PDF_ID y ejecutar `probarLectorPDF` → ver registro.
 */
const LP_ETIQUETA = 'TLI-leido';
const LP_MAX_MB = 18;                       // límite de envío directo a Gemini (~20 MB)
const PRUEBA_PDF_ID = '1zvO_YG7R8szEpAnCAlk9MWl4vS3KaYbl'; // Catálogo Oster Navidad 2026 (prueba)                   // ← ID de un PDF de Drive para probar (opcional)

function instalarLectorPDF() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'leerPDFsProveedores').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('leerPDFsProveedores').timeBased().everyHours(1).create();
  if (!GmailApp.getUserLabelByName(LP_ETIQUETA)) GmailApp.createLabel(LP_ETIQUETA);
  const n = lpLineaBase_();
  Logger.log('Listo: lector de PDF cada hora. ' + n + ' PDF anteriores marcados como ya leídos (no se reprocesan). IA: ' + (lpClave_() ? 'con clave' : 'falta GEMINI_API_KEY'));
}

/** Al instalar: lo que ya existe (PDF en carpetas y correos) se marca como leído, para no pisar datos actuales con archivos viejos. */
function lpLineaBase_() {
  const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh), etq = GmailApp.getUserLabelByName(LP_ETIQUETA);
  let n = 0;
  t.filas.filter(p => p.ID && p.Proveedor && p.Carpeta).forEach(p => {
    ['Catálogo', 'Stock'].forEach(sub => { const it = pvCarpeta_(p, sub).getFilesByType(MimeType.PDF); while (it.hasNext()) { lpMarcar_(it.next().getId()); n++; } });
    const correo = String(p['Correo (CONFIDENCIAL)'] || '').trim();
    if (/@/.test(correo)) GmailApp.search('from:(' + correo + ') has:attachment filename:pdf -label:' + LP_ETIQUETA, 0, 100).forEach(h => h.addLabel(etq));
  });
  return n;
}

/** Disparador horario. */
function leerPDFsProveedores() {
  const h = Number(Utilities.formatDate(new Date(), ZONA, 'H'));
  if (h < 7 || h > 20) return;
  if (!lpClave_()) { Logger.log('Falta GEMINI_API_KEY'); return; }
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh);
    t.filas.filter(p => p.ID && p.Proveedor && /^(invitado|activo)$/i.test(String(p.Estado).trim())).forEach(p => {
      const x = { sh: sh, h: t.h, p: p };
      try { lpCorreo_(x); } catch (e) { pvLog_(p, 'Lector PDF', '', '', 'Error correo: ' + e.message); }
      ['Catálogo', 'Stock'].forEach(sub => {
        const it = pvCarpeta_(p, sub).getFilesByType(MimeType.PDF);
        while (it.hasNext()) {
          const f = it.next();
          if (lpLeido_(f.getId())) continue;
          lpMarcar_(f.getId());
          try { lpProcesar_(x, f, sub === 'Stock' ? 'stock' : ''); }
          catch (e) {
            pvLog_(p, 'Lector PDF', f.getUrl(), '', 'Error: ' + e.message);
            if (/saturado/.test(e.message)) releerPDF(f.getId());   // se reintenta la próxima hora
          }
        }
      });
    });
  } finally { lock.releaseLock(); }
}

/** PDF adjuntos del correo del proveedor → su carpeta (Catálogo o Stock según el nombre; la IA confirma). */
function lpCorreo_(x) {
  const correo = String(x.p['Correo (CONFIDENCIAL)'] || '').trim();
  if (!/@/.test(correo)) return;
  const etq = GmailApp.getUserLabelByName(LP_ETIQUETA) || GmailApp.createLabel(LP_ETIQUETA);
  const hilos = GmailApp.search('from:(' + correo + ') has:attachment filename:pdf newer_than:14d -label:' + LP_ETIQUETA, 0, 20);
  hilos.forEach(hi => {
    hi.getMessages().forEach(m => m.getAttachments().forEach(a => {
      if (!/pdf$/i.test(a.getName()) && a.getContentType() !== 'application/pdf') return;
      const sub = /stock|inventario|existencia|disponib/i.test(a.getName() + ' ' + m.getSubject()) ? 'Stock' : 'Catálogo';
      const f = pvCarpeta_(x.p, sub).createFile(a.copyBlob().setName(Utilities.formatDate(m.getDate(), ZONA, 'yyyyMMdd') + ' ' + a.getName()));
      pvLog_(x.p, 'Correo → ' + sub, f.getUrl(), '', a.getName());
    }));
    hi.addLabel(etq);
  });
}

/** Lee un PDF con Gemini y lo escribe con pvFilas_. tipo '' = lo decide la IA. */
function lpProcesar_(x, f, tipo) {
  const r = lpLeer_(f.getBlob(), x.p, tipo);
  const filas = r.filas || [];
  if (!filas.length) { pvLog_(x.p, 'Lector PDF', f.getUrl(), 0, 'La IA no encontró filas: no se cambió nada'); return { ok: false, error: 'No encontramos productos en el PDF. Revise que no sea una imagen escaneada o envíe Excel.' }; }
  const d = { tipo: r.tipo === 'stock' ? 'stock' : 'catalogo', filas: filas, moneda: r.moneda || 'PEN', igv: r.igv !== false, archivo: 'PDF · ' + f.getName() };
  const res = pvFilas_(x, d);
  pvLog_(x.p, 'Lector PDF', f.getUrl(), filas.length, (res.ok ? res.msg : 'Error: ' + res.error) + (r.nota ? ' · ' + r.nota : ''));
  return res;
}

/** Portal: el proveedor sube un PDF (catálogo o stock). Responde al instante y lo lee en segundo plano
 *  (procesarColaPDF, ~1 min); el resultado aparece en «Últimos envíos» del portal. accion prov_pdf. */
function lpPortal_(x, d) {
  let f; try { f = DriveApp.getFileById(String(d.id || '')); } catch (e) { return { ok: false, error: 'Archivo no encontrado' }; }
  const tipo = d.tipo === 'stock' ? 'stock' : 'catalogo', sub = tipo === 'stock' ? 'Stock' : 'Catálogo';
  const par = f.getParents(); if (!par.hasNext() || par.next().getId() !== pvCarpeta_(x.p, sub).getId()) return { ok: false, error: 'Archivo no válido' };
  if (lpLeido_(f.getId())) return { ok: true, msg: 'Ya procesado' };
  const props = PropertiesService.getScriptProperties();
  if (d.leer) {                                                   // 2.ª llamada del portal: leer ya (sin esperar al disparador)
    if (!props.getProperty('lpq_' + f.getId())) return { ok: true, msg: 'Ya procesado' };
    const lock = LockService.getScriptLock(); if (!lock.tryLock(10000)) return { ok: true, msg: 'En cola: lo verá en «Últimos envíos».' };
    try { props.deleteProperty('lpq_' + f.getId()); const r = lpUno_(x, f, tipo); return r && r.ok ? { ok: true, msg: 'PDF leído con IA: ' + r.msg } : (r || { ok: true, msg: 'En cola: lo verá en «Últimos envíos».' }); }
    finally { lock.releaseLock(); }
  }
  props.setProperty('lpq_' + f.getId(), JSON.stringify({ id: x.p.ID, tipo: tipo }));
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'procesarColaPDF'))
    ScriptApp.newTrigger('procesarColaPDF').timeBased().after(1000).create();
  pvLog_(x.p, 'PDF en cola', f.getUrl(), '', 'Se lee con IA en 1-2 minutos');
  return { ok: true, msg: 'PDF recibido. Leyéndolo con IA (unos 30-60 s); puede cerrar la página: el resultado queda en «Últimos envíos».' };
}

/** Disparador de un solo uso: lee los PDF en cola del portal. */
function procesarColaPDF() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'procesarColaPDF').forEach(t => ScriptApp.deleteTrigger(t));
  const lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) { ScriptApp.newTrigger('procesarColaPDF').timeBased().after(60000).create(); return; }
  const props = PropertiesService.getScriptProperties(), t0 = Date.now();
  try {
    const cola = Object.keys(props.getProperties()).filter(k => k.indexOf('lpq_') === 0);
    if (!cola.length) return;
    const sh = pvHoja_('Vendemos por ti', PV_COLS), t = pvLeer_(sh);
    for (const k of cola) {
      if (Date.now() - t0 > 240000) { ScriptApp.newTrigger('procesarColaPDF').timeBased().after(1000).create(); break; } // quedan más
      const q = JSON.parse(props.getProperty(k) || '{}'), fid = k.slice(4);
      props.deleteProperty(k);
      const p = t.filas.find(r => r.ID === q.id); if (!p || lpLeido_(fid)) continue;
      let f; try { f = DriveApp.getFileById(fid); } catch (e) { continue; }
      lpUno_({ sh: sh, h: t.h, p: p }, f, q.tipo);
    }
  } finally { lock.releaseLock(); }
}

/** Lee un PDF de la cola; si Gemini está saturado lo deja para la lectura horaria. */
function lpUno_(x, f, tipo) {
  if (lpLeido_(f.getId())) return { ok: true, msg: 'Ya procesado' };
  lpMarcar_(f.getId());
  try {
    const r = lpProcesar_(x, f, tipo === 'stock' ? 'stock' : '');
    if (r && !r.ok) pvLog_(x.p, 'Lector PDF', f.getUrl(), 0, r.error);
    return r;
  } catch (e) {
    pvLog_(x.p, 'Lector PDF', f.getUrl(), '', 'Error: ' + e.message);
    if (/saturado/.test(e.message)) { releerPDF(f.getId()); return { ok: true, msg: 'El lector IA está ocupado: lo procesamos en la próxima hora.' }; }
    return { ok: false, error: 'No pudimos leer el PDF (' + e.message.slice(0, 80) + '). Lo revisamos nosotros.' };
  }
}

/** Llama a Gemini con el PDF y devuelve {tipo, moneda, igv, nota, filas:[...]}. */
function lpLeer_(blob, p, tipo) {
  if (blob.getBytes().length > LP_MAX_MB * 1048576) throw new Error('PDF de más de ' + LP_MAX_MB + ' MB');
  const cfg = (() => { try { return config_(); } catch (e) { return {}; } })();
  const modelo = cfg.modelo || 'gemini-flash-latest';
  const prompt = 'Eres un extractor de datos para Tecno Log IA (Perú). El PDF es del proveedor «' + p.Proveedor + '»' +
    (p.Marcas ? ' (marcas: ' + p.Marcas + ')' : '') + '.\n' +
    (tipo === 'stock' ? 'Es un reporte de STOCK.\n' : 'Decide si es un CATÁLOGO/lista de precios ("catalogo") o un reporte de STOCK ("stock").\n') +
    'Reglas:\n- Extrae TODAS las filas de producto, sin omitir ninguna y sin inventar.\n' +
    '- modelo: código o modelo tal como aparece (ej. PB-120). Si no hay código, usa el nombre corto del producto.\n' +
    '- precio: solo el número del precio para el distribuidor/mayorista (sin símbolo). Si hay varios precios, el de distribuidor; si no está claro, el primero y explícalo en "nota".\n' +
    '- stock/disp: unidades disponibles como número; vacío si no figura.\n' +
    '- moneda: "USD" o "PEN" según el documento. igv: true si los precios incluyen IGV, false si dicen "+IGV" o "sin IGV".\n' +
    '- Campos que no figuran: cadena vacía. No calcules ni conviertas nada.';
  const cuerpo = {
    contents: [{ role: 'user', parts: [{ inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(blob.getBytes()) } }, { text: prompt }] }],
    generationConfig: {
      maxOutputTokens: 32768, responseMimeType: 'application/json',
      responseSchema: {
        type: 'OBJECT', required: ['tipo', 'filas'],
        properties: {
          tipo: { type: 'STRING', enum: ['catalogo', 'stock'] }, moneda: { type: 'STRING', enum: ['PEN', 'USD'] },
          igv: { type: 'BOOLEAN' }, nota: { type: 'STRING' },
          filas: { type: 'ARRAY', items: { type: 'OBJECT', required: ['modelo'], properties: {
            modelo: { type: 'STRING' }, descripcion: { type: 'STRING' }, marca: { type: 'STRING' }, categoria: { type: 'STRING' },
            precio: { type: 'STRING' }, stock: { type: 'STRING' }, disp: { type: 'STRING' } } } }
        }
      }
    }
  };
  // Gemini saturado (429/500/503): reintenta y cambia de modelo antes de rendirse
  // Razonamiento mínimo = lectura rápida (Apps Script corta a los 6 min). Alias «latest»: Google los mantiene al día.
  const modelos = ['gemini-flash-latest', 'gemini-3-flash-preview', 'gemini-flash-lite-latest', modelo].filter((m, i, a) => a.indexOf(m) === i);
  const t0 = Date.now();
  let resp, err = 'sin respuesta';
  for (const m of modelos) {
    for (let k = 0; k < 2; k++) {
      if (Date.now() - t0 > 200000) break;                       // margen para no pasar los 6 min
      const gc = Object.assign({}, cuerpo.generationConfig, k === 0 ? { thinkingConfig: { thinkingLevel: 'minimal' } } : {});
      resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(m) + ':generateContent',
        { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': lpClave_() },
          payload: JSON.stringify(Object.assign({}, cuerpo, { generationConfig: gc })), muteHttpExceptions: true });
      const code = resp.getResponseCode();
      if (code === 200) break;
      err = 'Gemini ' + code + ' (' + m + '): ' + resp.getContentText().slice(0, 160);
      if (code === 404) break;                                   // modelo retirado → siguiente
      if ([400, 429, 500, 503].indexOf(code) < 0) throw new Error(err);
      if (code !== 400) Utilities.sleep(k ? 15000 : 5000);       // 400 = sin «minimal» → reintenta sin él
    }
    if (resp && resp.getResponseCode() === 200) break;
  }
  if (!resp || resp.getResponseCode() !== 200) throw new Error(err + ' · Gemini está saturado: se reintenta en la próxima hora.');
  const j = JSON.parse(resp.getContentText()), c = (j.candidates || [])[0] || {};
  if (c.finishReason === 'MAX_TOKENS') throw new Error('PDF demasiado largo para una sola lectura: divídelo en partes');
  const txt = ((c.content || {}).parts || []).map(q => q.text || '').join('');
  const r = JSON.parse(txt || '{}');
  if (tipo === 'stock') r.tipo = 'stock';
  (r.filas || []).forEach(f => { if (r.tipo === 'stock' && !f.disp) f.disp = f.stock; });
  return r;
}

/** Prueba: lee PRUEBA_PDF_ID y muestra en el registro lo que escribiría. NO escribe en ninguna hoja. */
function probarLectorPDF() {
  if (!PRUEBA_PDF_ID) { Logger.log('Pon el ID de un PDF en PRUEBA_PDF_ID'); return; }
  const f = DriveApp.getFileById(PRUEBA_PDF_ID);
  const t = Date.now(), r = lpLeer_(f.getBlob(), { Proveedor: 'Prueba', Marcas: '' }, '');
  Logger.log('Segundos: ' + Math.round((Date.now() - t) / 1000) + ' · ' + 'Tipo: ' + r.tipo + ' · Moneda: ' + r.moneda + ' · IGV incluido: ' + r.igv + ' · Filas: ' + (r.filas || []).length + (r.nota ? ' · Nota: ' + r.nota : ''));
  (r.filas || []).slice(0, 15).forEach(x => Logger.log(JSON.stringify(x)));
}

/** Volver a leer un PDF ya procesado (por ejemplo, tras corregirlo): ejecutar con su ID. */
function releerPDF(fileId) { if (fileId) PropertiesService.getScriptProperties().deleteProperty('lp_' + fileId); }

function lpClave_() { return PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY'); }
function lpLeido_(id) { return !!PropertiesService.getScriptProperties().getProperty('lp_' + id); }
function lpMarcar_(id) { PropertiesService.getScriptProperties().setProperty('lp_' + id, pvAhora_()); }
