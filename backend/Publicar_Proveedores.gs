/**
 * Tecno Log IA · Publicar catálogos de proveedores en bloque (Etapa 1b)
 *
 * Archivo NUEVO en el proyecto Apps Script «API Catálogo» (junto a Portal_Proveedores.gs).
 * Instalación única: ejecutar `instalarPublicacion` (agrega columnas y un aviso cada 15 min).
 *
 * Cada proveedor liquida distinto. En la hoja «Vendemos por ti», por proveedor:
 *   «Modo de precio»               Margen incluido → PVP = precio del proveedor (ej.: Miyagui)
 *                                  Margen %        → PVP = precio del proveedor × (1 + Margen %)
 *   «Margen %»                     solo para «Margen %» (ej.: 25)
 *   «Tipo de cambio (S/ por USD)»  solo si el proveedor carga precios en dólares
 *   «Acción catálogo»              escribe Calcular  → llena «PVP propuesto (S/)» en «Catálogo proveedores» para revisar
 *                                  escribe Publicar  → pasa a «Productos» (catálogo web) todo lo que esté «Precio listo»
 *   «Resultado catálogo»           lo escribe el script (qué hizo y cuándo)
 *
 * En «Catálogo proveedores» puedes corregir cualquier precio en «PVP final (S/)»: manda sobre el propuesto.
 *
 * DESTINO (orden del Fundador, 9-dic-2026: «nosotros decidimos a qué app van los productos, después de negociar»):
 *   «Destino por defecto» del proveedor y «Destino» por producto (manda el del producto):
 *     Consumidor  → app de consumidor final, a PVP (columna H de Productos)
 *     Distribuidor → catálogo de distribuidores, a precio distribuidor (columna W)
 *     Ambos       → las dos apps, cada una con su precio
 *   Sin destino = Consumidor (como hasta hoy). El proveedor nunca ve el destino ni los precios de venta.
 *   «Margen distribuidor %» (opcional) propone el precio distribuidor = costo con IGV × (1 + %);
 *   «Precio distribuidor final (S/)» manda sobre el propuesto. Sin precio distribuidor no se publica en Distribuidor.
 * Para que un producto NO se publique, pon su Estado en «No publicar».
 * Al publicar: producto nuevo → fila nueva en «Productos» (con fotos de su carpeta «Imágenes» si el nombre del
 * archivo empieza con el modelo); producto que ya existe → solo se actualiza su PVP. Teléfonos y correos nunca pasan.
 */
const PP_COLS_PROV = ['Modo de precio', 'Margen %', 'Tipo de cambio (S/ por USD)', 'Acción catálogo', 'Resultado catálogo',
  'Destino por defecto (Consumidor / Distribuidor / Ambos)', 'Margen distribuidor %'];
const PP_COLS_CAT = ['PVP propuesto (S/)', 'PVP final (S/)', 'Publicado',
  'Destino (Consumidor / Distribuidor / Ambos)', 'Precio distribuidor propuesto (S/)', 'Precio distribuidor final (S/)'];
const PP_W = 'Precio distribuidor (S/ inc. IGV)';
/** Destino del producto: el suyo, si no el del proveedor, si no Consumidor. */
function ppDestino_(p, r) {
  const d = String(r['Destino (Consumidor / Distribuidor / Ambos)'] || p['Destino por defecto (Consumidor / Distribuidor / Ambos)'] || 'Consumidor').toLowerCase();
  return { cons: /consum|ambos/.test(d), dist: /distrib|ambos/.test(d) };
}
/** Costo en S/ con IGV (base para el precio distribuidor). */
function ppCosto_(p, r) {
  let x = ppNum_(r['Precio Tecno Log IA']); if (!x || x <= 0) return null;
  if (String(r.Moneda).toUpperCase() === 'USD') { const tc = ppNum_(p['Tipo de cambio (S/ por USD)']); if (!tc) return null; x *= tc; }
  if (/no/i.test(String(r['IGV incluido']))) x *= 1 + PP_IGV;
  return x;
}
const PP_IGV = 0.18;

function instalarPublicacion() {
  pvHoja_('Vendemos por ti', PV_COLS.concat(PP_COLS_PROV));
  pvHoja_('Catálogo proveedores', PV_CAT.concat(PP_COLS_CAT));
  const pr = SpreadsheetApp.openById(BASE_MAESTRA).getSheetByName('Productos');
  if (pr.getLastColumn() < 25) pr.getRange(1, 25).setValue('Proveedor (ID · interno)').setFontWeight('bold');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'procesarCatalogos').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('procesarCatalogos').timeBased().everyMinutes(15).create();
  procesarCatalogos();
}

/** Lee «Acción catálogo» de cada proveedor y la ejecuta. También se puede ejecutar a mano. */
function procesarCatalogos() {
  const shP = pvHoja_('Vendemos por ti', PV_COLS.concat(PP_COLS_PROV)), tP = pvLeer_(shP);
  tP.filas.forEach(p => {
    const acc = String(p['Acción catálogo'] || '').trim().toLowerCase();
    if (!p.ID || !/^(calcular|publicar)$/.test(acc)) return;
    let res;
    try { res = acc === 'calcular' ? ppCalcular_(p) : ppPublicar_(p); }
    catch (e) { res = 'Error: ' + e.message; }
    pvSet_(shP, tP.h, p._fila, { 'Acción catálogo': '', 'Resultado catálogo': pvAhora_() + ' · ' + res });
    try { MailApp.sendEmail(pvCorreoAdmin_(), 'Catálogo ' + p.Proveedor + ': ' + acc, res); } catch (e) { /* */ }
  });
}

const ppNum_ = v => { if (typeof v === 'number') return v; const n = Number(String(v || '').replace(/[^\d.,-]/g, '').replace(/,(?=\d{3}\b)/g, '').replace(',', '.')); return isNaN(n) ? null : n; };
const ppRed_ = n => Math.round(n * 100) / 100;

/** PVP en S/ con IGV según el modo del proveedor. Devuelve {pvp} o {error}. */
function ppPrecio_(p, r) {
  const base = ppNum_(r['Precio Tecno Log IA']);
  if (!base || base <= 0) return { error: 'sin precio' };
  const modo = String(p['Modo de precio'] || '').toLowerCase();
  let x = base;
  if (String(r.Moneda).toUpperCase() === 'USD') {
    const tc = ppNum_(p['Tipo de cambio (S/ por USD)']);
    if (!tc) return { error: 'precio en USD sin tipo de cambio' };
    x *= tc;
  }
  if (/no/i.test(String(r['IGV incluido']))) x *= 1 + PP_IGV;
  if (/incluido/.test(modo)) return { pvp: ppRed_(x) };
  if (/%|margen/.test(modo)) {
    const m = ppNum_(p['Margen %']);
    if (m == null || m < 0) return { error: 'falta «Margen %» del proveedor' };
    return { pvp: ppRed_(x * (1 + m / 100)) };
  }
  return { error: 'falta «Modo de precio» del proveedor' };
}

function ppCalcular_(p) {
  const sh = pvHoja_('Catálogo proveedores', PV_CAT.concat(PP_COLS_CAT)), t = pvLeer_(sh);
  let ok = 0, mal = 0; const motivos = {};
  t.filas.forEach(r => {
    if (r['ID proveedor'] !== p.ID || /no publicar/i.test(r.Estado)) return;
    const c = ppPrecio_(p, r);
    if (c.error) { mal++; motivos[c.error] = (motivos[c.error] || 0) + 1; pvSet_(sh, t.h, r._fila, { 'Estado': 'Revisar: ' + c.error }); return; }
    const d = ppDestino_(p, r), md = ppNum_(p['Margen distribuidor %']), costo = ppCosto_(p, r);
    const extra = d.dist && md != null && costo ? { 'Precio distribuidor propuesto (S/)': ppRed_(costo * (1 + md / 100)) } : {};
    ok++; pvSet_(sh, t.h, r._fila, Object.assign({ 'PVP propuesto (S/)': c.pvp, 'Estado': 'Precio listo' }, extra));
  });
  if (!ok && !mal) return 'No hay productos de ' + p.ID + ' en «Catálogo proveedores».';
  return ok + ' con precio listo para revisar' + (mal ? ' · ' + mal + ' por revisar (' + Object.keys(motivos).map(k => k + ': ' + motivos[k]).join(', ') + ')' : '') + '. Revisa y luego escribe «Publicar».';
}

/** fotos del proveedor: {CLAVE: [url, ...]} según el nombre del archivo en su carpeta «Imágenes» */
function ppFotos_(p) {
  const out = {};
  let f; try { f = pvCarpeta_(p, 'Imágenes'); } catch (e) { return out; }
  const it = f.getFiles();
  while (it.hasNext()) {
    const a = it.next(); if (!/^image\//.test(a.getMimeType())) continue;
    const k = pvClave_(a.getName().replace(/\.[^.]+$/, '').split(/[ _]+/)[0]);
    if (!k) continue;
    try { a.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { continue; }
    (out[k] = out[k] || []).push('https://lh3.googleusercontent.com/d/' + a.getId() + '=w1000');
  }
  return out;
}

function ppPublicar_(p) {
  const sh = pvHoja_('Catálogo proveedores', PV_CAT.concat(PP_COLS_CAT)), t = pvLeer_(sh);
  const listos = t.filas.filter(r => r['ID proveedor'] === p.ID && /^precio listo$/i.test(String(r.Estado).trim()));
  if (!listos.length) return 'Nada para publicar: primero «Calcular» (Estado «Precio listo»).';
  const pr = SpreadsheetApp.openById(BASE_MAESTRA).getSheetByName('Productos');
  const tp = pvLeer_(pr), H = tp.h, col = n => H.indexOf(n);
  const porCodigo = {}; tp.filas.forEach(r => { porCodigo[pvClave_(r['Código'])] = r; });
  const fotos = ppFotos_(p), nuevas = [];
  let act = 0, sinFoto = 0;
  listos.forEach(r => {
    const d = ppDestino_(p, r);
    const pvp = ppNum_(r['PVP final (S/)']) || ppNum_(r['PVP propuesto (S/)']);
    const w = ppNum_(r['Precio distribuidor final (S/)']) || ppNum_(r['Precio distribuidor propuesto (S/)']);
    if (d.cons && !pvp) { pvSet_(sh, t.h, r._fila, { 'Estado': 'Revisar: sin PVP' }); return; }
    if (d.dist && !w) { pvSet_(sh, t.h, r._fila, { 'Estado': 'Revisar: sin precio distribuidor' }); return; }
    const precios = {}; if (d.cons) precios['PVP (S/)'] = pvp; if (d.dist) precios[PP_W] = w;
    const ex = porCodigo[r.Clave];
    if (ex) {
      pvSet_(pr, H, ex._fila, Object.assign({ 'Proveedor (ID · interno)': p.ID }, precios));
      act++;
    } else {
      const fs = fotos[r.Clave] || []; if (!fs.length) sinFoto++;
      const v = { 'ID': r.Modelo, 'Código': r.Modelo, 'Marca': r.Marca, 'Lista': 'Proveedores · ' + p.Proveedor,
        'Familia': String(r['Categoría'] || '').toUpperCase(), 'Categoría': r['Categoría'], 'Producto': r['Descripción'] || r.Modelo,
        'PVP (S/)': d.cons ? pvp : '', [PP_W]: d.dist ? w : '', 'Nuevo': 'Sí', 'Estado': 'Activo', 'Foto principal': fs[0] || '', 'Fotos (galería)': fs.slice(1).join(' | '),
        'Material encontrado': fs.length ? fs.length + ' foto(s)' : 'sin fotos', 'Proveedor (ID · interno)': p.ID };
      nuevas.push(H.map(c => v[c] !== undefined ? v[c] : ''));
    }
    pvSet_(sh, t.h, r._fila, { 'Estado': 'Publicado', 'Publicado': new Date() });
  });
  if (nuevas.length) pr.getRange(pr.getLastRow() + 1, 1, nuevas.length, H.length).setValues(nuevas);
  pvLog_(p, 'Publicación', '', nuevas.length + act, nuevas.length + ' nuevos · ' + act + ' precios actualizados');
  return nuevas.length + ' productos nuevos en el catálogo · ' + act + ' precios actualizados' + (sinFoto ? ' · ' + sinFoto + ' sin foto (sube imágenes nombradas con el modelo)' : '') + '.';
}
