/**
 * Tecno Log IA · Sincronización Hojas → Supabase (marketplace)
 *
 * Va como archivo NUEVO en el proyecto Apps Script «API Catálogo».
 * Requiere en Configuración del proyecto → Propiedades del script:
 *   SUPABASE_SECRET = sb_secret_…   (la clave SECRETA; nunca en el código, nunca en chats)
 * Instalar: ejecutar una vez `instalarSyncSupabase` (sincroniza ya y programa cada hora).
 *
 * Sube: productos (con sección y canal), costos (col W, privado) y stock (hoja «Stock»).
 * Los precios por nivel (A/B/C) se cargarán cuando el Fundador defina los márgenes.
 */
const SB_URL = 'https://khyqurbavvcfeanggcig.supabase.co';
const SB_BASE = '1_XtTBAGbIJFcbP6tLNTU4cADwF1eKN59WaX1olJkvOE';
const SB_SECCIONES = ['Hogar', 'Tecnología', 'Industria', 'Emprendedores'];
const SB_R_HOGAR = /^(oster|gibson|mr\.? ?coffee)$/i;
const SB_R_TEC = /tecnolog|celular|laptop|computad|tablet|televis|smart ?tv|audio|parlante|aud[ií]fono/i;
const SB_R_EMP = /helado|cono|paleter|bingsu|raspadill|cremol|refresquer|pop ?corn|algod|crep|waffl|wafle|panini|donut|hot dog|chocolate|barquill|sellador de vasos|deshidrat|caf[eé]|combo|hielo gourmet|exprimidor|extractor|ca[ñn]a/i;

// Misma regla que el catálogo (app.js → seccionDe)
function sbSeccion_(r) {
  const fija = String(r[23] || '').trim();
  const ok = SB_SECCIONES.find(s => s.toLowerCase() === fija.toLowerCase());
  if (ok) return ok;
  const marca = String(r[2] || ''), fam = String(r[4] || ''), cat = String(r[5] || '');
  if (fam === 'MENAJE' || SB_R_HOGAR.test(marca)) return 'Hogar';
  if (SB_R_TEC.test(cat + ' ' + fam)) return 'Tecnología';
  if (SB_R_EMP.test(cat)) return 'Emprendedores';
  return 'Industria';
}

function sbClave_() {
  const k = PropertiesService.getScriptProperties().getProperty('SUPABASE_SECRET');
  if (!k || !/^sb_secret_/.test(k)) throw new Error('Falta SUPABASE_SECRET (sb_secret_…) en Propiedades del script');
  return k;
}

/** upsert por lotes; devuelve filas si pide representación */
function sbUpsert_(tabla, filas, conflicto, devolver) {
  const k = sbClave_(), out = [];
  for (let i = 0; i < filas.length; i += 400) {
    const r = UrlFetchApp.fetch(SB_URL + '/rest/v1/' + tabla + '?on_conflict=' + conflicto + (devolver ? '&select=' + devolver : ''), {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { apikey: k, Authorization: 'Bearer ' + k,
        Prefer: 'resolution=merge-duplicates,' + (devolver ? 'return=representation' : 'return=minimal') },
      payload: JSON.stringify(filas.slice(i, i + 400)),
    });
    if (r.getResponseCode() >= 300) throw new Error(tabla + ' ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 300));
    if (devolver) out.push.apply(out, JSON.parse(r.getContentText()));
  }
  return out;
}

function sincronizarSupabase() {
  const b = SpreadsheetApp.openById(SB_BASE), sh = b.getSheetByName('Productos');
  const nc = Math.min(Math.max(sh.getLastColumn(), 22), 24);
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, nc).getValues().filter(r => r[0]);
  const ahora = new Date().toISOString();

  // 1) productos (sku = ID de la hoja)
  const prods = v.map(r => ({
    sku: String(r[0]), nombre: String(r[6] || r[1]), marca: String(r[2] || '') || null,
    categoria: String(r[5] || '') || null, descripcion: String(r[19] || '') || null,
    imagen_url: String(r[12] || '') || null, pvp: Number(r[7]) || 0,
    seccion: sbSeccion_(r), para_distribuidor: Number(r[22]) > 0,
    activo: String(r[9] || 'Activo') !== 'Oculto', actualizado: ahora,
  }));
  const ids = {};
  sbUpsert_('productos', prods, 'sku', 'id,sku').forEach(x => { ids[x.sku] = x.id; });

  // 2) costos (precio distribuidor col W = costo con IGV) — tabla privada
  const costos = v.filter(r => Number(r[22]) > 0 && ids[String(r[0])])
    .map(r => ({ producto_id: ids[String(r[0])], costo: Number(r[22]), actualizado: ahora }));
  if (costos.length) sbUpsert_('costos', costos, 'producto_id');

  // 3) stock: hoja «Stock» por clave de modelo (= código del producto)
  const clave = s => String(s || '').toUpperCase().replace(/[^A-Z0-9.]/g, '');
  const st = b.getSheetByName('Stock'), disp = {};
  if (st && st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 6).getValues().forEach(r => {
    const k = clave(r[4] || r[3]); if (k) disp[k] = (disp[k] || 0) + (Number(r[5]) || 0);
  });
  const stock = v.filter(r => ids[String(r[0])] && disp[clave(r[1])] !== undefined)
    .map(r => ({ producto_id: ids[String(r[0])], cantidad: Math.max(0, disp[clave(r[1])]), actualizado: ahora }));
  if (stock.length) sbUpsert_('stock', stock, 'producto_id');

  const msg = 'Supabase OK · productos ' + prods.length + ' · costos ' + costos.length + ' · stock ' + stock.length;
  console.log(msg);
  return msg;
}

/** Ejecutar UNA vez: sincroniza y programa cada hora (borra programaciones previas de esta función). */
function instalarSyncSupabase() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sincronizarSupabase').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizarSupabase').timeBased().everyHours(1).create();
  return sincronizarSupabase();
}
