/**
 * CENTRO DE MANDO · las dos marcas en una sola pantalla del Panel (privado, solo el Fundador).
 * Archivo NUEVO del proyecto «Motor de ventas». No cambia nada de la hoja de distribuidores:
 * solo LEE las dos hojas y, si lo pides, cambia el estado de un pedido.
 *
 * Config de la hoja maestra (filas «Centro de mando · …»): ID y nombre del canal consumidor, meta mensual
 * y las colas públicas de Shorts. Los datos de un canal nunca se envían al otro: todo queda en tu Panel.
 */
const MANDO_ESTADOS = ['Nuevo', 'Confirmado', 'Facturado', 'Despachado', 'Entregado', 'Pagado', 'Anulado'];
const API_EXTRA = { panelMando, panelMandoIA, panelMandoEstado };

function mandoCfg_() {
  const c = cfgMap_(hoja_());
  const g = k => String(c['Centro de mando · ' + k] || '').trim();
  return { idCons: g('canal consumidor (ID hoja)'), nomCons: g('nombre canal consumidor') || 'Canal consumidor',
    metaCons: Number(String(g('meta mensual canal consumidor')).replace(/[^\d.]/g, '')) || 0,
    colaCons: g('Shorts canal consumidor'), colaDist: g('Shorts distribuidores') };
}

/** Pedidos agrupados por N° (las dos hojas tienen las mismas 14 columnas A:N). */
function mandoPedidos_(ss, marca) {
  const sh = ss.getSheetByName('Pedidos'); const n = sh ? sh.getLastRow() - 1 : 0;
  const porNum = {}; if (n < 1) return [];
  sh.getRange(2, 1, n, 14).getValues().forEach((r, i) => {
    if (!r[1] && !r[3]) return;
    const k = String(r[1] || ('fila' + (i + 2)));
    const p = porNum[k] = porNum[k] || { marca, num: String(r[1] || '(sin N°)'), fecha: aFecha_(r[0]), razon: String(r[3] || ''),
      estado: String(r[10] || 'Nuevo'), canal: String(r[11] || ''), total: 0, items: [], lineas: [] };
    p.total += Number(r[9]) || 0; p.items.push((r[7] || 1) + ' × ' + (r[6] || r[5]));
    p.lineas.push({ cod: String(r[5] || ''), prod: String(r[6] || ''), cant: Number(r[7]) || 0, total: Number(r[9]) || 0, anulado: String(r[10]) === 'Anulado' });
  });
  return Object.values(porNum);
}

function mandoKpi_(peds, meta) {
  const hoy = new Date(), m0 = new Date(hoy.getFullYear(), hoy.getMonth(), 1), a0 = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  const diaMes = hoy.getDate(), diasMes = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 0).getDate();
  let mes = 0, ant = 0, antAlDia = 0, nMes = 0;
  peds.forEach(p => {
    if (p.estado === 'Anulado' || !p.fecha) return;
    if (p.fecha >= m0) { mes += p.total; nMes++; }
    else if (p.fecha >= a0) { ant += p.total; if (p.fecha.getDate() <= diaMes) antAlDia += p.total; }
  });
  const proy = diaMes ? mes / diaMes * diasMes : 0;
  return { mes: r2_(mes), ant: r2_(ant), vsAnt: antAlDia ? Math.round((mes / antAlDia - 1) * 100) : null, pedidos: nMes,
    ticket: nMes ? r2_(mes / nMes) : 0, meta, avance: meta ? Math.round(mes / meta * 100) : null, proyeccion: r2_(proy),
    abiertos: peds.filter(p => ['Entregado', 'Pagado', 'Anulado'].indexOf(p.estado) < 0).length };
}
const r2_ = x => Math.round((Number(x) || 0) * 100) / 100;
const dias_ = d => d ? Math.floor((hoyCero_() - dia0_(d)) / 86400000) : null;
const tel_ = s => { const d = String(s || '').replace(/\D/g, ''); return d.length === 9 ? '51' + d : d.length === 11 && d.indexOf('51') === 0 ? d : ''; };

/** Hoja del canal consumidor: órdenes, cotizaciones, carritos y recompra → tareas de la bandeja. */
function mandoConsumidor_(cfg) {
  const out = { ok: false, tareas: [], pedidos: [], error: '' };
  if (!cfg.idCons) { out.error = 'Falta el ID de la hoja en Config.'; return out; }
  let ss;
  try { ss = SpreadsheetApp.openById(cfg.idCons); } catch (e) {
    out.error = 'La cuenta del Motor (' + Session.getEffectiveUser().getEmail() + ') no tiene acceso a la hoja del canal consumidor. Compártela con ella como Editor.';
    return out;
  }
  out.ok = true; out.pedidos = mandoPedidos_(ss, 'cons');
  const leer = (nom, filaTit) => {
    const sh = ss.getSheetByName(nom); if (!sh || sh.getLastRow() <= filaTit) return { h: {}, d: [] };
    const v = sh.getRange(filaTit, 1, sh.getLastRow() - filaTit + 1, sh.getLastColumn()).getValues();
    const h = {}; v[0].forEach((t, i) => { if (t) h[String(t).trim()] = i; });
    return { h, d: v.slice(1).map((r, i) => ({ r, fila: filaTit + 1 + i })) };
  };
  const g = (o, x, k) => (o.h[k] != null ? x.r[o.h[k]] : '');
  // Órdenes nuevas (esperan tu aprobación)
  const or = leer('Órdenes', 1), conOrden = {};
  or.d.forEach(x => {
    const num = String(g(or, x, 'N° orden') || ''), est = String(g(or, x, 'Estado') || 'Nuevo'), doc = String(g(or, x, 'RUC / DNI') || '');
    if (!num) return; conOrden[doc] = true;
    if (est === 'Nuevo' || est === '') out.tareas.push({ marca: 'cons', pri: 1, tipo: 'Orden por aprobar', icon: '🧾',
      titulo: num + ' · ' + g(or, x, 'Cliente / razón social'), detalle: money_(g(or, x, 'Total (S/)')) + (/^Pagado/i.test(String(g(or, x, 'Pago') || '')) ? ' · ✅ pagado' : '') + ' · ' + String(g(or, x, 'Productos (código × cant.)')).slice(0, 120),
      pdf: String(g(or, x, 'PDF de la orden') || ''), wa: tel_(g(or, x, 'Celular')), num, edad: dias_(aFecha_(g(or, x, 'Fecha y hora'))) });
  });
  // Cobros (columna «Pago» de Órdenes + pestaña «Pagos»): pagadas hoy, por cobrar, por revisar
  const hoyTx = Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy');
  const pg = out.pagos = { hoyN: 0, hoyMonto: 0, cobrarN: 0, cobrarMonto: 0, revisarN: 0, revisarMonto: 0, activo: or.h['Pago'] != null };
  if (pg.activo) or.d.forEach(x => {
    const num = String(g(or, x, 'N° orden') || ''), pago = String(g(or, x, 'Pago') || ''), est = String(g(or, x, 'Estado') || '');
    const tot = Number(String(g(or, x, 'Total (S/)')).replace(',', '.')) || 0;
    if (!num || /anulad/i.test(est)) return;
    if (/^Pagado/i.test(pago)) { if (pago.indexOf(hoyTx) >= 0) { pg.hoyN++; pg.hoyMonto += tot; } return; }
    pg.cobrarN++; pg.cobrarMonto += tot;
    const d = dias_(aFecha_(g(or, x, 'Fecha y hora')));
    if (d != null && d >= 1 && d <= 10) out.tareas.push({ marca: 'cons', pri: 2, tipo: 'Orden sin pago', icon: '💳',
      titulo: num + ' · ' + g(or, x, 'Cliente / razón social'), detalle: money_(tot) + ' por cobrar · recuérdale el Yape', wa: tel_(g(or, x, 'Celular')), edad: d });
  });
  const pa = leer('Pagos', 1);
  pa.d.forEach(x => {
    const est = String(g(pa, x, 'Estado') || ''), d = dias_(aFecha_(g(pa, x, 'Fecha y hora')));
    if (!/^(Revisar|Sin orden)/i.test(est) || d == null || d > 7) return;
    const monto = Number(String(g(pa, x, 'Monto (S/)')).replace(',', '.')) || 0;
    pg.revisarN++; pg.revisarMonto += monto;
    out.tareas.push({ marca: 'cons', pri: 1, tipo: 'Yape por revisar', icon: '🟣', titulo: money_(monto) + ' · ' + (g(pa, x, 'Pagador') || 'pagador sin nombre'),
      detalle: est + ' · asígnalo a mano en la columna «Pago» de Órdenes', edad: d });
  });
  ['hoyMonto', 'cobrarMonto', 'revisarMonto'].forEach(k => { pg[k] = Math.round(pg[k] * 100) / 100; });
  // Cotizaciones abiertas sin orden (seguimiento en 24-72 h)
  const co = leer('Cotizaciones', 1);
  co.d.forEach(x => {
    const est = String(g(co, x, 'Estado') || ''), doc = String(g(co, x, 'DNI / RUC') || ''), d = dias_(aFecha_(g(co, x, 'Fecha')));
    if (est !== 'Abierta' || conOrden[doc] || d == null || d > 7) return;
    const notas = String(g(co, x, 'Notas') || ''), m = notas.match(/(\+?51)?\s?9\d{2}\s?\d{3}\s?\d{3}/);
    out.tareas.push({ marca: 'cons', pri: d >= 1 ? 2 : 3, tipo: 'Cotización sin orden', icon: '💬',
      titulo: g(co, x, 'N° cotización') + ' · ' + g(co, x, 'Nombre o razón social'), detalle: money_(g(co, x, 'Total (S/)')) + ' · hace ' + d + ' día(s)',
      wa: m ? tel_(m[0]) : '', edad: d });
  });
  // Carritos abandonados (últimos 3 días)
  const ca = leer('Carritos', 1);
  ca.d.forEach(x => {
    const est = String(g(ca, x, 'Estado') || ''), d = dias_(aFecha_(g(ca, x, 'Fecha y hora')));
    if (est === 'Convertido' || d == null || d > 3) return;
    out.tareas.push({ marca: 'cons', pri: 3, tipo: 'Carrito sin terminar', icon: '🛒',
      titulo: (g(ca, x, 'Nombre o razón social') || 'Visitante') + '', detalle: money_(g(ca, x, 'Total (S/)')) + ' · ' + String(g(ca, x, 'Productos (código × cant.)')).slice(0, 100),
      wa: tel_(g(ca, x, 'Celular')), edad: d });
  });
  // Recompra: ya le toca (solo clientes con marketing SÍ; la hoja ya filtra)
  const re = leer('Recompra', 3);
  re.d.forEach(x => {
    const d = Number(g(re, x, 'Días sin compra')), ciclo = Number(g(re, x, 'Ciclo (días)'));
    if (!g(re, x, 'Cliente') || !ciclo || d < ciclo) return;
    out.tareas.push({ marca: 'cons', pri: 2, tipo: 'Le toca recomprar', icon: '🔁', titulo: String(g(re, x, 'Cliente')),
      detalle: d + ' días sin compra · ciclo ' + ciclo + ' · ticket ' + String(g(re, x, 'Ticket prom. S/')), wa: tel_(g(re, x, 'Celular')), edad: d });
  });
  return out;
}
const money_ = n => 'S/ ' + (Number(String(n).replace(',', '.')) || 0).toLocaleString('es-PE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/** Shorts del día desde las colas públicas del motor de canales. */
function mandoShorts_(url) {
  if (!url) return null;
  try {
    const c = JSON.parse(UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText());
    const hoy = Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd'), ahora = new Date();
    const deHoy = c.filter(x => Utilities.formatDate(new Date(x.publicar_en), ZONA, 'yyyy-MM-dd') === hoy);
    const pub = deHoy.filter(x => x.youtube_id && new Date(x.publicar_en) <= ahora);
    const prox = deHoy.filter(x => new Date(x.publicar_en) > ahora).sort((a, b) => a.publicar_en < b.publicar_en ? -1 : 1)[0];
    return { hoy: deHoy.length, publicados: pub.length, subidos: deHoy.filter(x => x.youtube_id).length,
      ultimo: pub.length ? pub[pub.length - 1].youtube_url : '', proximo: prox ? { titulo: prox.titulo, hora: Utilities.formatDate(new Date(prox.publicar_en), ZONA, 'HH:mm') } : null };
  } catch (e) { return null; }
}

/** Todo el Centro de mando en una llamada. Se envía como JSON limpio: si algún dato trae una fecha (Date),
 *  google.script.run devuelve null y el Panel falla («reading 'marcas'»); así nunca pasa. */
function panelMando() { return JSON.parse(JSON.stringify(panelMandoDatos_())); }
function panelMandoDatos_() {
  const ss = hoja_(), cfg = mandoCfg_();
  const metaDist = Number(ss.getSheetByName('Hoy').getRange('D2').getValue()) || 0; // valor numérico, no el texto con formato
  const pedDist = mandoPedidos_(ss, 'dist');
  const cons = mandoConsumidor_(cfg);
  const dia = diaSemana_();
  // Bandeja del canal de distribuidores
  const tDist = [];
  let enCola = 0;
  if (dia <= 4) try { enCola = panelDatos().cola.length; } catch (e) { /* */ }
  if (dia <= 4) tDist.push({ marca: 'dist', pri: 1, tipo: 'Llamadas de hoy', icon: '📞', titulo: 'Tu lista de llamadas', detalle: enCola + ' clientes en «Hoy»', accion: 'llamadas' });
  else if (dia === 5) tDist.push({ marca: 'dist', pri: 1, tipo: 'Viernes de revisión', icon: '🗂️', titulo: 'Pedidos, envíos y facturas', detalle: 'Cierra la semana', accion: 'revision' });
  pedDist.filter(p => p.estado === 'Nuevo').forEach(p => tDist.push({ marca: 'dist', pri: 1, tipo: 'Pedido nuevo', icon: '📦',
    titulo: p.num + ' · ' + p.razon, detalle: money_(p.total) + ' · ' + p.items.slice(0, 3).join(', '), num: p.num, edad: dias_(p.fecha) }));
  const tareas = tDist.concat(cons.tareas).sort((a, b) => a.pri - b.pri || (b.edad || 0) - (a.edad || 0));
  // Pedidos en curso de las dos marcas
  const todos = pedDist.concat(cons.pedidos);
  const curso = todos.filter(p => ['Entregado', 'Pagado', 'Anulado'].indexOf(p.estado) < 0)
    .sort((a, b) => (a.fecha || 0) - (b.fecha || 0)).slice(0, 40)
    .map(p => ({ marca: p.marca, num: p.num, fecha: fmt_(p.fecha), dias: dias_(p.fecha), razon: p.razon, estado: p.estado, total: r2_(p.total), items: p.items.slice(0, 4).join(', ') }));
  // Top productos 90 días (las dos marcas juntas)
  const lim = new Date(Date.now() - 90 * 86400000), top = {};
  todos.forEach(p => { if (!p.fecha || p.fecha < lim) return; p.lineas.forEach(l => {
    if (l.anulado) return; const k = l.cod || l.prod; const t = top[k] = top[k] || { cod: l.cod, prod: l.prod, cant: 0, total: 0, marcas: {} };
    t.cant += l.cant; t.total += l.total; t.marcas[p.marca] = true; }); });
  const topL = Object.values(top).sort((a, b) => b.total - a.total).slice(0, 10).map(t => ({ cod: t.cod, prod: t.prod, cant: t.cant, total: r2_(t.total), marcas: Object.keys(t.marcas) }));
  const kd = mandoKpi_(pedDist, metaDist), kc = mandoKpi_(cons.pedidos, cfg.metaCons);
  // Tablero por zona (distribuidores): clientes, con WhatsApp, venta y pedidos del mes
  const zonas = [];
  try {
    const zv = ss.getSheetByName('Zonas').getRange('E2:H20').getValues().filter(r => r[0] && r[0] !== 'Total');
    const m0 = new Date(new Date().getFullYear(), new Date().getMonth(), 1), vz = {};
    const zonaCli = {}; const cl = ss.getSheetByName('Clientes'), C = colsClientes_(cl);
    if (C.zona) cl.getRange(2, 1, cl.getLastRow() - 1, cl.getLastColumn()).getValues().forEach(r => { zonaCli[r[0]] = r[C.zona - 1]; });
    ss.getSheetByName('Pedidos').getRange(2, 1, Math.max(1, ss.getSheetByName('Pedidos').getLastRow() - 1), 14).getValues().forEach(r => {
      const f = aFecha_(r[0]); if (!f || f < m0 || String(r[10]) === 'Anulado' || !r[1]) return;
      const z = String(r[4] || zonaCli[r[2]] || 'Sin zona'); const o = vz[z] = vz[z] || { venta: 0, peds: {} };
      o.venta += Number(r[9]) || 0; o.peds[r[1]] = 1; });
    zv.forEach(r => { const o = vz[r[1]] || { venta: 0, peds: {} };
      zonas.push({ zona: String(r[1]), clientes: Number(r[2]) || 0, wa: Number(r[3]) || 0, venta: r2_(o.venta), pedidos: Object.keys(o.peds).length }); });
  } catch (e) { /* sin pestaña Zonas */ }
  return {
    hoy: DIAS_ES[dia] + ' ' + fmt_(new Date(), 'dd/MM/yyyy'), ia: !!clave_(),
    marcas: { dist: { nombre: 'Tecno Log IA', kpi: kd, shorts: mandoShorts_(cfg.colaDist) },
              cons: { nombre: cfg.nomCons, kpi: kc, shorts: mandoShorts_(cfg.colaCons), ok: cons.ok, error: cons.error, pagos: cons.pagos || null } },
    total: { mes: r2_(kd.mes + kc.mes), ant: r2_(kd.ant + kc.ant), pedidos: kd.pedidos + kc.pedidos, proyeccion: r2_(kd.proyeccion + kc.proyeccion) },
    tareas: tareas.slice(0, 60), curso, top: topL, estados: MANDO_ESTADOS, zonas,
  };
}

/** Cambia el estado de un pedido por su N° (en la hoja de su marca). */
function panelMandoEstado(marca, num, estado) {
  if (MANDO_ESTADOS.indexOf(estado) < 0) throw new Error('Estado no válido');
  const ss = marca === 'cons' ? SpreadsheetApp.openById(mandoCfg_().idCons) : hoja_();
  let n = 0;
  const sh = ss.getSheetByName('Pedidos'), v = sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  v.forEach((r, i) => { if (String(r[0]) === String(num)) { sh.getRange(i + 2, 11).setValue(estado); n++; } });
  if (marca === 'cons') { // la orden también
    const o = ss.getSheetByName('Órdenes');
    if (o && o.getLastRow() > 1) {
      const h = o.getRange(1, 1, 1, o.getLastColumn()).getValues()[0], ce = h.indexOf('Estado') + 1;
      o.getRange(2, 1, o.getLastRow() - 1, 1).getValues().forEach((r, i) => { if (ce && String(r[0]) === String(num)) { o.getRange(i + 2, ce).setValue(estado); n++; } });
    }
  }
  if (!n) throw new Error('No encontré el pedido ' + num);
  return n;
}

/** Briefing IA: 5 prioridades del día para las dos marcas (sin datos de contacto). */
function panelMandoIA() {
  const m = panelMando();
  const datos = { hoy: m.hoy, marcas: Object.keys(m.marcas).map(k => ({ marca: m.marcas[k].nombre, kpi: m.marcas[k].kpi })),
    tareas: m.tareas.slice(0, 25).map(t => ({ marca: m.marcas[t.marca].nombre, tipo: t.tipo, titulo: t.titulo, detalle: t.detalle, dias: t.edad })),
    pedidos_en_curso: m.curso.slice(0, 20).map(p => ({ marca: m.marcas[p.marca].nombre, num: p.num, estado: p.estado, dias: p.dias, total: p.total })),
    top: m.top.slice(0, 5) };
  return gemini_('Eres el gerente comercial del Fundador. Con estos datos de sus dos marcas (una vende a distribuidores, la otra al ' +
    'usuario final; nunca se mezclan clientes ni precios entre ellas), escribe en español de Perú, máximo 120 palabras: ' +
    '1) una línea de cómo va el mes; 2) las 5 prioridades de hoy, numeradas, concretas y en orden (con N° de pedido o cliente cuando exista); ' +
    '3) un riesgo a vigilar. Sin inventar datos.\n' + JSON.stringify(datos), false);
}
