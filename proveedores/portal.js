// Tecno Log IA · Portal de proveedores (navegador). Backend: backend/Portal_Proveedores.gs
(() => {
  const API = (window.CATALOGO_CONFIG || {}).api;
  const K = new URLSearchParams(location.search).get('k') || '';
  const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
  let perfil = {}, maxMB = 25;

  const msg = (id, t, ok) => { const m = $('#' + id); m.textContent = t || ''; m.className = 'msg ' + (ok ? 'ok' : 'err'); };
  async function api(d) {
    const r = await fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ k: K }, d)) });
    const j = await r.json();
    if (!j.ok) throw new Error(String(j.error || 'Error').replace(/^Error:\s*/, ''));
    return j;
  }
  const b64 = blob => new Promise((ok, ko) => { const f = new FileReader(); f.onload = () => ok(String(f.result).split(',')[1]); f.onerror = ko; f.readAsDataURL(blob); });
  const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const barra = (card, p) => { const b = card.querySelector('.bar'); if (!b) return; b.hidden = p == null; b.firstElementChild.style.width = (p || 0) + '%'; };

  // ---------- zonas de arrastrar y soltar ----------
  $$('.drop').forEach(z => {
    const inp = $('#' + z.dataset.for);
    z.onclick = () => inp.click();
    ['dragenter', 'dragover'].forEach(ev => z.addEventListener(ev, e => { e.preventDefault(); z.classList.add('on'); }));
    ['dragleave', 'drop'].forEach(ev => z.addEventListener(ev, e => { e.preventDefault(); z.classList.remove('on'); }));
    z.addEventListener('drop', e => { inp.files = e.dataTransfer.files; inp.dispatchEvent(new Event('change')); });
  });

  // ---------- lectura de Excel / CSV ----------
  async function leerTabla(file) {
    if (!window.XLSX) throw new Error('Cargando lector de Excel… intente de nuevo en unos segundos');
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    // fila de encabezados = la de más celdas de texto entre las 25 primeras
    let hi = 0, best = -1;
    rows.slice(0, 25).forEach((r, i) => { const n = r.filter(x => String(x).trim() && isNaN(String(x).replace(/[,.\s]/g, ''))).length; if (n > best) { best = n; hi = i; } });
    const head = rows[hi].map((h, i) => String(h).trim() || 'Columna ' + (i + 1));
    const datos = rows.slice(hi + 1).filter(r => r.some(x => String(x).trim()));
    return { head, datos };
  }
  const PISTAS = {
    modelo: /modelo|sku|c[oó]d|item|art[ií]culo|referencia|part/i, precio: /precio|p\.?\s*unit|costo|valor|tarifa|price|mayor|distrib/i,
    descripcion: /descrip|nombre|producto|detalle/i, marca: /marca|brand/i, categoria: /categ|famil|l[ií]nea|rubro/i,
    stock: /stock|dispon|saldo|existen|cantidad|qty/i, disp: /dispon|stock|saldo|existen|cantidad|qty/i,
  };
  function mapear(cont, attr, head) {
    cont.querySelectorAll('select[' + attr + ']').forEach(s => {
      const campo = s.getAttribute(attr), req = s.closest('div').querySelector('label').textContent.includes('*');
      s.innerHTML = (req ? '' : '<option value="-1">— no tiene —</option>') + head.map((h, i) => `<option value="${i}">${esc(h)}</option>`).join('');
      const i = head.findIndex(h => PISTAS[campo] && PISTAS[campo].test(h));
      s.value = i >= 0 ? i : (req ? 0 : -1);
    });
  }
  function vista(el, head, datos) {
    el.innerHTML = '<table><tr>' + head.map(h => `<th>${esc(h)}</th>`).join('') + '</tr>' +
      datos.slice(0, 5).map(r => '<tr>' + head.map((_, i) => `<td>${esc(r[i])}</td>`).join('') + '</tr>').join('') + '</table>';
  }
  const filasDe = (cont, attr, datos) => {
    const m = {}; cont.querySelectorAll('select[' + attr + ']').forEach(s => m[s.getAttribute(attr)] = +s.value);
    return datos.map(r => { const o = {}; Object.keys(m).forEach(k => o[k] = m[k] >= 0 ? String(r[m[k]] ?? '').trim() : ''); return o; }).filter(o => o.modelo);
  };
  async function subirArchivo(tipo, file) {
    if (file.size > maxMB * 1048576) throw new Error('Máximo ' + maxMB + ' MB por archivo');
    return api({ accion: 'prov_archivo', tipo, nombre: file.name, mime: file.type, b64: await b64(file) });
  }

  // PDF en dos pasos visibles: 1) envío y recepción del documento · 2) lectura con IA
  async function enviarPDF(tipo, file, m, card) {
    const el = $('#' + m), t0 = Date.now(), seg = t => Math.round((Date.now() - t) / 1000) + ' s';
    const p = { e: { i: '⏳', t: 'Enviando documento…', d: t0 }, l: { i: '○', t: 'En espera', d: 0 } };
    const pinta = () => { el.className = 'msg ok'; el.innerHTML =
      `<div>${p.e.i} <b>1. Envío</b> · ${esc(p.e.t)}${p.e.d ? ' · ' + seg(p.e.d) : ''}</div>` +
      `<div style="margin-top:4px">${p.l.i} <b>2. Lectura con IA</b> · ${esc(p.l.t)}${p.l.d ? ' · ' + seg(p.l.d) : ''}</div>`; };
    let pct = 5; const reloj = setInterval(() => { if (p.l.d && pct < 95) { pct += 1; barra(card, pct); } pinta(); }, 1000);
    const fin = (paso, icono, txt) => { const t = paso.d ? seg(paso.d) : ''; paso.i = icono; paso.t = txt + (t ? ' (' + t + ')' : ''); paso.d = 0; };
    pinta(); barra(card, pct);
    try {
      // 1) envío y recepción
      let up, r;
      try { up = await subirArchivo(tipo, file); r = await api({ accion: 'prov_pdf', tipo, id: up.id }); }
      catch (x) { fin(p.e, '✖', x.message); p.l.t = 'No iniciada'; el.className = 'msg err'; return false; }
      fin(p.e, '✔', 'Documento recibido'); pct = 50; barra(card, pct);
      if (/ya procesado/i.test(r.msg)) { fin(p.l, '✔', 'Ya estaba leído'); return true; }
      // 2) lectura con IA
      p.l = { i: '⏳', t: 'Leyendo con IA… puede cerrar la página: el resultado queda en «Últimos envíos»', d: Date.now() }; pinta();
      try { const f = await api({ accion: 'prov_pdf', tipo, id: up.id, leer: 1 }); fin(p.l, '✔', f.msg.replace(/^PDF leído con IA:\s*/, '')); }
      catch (y) { fin(p.l, '⏳', 'En cola: lo verá en «Últimos envíos» en 1-2 min'); [60000, 120000].forEach(ms => setTimeout(cargar, ms)); }
      barra(card, 100); cargar(); return true;
    } finally { clearInterval(reloj); pinta(); }
  }

  // ---------- catálogo ----------
  let cat = null;
  $('#cat').onchange = async e => {
    const f = e.target.files[0]; if (!f) return; cat = { file: f }; msg('mCat', f.name, true); $('#catMap').hidden = true;
    try {
      if (!/\.pdf$/i.test(f.name)) { Object.assign(cat, await leerTabla(f)); mapear($('#catMap'), 'data-c', cat.head); vista($('#catPrev'), cat.head, cat.datos); $('#catMap').hidden = false; msg('mCat', cat.datos.length + ' filas leídas. Revise las columnas y envíe.', true); }
      else msg('mCat', 'PDF listo. Al enviarlo verá 2 pasos: 1) envío del documento · 2) lectura con IA.', true);
      $('#catEnv').disabled = false;
    } catch (x) { msg('mCat', x.message); }
  };
  $('#catEnv').onclick = async () => {
    const b = $('#catEnv'), card = b.closest('.card'); b.disabled = true;
    if (!cat.datos) { if (!await enviarPDF('catalogo', cat.file, 'mCat', card)) b.disabled = false; setTimeout(() => barra(card, null), 3000); return; }
    barra(card, 10);
    try {
      await subirArchivo('catalogo', cat.file); barra(card, 40);
      if (cat.datos) {
        const filas = filasDe($('#catMap'), 'data-c', cat.datos);
        if (!filas.length) throw new Error('La columna de modelo está vacía');
        const r = await api({ accion: 'prov_filas', tipo: 'catalogo', archivo: cat.file.name, filas, moneda: $('#moneda').value, igv: $('#igv').value === '1' });
        msg('mCat', '✔ ' + r.msg, true);
      }
      barra(card, 100); cargar();
    } catch (x) { msg('mCat', x.message); b.disabled = false; } finally { setTimeout(() => barra(card, null), 1500); }
  };

  // ---------- imágenes (se reducen a 1600 px, JPG) ----------
  async function optimizar(file) {
    try {
      const bm = await createImageBitmap(file), k = Math.min(1, 1600 / Math.max(bm.width, bm.height));
      const c = document.createElement('canvas'); c.width = Math.round(bm.width * k); c.height = Math.round(bm.height * k);
      const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(bm, 0, 0, c.width, c.height);
      const blob = await new Promise(ok => c.toBlob(ok, 'image/jpeg', 0.88));
      return new File([blob], file.name.replace(/\.[^.]+$/, '') + '.jpg', { type: 'image/jpeg' });
    } catch { return file; }
  }
  $('#img').onchange = async e => {
    const fs = [...e.target.files].filter(f => /^image\//.test(f.type)); if (!fs.length) return;
    const card = $('#img').closest('.card'); let ok = 0, err = [];
    for (let i = 0; i < fs.length; i++) {
      msg('mImg', `Subiendo ${i + 1} de ${fs.length}: ${fs[i].name}`, true); barra(card, i / fs.length * 100);
      try { await subirArchivo('imagen', await optimizar(fs[i])); ok++; } catch (x) { err.push(fs[i].name + ': ' + x.message); }
    }
    barra(card, null); e.target.value = '';
    msg('mImg', `✔ ${ok} imagen(es) subidas` + (err.length ? ' · Errores: ' + err.join(' | ') : ''), !err.length); cargar();
  };

  // ---------- stock ----------
  $$('.tabs button').forEach(t => t.onclick = () => { $$('.tabs button').forEach(x => { x.classList.toggle('on', x === t); $('#' + x.dataset.tab).hidden = x !== t; }); });
  let stk = null;
  $('#stk').onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    if (/\.pdf$/i.test(f.name)) { stk = { file: f, pdf: true }; $('#stkMap').hidden = true; $('#stkEnv').disabled = false; msg('mStk', 'PDF listo. Al enviarlo verá 2 pasos: 1) envío del documento · 2) lectura con IA.', true); return; }
    try { stk = Object.assign({ file: f }, await leerTabla(f)); mapear($('#stkMap'), 'data-s', stk.head); vista($('#stkPrev'), stk.head, stk.datos); $('#stkMap').hidden = false; $('#stkEnv').disabled = false; msg('mStk', stk.datos.length + ' filas leídas', true); }
    catch (x) { msg('mStk', x.message); }
  };
  $('#stkEnv').onclick = async () => {
    const b = $('#stkEnv'); b.disabled = true;
    try {
      if (stk.pdf) { const card = b.closest('.card'); if (!await enviarPDF('stock', stk.file, 'mStk', card)) b.disabled = false; setTimeout(() => barra(card, null), 3000); return; }
      const filas = filasDe($('#stkMap'), 'data-s', stk.datos);
      subirArchivo('stock', stk.file).catch(() => { }); // copia del archivo en Drive
      const r = await api({ accion: 'prov_filas', tipo: 'stock', archivo: stk.file.name, filas });
      msg('mStk', '✔ ' + r.msg, true); cargar();
    } catch (x) { msg('mStk', x.message); b.disabled = false; }
  };
  $('#stAuto').onclick = async () => {
    try {
      const r = await api({ accion: 'prov_enlace', tipo: 'stock_auto', url: $('#stUrl').value.trim(), pestana: $('#stPes').value, colModelo: $('#stMod').value, colDisponible: $('#stDis').value, colMarca: $('#stMar').value });
      msg('mStB', '✔ ' + r.msg, true); cargar();
    } catch (x) { msg('mStB', x.message); }
  };

  // ---------- enlaces de Drive ----------
  $$('[data-link]').forEach(b => b.onclick = async () => {
    try { const r = await api({ accion: 'prov_enlace', tipo: b.dataset.link, url: $('#' + b.dataset.src).value.trim() }); msg(b.dataset.m, '✔ ' + r.msg, true); cargar(); }
    catch (x) { msg(b.dataset.m, x.message); }
  });

  // ---------- datos ----------
  $('#fDat').onsubmit = async e => {
    e.preventDefault();
    try { const r = await api(Object.assign({ accion: 'prov_datos' }, Object.fromEntries(new FormData(e.target)))); msg('mDat', '✔ ' + r.msg, true); }
    catch (x) { msg('mDat', x.message); }
  };

  // ---------- perfil ----------
  async function cargar() {
    perfil = await api({ accion: 'prov_perfil' }); maxMB = perfil.maxMB || 25;
    $('#sub').textContent = perfil.proveedor + ' · ' + perfil.id;
    $('#cuenta').textContent = perfil.cuentaLectura || 'nuestra cuenta';
    const f = $('#fDat'); ['contacto', 'telefono', 'correo', 'ruc', 'rubro', 'condiciones'].forEach(n => { if (!f[n].value) f[n].value = perfil[n] || ''; });
    $('#kpis').innerHTML = [['Catálogo', perfil.ultCatalogo || 'pendiente'], ['Imágenes', perfil.imagenes || 0],
      ['Stock (' + (perfil.modoStock || 'sin definir') + ')', perfil.ultImport || 'pendiente']].map(k => `<div class="kpi">${esc(k[0])}<b>${esc(k[1])}</b></div>`).join('');
    if (perfil.modoStock === 'Automático') { $('[data-tab=stB]').click(); $('#stUrl').value = perfil.hojaStock; }
    $('#hist').innerHTML = (perfil.cargas || []).map(c => `<tr><td>${esc(c.fecha)}</td><td><b>${esc(c.tipo)}</b></td><td>${esc(c.detalle || c.archivo)}</td><td>${c.filas ? esc(c.filas) + ' filas' : ''}</td></tr>`).join('') || '<tr><td>Aún no hay envíos.</td></tr>';
  }

  // ---------- inicio ----------
  if (!API) { $('#mErr').textContent = 'Portal sin conexión (falta la API).'; return; }
  if (!K) {
    $('#publico').hidden = false;
    $('#fSol').onsubmit = async e => {
      e.preventDefault(); const b = e.target.querySelector('button'); b.disabled = true;
      try { const r = await api(Object.assign({ accion: 'prov_solicitud' }, Object.fromEntries(new FormData(e.target)))); msg('mSol', '✔ ' + r.msg, true); e.target.reset(); }
      catch (x) { msg('mSol', x.message); b.disabled = false; }
    };
  } else {
    $('#privado').hidden = false;
    cargar().catch(x => { $('#privado').hidden = true; $('#mErr').textContent = x.message; });
  }
})();
