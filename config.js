// Configuración de la app. Al publicar la API de Google Apps Script, pega aquí su URL (termina en /exec).
// Mientras esté vacía, la app usa la copia local data/productos.json (sin envío de órdenes).
window.CATALOGO_CONFIG = {
  api: 'https://script.google.com/macros/s/AKfycby_n087GKueloyFmtqNp7u-LcsRmKk9m3fZ70deCms2PhRr8vL4qsZL0oG9Jw5xOUs9/exec',
  // Supabase (marketplace). Clave PUBLICABLE: segura en el navegador; la protección está en RLS.
  supabase: { url: 'https://khyqurbavvcfeanggcig.supabase.co', key: 'sb_publishable_8v_OspJtzT0N9blqPyWDOg_xBXS-Wtj' },
  // Buscador IA (Apps Script «Buscador IA» de este canal, termina en /exec). Vacío = apagado.
  buscador: '',
};
