/* ===== Backup de toda la información (Configuración > Datos > Backup) =====
   Lee todas las colecciones de Firestore con la sesión del Super usuario y descarga:
   1. Un Excel legible (una hoja por tipo de información). Las imágenes y archivos adjuntos no caben en una celda:
      en el Excel aparece cuántos hay.
   2. Un JSON con TODO, imágenes y archivos incluidos (sirve para restaurar). */

const BK_DOCS_CONFIG = ['empresa', 'consecutivos', 'datos', 'tasas'];

/* Firestore Timestamp -> Date, recursivo (para el JSON) */
function bkNormalizar(v) {
  if (v && typeof v.toDate === 'function') return v.toDate().toISOString();
  if (Array.isArray(v)) return v.map(bkNormalizar);
  if (v && typeof v === 'object') return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, bkNormalizar(x)]));
  return v;
}

const bkEsArchivo = x => typeof x === 'string' && x.startsWith('data:');

/* Objeto anidado -> { 'costos.valorUnidad': 1.2, ... } para una fila de Excel */
function bkPlano(obj, pre = '', out = {}) {
  Object.entries(obj || {}).forEach(([k, v]) => {
    const key = pre ? `${pre}.${k}` : k;
    if (v && typeof v.toDate === 'function') out[key] = v.toDate();
    else if (Array.isArray(v)) {
      if (!v.length) out[key] = '';
      else if (v.every(bkEsArchivo)) out[key] = `${v.length} archivo(s)`;
      else if (v.some(x => x && typeof x === 'object')) out[key] = `${v.length} registro(s) (ver hoja aparte)`;
      else out[key] = v.join(', ');
    } else if (v && typeof v === 'object') bkPlano(v, key, out);
    else if (bkEsArchivo(v)) out[key] = '[archivo adjunto]';
    else out[key] = typeof v === 'string' && v.length > 32000 ? v.slice(0, 32000) : v;
  });
  return out;
}

function bkHoja(wb, nombre, filas) {
  const ws = wb.addWorksheet(nombre.slice(0, 31), { views: [{ state: 'frozen', ySplit: 1 }] });
  if (!filas.length) { ws.addRow(['Sin registros']); return; }
  const cols = [];
  filas.forEach(f => Object.keys(f).forEach(k => { if (!cols.includes(k)) cols.push(k); }));
  ws.columns = cols.map(k => ({ header: k, key: k, width: Math.min(45, Math.max(12, k.length + 2)) }));
  filas.forEach(f => ws.addRow(f));
  const cab = ws.getRow(1);
  cab.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  cab.eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0D0D0D' } }; });
  ws.eachRow((row, n) => { if (n > 1) row.eachCell(c => { if (c.value instanceof Date) c.numFmt = 'yyyy-mm-dd hh:mm'; }); });
}

function bkDescargar(blob, nombre) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = nombre;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

async function bkGenerar() {
  if (!sesionActual || sesionActual.rol !== APP_CONFIG.ROLES.SUPER) { alert('Solo el Super usuario puede descargar el backup.'); return; }
  if (!window.ExcelJS) { alert('No se cargó la librería de Excel. Revisa tu conexión y recarga la página.'); return; }
  const btn = document.getElementById('btnBackup');
  btn.disabled = true; const txt = btn.textContent; btn.textContent = 'Generando backup…';
  try {
    const C = APP_CONFIG.COLECCIONES;
    // Cada parte se lee por separado: si las reglas de Firestore no dejan leer alguna, el backup sigue con el resto y lo avisa
    const fallos = [];
    const leer = async (nombre, rotulo) => {
      try { return (await db.collection(nombre).get()).docs.map(d => ({ id: d.id, ...d.data() })); }
      catch (err) { console.error(`Backup: no se pudo leer ${nombre}`, err); fallos.push(`${rotulo} (${err.code || err.message})`); return []; }
    };
    const cotizaciones = await leer('cotizaciones', 'Cotizaciones');
    if (!cotizaciones.length && fallos.length) throw new Error(fallos.join(', '));
    const usuarios = await leer(C.usuarios, 'Usuarios');
    const usuarioEmail = await leer(C.usuarioEmail, 'Accesos usuario-correo');
    const configuracion = {};
    for (const id of BK_DOCS_CONFIG) {
      try { const d = await db.collection(C.configuracion).doc(id).get(); if (d.exists) configuracion[id] = d.data(); }
      catch (err) { console.error(`Backup: no se pudo leer configuracion/${id}`, err); fallos.push(`Configuración ${id} (${err.code || err.message})`); }
    }

    const esEP = c => c.origen === 'EasyPack';
    const sinDetalle = c => { const { pagos, pagosGroupack, ...resto } = c; return resto; };
    const pagos = [];
    cotizaciones.forEach(c => {
      (c.pagos || []).forEach(p => pagos.push({ cotizacion: c.id, cliente: c.cliente, tipo: 'Pago del cliente', ...bkPlano(p) }));
      (c.pagosGroupack || []).forEach(p => pagos.push({ cotizacion: c.id, cliente: c.cliente, tipo: 'Pago a Groupack', ...bkPlano(p) }));
    });
    const ordenes = cotizaciones.filter(c => c.orden && c.orden.booth).map(c => ({
      consecutivo: c.orden.booth, cotizacion: c.id, cliente: c.cliente, producto: c.nombreProducto || c.descripcion || '',
      ...bkPlano(c.orden)
    })).sort((a, b) => (a.consecutivo - b.consecutivo) || ((a.fila || 0) - (b.fila || 0)));
    const config = [];
    Object.entries(configuracion).forEach(([doc, datos]) => Object.entries(bkPlano(datos)).forEach(([campo, valor]) => config.push({ documento: doc, campo, valor })));

    const wb = new ExcelJS.Workbook();
    wb.created = new Date();
    bkHoja(wb, 'Cotizaciones', cotizaciones.filter(c => !esEP(c)).map(c => bkPlano(sinDetalle(c))));
    bkHoja(wb, 'Cotizaciones EasyPack', cotizaciones.filter(esEP).map(c => bkPlano(sinDetalle(c))));
    bkHoja(wb, 'Órdenes de compra', ordenes);
    bkHoja(wb, 'Pagos', pagos);
    bkHoja(wb, 'Usuarios', usuarios.map(u => bkPlano(u)));
    bkHoja(wb, 'Accesos (usuario-correo)', usuarioEmail.map(u => bkPlano(u)));
    bkHoja(wb, 'Configuración', config);

    const fecha = typeof hoyBogota === 'function' ? hoyBogota() : new Date().toISOString().slice(0, 10);
    const buf = await wb.xlsx.writeBuffer();
    bkDescargar(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `backup-adma-${fecha}.xlsx`);
    const json = { generado: new Date().toISOString(), cotizaciones, usuarios, usuario_email: usuarioEmail, configuracion };
    bkDescargar(new Blob([JSON.stringify(bkNormalizar(json), null, 1)], { type: 'application/json' }), `backup-adma-${fecha}-completo.json`);
    alert(`Backup listo: ${cotizaciones.length} cotizaciones, ${ordenes.length} ítems de órdenes, ${pagos.length} pagos y ${usuarios.length} usuarios.\n\nSe descargaron dos archivos: el Excel y un JSON completo (con imágenes y archivos adjuntos).` +
      (fallos.length ? `\n\nNo se pudieron incluir (sin permiso de lectura): ${fallos.join(', ')}.` : ''));
  } catch (err) {
    console.error('Error al generar el backup:', err);
    alert('No se pudo generar el backup.\n\nDetalle: ' + (err.code || err.message || err) + '\n\nEnvíale este detalle al soporte para revisarlo.');
  } finally { btn.disabled = false; btn.textContent = txt; }
}

document.addEventListener('DOMContentLoaded', () => {
  const b = document.getElementById('btnBackup');
  if (b) b.addEventListener('click', bkGenerar);
});
