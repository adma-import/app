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

/* Hoja principal: una fila por cotización con los datos clave ya calculados (los mismos de la pantalla de detalle). */
function bkResumen(wb, cotizaciones) {
  const fecha = c => (c.creadoEn && typeof c.creadoEn.toDate === 'function' ? c.creadoEn.toDate() : null);
  const n = v => (typeof v === 'number' && Number.isFinite(v) ? v : null);
  const filas = cotizaciones.filter(c => c.origen !== 'EasyPack').map(c => {
    const k = c.costos || {};
    const r = cotCalculos(c) || {};
    const R = c.modulo && c.costos ? pgResumen(c) : null;
    const cop = rmb => (n(rmb) != null && k.usdRmb > 0 && k.usdCop > 0 ? (rmb / k.usdRmb) * k.usdCop : null);
    const aumentoTxt = n(k.aumentoRmb) != null ? (k.aumentoTipo === 'porcentaje' ? `${k.aumentoRmb} %` : `${k.aumentoRmb} RMB por unidad`) : '';
    return {
      fecha: fecha(c),
      cliente: c.cliente || '',
      empresa: c.origen || '',
      comercial: c.comercial || '',
      producto: c.nombreProducto || c.descripcion || '',
      estado: COT_ESTADOS[cotEstadoDe(c)] || '',
      cantidad: n(c.cantidad),
      upc: n(k.unidadesPorCaja),
      cajas: n(r.cajas),
      cbmCaja: n(k.cbmCaja),
      cbmUnidad: n(k.cbmCaja) != null && k.unidadesPorCaja > 0 ? k.cbmCaja / k.unidadesPorCaja : null,
      cbmTotal: n(r.cbmTotal),
      via: c.costos ? (r.viaAerea ? 'Aérea' : 'Marítima') : '',
      valorUnidad: n(k.valorUnidad),
      aumento: aumentoTxt,
      comisionPct: n(r.comisionPct),
      comisionRmb: n(r.comisionTotal),
      comisionCop: cop(r.comisionTotal),
      productoCop: n(r.totalCop),
      flete360: n(r.logistica360),
      conFlete: n(r.totalConFlete),
      estadoPago: R ? PG_ESTADOS[R.estado] : '',
      pagado: R ? R.pagado : null,
      pendiente: R ? R.pendiente : null,
      modulo: c.modulo || '',
      orden: c.orden && c.orden.booth ? c.orden.booth : '',
      itemNo: (c.orden && c.orden.itemNo) || c.itemNo || '',
      shippingMark: (c.orden && c.orden.marca) || c.shippingMark || '',
      broker: k.broker || '',
      creadaPor: c.creadoPor || ''
    };
  }).sort((a, b) => (b.fecha ? b.fecha.getTime() : 0) - (a.fecha ? a.fecha.getTime() : 0));

  const COLS = [
    ['Fecha de creación', 'fecha', 17, 'yyyy-mm-dd hh:mm'], ['Cliente', 'cliente', 26], ['Empresa', 'empresa', 14], ['Comercial', 'comercial', 18],
    ['Producto', 'producto', 34], ['Estado de la cotización', 'estado', 16], ['Cantidad', 'cantidad', 11, '#,##0'], ['Unidades por caja', 'upc', 11, '#,##0'],
    ['Cantidad de cajas', 'cajas', 11, '#,##0'], ['CBM por caja', 'cbmCaja', 11, '0.0000'], ['CBM por unidad', 'cbmUnidad', 12, '0.000000'], ['CBM total', 'cbmTotal', 11, '0.0000'],
    ['Vía de transporte', 'via', 11], ['Valor por unidad (RMB)', 'valorUnidad', 14, '#,##0.00'], ['Aumento', 'aumento', 18],
    ['Comisión (%)', 'comisionPct', 11, '0.00'], ['Comisión (RMB)', 'comisionRmb', 14, '#,##0.00'], ['Comisión (COP)', 'comisionCop', 16, '#,##0.00'],
    ['Valor del producto sin flete (COP)', 'productoCop', 20, '#,##0.00'], ['Flete 360 (COP)', 'flete360', 18, '#,##0.00'], ['Valor del producto con flete (COP)', 'conFlete', 20, '#,##0.00'],
    ['Estado de pago', 'estadoPago', 13], ['Pagado (COP)', 'pagado', 16, '#,##0.00'], ['Pendiente (COP)', 'pendiente', 16, '#,##0.00'],
    ['Módulo', 'modulo', 13], ['Orden de compra No.', 'orden', 12], ['Item No', 'itemNo', 16], ['Shipping Mark', 'shippingMark', 22], ['Broker', 'broker', 16], ['Creada por', 'creadaPor', 16]
  ];
  const ws = wb.addWorksheet('Resumen cotizaciones', { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }] });
  ws.columns = COLS.map(([header, key, width, fmt]) => ({ header, key, width, style: fmt ? { numFmt: fmt } : {} }));
  filas.forEach(f => ws.addRow(f));
  const cab = ws.getRow(1);
  cab.height = 34;
  cab.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  cab.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  cab.eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0D0D0D' } }; });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: COLS.length } };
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
    bkResumen(wb, cotizaciones);
    bkHoja(wb, 'Detalle técnico cotizaciones', cotizaciones.filter(c => !esEP(c)).map(c => bkPlano(sinDetalle(c))));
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
