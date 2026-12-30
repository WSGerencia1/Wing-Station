/**
 * Inventario de bodega · Wing Station
 * Recibe los conteos de la app y los guarda en Drive:
 *   Bodega / Inventario Bodega / «Inventario bodega - Diciembre 2026.xlsx»
 * Un archivo de Excel por mes: la hoja «Resumen» compara los conteos del mes y cada conteo tiene su propia hoja.
 * Los datos viven en la subcarpeta «Datos de la app (no borrar)» y el Excel se vuelve a escribir con cada cambio:
 * lo que se edite a mano dentro del Excel se pierde en el siguiente guardado. Para cambiar un conteo, usar Corregir en la app.
 * El Excel lleva el mismo formato que los de las otras apps (Limpieza y desinfección, Recepción, Caja menor).
 *
 * Primera vez: ejecutar «configurar» (da los permisos y crea las carpetas) y luego
 *   Implementar › Nueva implementación › Aplicación web
 *   Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier persona
 * Para actualizar: Implementar › Administrar implementaciones › lápiz › Nueva versión
 */

/* ===================== CONFIGURACIÓN ===================== */
const CONTENEDOR_ID = '1AP_mcfPROUeruDWI7vrzPV2DXuiYJJrp'; // carpeta «Bodega»
const NOMBRE_CARPETA = 'Inventario Bodega';
const NOMBRE_DATOS = 'Datos de la app (no borrar)';
const NOMBRE_ARCHIVO = 'Inventario bodega';
/* ========================================================= */

const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Ejecutar una vez desde el editor: pide los permisos, crea las carpetas y comprueba que puede escribir un Excel. */
function configurar() {
  const c = carpeta_();
  carpetaDatos_();
  const f = DriveApp.createFile(excel_('2026-01', []).setName('Prueba inventario (se borra sola).xlsx'));
  Drive.Files.update({}, f.getId(), excel_('2026-01', []));
  f.setTrashed(true);
  console.log('Listo. Carpeta: ' + c.getUrl());
}

/* ---------- Entradas de la app ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out = { ok: true, app: 'inventario-bodega' };
  try {
    if (p.accion === 'listar') {
      revisarMes_(p.mes);
      const d = leerDatos_(p.mes).datos, x = archivoExcel_(p.mes);
      // De lo eliminado solo se informa que ya no está.
      out.registros = d.registros.map(r => r.borrado ? { id: r.id, fecha: r.fecha, mod: r.mod, borrado: true } : r);
      out.excelAlDia = !d.excelPendiente && (!!x || !d.registros.length);
      out.url = x ? x.getUrl() : '';
    }
  } catch (err) {
    console.error(err);
    out = { ok: false, error: String(err) };
  }
  if (/^[A-Za-z0-9_]+$/.test(p.callback || '')) {
    return ContentService.createTextOutput(p.callback + '(' + JSON.stringify(out) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return json_(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const data = JSON.parse(e.postData.contents);
    if (data.accion !== 'guardar' || !Array.isArray(data.registros)) return json_({ ok: false, error: 'accion' });
    revisarMes_(data.mes);
    return json_({ ok: true, cambios: guardar_(data.mes, data.registros, data.lista) });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Guardar ---------- */
function guardar_(mes, nuevos, lista) {
  const a = leerDatos_(mes), d = a.datos;
  let cambioLista = false;
  // Productos que la app cuenta hoy, [categoría, producto, unidad]: con ellos se arma el Excel.
  if (Array.isArray(lista) && lista.length && lista.length <= 500 && lista.every(p => Array.isArray(p) && p.length === 3 && p.every(t => typeof t === 'string' && t.length <= 120)) && JSON.stringify(lista) !== JSON.stringify(d.lista)) { d.lista = lista; cambioLista = d.registros.length > 0; }
  let n = 0;
  nuevos.forEach(r => {
    if (!valido_(r, mes)) { console.error('Inventario no válido: ' + JSON.stringify(r).slice(0, 500)); return; }
    if (mezclar_(d.registros, r)) n++;
  });
  if (n || cambioLista) { d.excelPendiente = true; escribirDatos_(mes, a.archivo, d); }
  // Si el Excel falla o lo borraron, el siguiente envío lo vuelve a escribir.
  if (d.excelPendiente || (d.registros.length && !archivoExcel_(mes))) {
    escribirExcel_(mes, d.registros, d.lista);
    d.excelPendiente = false;
    escribirDatos_(mes, leerDatos_(mes).archivo, d);
  }
  return n;
}

// Agrega o reemplaza un inventario. Un reintento con la misma versión no cambia nada, y lo eliminado conserva su conteo por si hay que recuperarlo.
function mezclar_(lista, r) {
  const i = lista.findIndex(x => x.id === r.id);
  if (i >= 0 && lista[i].mod >= r.mod) return false;
  const limpio = r.borrado ? Object.assign({}, lista[i], { id: r.id, fecha: r.fecha, mod: r.mod, borrado: true }) :
    { id: r.id, fecha: r.fecha, resp: r.resp.slice(0, 60), nota: String(r.nota || '').slice(0, 300), creado: String(r.creado).slice(0, 30), mod: r.mod, items: r.items.map(x => detalleValido_(x) ? [x[0], x[1], x[2], x[3], x[4].k !== undefined ? { k: x[4].k } : { p: x[4].p.map(y => [y[0], y[1]]), s: x[4].s }] : [x[0], x[1], x[2], x[3]]) };
  if (i >= 0) lista[i] = limpio; else lista.push(limpio);
  return true;
}

function valido_(r, mes) {
  const txt = (v, max) => typeof v === 'string' && v.length > 0 && v.length <= max;
  const base = !!r && txt(r.id, 80) && /^\d{4}-(0[1-9]|1[0-2])-\d{2}$/.test(r.fecha || '') && r.fecha.slice(0, 7) === mes && /^\d{4}-\d{2}-\d{2}T[\d:.]+Z$/.test(r.mod || '');
  if (!base || r.borrado) return base;
  return txt(r.resp, 60) && txt(r.creado, 30) && Array.isArray(r.items) && r.items.length > 0 && r.items.length <= 500 &&
    r.items.every(x => Array.isArray(x) && txt(x[0], 80) && txt(x[1], 120) && txt(x[2], 60) && (x[3] === null || (typeof x[3] === 'number' && isFinite(x[3]) && x[3] >= 0 && x[3] < 1e7))) &&
    r.items.some(x => x[3] !== null);
}

// Detalle de una cantidad: {k: kilos pesados}, o por paquetes {p: [[paquetes, contenido de cada uno]], s: sueltas}, que solo se guarda si la suma da el total.
function detalleValido_(x) {
  const d = x[4], num = v => typeof v === 'number' && isFinite(v) && v >= 0 && v < 1e7;
  if (!d) return false;
  if (d.k !== undefined) return num(d.k);
  return Array.isArray(d.p) && d.p.length <= 30 && num(d.s) && d.p.every(y => Array.isArray(y) && Number.isInteger(y[0]) && y[0] >= 0 && (num(y[1]) || y[0] === 0)) &&
    Math.abs(d.p.reduce((t, y) => t + y[0] * y[1], d.s) - x[3]) < 0.01;
}
function textoDetalle_(d, unidad) {
  if (!d) return '';
  const n = v => String(v).replace('.', ',');
  if (d.k !== undefined) return d.k ? n(d.k) + (d.k === 1 ? ' kilo' : ' kilos') : '';
  const c = /^Galón/.test(unidad) ? ['galón', 'galones'] : unidad === 'Kilogramo' ? ['kilo', 'kilos'] : null, de = v => n(v) + (c ? ' ' + (v === 1 ? c[0] : c[1]) : '');
  const g = d.p.filter(y => y[0] > 0).map(y => y[0] + (y[0] === 1 ? ' paquete de ' : ' paquetes de ') + de(y[1]));
  if (d.s) g.push(de(d.s) + (c ? ' suelto' : ' suelta') + (d.s === 1 ? '' : 's'));
  return g.join(' + ');
}

/* ---------- Archivos en Drive ---------- */
function leerDatos_(mes) {
  const nombre = 'inventario-' + mes + '.json', props = PropertiesService.getScriptProperties(), id = props.getProperty('DATOS_' + mes);
  let f = null;
  if (id) { try { f = DriveApp.getFileById(id); if (f.isTrashed()) f.setTrashed(false); } catch (e) { console.error(e); } }
  if (!f) f = primero_(carpetaDatos_().getFilesByName(nombre));
  // Sin los datos no se puede reescribir el Excel sin perder los conteos anteriores: mejor detenerse.
  if (!f && (id || archivoExcel_(mes))) throw new Error('No se encuentra «' + nombre + '» en «' + NOMBRE_DATOS + '». No se cambia nada para no perder inventarios.');
  if (!f) return { archivo: null, datos: { registros: [], excelPendiente: false } };
  return { archivo: f, datos: JSON.parse(f.getBlob().getDataAsString('UTF-8')) };
}

function escribirDatos_(mes, archivo, datos) {
  const t = JSON.stringify(datos);
  const f = archivo ? archivo.setContent(t) : carpetaDatos_().createFile('inventario-' + mes + '.json', t, 'application/json');
  PropertiesService.getScriptProperties().setProperty('DATOS_' + mes, f.getId());
}

function nombreExcel_(mes) { const p = mes.split('-'); return NOMBRE_ARCHIVO + ' - ' + MESES[Number(p[1]) - 1] + ' ' + p[0] + '.xlsx'; }

function archivoExcel_(mes) {
  const id = PropertiesService.getScriptProperties().getProperty('EXCEL_' + mes);
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return f; } catch (e) { console.error(e); } }
  return primero_(carpeta_().getFilesByName(nombreExcel_(mes)));
}

// Reescribe el mismo archivo, así el enlace del Excel del mes no cambia.
function escribirExcel_(mes, registros, lista) {
  const blob = excel_(mes, registros, lista), f = archivoExcel_(mes);
  let id;
  if (f) { id = f.getId(); Drive.Files.update({}, id, blob); }
  else id = carpeta_().createFile(blob).getId();
  PropertiesService.getScriptProperties().setProperty('EXCEL_' + mes, id);
}

function excel_(mes, registros, lista) {
  const partes = libro_(mes, registros, lista).map(x => /\.png$/.test(x[0]) ? Utilities.newBlob(Utilities.base64Decode(x[1]), 'image/png', x[0]) : Utilities.newBlob(x[1], 'application/xml', x[0]));
  return Utilities.zip(partes, nombreExcel_(mes)).setContentType(XLSX);
}

// Primer elemento que no esté en la papelera (DriveApp también devuelve los borrados).
function primero_(it) {
  while (it.hasNext()) { const x = it.next(); if (!x.isTrashed()) return x; }
  return null;
}

function carpetaGuardada_(clave, crear) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(clave);
  if (id) { try { const c = DriveApp.getFolderById(id); if (!c.isTrashed()) return c; } catch (e) { console.error(e); } }
  const c = crear();
  props.setProperty(clave, c.getId());
  return c;
}
function carpeta_() {
  return carpetaGuardada_('CARPETA', () => { const d = DriveApp.getFolderById(CONTENEDOR_ID); return primero_(d.getFoldersByName(NOMBRE_CARPETA)) || d.createFolder(NOMBRE_CARPETA); });
}
function carpetaDatos_() {
  return carpetaGuardada_('CARPETA_DATOS', () => { const d = carpeta_(); return primero_(d.getFoldersByName(NOMBRE_DATOS)) || d.createFolder(NOMBRE_DATOS); });
}

/* ---------- Libro de Excel ---------- */
// Mismo formato que el Excel de Limpieza y desinfección: franja con el logo, título, encabezados en verde petróleo,
// una fila clara por línea de productos, filas alternadas y, en naranja, lo que quedó sin contar.
const PETROLEO = '154753', CLARO = 'E6EFF1', BLANCO = 'FFFFFF', ALTERNO = 'F4F6F7', NARANJA = 'FFF4E0', BORDE = 'CFDDE1';
// Letras Arial: [negrita, color, tamaño]
const LETRAS = { texto: [0, '1A2B2E', 10], titulo: [1, PETROLEO, 14], encabezado: [1, BLANCO, 10], linea: [1, PETROLEO, 10], nota: [0, '4D6C75', 9], franja: [0, BLANCO, 10] };
const LOGO_PX = [354, 70], DIAS = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

// Arma los archivos internos de un .xlsx: [ruta, contenido]. El logo va en base64.
function libro_(mes, registros, lista) {
  const vivos = registros.filter(r => !r.borrado).map(r => deLista_(r, lista)).sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : a.creado < b.creado ? -1 : 1);
  const usados = {}, estilos = estilos_();
  const nombres = vivos.map(r => { const p = r.fecha.split('-'), base = p[2] + ' ' + MESES[Number(p[1]) - 1].slice(0, 3).toLowerCase(); usados[base] = (usados[base] || 0) + 1; return usados[base] > 1 ? base + ' (' + usados[base] + ')' : base; });
  const hojas = [['Resumen', hojaResumen_(mes, vivos, nombres, estilos)]];
  for (let i = vivos.length - 1; i >= 0; i--) hojas.push([nombres[i], hojaConteo_(vivos[i], estilos)]); // el más reciente primero
  const cab = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', ns = 'http://schemas.openxmlformats.org/', rel = ns + 'officeDocument/2006/relationships', app = 'application/vnd.openxmlformats-officedocument.', ct = app + 'spreadsheetml.';
  const rels = x => cab + '<Relationships xmlns="' + ns + 'package/2006/relationships">' + x.map((y, i) => '<Relationship Id="rId' + (i + 1) + '" Type="' + rel + '/' + y[0] + '" Target="' + y[1] + '"/>').join('') + '</Relationships>';
  const parte = (ruta, tipo) => '<Override PartName="/xl/' + ruta + '.xml" ContentType="' + tipo + '+xml"/>';
  const partes = [
    ['[Content_Types].xml', cab + '<Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
      parte('workbook', ct + 'sheet.main') + parte('styles', ct + 'styles') + hojas.map((h, i) => parte('worksheets/sheet' + (i + 1), ct + 'worksheet') + parte('drawings/drawing' + (i + 1), app + 'drawing')).join('') + '</Types>'],
    ['_rels/.rels', rels([['officeDocument', 'xl/workbook.xml']])],
    ['xl/workbook.xml', cab + '<workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + rel + '"><sheets>' + hojas.map((h, i) => '<sheet name="' + xml_(h[0]) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', rels(hojas.map((h, i) => ['worksheet', 'worksheets/sheet' + (i + 1) + '.xml']).concat([['styles', 'styles.xml']]))],
    ['xl/styles.xml', cab + estilos.xml()],
    ['xl/media/logo.png', LOGO]
  ];
  hojas.forEach((h, i) => {
    const n = i + 1;
    partes.push(['xl/worksheets/sheet' + n + '.xml', cab + h[1].xml], ['xl/worksheets/_rels/sheet' + n + '.xml.rels', rels([['drawing', '../drawings/drawing' + n + '.xml']])],
      ['xl/drawings/drawing' + n + '.xml', cab + dibujo_(h[1].anchos)], ['xl/drawings/_rels/drawing' + n + '.xml.rels', rels([['image', '../media/logo.png']])]);
  });
  return partes;
}

// Cada combinación que se pide queda registrada una sola vez.
// o: {l: letra de LETRAS, f: color de fondo, b: con borde, h: 'left' o 'center', w: ajustar texto, n: formato de número}
function estilos_() {
  // El estilo 0 es Calibri 11: Excel mide con él el ancho de las columnas.
  const lista = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'], letras = Object.keys(LETRAS), fondos = [], idx = {};
  const pedir = o => {
    const k = JSON.stringify(o);
    if (k in idx) return idx[k];
    if (o.f && fondos.indexOf(o.f) < 0) fondos.push(o.f);
    lista.push('<xf numFmtId="' + (o.n || 0) + '" fontId="' + (letras.indexOf(o.l) + 1) + '" fillId="' + (o.f ? fondos.indexOf(o.f) + 2 : 0) + '" borderId="' + (o.b ? 1 : 0) + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' +
      '<alignment horizontal="' + (o.h || 'left') + '" vertical="center"' + (o.w ? ' wrapText="1"' : '') + '/></xf>');
    return idx[k] = lista.length - 1;
  };
  const color = c => 'rgb="FF' + c + '"/>', lado = n => '<' + n + ' style="thin"><color ' + color(BORDE) + '</' + n + '>';
  return { pedir: pedir, xml: () => '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="' + (letras.length + 1) + '"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
    letras.map(k => '<font>' + (LETRAS[k][0] ? '<b/>' : '') + '<sz val="' + LETRAS[k][2] + '"/><color ' + color(LETRAS[k][1]) + '<name val="Arial"/><family val="2"/></font>').join('') + '</fonts>' +
    '<fills count="' + (fondos.length + 2) + '"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + fondos.map(c => '<fill><patternFill patternType="solid"><fgColor ' + color(c) + '</patternFill></fill>').join('') + '</fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + ['left', 'right', 'top', 'bottom'].map(lado).join('') + '<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="' + lista.length + '">' + lista.join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' };
}

function xml_(v) {
  return String(v).replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}
function col_(n) { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; }

// El logo va en el centro de la franja, sin deformarlo.
function pxColumna_(w) { return Math.floor(w * 7 + 5); }
function dibujo_(anchos) {
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/', px = anchos.map(pxColumna_);
  let x = Math.max(0, Math.round((px.reduce((t, w) => t + w, 0) - LOGO_PX[0]) / 2)), c = 0;
  while (c < px.length - 1 && x >= px[c]) x -= px[c++];
  return '<xdr:wsDr xmlns:xdr="' + a + 'spreadsheetDrawing" xmlns:a="' + a + 'main"><xdr:oneCellAnchor><xdr:from><xdr:col>' + c + '</xdr:col><xdr:colOff>' + x * 9525 + '</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>47625</xdr:rowOff></xdr:from>' +
    '<xdr:ext cx="' + LOGO_PX[0] * 9525 + '" cy="' + LOGO_PX[1] * 9525 + '"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="Wing Station"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>';
}

// h: {titulo, detalle, encabezados, anchos, lineas: [[línea, filas: [valores]]], total, nota, pie}
// En las filas, null es un producto que quedó sin contar (naranja) y '' uno que no estaba en la lista de ese conteo.
function hoja_(h, est) {
  const n = h.anchos.length, filas = [], unir = [];
  const fila = (alto, celdas) => { filas.push([alto, celdas]); return filas.length; };
  // Texto en la primera columna y el mismo fondo hasta el final de la tabla.
  const ancha = (alto, v, o) => { const f = fila(alto, h.anchos.map((w, i) => [i ? '' : v, o])); unir.push('A' + f + ':' + col_(n) + f); };
  const renglones = (t, w) => Math.ceil(String(t).length / w) || 1, total = h.anchos.reduce((a, b) => a + b, 0);
  ancha(60, 'WING STATION', { l: 'franja', f: PETROLEO, h: 'center' }); // queda detrás del logo: se lee donde el visor no muestra imágenes
  fila(27, [[h.titulo, { l: 'titulo' }]]);
  ancha(20, h.detalle, { l: 'nota', f: CLARO });
  fila(24, h.encabezados.map(t => [t, { l: 'encabezado', f: PETROLEO, b: 1, h: 'center' }]));
  h.lineas.forEach(([linea, items]) => {
    ancha(20, linea, { l: 'linea', f: CLARO, b: 1 });
    items.forEach((x, k) => fila(Math.max(21, 8 + 13 * Math.max.apply(null, x.map((v, i) => typeof v === 'string' ? renglones(v, h.anchos[i]) : 1))), x.map((v, i) => {
      const o = { l: 'texto', f: v === null ? NARANJA : k % 2 ? ALTERNO : BLANCO, b: 1, h: i ? 'center' : 'left', w: 1 };
      if (typeof v === 'number') o.n = Number.isInteger(v) ? 3 : 4;
      return [v, o];
    })));
  });
  ancha(21, h.total, { l: 'linea', f: CLARO, b: 1 });
  if (h.nota) ancha(8 + 13 * renglones('Observaciones: ' + h.nota, total), 'Observaciones: ' + h.nota, { l: 'texto', b: 1, w: 1 });
  fila(15, [[h.pie, { l: 'nota' }]]);
  const celda = (f, c, v, o) => { const a = ' r="' + col_(c) + f + '" s="' + est.pedir(o) + '"'; return v === null || v === '' ? '<c' + a + '/>' : typeof v === 'number' ? '<c' + a + '><v>' + v + '</v></c>' : '<c' + a + ' t="inlineStr"><is><t xml:space="preserve">' + xml_(v) + '</t></is></c>'; };
  return { anchos: h.anchos, xml: '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="FF' + PETROLEO + '"/><pageSetUpPr fitToPage="1"/></sheetPr>' +
    '<sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>' +
    '<cols>' + h.anchos.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols><sheetData>' +
    filas.map((x, i) => '<row r="' + (i + 1) + '" ht="' + x[0] + '" customHeight="1">' + x[1].map((y, c) => celda(i + 1, c + 1, y[0], y[1])).join('') + '</row>').join('') + '</sheetData>' +
    '<mergeCells count="' + unir.length + '">' + unir.map(u => '<mergeCell ref="' + u + '"/>').join('') + '</mergeCells><printOptions horizontalCentered="1"/><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>' +
    '<pageSetup orientation="' + (total > 130 ? 'landscape' : 'portrait') + '" fitToWidth="1" fitToHeight="0"/><drawing r:id="rId1"/></worksheet>' };
}

// El conteo como sale en el Excel, sin tocar lo guardado: en el orden y las categorías de la lista de hoy, y con la descripción
// de hoy si la unidad es la misma. Lo que se sacó de la lista no aparece, salvo que tenga cantidad (esa no se esconde).
function deLista_(r, lista) {
  if (!lista || lista[0].length !== 3) return r;
  const m = {}, unidad = t => t.replace(/ x \d+ gramos$/, '').replace('Paquete x 16 onz', 'Libra');
  r.items.forEach(x => { m[x[1]] = x; });
  const items = lista.filter(p => m[p[1]]).map(p => { const x = m[p[1]]; delete m[p[1]]; return [p[0], p[1], unidad(p[2]) === unidad(x[2]) ? p[2] : x[2]].concat(x.slice(3)); });
  return Object.assign({}, r, { items: items.concat(r.items.filter(x => m[x[1]] && x[3])) });
}

// Agrupa los productos por línea, en el orden en que vienen.
function porLinea_(items) {
  const g = [], i = {};
  items.forEach(x => { if (!(x[0] in i)) { i[x[0]] = g.length; g.push([x[0], []]); } g[i[x[0]]][1].push(x); });
  return g;
}

function titulo_(t) { return t.charAt(0).toUpperCase() + t.slice(1).toLowerCase().replace(/^b\b/, 'B'); }
const PIE = 'Cantidades en la unidad de cada producto   ·   En naranja: quedó sin contar';

function hojaConteo_(r, est) {
  const p = r.fecha.split('-').map(Number), dia = DIAS[new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()];
  const conDetalle = r.items.some(x => textoDetalle_(x[4], x[2])), contados = r.items.filter(x => x[3] !== null).length;
  return hoja_({
    titulo: 'Inventario de bodega · Planta · ' + dia + ' ' + p[2] + ' de ' + MESES[p[1] - 1].toLowerCase() + ' de ' + p[0],
    detalle: 'Responsable: ' + r.resp,
    encabezados: ['Producto', 'Unidad', 'Cantidad'].concat(conDetalle ? ['Detalle'] : []),
    anchos: conDetalle ? [46, 24, 14, 44] : [54, 26, 20],
    lineas: porLinea_(r.items).map(([l, xs]) => [titulo_(l), xs.map(x => [x[1], x[2], x[3]].concat(conDetalle ? [textoDetalle_(x[4], x[2])] : []))]),
    total: 'Contados: ' + contados + ' de ' + r.items.length + '   ·   Sin contar: ' + (r.items.length - contados),
    nota: r.nota, pie: PIE
  }, est);
}

function hojaResumen_(mes, regs, nombres, est) {
  const p = mes.split('-'), orden = [], vistos = {}, clave = x => x[1] + '|' + x[2];
  // El orden lo da el conteo más reciente; lo que ya no está en la lista va al final de su línea.
  regs.slice().reverse().forEach(r => r.items.forEach(x => { if (!vistos[clave(x)]) { vistos[clave(x)] = true; orden.push(x); } }));
  const cant = regs.map(r => { const m = {}; r.items.forEach(x => { m[clave(x)] = x[3]; }); return m; });
  return hoja_({
    titulo: 'Inventario de bodega · Planta · ' + MESES[Number(p[1]) - 1] + ' ' + p[0],
    detalle: regs.length ? 'Cantidad en cada conteo del mes. El detalle de cada uno está en su propia hoja.' : 'Todavía no hay inventarios este mes.',
    encabezados: ['Producto', 'Unidad'].concat(regs.length ? nombres : ['Cantidad']),
    anchos: [54, 26].concat(regs.length ? regs.map(() => regs.length > 2 ? 12 : 20) : [20]),
    lineas: porLinea_(orden).map(([l, xs]) => [titulo_(l), xs.map(x => [x[1], x[2]].concat(cant.map(m => clave(x) in m ? m[clave(x)] : '')))]),
    total: 'Conteos del mes: ' + regs.length + '   ·   Productos: ' + orden.length, pie: PIE
  }, est);
}

/* ---------- Ayudas ---------- */
function revisarMes_(mes) { if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(mes || '')) throw new Error('Mes no válido'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Logo, tomado del Excel de Limpieza y desinfección.
const LOGO = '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' +
  'AAAASUVORK5CYII=';
