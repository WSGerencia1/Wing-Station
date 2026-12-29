/**
 * Inventario de bodega · Wing Station
 * Recibe los conteos de la app y los guarda en Drive:
 *   Bodega / Inventario Bodega / «Inventario bodega - Diciembre 2026.xlsx»
 * Un archivo de Excel por mes: la hoja «Resumen» compara los conteos del mes y cada conteo tiene su propia hoja.
 * Los datos viven en la subcarpeta «Datos de la app (no borrar)» y el Excel se vuelve a escribir con cada cambio:
 * lo que se edite a mano dentro del Excel se pierde en el siguiente guardado. Para cambiar un conteo, usar Corregir en la app.
 * El Excel lleva el formato de «Formato Temperatura WS.xlsx».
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
    return json_({ ok: true, cambios: guardar_(data.mes, data.registros) });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Guardar ---------- */
function guardar_(mes, nuevos) {
  const a = leerDatos_(mes), d = a.datos;
  let n = 0;
  nuevos.forEach(r => {
    if (!valido_(r, mes)) { console.error('Inventario no válido: ' + JSON.stringify(r).slice(0, 500)); return; }
    if (mezclar_(d.registros, r)) n++;
  });
  if (n) { d.excelPendiente = true; escribirDatos_(mes, a.archivo, d); }
  // Si el Excel falla o lo borraron, el siguiente envío lo vuelve a escribir.
  if (d.excelPendiente || (d.registros.length && !archivoExcel_(mes))) {
    escribirExcel_(mes, d.registros);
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
    { id: r.id, fecha: r.fecha, resp: r.resp.slice(0, 60), nota: String(r.nota || '').slice(0, 300), creado: String(r.creado).slice(0, 30), mod: r.mod, items: r.items.map(x => detalleValido_(x) ? [x[0], x[1], x[2], x[3], { p: x[4].p.map(y => [y[0], y[1]]), s: x[4].s }] : [x[0], x[1], x[2], x[3]]) };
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

// Conteo por paquetes: {p: [[paquetes, unidades de cada uno]], s: unidades sueltas}. Solo se guarda si la suma da el total.
function detalleValido_(x) {
  const d = x[4], ent = v => Number.isInteger(v) && v >= 0;
  return !!d && Array.isArray(d.p) && d.p.length <= 30 && ent(d.s) && d.p.every(y => Array.isArray(y) && ent(y[0]) && (ent(y[1]) || y[0] === 0)) &&
    d.p.reduce((t, y) => t + y[0] * y[1], d.s) === x[3];
}
function textoDetalle_(d) {
  if (!d) return '';
  const g = d.p.filter(y => y[0] > 0).map(y => y[0] + (y[0] === 1 ? ' paquete de ' : ' paquetes de ') + y[1]);
  if (d.s) g.push(d.s + (d.s === 1 ? ' suelta' : ' sueltas'));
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
function escribirExcel_(mes, registros) {
  const blob = excel_(mes, registros), f = archivoExcel_(mes);
  let id;
  if (f) { id = f.getId(); Drive.Files.update({}, id, blob); }
  else id = carpeta_().createFile(blob).getId();
  PropertiesService.getScriptProperties().setProperty('EXCEL_' + mes, id);
}

function excel_(mes, registros) {
  const partes = libro_(mes, registros).map(x => /\.png$/.test(x[0]) ? Utilities.newBlob(Utilities.base64Decode(x[1]), 'image/png', x[0]) : Utilities.newBlob(x[1], 'application/xml', x[0]));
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
// Mismo formato que «Formato Temperatura WS.xlsx»: franja con el logo, Calibri 9 en negro, un recuadro por línea con
// borde grueso por fuera y fino por dentro, los datos en otro recuadro a la derecha y las observaciones al final.
const ALTO = 12, FRANJA = '154753', PX_FRANJA = 850;

// Arma los archivos internos de un .xlsx: [ruta, contenido]. El logo va en base64.
function libro_(mes, registros) {
  const vivos = registros.filter(r => !r.borrado).sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : a.creado < b.creado ? -1 : 1);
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
      ['xl/drawings/drawing' + n + '.xml', cab + dibujo_(h[1].columnas)], ['xl/drawings/_rels/drawing' + n + '.xml.rels', rels([['image', '../media/logo.png']])]);
  });
  return partes;
}

// Cada combinación de letra, borde y alineación que se pide queda registrada una sola vez.
// o: {n: negrita, c: centrado, w: ajustar texto, d: con decimales, m: entero con miles, f: franja, t: texto blanco de la franja, b: bordes [izq, der, arr, aba] con '', 'thin' o 'medium'}
function estilos_() {
  const lista = [], bordes = ['<border><left/><right/><top/><bottom/><diagonal/></border>'], idx = {};
  const indice = (l, x) => { const i = l.indexOf(x); return i >= 0 ? i : l.push(x) - 1; };
  const pedir = o => {
    const k = JSON.stringify(o);
    if (k in idx) return idx[k];
    const lado = (n, t) => t ? '<' + n + ' style="' + t + '"><color auto="1"/></' + n + '>' : '<' + n + '/>', b = o.b || ['', '', '', ''];
    const bi = indice(bordes, '<border>' + lado('left', b[0]) + lado('right', b[1]) + lado('top', b[2]) + lado('bottom', b[3]) + '<diagonal/></border>');
    lista.push('<xf numFmtId="' + (o.d ? 4 : o.m ? 3 : 0) + '" fontId="' + (o.t ? 3 : o.n ? 1 : 0) + '" fillId="' + (o.f ? 2 : 0) + '" borderId="' + bi + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="' + (o.w ? 'top' : 'center') + '"' + (o.c ? ' horizontal="center"' : '') + (o.w ? ' wrapText="1"' : '') + '/></xf>');
    return idx[k] = lista.length - 1;
  };
  // El estilo 0 es Calibri 11: Excel mide con él el ancho de las columnas.
  lista.push('<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/>');
  const letra = n => '<font>' + (n ? '<b/>' : '') + '<sz val="9"/><color rgb="FF000000"/><name val="Calibri"/><family val="2"/></font>';
  return { pedir: pedir, xml: () => '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="4">' + letra(0) + letra(1) + letra(0).replace('"9"', '"11"') + letra(1).replace('"9"', '"16"').replace('FF000000', 'FFFFFFFF') + '</fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF' + FRANJA + '"/></patternFill></fill></fills>' +
    '<borders count="' + bordes.length + '">' + bordes.join('') + '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="2" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="' + lista.length + '">' + lista.join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' };
}

function xml_(v) {
  return String(v).replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}
function col_(n) { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; }

// La franja mide lo mismo que la tabla, hasta PX_FRANJA; si la tabla es más ancha sigue el color de fondo.
function altoFranja_(px) { return Math.round(px * 520668 / 5038725); } // proporción que tiene en el formato de temperaturas
// Se ancla a las celdas, como en ese formato, para que cierre justo con la tabla.
function dibujo_(columnas) {
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/', punto = (n, c, f) => '<xdr:' + n + '><xdr:col>' + c + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + f + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:' + n + '>';
  return '<xdr:wsDr xmlns:xdr="' + a + 'spreadsheetDrawing" xmlns:a="' + a + 'main"><xdr:twoCellAnchor>' + punto('from', 1, 0) + punto('to', columnas, 3) +
    '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="Wing Station"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';
}

// Hoja con el formato de temperaturas. Columnas: A margen, B producto, C unidad, D separación y desde E los datos.
// h: {datos: renglones desde el 6, anchos: anchos en px desde E, lineas: [[línea, encabezados, filas: [producto, unidad, valores]]], nota, fijar}
function hoja_(h, est) {
  const anchos = [14, 230, 150, 32].concat(h.anchos), total = anchos.slice(1).reduce((a, b) => a + b, 0), ultima = anchos.length;
  let px = 0, columnas = 1; // columnas que ocupa el logo
  while (columnas < ultima && px + anchos[columnas] <= PX_FRANJA) px += anchos[columnas++];
  const filas = {}, altos = {}, unir = [], N = { n: 1 }, NC = { n: 1, c: 1 };
  const pon = (f, c, v, o) => { (filas[f] = filas[f] || {})[c] = [v, est.pedir(o)]; };
  // Recuadro: grueso por fuera y fino entre renglones; entre columnas solo si llevan datos.
  const caja = (f1, f2, c1, c2, f, c, interior) => [c === c1 ? 'medium' : interior, c === c2 ? 'medium' : interior, f === f1 ? 'medium' : 'thin', f === f2 ? 'medium' : 'thin'];
  for (let f = 1; f <= 3; f++) { altos[f] = altoFranja_(px) * 0.75 / 3; for (let c = 2; c <= ultima; c++) pon(f, c, '', { f: 1 }); }
  pon(2, 2, '  WING STATION', { f: 1, t: 1 }); // queda detrás del logo: se lee donde el visor no muestra imágenes
  pon(4, 2, 'INVENTARIO DE BODEGA', NC); unir.push('B4:' + col_(ultima) + '4'); altos[4] = 18;
  h.datos.forEach((t, i) => pon(6 + i, 2, t, N));
  let f = 7 + h.datos.length;
  h.lineas.forEach(([linea, enc, items]) => {
    pon(f, 2, linea, N);
    enc.forEach((t, i) => pon(f, 5 + i, t, NC));
    const f1 = f + 1, f2 = f + items.length, c2 = 4 + enc.length;
    items.forEach((x, k) => {
      const r = f1 + k;
      pon(r, 2, x[0], { n: 1, b: caja(f1, f2, 2, 3, r, 2, '') });
      pon(r, 3, '(' + x[1] + ')', { n: 1, b: caja(f1, f2, 2, 3, r, 3, '') });
      enc.forEach((t, i) => { const v = x[2][i], o = { b: caja(f1, f2, 5, c2, r, 5 + i, 'thin'), c: 1 }; if (typeof v === 'number') o[Number.isInteger(v) ? 'm' : 'd'] = 1; pon(r, 5 + i, v, o); });
    });
    f = f2 + 2;
  });
  pon(f, 2, 'LAS CANTIDADES ESTÁN EN LA UNIDAD DE CADA PRODUCTO. EN BLANCO: SIN CONTAR.', N);
  if (h.nota !== undefined) {
    f += 2;
    for (let r = f; r <= f + 2; r++) for (let c = 2; c <= ultima; c++) pon(r, c, r === f && c === 2 ? 'OBSERVACIONES' + (h.nota ? ': ' + h.nota : '') : '', { w: 1, b: [c === 2 ? 'medium' : '', c === ultima ? 'medium' : '', r === f ? 'medium' : '', r === f + 2 ? 'medium' : ''] });
    unir.push('B' + f + ':' + col_(ultima) + (f + 2)); altos[f] = altos[f + 1] = altos[f + 2] = 18;
    f += 2;
  }
  const celda = (r, c, v) => { const a = ' r="' + col_(c) + r + '" s="' + v[1] + '"'; return v[0] === null || v[0] === '' || v[0] === undefined ? '<c' + a + '/>' : typeof v[0] === 'number' ? '<c' + a + '><v>' + v[0] + '</v></c>' : '<c' + a + ' t="inlineStr"><is><t xml:space="preserve">' + xml_(v[0]) + '</t></is></c>'; };
  let datos = '';
  for (let r = 1; r <= f; r++) datos += '<row r="' + r + '" ht="' + (altos[r] || ALTO) + '" customHeight="1">' + Object.keys(filas[r] || {}).map(Number).sort((a, b) => a - b).map(c => celda(r, c, filas[r][c])).join('') + '</row>';
  return { columnas: columnas, xml: '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
    '<sheetViews><sheetView showGridLines="0" workbookViewId="0">' + (h.fijar ? '<pane xSplit="4" topLeftCell="E1" activePane="topRight" state="frozen"/>' : '') + '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="' + ALTO + '"/>' +
    '<cols>' + anchos.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + (w / 7).toFixed(2) + '" customWidth="1"/>').join('') + '</cols><sheetData>' + datos + '</sheetData>' +
    '<mergeCells count="' + unir.length + '">' + unir.map(u => '<mergeCell ref="' + u + '"/>').join('') + '</mergeCells><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>' +
    '<pageSetup orientation="' + (total > 900 ? 'landscape' : 'portrait') + '" fitToWidth="1" fitToHeight="0"/><drawing r:id="rId1"/></worksheet>' };
}

// Agrupa los productos por línea, en el orden en que vienen.
function porLinea_(items) {
  const g = [], i = {};
  items.forEach(x => { if (!(x[0] in i)) { i[x[0]] = g.length; g.push([x[0], []]); } g[i[x[0]]][1].push(x); });
  return g;
}

function hojaConteo_(r, est) {
  const conDetalle = r.items.some(x => textoDetalle_(x[4]));
  return hoja_({
    datos: ['FECHA   ' + r.fecha.split('-').reverse().join('/'), 'BODEGA   Planta', 'RESPONSABLE   ' + r.resp],
    anchos: conDetalle ? [90, 340] : [130],
    lineas: porLinea_(r.items).map(([l, xs]) => { const d = xs.some(x => textoDetalle_(x[4])); return [l, d ? ['CANTIDAD', 'DETALLE DE PAQUETES'] : ['CANTIDAD'], xs.map(x => [x[1], x[2], d ? [x[3], textoDetalle_(x[4])] : [x[3]]])]; }),
    nota: r.nota || ''
  }, est);
}

function hojaResumen_(mes, regs, nombres, est) {
  const p = mes.split('-'), orden = [], vistos = {}, clave = x => x[1] + '|' + x[2];
  // El orden lo da el conteo más reciente; lo que ya no está en la lista va al final de su línea.
  regs.slice().reverse().forEach(r => r.items.forEach(x => { if (!vistos[clave(x)]) { vistos[clave(x)] = true; orden.push(x); } }));
  const cant = regs.map(r => { const m = {}; r.items.forEach(x => { m[clave(x)] = x[3]; }); return m; });
  return hoja_({
    datos: ['MES   ' + MESES[Number(p[1]) - 1] + ' ' + p[0], regs.length ? 'CANTIDAD EN CADA CONTEO DEL MES' : 'SIN INVENTARIOS'],
    anchos: regs.length ? regs.map(() => 72) : [130],
    lineas: porLinea_(orden).map(([l, xs]) => [l, nombres, xs.map(x => [x[1], x[2], cant.map(m => clave(x) in m ? m[clave(x)] : null)])]),
    fijar: regs.length > 6
  }, est);
}

/* ---------- Ayudas ---------- */
function revisarMes_(mes) { if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(mes || '')) throw new Error('Mes no válido'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Franja con el logo, tomada de «Formato Temperatura WS.xlsx».
const LOGO = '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';
