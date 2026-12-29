/**
 * Guarda la lista de compras en esta planilla.
 * 1. Ejecutá "configurar" una vez: prepara las hojas y crea la clave.
 * 2. Implementá como aplicación web: ejecutar como vos, acceso para cualquier persona.
 * Sin la clave, nadie puede leer ni cambiar nada.
 */
const HOJAS = {
  items: ['Productos', { name: 'Producto', sec: 'Sección', desc: 'Marca y detalle', basic: 'Es básico', gone: 'Eliminado', foto: 'Foto (id)' }],
  marks: ['Comprar', { place: 'Casa', pid: 'Producto (id)', st: 'Estado', buy: 'Comprado', qty: 'Cantidad', note: 'Comentario', at: 'Fecha (ms)' }],
  places: ['Lugares', { name: 'Nombre', kind: 'Tipo', order: 'Orden' }],
  lists: ['Listas de viaje', { place: 'Destino', name: 'Lista', order: 'Orden' }],
  wishes: ['Items de viaje', { list: 'Lista (id)', name: 'Item', qty: 'Cantidad', note: 'Comentario', done: 'Listo', at: 'Fecha (ms)', foto: 'Foto (id)' }],
  menu: ['Menú', { place: 'Casa', pid: 'Producto (id)', name: 'Producto', sec: 'Sección', ref: 'Cantidad de referencia', title: 'Menú', at: 'Desde (ms)', until: 'Hasta (ms)' }]
};
// Cada foto es un texto en la hoja Fotos. Una celda admite hasta 50.000 caracteres.
const FOTO = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]{1,49000}$/, ID = /^[\w.~:@+-]{1,200}$/;
const SI_NO = ['basic', 'gone', 'buy', 'done'], NUMEROS = ['at', 'until', 'order'];

function configurar() {
  const libro = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  Object.keys(HOJAS).forEach(function (c) { hoja_(libro, c); });
  let clave = props.getProperty('CLAVE');
  if (!clave) { clave = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); props.setProperty('CLAVE', clave); }
  props.setProperty('LIBRO', libro.getId());
  const h = libro.getSheetByName('Clave') || libro.insertSheet('Clave');
  h.getRange(1, 1, 2, 1).setValues([['Clave de la familia. Quien la tenga puede ver y cambiar la lista.'], [clave]]);
  h.setColumnWidth(1, 460);
}

function titulos_(c) { return ['id'].concat(Object.keys(HOJAS[c][1]).map(function (f) { return HOJAS[c][1][f]; })); }

function hoja_(libro, c) {
  const titulos = titulos_(c);
  let h = libro.getSheetByName(HOJAS[c][0]);
  if (!h) { h = libro.insertSheet(HOJAS[c][0]); }
  if (h.getLastRow() === 0) { h.getRange(1, 1, 1, titulos.length).setValues([titulos]); h.setFrozenRows(1); }
  return h;
}

function filas_(h, ancho) {
  const n = h.getLastRow() - 1;
  return n > 0 ? h.getRange(2, 1, n, ancho).getValues() : [];
}

function leer_(libro) {
  const todo = {};
  Object.keys(HOJAS).forEach(function (c) {
    const campos = Object.keys(HOJAS[c][1]);
    todo[c] = {};
    filas_(hoja_(libro, c), campos.length + 1).forEach(function (f) {
      const id = String(f[0]).trim();
      if (!id) return;
      const d = {};
      campos.forEach(function (k, i) {
        const v = f[i + 1];
        d[k] = SI_NO.indexOf(k) >= 0 ? /^(true|verdadero|si|sí)$/i.test(String(v)) : NUMEROS.indexOf(k) >= 0 ? Number(v) || 0 : String(v);
      });
      todo[c][id] = d;
    });
  });
  return todo;
}

function escribir_(libro, ops) {
  const porHoja = {};
  ops.slice(0, 500).forEach(function (op) {
    const p = String(op[0]).split('/');
    if (p.length !== 2 || !Object.prototype.hasOwnProperty.call(HOJAS, p[0]) || !ID.test(p[1])) return;
    (porHoja[p[0]] = porHoja[p[0]] || []).push([p[1], op[1]]);
  });
  Object.keys(porHoja).forEach(function (c) {
    const h = hoja_(libro, c), titulos = titulos_(c);
    h.getRange(1, 1, 1, titulos.length).setValues([titulos]);
    const campos = Object.keys(HOJAS[c][1]), ancho = campos.length + 1;
    const antes = filas_(h, ancho), filas = antes.filter(function (f) { return String(f[0]).trim(); }), donde = {};
    filas.forEach(function (f, i) { donde[String(f[0]).trim()] = i; });
    porHoja[c].forEach(function (op) {
      const id = op[0], d = op[1];
      if (!d) { if (id in donde) filas[donde[id]] = null; delete donde[id]; return; }
      const fila = [id].concat(campos.map(function (k) { const v = d[k]; return v === undefined || v === null ? '' : String(v).slice(0, 300); }));
      if (id in donde) filas[donde[id]] = fila; else { donde[id] = filas.length; filas.push(fila); }
    });
    // El apóstrofo guarda todo como texto: "1/2" no se vuelve fecha ni "=..." una fórmula.
    const quedan = filas.filter(Boolean).map(function (f) { return f.map(function (v) { return v === '' ? '' : "'" + v; }); });
    const nuevas = quedan.length;
    while (quedan.length < antes.length) quedan.push(new Array(ancho).fill(''));
    if (quedan.length) h.getRange(2, 1, quedan.length, ancho).setValues(quedan);
    if (antes.length > nuevas) h.getRange(nuevas + 2, 1, antes.length - nuevas, ancho).clearContent();
  });
}

function hojaFotos_(libro) {
  let h = libro.getSheetByName('Fotos');
  if (!h) { h = libro.insertSheet('Fotos'); h.getRange(1, 1, 1, 2).setValues([['id', 'Foto (no editar)']]); h.setFrozenRows(1); }
  return h;
}

// Guarda las fotos nuevas y borra las que ya no usa ningún producto.
function guardarFotos_(libro, ops) {
  const nuevas = ops.slice(0, 500).filter(function (op) { return /^fotos\//.test(op[0]) && ID.test(String(op[0]).slice(6)) && op[1] && FOTO.test(op[1].data); });
  if (!nuevas.length) return;
  const h = hojaFotos_(libro), datos = leer_(libro), usadas = {};
  ['items', 'wishes'].forEach(function (c) { Object.keys(datos[c]).forEach(function (i) { const d = datos[c][i]; if (d.foto && !d.gone) usadas[d.foto] = true; }); });
  const ids = filas_(h, 1).map(function (f) { return String(f[0]); });
  for (let i = ids.length - 1; i >= 0; i--) if (!usadas[ids[i]]) { h.deleteRow(i + 2); ids.splice(i, 1); }
  nuevas.forEach(function (op) {
    const id = String(op[0]).slice(6);
    if (!usadas[id] || ids.indexOf(id) >= 0) return;
    h.getRange(ids.length + 2, 1, 1, 2).setValues([["'" + id, "'" + op[1].data]]);
    ids.push(id);
  });
}

function leerFotos_(libro, pedidas) {
  const h = libro.getSheetByName('Fotos'), fotos = {};
  if (!h) return fotos;
  const ids = filas_(h, 1).map(function (f) { return String(f[0]); });
  pedidas.slice(0, 8).forEach(function (id) { const i = ids.indexOf(String(id)); if (i >= 0) fotos[ids[i]] = String(h.getRange(i + 2, 2, 1, 1).getValues()[0][0]); });
  return fotos;
}

function responder_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return responder_({ ok: true }); }

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (x) { return responder_({ error: 'pedido' }); }
  const props = PropertiesService.getScriptProperties(), clave = props.getProperty('CLAVE');
  if (!clave || p.k !== clave) return responder_({ error: 'clave' });
  if (Array.isArray(p.fotos)) return responder_({ fotos: leerFotos_(SpreadsheetApp.openById(props.getProperty('LIBRO')), p.fotos) });
  const candado = LockService.getScriptLock();
  try { candado.waitLock(20000); } catch (x) { return responder_({ error: 'ocupado' }); }
  try {
    const libro = SpreadsheetApp.openById(props.getProperty('LIBRO'));
    if (Array.isArray(p.ops) && p.ops.length) { escribir_(libro, p.ops); guardarFotos_(libro, p.ops); SpreadsheetApp.flush(); }
    const datos = leer_(libro);
    const huella = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(datos), Utilities.Charset.UTF_8));
    return responder_(huella === p.h ? { v: 2, h: huella } : { v: 2, h: huella, datos: datos });
  } finally { candado.releaseLock(); }
}
