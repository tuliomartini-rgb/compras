/**
 * Guarda la lista de compras en esta planilla.
 * 1. Completá CARPETA y ejecutá "configurar": prepara las hojas, crea la clave y prueba la carpeta de fotos.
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
// Id de la carpeta de Drive para las fotos: lo que sigue a /folders/ en su dirección.
const CARPETA = '';
// Una foto entra en una celda (hasta 50.000 caracteres), por si Drive no responde.
const FOTO = /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]{1,49000}$/, ID = /^[\w.~:@+-]{1,200}$/;
const SI_NO = ['basic', 'gone', 'buy', 'done'], NUMEROS = ['at', 'until', 'order'];

function configurar() {
  const libro = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  Object.keys(HOJAS).forEach(function (c) { hoja_(libro, c); });
  let clave = props.getProperty('CLAVE');
  if (!clave) { clave = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); props.setProperty('CLAVE', clave); }
  props.setProperty('LIBRO', libro.getId());
  if (CARPETA) {
    console.log('Fotos en la carpeta: ' + DriveApp.getFolderById(CARPETA).getName());
    props.setProperty('CARPETA', CARPETA);
    pasarFotos_(libro);
  }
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

// Una fila por foto: qué archivo de Drive es y de qué producto.
function hojaFotos_(libro) {
  let h = libro.getSheetByName('Fotos');
  if (!h) { h = libro.insertSheet('Fotos'); h.setFrozenRows(1); }
  h.getRange(1, 1, 1, 3).setValues([['id', 'Archivo en Drive (no editar)', 'Producto (id)']]);
  return h;
}

function duenos_(libro) {
  const datos = leer_(libro), de = {};
  ['items', 'wishes'].forEach(function (c) { Object.keys(datos[c]).forEach(function (i) { const d = datos[c][i]; if (d.foto && !d.gone) de[d.foto] = i; }); });
  return de;
}

// El archivo se llama como el id del producto. Las fotos siguientes llevan -2, -3...: ninguna se borra ni se pisa.
function aDrive_(carpeta, data, producto, filas) {
  const n = filas.filter(function (f) { return String(f[2]) === producto && !/^data:/.test(f[1]); }).length + 1;
  const bytes = Utilities.base64Decode(data.split(',')[1]);
  return carpeta.createFile(Utilities.newBlob(bytes, 'image/jpeg', producto + (n > 1 ? '-' + n : '') + '.jpg')).getId();
}

function carpeta_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('CARPETA')); }

function guardarFotos_(libro, ops) {
  const nuevas = ops.slice(0, 500).filter(function (op) { return /^fotos\//.test(op[0]) && ID.test(String(op[0]).slice(6)) && op[1] && FOTO.test(op[1].data); });
  if (!nuevas.length) return;
  const h = hojaFotos_(libro), filas = filas_(h, 3), de = duenos_(libro);
  nuevas.forEach(function (op) {
    const id = String(op[0]).slice(6), data = op[1].data;
    if (!de[id] || filas.some(function (f) { return String(f[0]) === id; })) return;
    let archivo;
    // Si Drive falla, la foto queda en la planilla; "configurar" la pasa a la carpeta.
    try { archivo = aDrive_(carpeta_(), data, de[id], filas); } catch (x) { console.error(x); archivo = data; }
    h.getRange(filas.length + 2, 1, 1, 3).setValues([["'" + id, "'" + archivo, "'" + de[id]]]);
    filas.push([id, archivo, de[id]]);
  });
}

function pasarFotos_(libro) {
  if (!libro.getSheetByName('Fotos')) return;
  const h = hojaFotos_(libro), filas = filas_(h, 3), de = duenos_(libro), carpeta = carpeta_();
  filas.forEach(function (f, i) {
    const producto = String(f[2]) || de[f[0]];
    if (!producto || !FOTO.test(f[1])) return;
    f[1] = aDrive_(carpeta, String(f[1]), producto, filas); f[2] = producto;
    h.getRange(i + 2, 1, 1, 3).setValues([["'" + f[0], "'" + f[1], "'" + producto]]);
  });
}

// Solo entrega archivos anotados en la hoja Fotos. La carpeta y los archivos siguen privados.
function leerFotos_(libro, pedidas) {
  const h = libro.getSheetByName('Fotos'), fotos = {};
  if (!h) return fotos;
  const filas = filas_(h, 2);
  pedidas.slice(0, 8).forEach(function (id) {
    const f = filas.filter(function (f) { return String(f[0]) === String(id); })[0];
    if (!f) return;
    try { fotos[id] = FOTO.test(f[1]) ? String(f[1]) : 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(String(f[1])).getBlob().getBytes()); } catch (x) { console.error(x); }
  });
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
