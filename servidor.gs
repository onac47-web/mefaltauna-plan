// Puente entre la página «Me falta una · Plan» (GitHub Pages) y la hoja de Google del plan.
// Va pegado en Extensiones → Apps Script de la hoja (copiado tal cual de GitHub: no lleva ninguna clave).
//
// Primera vez: elegir la función «preparar» arriba y pulsar Ejecutar. Crea las pestañas, carga enero
// y genera una clave privada; el enlace con la clave queda en la pestaña «Enlace» de la hoja.
var PAGINA = 'https://onac47-web.github.io/mefaltauna-plan/';
var ZONA = 'Europe/Madrid';

var CAB = {
  Videos: ['id', 'fecha', 'hora', 'tipo', 'numero', 'titulo', 'nota', 'grabado', 'montado', 'ig', 'tt', 'yt', 'fijado',
           'nuevas', 'c1', 'c2', 'c3', 'mejor', 'repetida', 'precio', 'hit', 'apuntado', 'oculto', 'guion'],
  Hits: ['id', 'nombre', 'conseguido', 'video'],
  Tareas: ['id', 'texto', 'hecho', 'fecha_hecho', 'oculto'],
  Ajustes: ['clave', 'valor', 'explicacion'],
  Balance: ['id', 'mes', 'visualizaciones', 'suscriptores', 'horas', 'mejor_video', 'mejor_vis', 'nota',
            'ig_vis', 'ig_seg', 'ig_inter', 'ig_mejor', 'ig_mejor_vis', 'tt_vis', 'tt_seg', 'tt_inter', 'tt_mejor', 'tt_mejor_vis', 'yt_inter']
};
var MARCAS = ['grabado', 'montado', 'ig', 'tt', 'yt', 'fijado'];
var EDITABLES = ['fecha', 'hora', 'tipo', 'numero', 'titulo', 'nota', 'guion'];
var APUNTE = ['nuevas', 'c1', 'c2', 'c3', 'mejor', 'repetida', 'precio', 'hit'];
var AJUSTES = [
  ['precio_sobre', '4,49', 'Precio que se cuenta por cada sobre del reto'],
  ['total_album', '228', 'Cartas del álbum de Dominio Delta'],
  ['base_sobre', '16', 'Último sobre apuntado antes de usar la página'],
  ['base_cartas', '', 'Cartas en el álbum después de ese sobre'],
  ['base_valor', '', 'Valor de la colección después de ese sobre (€)'],
  ['hits_total', '14', 'Hits que faltaban del 30 aniversario al empezar'],
  ['seg_yt', '', 'Suscriptores de YouTube'],
  ['seg_ig', '', 'Seguidores de Instagram'],
  ['seg_tt', '', 'Seguidores de TikTok'],
  ['objetivo_sorteo', '50', 'Suscriptores para el sorteo']
];

function clave() {
  var p = PropertiesService.getScriptProperties();
  var k = p.getProperty('CLAVE');
  if (!k) {
    k = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
    p.setProperty('CLAVE', k);
  }
  return k;
}

function json(x) {
  return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
}

// Añade a las pestañas las columnas nuevas de versiones posteriores del código (sin tocar los datos).
function asegurarColumnas() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(CAB).forEach(function (t) {
    var h = ss.getSheetByName(t);
    if (!h) return;
    var cab = h.getRange(1, 1, 1, Math.max(1, h.getLastColumn())).getDisplayValues()[0];
    var faltan = CAB[t].filter(function (c) { return cab.indexOf(c) < 0; });
    if (!faltan.length) return;
    var col = cab.filter(String).length + 1;
    if (h.getMaxColumns() < col + faltan.length - 1) h.insertColumnsAfter(h.getMaxColumns(), col + faltan.length - 1 - h.getMaxColumns());
    h.getRange(1, col, h.getMaxRows(), faltan.length).setNumberFormat('@');
    h.getRange(1, col, 1, faltan.length).setValues([faltan]).setFontWeight('bold');
  });
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  asegurarColumnas();
  if (p.accion === 'datos') {
    if (p.k !== clave()) return json({ error: 'clave' });
    return json({ datos: getDatos() });
  }
  return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:30px">El plan está en ' +
    '<a href="' + PAGINA + '" target="_top">' + PAGINA + '</a>. Usa el enlace completo, con la clave.</p>')
    .setTitle('Me falta una · Plan');
}

function doPost(e) {
  try {
    var p = JSON.parse(e.postData.contents);
    if (p.k !== clave()) return json({ error: 'clave' });
    var candado = LockService.getScriptLock();
    candado.waitLock(10000);
    try {
      asegurarColumnas();
      var r = accion(p);
      return json({ ok: true, resultado: r, datos: getDatos() });
    } finally {
      candado.releaseLock();
    }
  } catch (err) {
    return json({ error: String(err.message || err) });
  }
}

function accion(p) {
  switch (p.accion) {
    case 'marcar':
      if (MARCAS.indexOf(p.campo) < 0) throw new Error('Casilla no válida');
      return cambiar('Videos', p.id, campo(p.campo, p.valor ? 'sí' : ''));
    case 'apuntar':
      var v = {};
      APUNTE.forEach(function (c) { if (c in p.datos) v[c] = limpio(p.datos[c]); });
      v.grabado = 'sí';
      v.apuntado = ahora();
      cambiar('Videos', p.id, v);
      if (p.datos.hit) marcarHit(p.datos.hit, p.id);
      return p.id;
    case 'desapuntar':
      var vacio = { apuntado: '' };
      APUNTE.forEach(function (c) { vacio[c] = ''; });
      desmarcarHits(p.id);
      return cambiar('Videos', p.id, vacio);
    case 'video':
      var d = {};
      EDITABLES.forEach(function (c) { if (c in p.datos) d[c] = limpio(p.datos[c], c === 'guion' ? 30000 : 500); });
      if (p.id) return cambiar('Videos', p.id, d);
      return nueva('Videos', d);
    case 'borrarVideo':
      return cambiar('Videos', p.id, { oculto: 'sí' });
    case 'tarea':
      return cambiar('Tareas', p.id, { hecho: p.valor ? 'sí' : '', fecha_hecho: p.valor ? ahora() : '' });
    case 'nuevaTarea':
      return nueva('Tareas', { texto: limpio(p.texto) });
    case 'borrarTarea':
      return cambiar('Tareas', p.id, { oculto: 'sí' });
    case 'ajustes':
      guardarAjustes(p.valores || {});
      if (p.hits) guardarHits(p.hits);
      return true;
    case 'balance':
      var b = {};
      CAB.Balance.forEach(function (c) { if (c !== 'id' && c in p.datos) b[c] = limpio(p.datos[c]); });
      return p.id ? cambiar('Balance', p.id, b) : nueva('Balance', b);
    default:
      throw new Error('Acción desconocida');
  }
}

function campo(k, v) { var o = {}; o[k] = v; return o; }
function limpio(v, max) { return v == null ? '' : String(v).slice(0, max || 500); }
function ahora() { return Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd HH:mm'); }

function hoja(nombre) {
  var h = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!h) throw new Error('Falta la pestaña ' + nombre + ' (ejecuta «preparar»)');
  return h;
}

function leerTab(nombre) {
  var filas = hoja(nombre).getDataRange().getDisplayValues();
  var cab = filas.shift();
  return filas.map(function (f) {
    var o = {};
    cab.forEach(function (c, i) { o[c] = f[i]; });
    return o;
  }).filter(function (o) { return (o.id || o.clave) && o.oculto !== 'sí'; });
}

function getDatos() {
  var datos = {};
  Object.keys(CAB).forEach(function (t) { datos[t] = leerTab(t); });
  return datos;
}

function cambiar(tab, id, valores) {
  var h = hoja(tab);
  var filas = h.getDataRange().getDisplayValues();
  var cab = filas[0];
  for (var i = 1; i < filas.length; i++) {
    if (filas[i][0] === String(id)) {
      Object.keys(valores).forEach(function (c) {
        var col = cab.indexOf(c);
        if (col < 0) throw new Error('Columna ' + c);
        h.getRange(i + 1, col + 1).setValue(valores[c]);
      });
      return id;
    }
  }
  throw new Error('No encontrado: ' + id);
}

function nueva(tab, valores) {
  var h = hoja(tab);
  var filas = h.getDataRange().getDisplayValues();
  var cab = filas[0];
  var max = 0;
  filas.slice(1).forEach(function (f) { var n = parseInt(String(f[0]).replace(/\D/g, ''), 10); if (n > max) max = n; });
  var id = tab.charAt(0) + (max + 1);
  valores.id = id;
  h.appendRow(cab.map(function (c) { return c in valores ? valores[c] : ''; }));
  return id;
}

function guardarAjustes(valores) {
  var h = hoja('Ajustes');
  var filas = h.getDataRange().getDisplayValues();
  Object.keys(valores).forEach(function (k) {
    for (var i = 1; i < filas.length; i++) {
      if (filas[i][0] === k) { h.getRange(i + 1, 2).setValue(limpio(valores[k])); return; }
    }
    h.appendRow([k, limpio(valores[k]), '']);
  });
}

// La lista de hits que faltan: se conservan los conseguidos y se reescriben los pendientes.
function guardarHits(nombres) {
  var h = hoja('Hits');
  var actuales = leerTab('Hits');
  var conseguidos = actuales.filter(function (x) { return x.conseguido === 'sí'; });
  var filas = [CAB.Hits];
  conseguidos.forEach(function (x) { filas.push([x.id, x.nombre, x.conseguido, x.video]); });
  var n = 0;
  actuales.forEach(function (x) { var k = parseInt(x.id.replace(/\D/g, ''), 10); if (k > n) n = k; });
  nombres.map(function (s) { return String(s).trim(); }).filter(String).forEach(function (s) {
    var ya = conseguidos.some(function (x) { return x.nombre === s; });
    if (!ya) { n++; filas.push(['H' + n, s.slice(0, 120), '', '']); }
  });
  h.clearContents();
  h.getRange(1, 1, filas.length, CAB.Hits.length).setValues(filas);
}

function marcarHit(idHit, video) {
  cambiar('Hits', idHit, { conseguido: 'sí', video: video });
}

function desmarcarHits(video) {
  leerTab('Hits').forEach(function (x) {
    if (x.video === String(video)) cambiar('Hits', x.id, { conseguido: '', video: '' });
  });
}

// ---- Primera vez ----

function preparar() {
  var ss = SpreadsheetApp.getActive();
  asegurarColumnas();
  Object.keys(CAB).forEach(function (t) {
    var h = ss.getSheetByName(t);
    if (h) return;
    h = ss.insertSheet(t);
    // Todo como texto, para que Sheets no convierta fechas, horas ni decimales.
    h.getRange(1, 1, h.getMaxRows(), h.getMaxColumns()).setNumberFormat('@');
    h.getRange(1, 1, 1, CAB[t].length).setValues([CAB[t]]).setFontWeight('bold');
    h.setFrozenRows(1);
    var filas = SEMILLA[t] ? SEMILLA[t]() : [];
    if (filas.length) h.getRange(2, 1, filas.length, CAB[t].length).setValues(filas.map(function (o) {
      return CAB[t].map(function (c) { return c in o ? o[c] : ''; });
    }));
  });
  var vacia = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (vacia && ss.getSheets().length > 1 && vacia.getLastRow() === 0) ss.deleteSheet(vacia);
  return enlace();
}

// Escribe (o repite) el enlace privado del plan en la pestaña «Enlace».
function enlace() {
  var ss = SpreadsheetApp.getActive();
  var h = ss.getSheetByName('Enlace') || ss.insertSheet('Enlace', 0);
  var url = PAGINA + '#' + clave();
  h.clearContents();
  h.getRange(1, 1, 3, 1).setValues([['Abrid el plan con este enlace (es privado: no lo publiquéis):'], [url],
    ['Si cambiáis el código, volved a implementar: Implementar → Gestionar implementaciones → editar → Nueva versión.']]);
  console.log('Enlace del plan: ' + url);
  return url;
}

var SEMILLA = {
  Videos: function () {
    var filas = [{ id: 'V1', fecha: '2027-01-01', hora: '17:00', tipo: 'Caza', numero: '5', titulo: 'Primer sobre de 2027',
                   grabado: 'sí', montado: 'sí', yt: 'sí', fijado: 'sí' }];
    var n = 1, sobre = 17, caza = 6;
    for (var d = 2; d <= 31; d++) {
      var f = new Date(2027, 0, d);
      var dia = f.getDay();
      var fecha = '2027-01-' + (d < 10 ? '0' : '') + d;
      if (dia === 2 || dia === 4 || dia === 6) {
        n++;
        filas.push({ id: 'V' + n, fecha: fecha, hora: '19:00', tipo: 'Reto', numero: String(sobre),
                     titulo: sobre === 17 ? 'Primer sobre del reto de 2027' : '' });
        sobre++;
      } else if (dia === 0) {
        n++;
        filas.push({ id: 'V' + n, fecha: fecha, hora: '19:00', tipo: 'Caza', numero: String(caza), titulo: '' });
        caza++;
      }
    }
    return filas;
  },
  Tareas: function () {
    return ['Poner el punto de partida en Ajustes (cartas y valor tras el sobre 16)',
            'Escribir en Ajustes la lista de hits del 30 aniversario que faltan',
            'Apuntar los sobres ya grabados',
            'Grabar 2 sobres de reserva',
            'Logo nuevo: elegir entre 3 versiones',
            'Bases del sorteo de los 50 suscriptores (envío solo a España)'].map(function (t, i) {
      return { id: 'T' + (i + 1), texto: t };
    });
  },
  Ajustes: function () {
    return AJUSTES.map(function (a) { return { clave: a[0], valor: a[1], explicacion: a[2] }; });
  },
  Balance: function () {
    return [{ id: 'B1', mes: '2026-12', visualizaciones: '53268', suscriptores: '34', horas: '129,2',
              mejor_video: 'Abro un sobre del 30 ANIVERSARIO', mejor_vis: '7035',
              nota: 'Lo que más funciona: 30 aniversario · títulos con dinero · no saltarse días' }];
  }
};
