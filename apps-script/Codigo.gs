/**
 * Santos Rock: guarda las respuestas de la página web en esta hoja de cálculo.
 * Va en la hoja de respuestas: Extensiones > Apps Script.
 * No guarda correo, nombre ni dirección IP.
 * @OnlyCurrentDoc Limita el permiso a esta hoja, no a todo el Drive.
 */
const SATISFACCION = ['Muy satisfecho', 'Poco satisfecho'];
const ASPECTOS = [
  ['sonido', 'Calidad del sonido'],
  ['bandas', 'Variedad y selección de bandas'],
  ['organizacion', 'Organización y logística'],
  ['horarios', 'Duración y horarios'],
  ['instalaciones', 'Instalaciones y comodidad'],
  ['comidas', 'Comidas del festival'],
  ['ambiente', 'Ambiente del festival'],
  ['precio', 'Relación precio-experiencia']
];
const ENCABEZADOS = ['Fecha', 'Satisfacción general', 'Qué le impidió quedar satisfecho']
  .concat(ASPECTOS.map(a => a[1]))
  .concat(['Lo que más disfrutó y qué mejorar', 'Banda 1', 'Banda 2', 'Banda 3', 'Banda 4', 'Banda 5', 'Recomendaría (0 a 10)', 'ID']);
const COL_ID = ENCABEZADOS.length;
const COL_MOTIVO = 3;
const COL_ASPECTOS = 4;
const COL_COMENTARIO = COL_ASPECTOS + ASPECTOS.length;
const COL_BANDAS = COL_COMENTARIO + 1;

/** Ejecútela una vez desde el editor para dar permiso y crear las pestañas. */
function preparar() {
  hojaRespuestas_();
  actualizarResumen();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Santos Rock').addItem('Actualizar resumen', 'actualizarResumen').addToUi();
}

function doGet() {
  return json_({ ok: true, mensaje: 'El guardado de Santos Rock está activo.' });
}

function doPost(e) {
  let fila, id;
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.sitio) return json_({ ok: true }); // campo trampa: lo llenan los bots
    id = String(d.id || '').slice(0, 40);
    fila = fila_(d, id);
  } catch (err) {
    return json_({ ok: false, error: 'Datos no válidos' });
  }

  const candado = LockService.getScriptLock();
  try {
    candado.waitLock(20000);
    const hoja = hojaRespuestas_();
    const ultima = hoja.getLastRow();
    const repetida = ultima > 1 && hoja.getRange(2, COL_ID, ultima - 1, 1).getValues().some(r => r[0] === id);
    if (!repetida) {
      hoja.appendRow(fila);
      SpreadsheetApp.flush();
    }
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'No se pudo guardar' });
  } finally {
    candado.releaseLock();
  }

  // La respuesta ya quedó guardada: un fallo del resumen no debe avisarse como error.
  try { actualizarResumen(); } catch (err) { console.error(err); }
  return json_({ ok: true });
}

function fila_(d, id) {
  if (!/^[a-z0-9]{8,40}$/.test(id)) throw new Error('id');
  if (SATISFACCION.indexOf(d.satisfaccion) < 0) throw new Error('satisfaccion');
  const notas = ASPECTOS.map(a => entero_(d.aspectos[a[0]], 1, 5));
  const bandas = (Array.isArray(d.bandas) ? d.bandas : []).slice(0, 5).map(b => texto_(b, 100));
  while (bandas.length < 5) bandas.push('');
  const motivo = d.satisfaccion === 'Poco satisfecho' ? texto_(d.motivo, 2000) : '';
  return [new Date(), d.satisfaccion, motivo].concat(notas, [texto_(d.comentario, 2000)], bandas, [entero_(d.nps, 0, 10), id]);
}

function entero_(v, min, max) {
  if (!Number.isInteger(v) || v < min || v > max) throw new Error('número');
  return v;
}

/** El apóstrofo evita que un texto como "=ALGO()" se ejecute como fórmula. */
function texto_(v, max) {
  const t = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@']/.test(t) ? "'" + t : t;
}

function hojaRespuestas_() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName('Respuestas');
  if (!hoja) hoja = libro.insertSheet('Respuestas', 0);
  const ultima = hoja.getLastRow();
  // Sin respuestas todavía, los encabezados se rehacen si cambiaron las preguntas.
  const distintos = ultima === 1 && hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0].join('|') !== ENCABEZADOS.join('|');
  if (ultima === 0 || distintos) {
    hoja.clear();
    hoja.showColumns(1, hoja.getMaxColumns());
    hoja.appendRow(ENCABEZADOS);
    hoja.getRange(1, 1, 1, COL_ID).setFontWeight('bold').setBackground('#173a2e').setFontColor('#fcee21').setWrap(true);
    hoja.setFrozenRows(1);
    // Texto plano: así una banda llamada "311" o "1975" no se convierte en número o fecha.
    hoja.getRange(2, COL_MOTIVO, hoja.getMaxRows() - 1, 1).setNumberFormat('@');
    hoja.getRange(2, COL_COMENTARIO, hoja.getMaxRows() - 1, 6).setNumberFormat('@');
    hoja.hideColumns(COL_ID);
  }
  return hoja;
}

/** Recalcula la pestaña Resumen a partir de todas las respuestas. */
function actualizarResumen() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const datos = hojaRespuestas_().getDataRange().getValues().slice(1).filter(r => r[1] !== '');
  const total = datos.length;
  const pct = n => (total ? Math.round((n / total) * 1000) / 10 + ' %' : '');
  const filas = [['Respuestas recibidas', total, '']];

  const nps = datos.map(r => Number(r[COL_ID - 2]));
  const promotores = nps.filter(n => n >= 9).length;
  const detractores = nps.filter(n => n <= 6).length;
  filas.push(['NPS (de -100 a 100)', total ? Math.round(((promotores - detractores) / total) * 100) : '', '']);
  filas.push(['Promotores (9 y 10)', promotores, pct(promotores)]);
  filas.push(['Pasivos (7 y 8)', total - promotores - detractores, pct(total - promotores - detractores)]);
  filas.push(['Detractores (0 a 6)', detractores, pct(detractores)]);

  filas.push(['', '', ''], ['Satisfacción general', 'Respuestas', 'Porcentaje']);
  SATISFACCION.forEach(s => {
    const n = datos.filter(r => r[1] === s).length;
    filas.push([s, n, pct(n)]);
  });

  filas.push(['', '', ''], ['Aspecto', 'Promedio (1 a 5)', '']);
  ASPECTOS.forEach((a, i) => {
    const suma = datos.reduce((t, r) => t + Number(r[COL_ASPECTOS - 1 + i]), 0);
    filas.push([a[1], total ? Math.round((suma / total) * 100) / 100 : '', '']);
  });

  // Agrupa sin distinguir mayúsculas ni tildes; conserva la primera forma en que se escribió.
  const votos = {};
  datos.forEach(r => {
    const vistas = {};
    r.slice(COL_BANDAS - 1, COL_BANDAS + 4).forEach(b => {
      const nombre = String(b).trim();
      const clave = 'b:' + nombre.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
      if (!nombre || vistas[clave]) return;
      vistas[clave] = true;
      votos[clave] = votos[clave] || [texto_(nombre, 100), 0, ''];
      votos[clave][1]++;
    });
  });
  filas.push(['', '', ''], ['Bandas más pedidas', 'Menciones', '']);
  Object.keys(votos).map(k => votos[k]).sort((a, b) => b[1] - a[1]).slice(0, 50).forEach(v => filas.push(v));

  const hoja = libro.getSheetByName('Resumen') || libro.insertSheet('Resumen', 1);
  hoja.clearContents();
  hoja.getRange(1, 1, filas.length, 3).setValues(filas);
  hoja.setColumnWidth(1, 280);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
