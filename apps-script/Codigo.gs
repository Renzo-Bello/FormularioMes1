// Strengthlab · Check-in Mes 1
// Recibe las respuestas del formulario (index.html) y las guarda en la
// pestaña "Respuestas" de la planilla indicada en ID_PLANILLA.
//
// - Cada envío trae un "ID de envío". Si la misma persona vuelve a generar
//   su PDF, se actualiza su fila en lugar de crear una nueva.
// - Las columnas se buscan por su encabezado: puedes moverlas o agregar
//   columnas propias (por ejemplo "Notas") y el script no las toca.

// Planilla "Strengthlab · Check-in Mes 1 (respuestas)"
var ID_PLANILLA = '1jJAAIKWoap-pUH03C8JYzGC0VT2lGGfAC2G9VaMLlEk';
var HOJA = 'Respuestas';

// [clave que envía el formulario, encabezado de la columna]
var CAMPOS = [
  ['fecha', 'Fecha de envío'],
  ['nombre', 'Nombre'],
  ['ocupacion_ini', 'Ocupación al entrar'],
  ['ocupacion_act', 'Ocupación actual'],
  ['acomp', '1. Acompañamiento y comunicación (1 a 5)'],
  ['ajuste', '2. Plan ajustado a su ritmo de vida (1 a 5)'],
  ['razon_ajuste', '3. Por qué eligió ese número (pregunta 2)'],
  ['area', '4. Área donde necesita más apoyo'],
  ['dudas', '5. Qué no quedó claro del plan'],
  ['mejora', '6. Qué mejoraría del servicio'],
  ['progreso', '7. Progreso físico o de rendimiento (1 a 5)'],
  ['freq', '8. Entrenamientos por semana'],
  ['nutri', '9. Seguimiento del plan alimentario (1 a 5)'],
  ['complicacion', '10. Situaciones o alimentos complicados'],
  ['mood', '11. Ánimo y motivación'],
  ['sueno', '12. Energía y sueño (1 a 5)'],
  ['emocional', '13. Factores personales o emocionales'],
  ['jornada', '14. Jornada de trabajo o estudio'],
  ['horas', '15. Horas de trabajo al día'],
  ['trabajo_impacto', '16. Cuánto afecta el trabajo a su energía (1 a 5)'],
  ['trabajo_barreras', '17. Qué del trabajo le dificulta cumplir el plan'],
  ['dolor', '18. Dolor o molestia física'],
  ['dolor_detalle', '19. Dónde le duele y cuándo aparece'],
  ['mejorar', '20. Lo que más le cuesta y quiere mejorar'],
  ['recomienda', '21. ¿Recomendaría el servicio?'],
  ['razon', '22. Razón de la recomendación'],
  ['expectativas', '23. Qué espera lograr al terminar los 3 meses'],
  ['adherencia', 'Qué añadiría para mejorar su adherencia'],
  ['libre', 'Algo más que agregar'],
  ['id', 'ID de envío']
];

var MAX_TEXTO = 5000;

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var datos = JSON.parse(e.postData.contents);
    if (!datos || !datos.id || !tieneRespuestas(datos)) {
      return responder({ ok: false, error: 'Faltan datos obligatorios' });
    }
    datos.fecha = new Date();

    var hoja = obtenerHoja();
    var encabezados = asegurarEncabezados(hoja);
    var colId = encabezados.indexOf('ID de envío') + 1;
    var filaExistente = buscarFila(hoja, colId, String(datos.id));

    var fila = filaExistente
      ? hoja.getRange(filaExistente, 1, 1, encabezados.length).getValues()[0]
      : encabezados.map(function () { return ''; });

    CAMPOS.forEach(function (campo) {
      var col = encabezados.indexOf(campo[1]);
      if (col >= 0) fila[col] = limpiar(datos[campo[0]]);
    });

    if (filaExistente) {
      hoja.getRange(filaExistente, 1, 1, fila.length).setValues([fila]);
    } else {
      hoja.appendRow(fila);
    }
    return responder({ ok: true, actualizado: Boolean(filaExistente) });
  } catch (err) {
    return responder({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Abrir la URL en el navegador sirve para comprobar que está publicada.
function doGet() {
  return responder({ ok: true, mensaje: 'El script de Strengthlab (Mes 1) está activo.' });
}

// Un envío sin ninguna respuesta no se guarda.
function tieneRespuestas(datos) {
  return CAMPOS.some(function (campo) {
    var valor = datos[campo[0]];
    return campo[0] !== 'id' && campo[0] !== 'fecha' &&
      valor !== undefined && valor !== null && String(valor).trim() !== '';
  });
}

function obtenerHoja() {
  var libro = SpreadsheetApp.openById(ID_PLANILLA);
  return libro.getSheetByName(HOJA) || libro.insertSheet(HOJA);
}

// Devuelve los encabezados de la fila 1 y agrega al final los que falten.
function asegurarEncabezados(hoja) {
  var ultimaCol = Math.max(hoja.getLastColumn(), 1);
  var encabezados = hoja.getRange(1, 1, 1, ultimaCol).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  if (encabezados.length === 1 && encabezados[0] === '') encabezados = [];
  var faltantes = CAMPOS.map(function (c) { return c[1]; })
    .filter(function (h) { return encabezados.indexOf(h) < 0; });
  if (faltantes.length) {
    hoja.getRange(1, encabezados.length + 1, 1, faltantes.length).setValues([faltantes]);
    encabezados = encabezados.concat(faltantes);
  }
  return encabezados;
}

function buscarFila(hoja, col, id) {
  var ultima = hoja.getLastRow();
  if (ultima < 2) return 0;
  var ids = hoja.getRange(2, col, ultima - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) return i + 2;
  }
  return 0;
}

// Números y fechas tal cual; el texto se recorta y nunca se guarda como fórmula.
function limpiar(valor) {
  if (valor === null || valor === undefined) return '';
  if (typeof valor === 'number' || valor instanceof Date) return valor;
  var texto = String(valor).slice(0, MAX_TEXTO);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
