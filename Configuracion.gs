/**
 * Configuracion.gs
 * Constantes globales y lectura de la hoja "Configuracion".
 * Todo lo configurable (correos, logo, colores, empresa) sale de la planilla,
 * nunca del codigo. Asi se puede cambiar sin tocar el proyecto de Apps Script.
 */

// ID de la planilla de base de datos.
var SPREADSHEET_ID = '1xhirkg0v9gMZlwCq06gy8yiTRT5dU50NVzPZFJTw_Io';

// Nombres de las hojas (sin tildes, tal como estan en la planilla).
var HOJAS = {
  PEDIDOS: 'Pedidos',
  DETALLE: 'DetallePedido',
  CATALOGO: 'Catalogo',
  HORARIO: 'Horario',
  CONFIG: 'Configuracion',
  HISTORIAL: 'HistorialCorreos',
  COOPERATIVAS: 'Cooperativas'
};

// Claves de duracion de cache (segundos).
var CACHE_SEGUNDOS = 300; // 5 minutos

/**
 * Devuelve el objeto Spreadsheet. Centralizado para no repetir el openById.
 */
function getPlanilla() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * Lee la hoja Configuracion (formato Parametro | Valor) y la devuelve
 * como un objeto { Parametro: Valor }.
 */
function leerConfiguracion() {
  var hoja = getPlanilla().getSheetByName(HOJAS.CONFIG);
  var datos = hoja.getDataRange().getValues();
  var config = {};
  // Fila 0 son los encabezados; arrancamos en 1.
  for (var i = 1; i < datos.length; i++) {
    var clave = String(datos[i][0]).trim();
    if (clave === '') continue;
    config[clave] = datos[i][1];
  }
  return config;
}

/**
 * Devuelve un valor de configuracion con un valor por defecto opcional.
 */
function getConfig(clave, porDefecto) {
  var config = leerConfiguracion();
  var valor = config[clave];
  if (valor === undefined || valor === null || String(valor).trim() === '') {
    return porDefecto !== undefined ? porDefecto : '';
  }
  return valor;
}

/**
 * Interpreta valores SI/NO (o TRUE/FALSE, 1/0) como booleano.
 */
function esSi(valor) {
  if (valor === true) return true;
  var v = String(valor).trim().toUpperCase();
  return v === 'SI' || v === 'SÍ' || v === 'TRUE' || v === '1' || v === 'X';
}
