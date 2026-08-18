/**
 * Catalogo.gs
 * Lectura dinamica del Catalogo y de los Horarios desde la planilla.
 * Se usa cache para no leer la hoja en cada arranque.
 */

/**
 * Convierte la fila de encabezados en un mapa { nombreNormalizado: indice }.
 * Normaliza: minusculas y sin tildes, para tolerar variaciones de tipeo.
 */
function mapearEncabezados(encabezados) {
  var mapa = {};
  for (var i = 0; i < encabezados.length; i++) {
    var clave = normalizarClave(encabezados[i]);
    mapa[clave] = i;
  }
  return mapa;
}

function normalizarClave(texto) {
  return String(texto)
    .trim()
    .toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, ''); // quita tildes
}

/**
 * Lee el Catalogo. Devuelve un array de objetos producto normalizados.
 * Cachea el resultado por CACHE_SEGUNDOS.
 */
function leerCatalogo() {
  var cache = CacheService.getScriptCache();
  var cacheado = cache.get('catalogo');
  if (cacheado) {
    return JSON.parse(cacheado);
  }

  var hoja = getPlanilla().getSheetByName(HOJAS.CATALOGO);
  var datos = hoja.getDataRange().getValues();
  if (datos.length < 2) return [];

  var m = mapearEncabezados(datos[0]);
  var mapa = {}; // NombreComercial -> objeto producto agrupado
  var ordenLista = [];

  for (var i = 1; i < datos.length; i++) {
    var fila = datos[i];
    var nombre = String(fila[m['nombrecomercial']] || '').trim();
    if (nombre === '') continue;

    var presentacion = String(fila[m['presentacion']] || '').trim();
    var pres = {
      codigo: String(fila[m['codigo']] || '').trim(),
      presentacion: presentacion,
      unidadVenta: String(fila[m['unidadventa']] || 'unidad').trim(),
      permiteFeteado: esSi(fila[m['permitefeteado']]),
      pesoKg: Number(fila[m['pesokg']]) || 0,
      precioKg: Number(fila[m['preciokg']]) || 0
    };

    if (!mapa[nombre]) {
      mapa[nombre] = {
        nombre: nombre,
        categoria: String(fila[m['categoria']] || '').trim(),
        orden: Number(fila[m['orden']]) || 999,
        fotoDriveID: String(fila[m['fotodriveid']] || '').trim(),
        presentaciones: []
      };
      ordenLista.push(nombre);
    }
    mapa[nombre].presentaciones.push(pres);
  }

  // Pasar a array
  var productos = ordenLista.map(function (n) { return mapa[n]; });

  // Ordenar presentaciones dentro de cada producto: Minipieza < Media < Entera
  var rango = { 'minipieza': 1, 'media pieza': 2, 'pieza entera': 3 };
  productos.forEach(function (p) {
    p.presentaciones.sort(function (a, b) {
      var ra = rango[a.presentacion.toLowerCase()] || 9;
      var rb = rango[b.presentacion.toLowerCase()] || 9;
      return ra - rb;
    });
  });

  // Ordenar productos por Orden y luego alfabetico
  productos.sort(function (a, b) {
    if (a.orden !== b.orden) return a.orden - b.orden;
    return a.nombre.localeCompare(b.nombre);
  });

  cache.put('catalogo', JSON.stringify(productos), CACHE_SEGUNDOS);
  return productos;
}

/**
 * Lee los horarios habilitados de la hoja Horario (columna Hora).
 * Normaliza valores que Sheets guarda como Date a texto "H:MM".
 */
function leerHorarios() {
  var cache = CacheService.getScriptCache();
  var cacheado = cache.get('horarios');
  if (cacheado) {
    return JSON.parse(cacheado);
  }

  var hoja = getPlanilla().getSheetByName(HOJAS.HORARIO);
  var datos = hoja.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var horarios = [];

  for (var i = 1; i < datos.length; i++) {
    var valor = datos[i][0];
    if (valor === '' || valor === null) continue;

    var texto;
    if (Object.prototype.toString.call(valor) === '[object Date]') {
      // Sheets guardo la hora como fecha; formateamos a H:mm.
      texto = Utilities.formatDate(valor, tz, 'H:mm');
    } else {
      texto = String(valor).trim();
    }
    horarios.push(texto);
  }

  cache.put('horarios', JSON.stringify(horarios), CACHE_SEGUNDOS);
  return horarios;
}

/**
 * Lee las cooperativas habilitadas de la hoja Cooperativas (columna Cooperativa).
 */
function leerCooperativas() {
  var cache = CacheService.getScriptCache();
  var cacheado = cache.get('cooperativas');
  if (cacheado) {
    return JSON.parse(cacheado);
  }

  var hoja = getPlanilla().getSheetByName(HOJAS.COOPERATIVAS);
  var cooperativas = [];
  if (hoja) {
    var datos = hoja.getDataRange().getValues();
    for (var i = 1; i < datos.length; i++) {
      var valor = String(datos[i][0] || '').trim();
      if (valor !== '') cooperativas.push(valor);
    }
  }

  cache.put('cooperativas', JSON.stringify(cooperativas), CACHE_SEGUNDOS);
  return cooperativas;
}

/**
 * Limpia la cache. Util para forzar recarga tras editar el Catalogo.
 * Se puede correr manualmente desde el editor de Apps Script.
 */
function limpiarCache() {
  CacheService.getScriptCache().removeAll(['catalogo', 'horarios', 'cooperativas']);
}
