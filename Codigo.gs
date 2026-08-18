/**
 * Codigo.gs
 * Punto de entrada de la aplicacion web y utilidades comunes.
 */

/**
 * Sirve la aplicacion web (una sola pagina).
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Pedido de Fiambres')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Permite incluir archivos .html dentro de Index (CSS y JS separados).
 * Uso en Index.html: <?!= include('Estilos'); ?>
 */
function include(nombreArchivo) {
  return HtmlService.createHtmlOutputFromFile(nombreArchivo).getContent();
}

/**
 * Una sola llamada de arranque para el front: catalogo + horarios + config.
 * Reduce la latencia inicial (una unica ida al servidor en lugar de tres).
 */
function getBootstrap() {
  return {
    catalogo: leerCatalogo(),
    horarios: leerHorarios(),
    cooperativas: leerCooperativas(),
    config: getConfigPublica()
  };
}

/**
 * Solo la config (liviano): permite mostrar la pantalla de inicio enseguida.
 */
function getInicio() {
  return { config: getConfigPublica() };
}

/**
 * El resto de los datos (catalogo, horarios, cooperativas): se cargan
 * en segundo plano una vez que ya se ve la pantalla de inicio.
 */
function getDatos() {
  return {
    catalogo: leerCatalogo(),
    horarios: leerHorarios(),
    cooperativas: leerCooperativas()
  };
}

/**
 * Devuelve solo la configuracion que el front necesita conocer
 * (nunca exponemos correos ni datos sensibles al navegador).
 */
function getConfigPublica() {
  var c = leerConfiguracion();
  return {
    empresa: c['Empresa'] || 'Pedido de Fiambres',
    colorPrincipal: c['ColorPrincipal'] || '#00529B',
    logoDataUrl: obtenerLogoDataUrl(),
    cenefaDataUrl: obtenerCenefaDataUrl(),
    linkCatalogo: c['LinkCatalogo'] || '',
    fechaReunion: formatearFechaReunionIso(c['FechaReunion']),
    tieneClave: !!(c['ClaveAdmin'] && String(c['ClaveAdmin']).trim() !== '')
  };
}

/**
 * Convierte la FechaReunion de la config a texto "AAAA-MM-DD".
 * Acepta que venga como Date (lo habitual en Sheets) o como texto.
 * Devuelve '' si no hay o no se puede interpretar.
 */
function formatearFechaReunionIso(valor) {
  if (!valor) return '';
  try {
    if (Object.prototype.toString.call(valor) === '[object Date]') {
      return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    var s = String(valor).trim();
    // Si viene como dd/mm/aaaa lo convertimos
    var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) {
      return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    }
    return s; // asumimos que ya viene AAAA-MM-DD
  } catch (e) {
    return '';
  }
}

/**
 * Valida la clave de administrador contra la config.
 */
function claveAdminValida(clave) {
  if (!clave) return false;
  var c = leerConfiguracion();
  var real = c['ClaveAdmin'] ? String(c['ClaveAdmin']).trim() : '';
  return real !== '' && String(clave).trim() === real;
}

/**
 * Genera un ID de pedido legible y unico: PED-AAAAMMDD-HHMMSS-XXX
 */
function generarIdPedido() {
  var ahora = new Date();
  var tz = Session.getScriptTimeZone();
  var base = Utilities.formatDate(ahora, tz, 'yyyyMMdd-HHmmss');
  var azar = Math.floor(Math.random() * 900 + 100); // 3 digitos
  return 'PED-' + base + '-' + azar;
}

/**
 * Escapa texto para insertarlo en HTML (correo) de forma segura.
 */
function escaparHtml(texto) {
  if (texto === null || texto === undefined) return '';
  return String(texto)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
