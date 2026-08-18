/**
 * Pedidos.gs
 * Guardado del pedido y su detalle. Incluye:
 * - Validacion en servidor (nunca se confia solo en el front).
 * - LockService para evitar colisiones si dos personas envian a la vez.
 * - Idempotencia por submissionToken para no duplicar ante doble clic o reintento.
 */

/**
 * Funcion principal llamada desde el front al presionar "Enviar Pedido".
 * @param {Object} datos { nombre, fechaRetiro, horaRetiro, observaciones,
 *                          productos: [...], submissionToken }
 * @return {Object} { ok, idPedido, mensaje }
 */
function guardarPedido(datos) {
  // 1) Idempotencia: si este token ya se proceso, devolver el resultado previo.
  var cache = CacheService.getScriptCache();
  var tokenKey = 'token_' + (datos && datos.submissionToken ? datos.submissionToken : '');
  if (datos && datos.submissionToken) {
    var previo = cache.get(tokenKey);
    if (previo) {
      return { ok: true, idPedido: previo, mensaje: 'Pedido ya registrado.' };
    }
  }

  // 2) Validacion de servidor.
  var errores = validarPedido(datos);
  if (errores.length > 0) {
    return { ok: false, mensaje: errores.join(' ') };
  }

  // 3) Lock para escritura concurrente segura.
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // hasta 15 s de espera
  } catch (e) {
    return { ok: false, mensaje: 'El sistema esta ocupado, intenta de nuevo en unos segundos.' };
  }

  try {
    var planilla = getPlanilla();
    var idPedido = generarIdPedido();
    var ahora = new Date();
    var tz = Session.getScriptTimeZone();
    var fechaPedidoTxt = Utilities.formatDate(ahora, tz, 'dd/MM/yyyy');
    var timestampTxt = Utilities.formatDate(ahora, tz, 'dd/MM/yyyy HH:mm:ss');

    var usuario = '';
    try { usuario = Session.getActiveUser().getEmail() || ''; } catch (e) { usuario = ''; }

    // 3a) Fila en Pedidos.
    var hojaPedidos = planilla.getSheetByName(HOJAS.PEDIDOS);
    hojaPedidos.appendRow([
      idPedido,
      fechaPedidoTxt,
      datos.nombre,
      datos.cooperativa || '',
      datos.fechaRetiro,
      datos.horaRetiro,
      datos.observaciones || '',
      'Nuevo',
      usuario,
      timestampTxt
    ]);

    // 3b) Filas en DetallePedido (una por producto), en bloque.
    var hojaDetalle = planilla.getSheetByName(HOJAS.DETALLE);
    var filasDetalle = datos.productos.map(function (p) {
      return [
        idPedido,
        p.codigo || '',
        p.producto,
        p.presentacion || '',
        p.modalidad,
        p.cantidad,
        p.unidad,
        p.pesoAproximado || '',
        p.observaciones || ''
      ];
    });
    if (filasDetalle.length > 0) {
      var inicio = hojaDetalle.getLastRow() + 1;
      hojaDetalle.getRange(inicio, 1, filasDetalle.length, 9).setValues(filasDetalle);
    }

    // 3c) Guardar token de idempotencia (dura lo mismo que la sesion de cache).
    if (datos.submissionToken) {
      cache.put(tokenKey, idPedido, 600); // 10 minutos
    }

    // 4) Enviar correo. Si falla, NO revierte el pedido; se registra el fallo.
    try {
      enviarCorreoPedido(idPedido, datos, fechaPedidoTxt);
    } catch (errCorreo) {
      registrarHistorialCorreo(idPedido, '(error)', 'Fallo: ' + errCorreo.message);
    }

    return { ok: true, idPedido: idPedido, mensaje: 'Pedido enviado correctamente.' };

  } catch (err) {
    return { ok: false, mensaje: 'No se pudo guardar el pedido: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Valida el pedido en servidor. Devuelve un array de mensajes de error.
 */
function validarPedido(datos) {
  var e = [];
  if (!datos) { return ['Datos vacios.']; }
  if (!datos.nombre || String(datos.nombre).trim() === '') {
    e.push('Falta el nombre del solicitante.');
  }
  if (!datos.cooperativa || String(datos.cooperativa).trim() === '') {
    e.push('Falta la cooperativa.');
  }
  if (!datos.fechaRetiro || String(datos.fechaRetiro).trim() === '') {
    e.push('Falta la fecha de retiro.');
  }
  if (!datos.horaRetiro || String(datos.horaRetiro).trim() === '') {
    e.push('Falta el horario de retiro.');
  }

  // Regla del martes: la fecha de retiro debe ser >= al proximo martes.
  // Si la clave admin es valida, se saltea. Ante cualquier duda, NO bloquea
  // (para no perder un pedido valido por un error de configuracion).
  try {
    if (!claveAdminValida(datos.claveAdmin) && datos.fechaRetiro) {
      var limite = proximoMartesLimite();
      var retiro = parseFechaDdMmAaaa(datos.fechaRetiro);
      if (limite && retiro && retiro < limite) {
        e.push('La fecha de retiro no cumple el plazo de preparacion (debe ser posterior al proximo martes).');
      }
    }
  } catch (errFecha) {
    // Si algo falla al validar la fecha, dejamos pasar el pedido.
  }

  if (!datos.productos || !datos.productos.length) {
    e.push('Agrega al menos un producto.');
  } else {
    for (var i = 0; i < datos.productos.length; i++) {
      var p = datos.productos[i];
      if (!p.producto || String(p.producto).trim() === '') {
        e.push('Hay un producto sin seleccionar.');
        break;
      }
      if (!p.cantidad || Number(p.cantidad) <= 0) {
        e.push('El producto "' + p.producto + '" no tiene cantidad valida.');
        break;
      }
    }
  }
  return e;
}

/**
 * Devuelve la fecha minima de retiro permitida (proximo martes a partir de manana),
 * como objeto Date a medianoche. La regla: entre el pedido (hoy) y el retiro
 * debe haber un martes; el martes mismo vale como retiro; no se pide un martes.
 */
function proximoMartesLimite() {
  var hoy = new Date();
  hoy.setHours(0, 0, 0, 0);
  // Empezamos a mirar desde manana (no se puede retirar/pedir el mismo dia con feteado ya hecho)
  var d = new Date(hoy);
  d.setDate(d.getDate() + 1);
  // Avanzamos hasta el proximo martes (getDay(): 0=Dom,1=Lun,2=Mar,...)
  while (d.getDay() !== 2) {
    d.setDate(d.getDate() + 1);
  }
  d.setHours(0, 0, 0, 0);
  return d;
}

/**
 * Parsea "dd/MM/aaaa" a Date (medianoche). Devuelve null si no se puede.
 */
function parseFechaDdMmAaaa(txt) {
  if (!txt) return null;
  var m = String(txt).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  var d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  d.setHours(0, 0, 0, 0);
  return d;
}
