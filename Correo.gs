/**
 * Correo.gs
 * Arma y envia el correo HTML del pedido y registra el resultado
 * en la hoja HistorialCorreos.
 */

/**
 * Envia el correo del pedido a administracion, logistica y (opcional) al solicitante.
 */
function enviarCorreoPedido(idPedido, datos, fechaPedidoTxt) {
  var config = leerConfiguracion();
  var color = config['ColorPrincipal'] || '#00529B';
  var empresa = config['Empresa'] || 'Pedido de Fiambres';

  // Destinatarios principales.
  var destinatarios = [];
  if (config['CorreoAdministracion']) destinatarios.push(String(config['CorreoAdministracion']).trim());
  if (config['CorreoLogistica']) destinatarios.push(String(config['CorreoLogistica']).trim());

  // Copia al solicitante si esta habilitado y hay un email valido.
  var copia = [];
  if (esSi(config['CorreoSolicitanteCopia']) && datos.emailSolicitante) {
    copia.push(String(datos.emailSolicitante).trim());
  }

  var asunto = 'Nuevo pedido de fiambres - ' + datos.nombre + ' (' + idPedido + ')';
  var cuerpoHtml = construirHtmlCorreo(idPedido, datos, fechaPedidoTxt, color, empresa);

  MailApp.sendEmail({
    to: destinatarios.join(','),
    cc: copia.join(','),
    subject: asunto,
    htmlBody: cuerpoHtml,
    name: empresa
  });

  var todos = destinatarios.concat(copia).join(', ');
  registrarHistorialCorreo(idPedido, todos, 'Enviado');
}

/**
 * Construye el cuerpo HTML del correo (tabla de productos incluida).
 */
function construirHtmlCorreo(idPedido, datos, fechaPedidoTxt, color, empresa) {
  // Arma la columna "Cantidad" (numero + unidad) y "Detalle" (modalidad + peso)
  var filas = datos.productos.map(function (p, i) {
    var bg = (i % 2 === 0) ? '#ffffff' : '#f4f7fa';

    // Cantidad + unidad. Para feteado, la unidad es Gramos/Kilogramos -> abreviamos.
    var uni = String(p.unidad || '');
    var cantTxt;
    if (uni.toLowerCase() === 'gramos') cantTxt = p.cantidad + ' g';
    else if (uni.toLowerCase() === 'kilogramos') cantTxt = p.cantidad + ' kg';
    else cantTxt = String(p.cantidad); // piezas/unidades/cajas: el detalle aclara

    // Detalle: presentacion/modalidad + peso aproximado si lo hay
    var detalle = escaparHtml(p.modalidad || '');
    if (p.pesoAproximado) {
      detalle += ' <span style="color:#888;">&middot; &asymp; ' + escaparHtml(p.pesoAproximado) + '</span>';
    }

    return '' +
      '<tr style="background:' + bg + ';">' +
        '<td style="padding:10px;border-bottom:1px solid #e9edf1;white-space:nowrap;"><strong>' + escaparHtml(p.codigo || '-') + '</strong></td>' +
        '<td style="padding:10px;border-bottom:1px solid #e9edf1;">' + escaparHtml(p.producto) + '</td>' +
        '<td style="padding:10px;border-bottom:1px solid #e9edf1;text-align:center;white-space:nowrap;"><strong>' + escaparHtml(cantTxt) + '</strong></td>' +
        '<td style="padding:10px;border-bottom:1px solid #e9edf1;">' + detalle + '</td>' +
        '<td style="padding:10px;border-bottom:1px solid #e9edf1;">' + (p.observaciones ? escaparHtml(p.observaciones) : '&mdash;') + '</td>' +
      '</tr>';
  }).join('');

  return '' +
  '<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;margin:auto;color:#333;border:1px solid #e5e7eb;border-radius:10px;overflow:hidden;">' +
    '<div style="background:' + color + ';color:#fff;padding:18px 22px;">' +
      '<div style="font-size:19px;font-weight:bold;">' + escaparHtml(empresa) + '</div>' +
      '<div style="opacity:.9;font-size:14px;">Nuevo pedido de fiambres</div>' +
    '</div>' +
    '<div style="padding:22px;">' +
      '<p style="font-size:15px;line-height:1.6;margin:0 0 18px;">' +
        'Nuevo pedido de <strong style="color:' + color + ';font-size:16px;">' + escaparHtml(datos.nombre) + '</strong>' +
        (datos.cooperativa ? ' (' + escaparHtml(datos.cooperativa) + ')' : '') + '.<br>' +
        'Retira el <strong>' + escaparHtml(datos.fechaRetiro) + '</strong> a las <strong>' + escaparHtml(datos.horaRetiro) + ' hs</strong>.' +
      '</p>' +
      (datos.observaciones ?
        '<p style="background:#f9fafb;border-left:3px solid ' + color + ';padding:10px 14px;font-size:14px;margin:0 0 20px;">' +
          '<strong>Observaciones:</strong> ' + escaparHtml(datos.observaciones) + '</p>' : '') +
      // Pedido en TABLA (5 columnas: incluye Codigo para logistica/ERP)
      '<table style="width:100%;border-collapse:collapse;font-size:13px;">' +
        '<thead>' +
          '<tr style="background:' + color + ';color:#fff;text-align:left;">' +
            '<th style="padding:10px;">Cód.</th>' +
            '<th style="padding:10px;">Producto</th>' +
            '<th style="padding:10px;text-align:center;">Cantidad</th>' +
            '<th style="padding:10px;">Detalle</th>' +
            '<th style="padding:10px;">Obs.</th>' +
          '</tr>' +
        '</thead>' +
        '<tbody>' + filas + '</tbody>' +
      '</table>' +
      '<p style="margin-top:22px;font-size:12px;color:#9ca3af;">' +
        'Pedido ' + escaparHtml(idPedido) + ' &middot; generado automaticamente el ' + escaparHtml(fechaPedidoTxt) + '.</p>' +
    '</div>' +
  '</div>';
}

/**
 * Registra un evento de correo en la hoja HistorialCorreos.
 */
function registrarHistorialCorreo(idPedido, destinatarios, resultado) {
  try {
    var hoja = getPlanilla().getSheetByName(HOJAS.HISTORIAL);
    var tz = Session.getScriptTimeZone();
    var fecha = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');
    hoja.appendRow([fecha, idPedido, destinatarios, resultado]);
  } catch (e) {
    // Si ni siquiera se puede registrar, no interrumpimos el flujo principal.
  }
}
