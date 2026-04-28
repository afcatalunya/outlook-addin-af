/* ============================================================
 * ALUMINIOS FRANCO, S.A. - Etiquetador de correo saliente
 * commands.js
 *
 * Cada botón del ribbon llama a marcarEtiqueta(...) con su valor.
 * Estrategia DUAL para máxima robustez con cuenta IMAP:
 *   1. Header SMTP personalizado:  X-AF-Etiqueta: OFERTA
 *   2. Comentario HTML invisible:  <!--AF-ETIQUETA:OFERTA-->
 *
 * El cliente NO ve nada (los headers son técnicos y los comentarios
 * HTML no se renderizan). El script local IMAP detecta cualquiera
 * de los dos marcadores y mueve el email a la subcarpeta correcta.
 * ============================================================ */

const ETIQUETAS_VALIDAS = [
  "OFERTA", "SEGUIMIENTO", "PEDIDO", "URGENTE", "PROSPECTO", "PROVEEDOR"
];

Office.onReady(function (info) {
  // Registramos cada función para que Outlook la pueda invocar desde el ribbon.
  // Los nombres deben coincidir con <FunctionName> del manifest.xml
  Office.actions.associate("marcarOferta",      function (e) { marcarEtiqueta("OFERTA",      e); });
  Office.actions.associate("marcarSeguimiento", function (e) { marcarEtiqueta("SEGUIMIENTO", e); });
  Office.actions.associate("marcarPedido",      function (e) { marcarEtiqueta("PEDIDO",      e); });
  Office.actions.associate("marcarUrgente",     function (e) { marcarEtiqueta("URGENTE",     e); });
  Office.actions.associate("marcarProspecto",   function (e) { marcarEtiqueta("PROSPECTO",   e); });
  Office.actions.associate("marcarProveedor",   function (e) { marcarEtiqueta("PROVEEDOR",   e); });
});

/**
 * Aplica la etiqueta al email actual en composición.
 * @param {string} etiqueta - Una de ETIQUETAS_VALIDAS
 * @param {Office.AddinCommands.Event} event - Event del ribbon (REQUIERE event.completed())
 */
function marcarEtiqueta(etiqueta, event) {
  if (ETIQUETAS_VALIDAS.indexOf(etiqueta) === -1) {
    completarConError(event, "Etiqueta no válida: " + etiqueta);
    return;
  }

  var item = Office.context.mailbox.item;
  if (!item) {
    completarConError(event, "No hay item activo.");
    return;
  }

  // 1. Intentar añadir el header SMTP X-AF-Etiqueta
  setHeaderEtiqueta(item, etiqueta, function (headerOK, headerErr) {
    // 2. Sea cual sea el resultado del header, añadimos también el comment HTML como respaldo.
    setBodyMarcador(item, etiqueta, function (bodyOK, bodyErr) {
      var ok = headerOK || bodyOK;
      if (ok) {
        notificar(item, "✓ Etiquetado como " + etiqueta);
      } else {
        notificar(item, "Error: " + (headerErr || bodyErr || "desconocido"));
      }
      // OBLIGATORIO en function commands
      event.completed();
    });
  });
}

/* -------------------- Helpers internos -------------------- */

function setHeaderEtiqueta(item, etiqueta, cb) {
  if (!item.internetHeaders || typeof item.internetHeaders.setAsync !== "function") {
    // API no disponible (versión Mailbox < 1.8 o cuenta no soportada)
    cb(false, "internetHeaders no disponible");
    return;
  }
  var headers = { "x-af-etiqueta": etiqueta };
  try {
    item.internetHeaders.setAsync(headers, function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        cb(true, null);
      } else {
        cb(false, result.error ? result.error.message : "fallo header");
      }
    });
  } catch (ex) {
    cb(false, ex.message || "excepcion en setAsync header");
  }
}

function setBodyMarcador(item, etiqueta, cb) {
  if (!item.body) {
    cb(false, "body no disponible");
    return;
  }
  var nuevoMarcador = "<!--AF-ETIQUETA:" + etiqueta + "-->";

  item.body.getAsync(Office.CoercionType.Html, function (getResult) {
    if (getResult.status !== Office.AsyncResultStatus.Succeeded) {
      cb(false, getResult.error ? getResult.error.message : "no se pudo leer body");
      return;
    }
    var html = getResult.value || "";
    // Quitar marcador anterior si existiera (toggle de etiqueta)
    html = html.replace(/<!--\s*AF-ETIQUETA:\s*[A-Z]+\s*-->/gi, "");
    // Insertar el nuevo justo al inicio (no afecta visualmente al cliente)
    var nuevoHtml = nuevoMarcador + html;

    item.body.setAsync(
      nuevoHtml,
      { coercionType: Office.CoercionType.Html },
      function (setResult) {
        if (setResult.status === Office.AsyncResultStatus.Succeeded) {
          cb(true, null);
        } else {
          cb(false, setResult.error ? setResult.error.message : "fallo set body");
        }
      }
    );
  });
}

function notificar(item, mensaje) {
  if (!item.notificationMessages || typeof item.notificationMessages.replaceAsync !== "function") {
    return; // Algunas versiones no soportan notifications en function command
  }
  try {
    item.notificationMessages.replaceAsync("af-etiqueta", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: mensaje.substring(0, 150),
      icon: "icon16",
      persistent: false
    });
  } catch (ex) { /* swallow - notificación es estética */ }
}

function completarConError(event, msg) {
  console.error("[AF-Etiquetador]", msg);
  event.completed();
}
