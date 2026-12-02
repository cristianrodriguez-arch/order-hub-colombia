/**
 * =========================================================================================
 * PROYECTO: ORDER HUB - ISDIN COLOMBIA
 * ARCHIVO: cartera.js
 * MÓDULO: Bloqueo de despachos por cartera
 * =========================================================================================
 * De dónde sale: el archivo de cartera (CONFIG.CARTERA), hoja Bloqueos_Despachos, columnas
 *   Fecha · Estado · Cuenta · NIT · Cliente · KAM · Mora_max_dias · Saldo_vencido · Usuario · Nota.
 *   Es la lista ACTUAL de bloqueados: un cliente está bloqueado si su Cuenta (= SAP ID) aparece con un Estado
 *   que dice "Bloqueado". Si cartera lo quita del archivo, queda desbloqueado.
 *
 * Autorización puntual: en la Nota del cliente bloqueado, cartera escribe "Autorizar: 17541, 17542". Esas OC
 *   sí se pueden tomar; las demás del cliente siguen bloqueadas.
 *
 * Qué hace el Order Hub:
 *   - Tablero: la tarjeta de un cliente bloqueado (MEDIPIEL, CMX, FALABELLA, CUTIS) se ve en gris y al tocarla
 *     sale el aviso. Si tiene OC autorizadas, deja entrar solo para esas (estadoCarteraModulos).
 *   - Análisis (todos los clientes, CEN incluido): las OC bloqueadas no se muestran y salen en el aviso de
 *     "órdenes que no se pueden procesar"; los archivos se quedan en la carpeta (aplicarBloqueoCartera_).
 *   - Correo de alerta a cartera (CONFIG.CARTERA.CORREO_ALERTA) y a la KAM del cliente, una sola vez por OC.
 *   - Guardado: se vuelve a revisar el bloqueo por si cambió mientras el asistente estaba abierto
 *     (validarCarteraAlGuardar_), y los archivos de un cliente bloqueado no se mueven a procesados.
 * =========================================================================================
 */

/** Lectura de la hoja de cartera, guardada durante la ejecución para no leerla varias veces. */
let CARTERA_CACHE_ = null;

/**
 * Lee la hoja de bloqueos de cartera.
 * @return {Object} { "<SAP ID>": { cuenta, cliente, kam, fecha, mora, saldo, nota, usuario, autorizadas: [String] } }
 *   solo con los clientes cuyo Estado dice "Bloqueado".
 * @throws Si no se puede abrir el archivo o la hoja, o si le faltan las columnas Estado y Cuenta. No se sigue en
 *   silencio: sin esta lectura no se puede saber si un cliente está bloqueado.
 */
function bloqueosCartera_() {
  if (CARTERA_CACHE_) return CARTERA_CACHE_;
  const cfg = CONFIG.CARTERA || {};
  let sh;
  try {
    const libro = SpreadsheetApp.openById(cfg.SPREADSHEET_ID || CONFIG.SPREADSHEET_ID);
    sh = libro.getSheetByName(cfg.HOJA || "Bloqueos_Despachos");
  } catch (e) {
    throw new Error("No se pudo abrir el archivo de bloqueos de cartera (" + e.message + "). Pida acceso de lectura a cartera.");
  }
  if (!sh) throw new Error(`No existe la hoja "${cfg.HOJA}" en el archivo de bloqueos de cartera.`);
  CARTERA_CACHE_ = bloqueosDesdeFilas_(sh.getDataRange().getValues());
  return CARTERA_CACHE_;
}

/**
 * Arma el mapa de bloqueados a partir de los valores de la hoja (sin acceso a Google, para poder probarla).
 * Busca los encabezados por nombre, así no importa el orden de las columnas.
 * @param {Array<Array<*>>} data Valores de la hoja, con encabezados en la fila 1.
 * @return {Object} Ver bloqueosCartera_.
 */
function bloqueosDesdeFilas_(data) {
  const norm = v => String(v === null || v === undefined ? "" : v).normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
  const mapa = {};
  if (!data || data.length < 1) return mapa;
  const enc = data[0].map(norm);
  const col = n => enc.indexOf(n);
  const c = { fecha: col("FECHA"), estado: col("ESTADO"), cuenta: col("CUENTA"), cliente: col("CLIENTE"), kam: col("KAM"),
              mora: col("MORAMAXDIAS"), saldo: col("SALDOVENCIDO"), usuario: col("USUARIO"), nota: col("NOTA") };
  if (c.estado === -1 || c.cuenta === -1) throw new Error("La hoja de bloqueos de cartera no tiene las columnas Estado y Cuenta.");
  const leer = (f, k) => c[k] === -1 ? "" : f[c[k]];

  for (let i = 1; i < data.length; i++) {
    const f = data[i];
    if (!norm(leer(f, "estado")).includes("BLOQUEAD")) continue;
    const sap = norm(leer(f, "cuenta"));
    if (!sap) continue;
    const nota = String(leer(f, "nota") || "").trim();
    const previo = mapa[sap];
    mapa[sap] = {
      cuenta: sap,
      cliente: String(leer(f, "cliente") || (previo && previo.cliente) || "").trim(),
      kam: String(leer(f, "kam") || "").trim(),
      fecha: leer(f, "fecha"),
      mora: leer(f, "mora"),
      saldo: leer(f, "saldo"),
      usuario: String(leer(f, "usuario") || "").trim(),
      nota: [previo && previo.nota, nota].filter(Boolean).join(" | "),
      autorizadas: (previo ? previo.autorizadas : []).concat(ocsAutorizadasDesdeNota_(nota))
    };
  }
  return mapa;
}

/**
 * OC autorizadas en una Nota: lo que viene después de "Autorizar" / "Autorizada(s)" / "Autorizo", separado por
 * comas, punto y coma o espacios. Ejemplo: "Autorizar: 17541, OCC-860" -> ["17541", "OCC-860"].
 */
function ocsAutorizadasDesdeNota_(nota) {
  const m = String(nota || "").match(/autoriz\w*\s*:?\s*(.+)$/i);
  if (!m) return [];
  return m[1].split(/[,;\s]+/).map(t => t.trim()).filter(t => /\d/.test(t));
}

/**
 * ¿La OC está en la lista de autorizadas? Compara sin signos ni mayúsculas, y también solo por el número
 * (así "OCC-860", "860" y "002-OCC-00000860" se reconocen como la misma OC).
 */
function ocAutorizadaCartera_(bloqueo, oc) {
  const alnum = v => String(v || "").replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
  const numero = v => { const d = String(v || "").match(/(\d+)\s*$/); return d ? d[1].replace(/^0+/, "") : ""; };
  const a = alnum(oc), n = numero(oc);
  return (bloqueo.autorizadas || []).some(t => (a && alnum(t) === a) || (n && numero(t) === n));
}

/**
 * Para el tablero: estado de cartera de los clientes que tienen módulo propio (los que tienen SOLICITANTE).
 * Llamada desde index.html al cargar. No lanza errores: si no se puede leer el archivo, lo devuelve en "error"
 * y el tablero lo avisa (el análisis igual vuelve a revisar y se detiene).
 * @return {{error: String, modulos: Object}} modulos: { MEDIPIEL: { cliente, fecha, mora, saldo, nota, autorizadas } }
 *   solo para los módulos bloqueados.
 */
function estadoCarteraModulos() {
  const resultado = { error: "", modulos: {} };
  try {
    const bloqueos = bloqueosCartera_();
    Object.keys(CONFIG.CLIENTES).forEach(modulo => {
      const sap = CONFIG.CLIENTES[modulo].SOLICITANTE;
      const b = sap ? bloqueos[String(sap).replace(/\D/g, "")] : null;
      if (b) resultado.modulos[modulo] = carteraParaPantalla_(b, CONFIG.CLIENTES[modulo].NOMBRE_CLIENTE);
    });
  } catch (e) {
    resultado.error = e.message;
  }
  return resultado;
}

/** Datos del bloqueo listos para mostrar (fecha y saldo como texto). */
function carteraParaPantalla_(b, nombreRespaldo) {
  const fecha = b.fecha instanceof Date ? Utilities.formatDate(b.fecha, "GMT-5", "dd/MM/yyyy") : String(b.fecha || "").split(" ")[0];
  // El saldo llega como número o como texto con puntos de miles ("2.500.000"): se dejan solo los dígitos
  const saldo = typeof b.saldo === "number" ? b.saldo : (Number(String(b.saldo || "").replace(/[^\d-]/g, "")) || 0);
  return {
    cliente: b.cliente || nombreRespaldo || b.cuenta,
    cuenta: b.cuenta,
    fecha: fecha,
    mora: b.mora,
    saldo: saldo ? "$" + Math.round(saldo).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".") : "",
    nota: b.nota,
    autorizadas: b.autorizadas || []
  };
}

/**
 * Aplica el bloqueo de cartera al resultado del análisis de cualquier motor (antes de mostrarlo en el asistente).
 * Quita los pedidos bloqueados (y sus productos), los explica en "errores", marca sus archivos para que no se
 * muevan (CEN: estadoArchivos) y envía la alerta por correo (una vez por OC).
 *
 * @param {Object} resultado Respuesta del preAnalizar del motor ({pedidosExtraidos, itemsExtraidos, errores, ...}).
 * @param {Function} sapDe pedido -> SAP ID del cliente.
 * @param {Function} ocDe pedido -> número de OC (el que cartera escribe en la Nota).
 * @return {Object} El mismo resultado, filtrado, con resultado.bloqueosCartera = [{cliente, cuenta, ocs}].
 * @throws Si no se puede leer el archivo de cartera (ver bloqueosCartera_).
 */
function aplicarBloqueoCartera_(resultado, sapDe, ocDe) {
  if (!resultado || !resultado.pedidosExtraidos || resultado.pedidosExtraidos.length === 0) return resultado;
  const r = aplicarBloqueoCarteraSobre_(resultado, bloqueosCartera_(), sapDe, ocDe);
  if (r.bloqueosCartera.length > 0) {
    try { enviarAlertaCartera_(r.bloqueosCartera); } catch (e) { console.error("No se pudo enviar la alerta de cartera: " + e.message); }
  }
  return r;
}

/** Lógica de aplicarBloqueoCartera_ sin acceso a Google (para probarla). No envía correos. */
function aplicarBloqueoCarteraSobre_(resultado, bloqueos, sapDe, ocDe) {
  const sapLimpio = v => String(v || "").replace(/\D/g, "");
  const porCliente = {};
  const quitar = new Set();

  resultado.pedidosExtraidos.forEach(p => {
    const sap = sapLimpio(sapDe(p));
    const b = bloqueos[sap];
    const oc = ocDe(p);
    if (!b || ocAutorizadaCartera_(b, oc)) return;
    quitar.add(p);
    const cli = porCliente[sap] || (porCliente[sap] = { bloqueo: b, cuenta: sap, ocs: [] });
    const items = resultado.itemsExtraidos.filter(i => i.Pedido_ID === p.Pedido_ID && (!p.Cliente_Key || !i.Cliente_Key || i.Cliente_Key === p.Cliente_Key));
    cli.ocs.push({
      oc: String(oc),
      etiqueta: p.Etiqueta || String(oc),
      unidades: items.reduce((s, i) => s + (Number(i.Cant) || 0), 0),
      valor: items.reduce((s, i) => s + (Number(i.Cant) || 0) * (Number(i.Valor_Unitario) || 0), 0),
      archivo: p.Archivo_Nombre || ""
    });
    if (resultado.estadoArchivos && p.Archivo_Id && resultado.estadoArchivos[p.Archivo_Id]) {
      resultado.estadoArchivos[p.Archivo_Id].bloqueado = true; // CEN: el Excel no se mueve a procesados
    }
  });

  if (quitar.size === 0) return Object.assign(resultado, { bloqueosCartera: [] });

  const pedidos = resultado.pedidosExtraidos.filter(p => !quitar.has(p));
  const items = resultado.itemsExtraidos.filter(i => pedidos.some(p => p.Pedido_ID === i.Pedido_ID && (!p.Cliente_Key || !i.Cliente_Key || i.Cliente_Key === p.Cliente_Key)));
  const errores = (resultado.errores || []).slice();
  const bloqueosCartera = Object.keys(porCliente).map(sap => {
    const x = porCliente[sap];
    const info = carteraParaPantalla_(x.bloqueo);
    const ocsTexto = Array.from(new Set(x.ocs.map(o => o.etiqueta))).join(", ");
    errores.push(`🔒 Cliente bloqueado por cartera: ${info.cliente} (SAP ${sap})` +
      `${info.mora !== "" && info.mora !== undefined ? ", mora " + info.mora + " días" : ""}${info.saldo ? ", saldo vencido " + info.saldo : ""}. ` +
      `No se pueden tomar: ${ocsTexto}. Para tomar una OC, cartera debe escribirla en la Nota ("Autorizar: <OC>").`);
    return { cliente: info.cliente, cuenta: sap, info: info, ocs: x.ocs };
  });

  const salida = Object.assign({}, resultado, { pedidosExtraidos: pedidos, itemsExtraidos: items, errores: errores, bloqueosCartera: bloqueosCartera });
  // CEN: la lista de clientes del selector se recalcula con lo que queda
  if (Array.isArray(resultado.clientesDetectados)) {
    salida.clientesDetectados = resultado.clientesDetectados
      .map(c => Object.assign({}, c, { count: pedidos.filter(p => p.Cliente_Key === c.key).length }))
      .filter(c => c.count > 0);
  }
  return salida;
}

/**
 * Revisión al guardar: si mientras el asistente estaba abierto cartera bloqueó al cliente, no se guarda nada.
 * @param {Array<Object>} pedidos Pedidos que se van a guardar.
 * @param {Function} sapDe pedido -> SAP ID. @param {Function} ocDe pedido -> OC.
 * @return {Boolean} true si alguno de esos clientes está bloqueado (con sus OC autorizadas): en ese caso los
 *   archivos NO se mueven a procesados, porque traen otras OC que siguen bloqueadas.
 * @throws Si algún pedido es de un cliente bloqueado y su OC no está autorizada.
 */
function validarCarteraAlGuardar_(pedidos, sapDe, ocDe) {
  const bloqueos = bloqueosCartera_();
  const sapLimpio = v => String(v || "").replace(/\D/g, "");
  const noAutorizados = (pedidos || []).filter(p => { const b = bloqueos[sapLimpio(sapDe(p))]; return b && !ocAutorizadaCartera_(b, ocDe(p)); });
  if (noAutorizados.length > 0) {
    throw new Error("No se guardó nada: el cliente está bloqueado por cartera y estas OC no están autorizadas: " +
      noAutorizados.map(p => p.Etiqueta || ocDe(p)).join(", ") + ". Vuelva a analizar la carpeta.");
  }
  return (pedidos || []).some(p => bloqueos[sapLimpio(sapDe(p))]);
}

/**
 * Correo de alerta a cartera y a la KAM de cada cliente bloqueado, con las OC que no se pudieron tomar.
 * Cada OC se avisa una sola vez (se recuerda en las propiedades del script por 60 días).
 * En modo prueba va al correo de prueba o, si no hay, a quien está usando el Order Hub (nunca a cartera).
 */
function enviarAlertaCartera_(bloqueosCartera) {
  const props = PropertiesService.getScriptProperties();
  let avisadas = {};
  try { avisadas = JSON.parse(props.getProperty("CARTERA_AVISADAS") || "{}"); } catch (e) { avisadas = {}; }
  const ahora = Date.now();
  Object.keys(avisadas).forEach(k => { if (ahora - avisadas[k] > 60 * 86400000) delete avisadas[k]; });

  const pesos = n => "$" + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  bloqueosCartera.forEach(b => {
    const nuevas = b.ocs.filter(o => !avisadas[`${b.cuenta}|${o.oc}`]);
    if (nuevas.length === 0) return;

    const kam = obtenerInfoKamPorSolicitante_(b.cuenta);
    let destino = [CONFIG.CARTERA.CORREO_ALERTA, kam && kam.correo].filter(Boolean).join(",");
    let asunto = `🔒 Pedido de cliente bloqueado por cartera: ${b.cliente}`;
    if (CONFIG.PRUEBA.ACTIVO) {
      let usuario = "";
      try { usuario = Session.getActiveUser().getEmail(); } catch (e) {}
      destino = CONFIG.PRUEBA.CORREO_DESTINO || usuario;
      asunto = "[PRUEBA] " + asunto;
    }
    if (!destino) return;

    const filas = nuevas.map(o => `<tr><td style="padding:4px 8px;">${o.etiqueta}</td><td style="padding:4px 8px; text-align:right;">${o.unidades}</td><td style="padding:4px 8px; text-align:right;">${pesos(o.valor)}</td><td style="padding:4px 8px; color:#6B7280;">${o.archivo}</td></tr>`).join("");
    const html = `
      <div style="font-family: 'Inter', sans-serif; color: #2B2830; max-width: 640px; margin: 0 auto; padding: 20px; border: 1px solid #E5E7EB; border-radius: 12px;">
        <div style="text-align: center; border-bottom: 2px solid #B91C1C; padding-bottom: 15px; margin-bottom: 20px;">
          <h1 style="color: #2B2830; font-size: 24px; margin: 0; font-weight: 900; letter-spacing: 2px;">ISDIN</h1>
          <p style="color: #B91C1C; font-size: 11px; font-weight: 700; margin: 5px 0 0; text-transform: uppercase; letter-spacing: 1px;">Alerta de cartera - Order Hub</p>
        </div>
        <p style="font-size: 14px; color: #4B5563;">Llegaron órdenes de compra de <strong>${b.cliente}</strong> (SAP ${b.cuenta}), que está <strong>bloqueado por cartera</strong>. No se tomaron y quedan en la carpeta hasta que se desbloquee o se autoricen.</p>
        <p style="font-size: 13px; color: #4B5563;">Bloqueado desde: <strong>${b.info.fecha || "-"}</strong> · Mora: <strong>${b.info.mora !== "" ? b.info.mora + " días" : "-"}</strong> · Saldo vencido: <strong>${b.info.saldo || "-"}</strong>${b.info.nota ? "<br>Nota: " + b.info.nota : ""}</p>
        <table style="width: 100%; border-collapse: collapse; font-size: 12px; margin: 10px 0;">
          <tr style="background: #F3F4F6;"><th style="padding:4px 8px; text-align:left;">OC</th><th style="padding:4px 8px; text-align:right;">Unidades</th><th style="padding:4px 8px; text-align:right;">Valor estimado</th><th style="padding:4px 8px; text-align:left;">Archivo</th></tr>
          ${filas}
        </table>
        <p style="font-size: 12px; color: #4B5563;">Para autorizar una OC puntual, cartera escribe en la columna Nota del cliente en Bloqueos_Despachos: <strong>Autorizar: &lt;número de OC&gt;</strong>.</p>
        <p style="font-size: 12px; color: #9CA3AF; margin-top: 20px; text-align: center;">Correo automático del Order Hub de ISDIN Colombia. Por favor no responder.</p>
      </div>`;

    MailApp.sendEmail({ to: destino, subject: asunto, htmlBody: html });
    nuevas.forEach(o => { avisadas[`${b.cuenta}|${o.oc}`] = ahora; });
  });
  props.setProperty("CARTERA_AVISADAS", JSON.stringify(avisadas));
}
