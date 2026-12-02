/**
 * =========================================================================================
 * PROYECTO: ORDER HUB - ISDIN COLOMBIA
 * ARCHIVO: cutis_motor.js
 * MÓDULO: Integración de órdenes de compra de CUTIS S.A. (Cross docking) a partir de su Excel
 * =========================================================================================
 * CÓMO ES EL EXCEL DE CUTIS ("CROSSDOKING ISDIN - <fecha>.xlsx", llega por correo)
 *   Una sola hoja con una matriz producto x punto de venta:
 *   - Fila de encabezados: "Codigo barra principal" (= EAN), "Item" (código interno de Cutis),
 *     "Desc item", "Laboratorio", luego un C.O. (código de punto de venta: 002, 005, ...) por columna,
 *     y al final "Total".
 *   - Fila de arriba de los encabezados: la OC de cada punto (p. ej. "OCC-860"), a veces resaltada.
 *   - Primera fila: totales por punto (no se usa).
 *   - Debajo: una fila por producto con las unidades de cada punto.
 *   El Excel no trae el nombre del punto: sale de la hoja Destinatarios (Nombre_destino de la fila con
 *   Cruce_cliente = C.O.). Un punto nuevo solo se agrega en Destinatarios.
 *
 * REGLA DE NEGOCIO
 *   - Cada punto de venta (C.O.) con unidades es un pedido: su OC, su consecutivo, su fila en CONSOLIDADO
 *     y su bloque en el CSV. Un archivo trae ~22 pedidos.
 *   - Destino SAP: hoja Destinatarios, filas de Cutis (Id_origen = SOLICITANTE) con Cruce_cliente = C.O.
 *     Si el C.O. no está, el asistente pide el Id_destino (que debe existir en Destinatarios).
 *   - Duplicados: cliente + C.O. + número de OC. El número de OC se repite entre puntos (OCC-303 puede
 *     ser de Buga y de Popayán), por eso el C.O. es parte de la clave. En CONSOLIDADO el C.O. de una fila
 *     se deduce de su Id Destino (vía Destinatarios); las filas ANULADO no cuentan.
 *   - Producto cruzado: solo si su EAN está en la hoja Productos (regla común a todos los clientes).
 *   - Precio: Costo de la lista "Cutis" en Productos.
 *   - Se valida que la suma de los puntos coincida con la columna Total de cada producto.
 *
 * QUIÉN LO LLAMA
 *   - wizard_ui.html (CLIENTES_UI.CUTIS): preAnalizarCUTIS, guardarDefinitivoCUTIS y cutis_resolverDestinoPorId.
 *   - Reutiliza funciones genéricas de falabella_motor.js (lectura de Productos, Destinatarios, Excel,
 *     líneas del CSV, consecutivo y movimiento de archivos), que no dependen del cliente.
 * =========================================================================================
 */

/** Con más posiciones que esto (sumando todos los puntos), el correo a la KAM muestra solo el resumen de cada punto. */
const CUTIS_MAX_PRODUCTOS_DETALLE_CORREO = 150;

/**
 * Lee los Excel de Cutis y devuelve un pedido por punto de venta con unidades. Solo lee.
 * @return {{pedidosExtraidos, itemsExtraidos, errores, yaProcesados}}
 */
function preAnalizarCUTIS() {
  const configCli = CONFIG.CLIENTES["CUTIS"];
  if (!configCli) throw new Error("No se encontró la configuración del cliente CUTIS en CONFIG de main.js.");
  if (!configCli.FOLDER_ID) throw new Error("Falta la carpeta de Cutis (CONFIG.CLIENTES.CUTIS.FOLDER_ID en main.js).");

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const destinos = falabella_leerDestinos_(ss, configCli.SOLICITANTE);
  const registrados = cutis_leerRegistrados_(ss, configCli, destinos);
  const productos = falabella_getPreciosMap_(ss, configCli);
  const bodega = obtenerMapaBodegaGeneral_(ss.getSheetByName(CONFIG.SHEET_BODEGA || "Bodega"));

  const tablas = [];
  const errores = [];
  falabella_listarArchivos_(configCli).forEach(file => {
    let tempId = null;
    try {
      tempId = falabella_convertirExcelASheet_(file);
      const hoja = SpreadsheetApp.openById(tempId).getSheets().map(h => h.getDataRange().getValues());
      const tabla = cutis_leerMatriz_(hoja);
      if (!tabla) throw new Error('no tiene la tabla de Cutis (encabezado "Codigo barra principal" con los C.O. de los puntos).');
      tablas.push({ archivoId: file.getId(), archivoNombre: file.getName(), fechaPedido: cutis_fechaDesdeNombre_(file.getName()), tabla: tabla });
    } catch (e) {
      errores.push(`${file.getName()}: ${e.message}`);
    } finally {
      if (tempId) {
        try { DriveApp.getFileById(tempId).setTrashed(true); } catch (ignore) {}
      }
    }
  });

  const r = cutis_armarPedidos_(tablas, { registrados, productos, bodega, destinos, configCli });
  // Bloqueo de cartera: las OC de un cliente bloqueado no se muestran (cartera.js)
  return aplicarBloqueoCartera_({
    pedidosExtraidos: r.pedidosExtraidos,
    itemsExtraidos: r.itemsExtraidos,
    errores: errores.concat(r.errores),
    yaProcesados: r.yaProcesados
  }, () => configCli.SOLICITANTE, p => p.OC);
}

/**
 * Busca la matriz de Cutis en las hojas de un libro: la fila cuyo primer encabezado es
 * "Codigo barra principal". Los C.O. son las columnas con un número de 1 a 3 dígitos entre
 * "Laboratorio" (o "Desc item") y "Total"; la OC de cada uno está en la fila de arriba.
 *
 * @param {Array<Array<Array<*>>>} hojas Valores de cada hoja (getValues()).
 * @return {Object|null} { puntos: [{ co, oc, col }], colEan, colItem, colDesc, colTotal,
 *   filas: [{ ean, item, descripcion, cantidades: {co: n}, total, fila }] } o null si no la encuentra.
 */
function cutis_leerMatriz_(hojas) {
  for (const data of hojas) {
    for (let r = 0; r < Math.min(data.length, 15); r++) {
      const enc = data[r].map(falabella_normalizar_);
      const colEan = enc.indexOf("CODIGOBARRAPRINCIPAL");
      if (colEan === -1) continue;
      const colItem = enc.indexOf("ITEM");
      const colDesc = enc.indexOf("DESCITEM");
      const colTotal = enc.indexOf("TOTAL");
      const filaOc = r > 0 ? data[r - 1] : [];

      const puntos = [];
      const hasta = colTotal !== -1 ? colTotal : data[r].length;
      for (let c = colEan + 1; c < hasta; c++) {
        const co = cutis_normalizarCo_(data[r][c]);
        if (!co) continue;
        puntos.push({ co: co, oc: String(filaOc[c] || "").trim().toUpperCase(), col: c });
      }
      if (puntos.length === 0) return null;

      const filas = [];
      for (let i = r + 1; i < data.length; i++) {
        const fila = data[i];
        const ean = falabella_limpiarCodigo_(fila[colEan]);
        if (!ean) continue;
        const cantidades = {};
        puntos.forEach(p => { cantidades[p.co] = Math.max(0, Math.round(Number(fila[p.col]) || 0)); });
        filas.push({
          ean: ean,
          item: colItem !== -1 ? falabella_limpiarCodigo_(fila[colItem]) : "",
          descripcion: colDesc !== -1 ? String(fila[colDesc] || "").trim() : "",
          cantidades: cantidades,
          total: colTotal !== -1 ? Number(fila[colTotal]) || 0 : null,
          fila: i + 1
        });
      }
      return { puntos: puntos, filas: filas };
    }
  }
  return null;
}

/**
 * Arma un pedido por punto de venta (C.O.) con sus productos. Sin acceso a Google, para poder probarla.
 * @param {Array<{archivoId, archivoNombre, fechaPedido, tabla}>} tablas Matrices leídas.
 * @param {Object} ctx { registrados (cutis_registrosDesdeFilas_), productos (falabella_getPreciosMap_),
 *   bodega (obtenerMapaBodegaGeneral_), destinos (falabella_leerDestinos_), configCli }.
 * @return {{pedidosExtraidos, itemsExtraidos, errores, yaProcesados}}
 */
function cutis_armarPedidos_(tablas, ctx) {
  const pedidosExtraidos = [];
  const itemsExtraidos = [];
  const errores = [];
  const yaProcesados = [];
  const archivoDeClave = {};

  tablas.forEach(t => {
    // Cuadre: la suma de los puntos debe ser igual a la columna Total de cada producto.
    const descuadres = t.tabla.filas.filter(f => f.total !== null && Object.values(f.cantidades).reduce((a, b) => a + b, 0) !== f.total);
    if (descuadres.length > 0) {
      errores.push(`${t.archivoNombre}: la suma de los puntos no coincide con la columna Total en la(s) fila(s) ${descuadres.map(f => f.fila).join(", ")}. No se procesa el archivo; revíselo.`);
      return;
    }

    t.tabla.puntos.forEach(p => {
      const filas = t.tabla.filas.filter(f => f.cantidades[p.co] > 0);
      if (filas.length === 0) return; // punto sin unidades en esta orden
      // Destino y nombre del punto: fila de Cutis en Destinatarios con Cruce_cliente = C.O. (acepta "002" o 2).
      // Sin esa fila (o sin ciudad) el punto queda pendiente y el asistente pide el Id_destino.
      const filaDestino = ctx.destinos.find(d => cutis_normalizarCo_(d.cruce) === p.co) || null;
      const destino = filaDestino && filaDestino.ciudad ? filaDestino : null;
      const nombre = filaDestino && filaDestino.nombreDestino ? filaDestino.nombreDestino : `C.O. ${p.co}`;
      const punto = `C.O. ${p.co}` + (filaDestino && filaDestino.nombreDestino ? ` ${filaDestino.nombreDestino}` : "");
      const etiqueta = `${p.oc || "SIN OC"} · ${punto}`;

      const numOc = cutis_numeroOc_(p.oc);
      if (!numOc) {
        errores.push(`${t.archivoNombre}: el punto ${punto} tiene unidades pero no tiene número de OC en la fila de arriba del encabezado.`);
        return;
      }
      const clave = `${p.co}|${numOc}`;
      if (archivoDeClave[clave]) {
        errores.push(`${t.archivoNombre}: la OC ${p.oc} del punto ${punto} ya viene en otro archivo de la carpeta. Deje solo uno.`);
        return;
      }
      if (ctx.registrados.has(clave)) {
        yaProcesados.push(etiqueta);
        return;
      }
      archivoDeClave[clave] = t.archivoId;

      const pedidoId = `${numOc}-${p.co}`;
      pedidosExtraidos.push({
        Pedido_ID: pedidoId,
        Etiqueta: etiqueta,
        OC: p.oc,
        CO: p.co,
        Punto_Nombre: nombre,
        Fecha_Pedido: t.fechaPedido,
        Fecha_Entrega: "",
        Cruce_Destino: p.co,
        Lugar_Entrega_Id: p.co,
        Lugar_Entrega_Nombre: nombre,
        Id_Destino: destino ? destino.idDestino : "",
        Destinatario: destino ? destino.nombreDestino : nombre,
        Ciudad: destino ? destino.ciudad : "",
        Destino_Pendiente: !destino,
        Archivo_Nombre: t.archivoNombre,
        Archivo_Id: t.archivoId
      });

      filas.forEach((f, idx) => {
        const prod = falabella_resolverProducto_(f.ean, ctx.productos, ctx.bodega);
        itemsExtraidos.push({
          Item_ID: `${pedidoId}_${idx + 1}`,
          Pedido_ID: pedidoId,
          Producto_Cod: f.ean,
          Cod_Cliente: f.item,
          Descripcion: prod.descripcion || f.descripcion || "Producto Cutis",
          Cant: f.cantidades[p.co],
          Valor_Unitario: prod.precio,
          EAN_Mapeado: prod.eanMapeado,
          Materiales_Disponibles: prod.materiales
        });
      });
    });
  });

  return { pedidosExtraidos, itemsExtraidos, errores, yaProcesados };
}

/**
 * Pedidos de Cutis ya registrados en CONSOLIDADO, como claves "<C.O.>|<número de OC>".
 */
function cutis_leerRegistrados_(ss, configCli, destinos) {
  const sh = ss.getSheetByName(CONFIG.SHEET_PEDIDOS || "CONSOLIDADO");
  if (!sh || sh.getLastRow() < 4) return { has: () => false, claves: new Set() };
  const data = sh.getDataRange().getValues();
  return cutis_registrosDesdeFilas_(data, configCli.SOLICITANTE, destinos);
}

/**
 * Índice de duplicados de Cutis a partir de los valores de CONSOLIDADO (sin acceso a Google).
 * - Número de OC: de "OCC-860", "002-OCC-00000860" o "860" sale 860.
 * - C.O.: el prefijo "002-" si la OC lo trae; si no, el Cruce_cliente del Id Destino de la fila en
 *   Destinatarios. Si no se puede saber el C.O., la fila bloquea esa OC en todos los puntos ("*").
 * - Las filas con ANULADO en la primera "NO ENTREGA FACTURACIÓN" no cuentan.
 * @return {{has: Function, claves: Set<String>}} has("<C.O.>|<número>") dice si ya está registrado.
 *   claves guarda "<C.O.>|<número>" (y "*|<número>" para filas sin C.O. conocido).
 * @throws Si faltan las columnas Orden De Compra, Sap Id o Id Destino.
 */
function cutis_registrosDesdeFilas_(data, solicitante, destinos) {
  const claves = new Set();
  const filaEnc = data.slice(0, 5).findIndex(f => f.some(h => falabella_normalizar_(h) === "ORDENDECOMPRA"));
  if (filaEnc === -1) throw new Error("No se encontró el encabezado 'Orden De Compra' en CONSOLIDADO; no se puede revisar duplicados.");
  const enc = data[filaEnc].map(falabella_normalizar_);
  const colOc = enc.indexOf("ORDENDECOMPRA"), colSap = enc.indexOf("SAPID"), colDest = enc.indexOf("IDDESTINO");
  const colEstado = enc.indexOf("NOENTREGAFACTURACION");
  if (colSap === -1 || colDest === -1) throw new Error("CONSOLIDADO debe tener 'Sap Id' e 'Id Destino'; no se puede revisar duplicados.");

  const coPorDestino = {};
  destinos.forEach(d => { if (d.cruce) coPorDestino[d.idDestino] = cutis_normalizarCo_(d.cruce); });
  const sapCli = falabella_normalizar_(solicitante);

  for (let i = filaEnc + 1; i < data.length; i++) {
    const f = data[i];
    if (falabella_normalizar_(f[colSap]) !== sapCli) continue;
    if (colEstado !== -1 && falabella_normalizar_(f[colEstado]).includes("ANULAD")) continue;
    const textoOc = String(f[colOc] || "").trim();
    const num = cutis_numeroOc_(textoOc);
    if (!num) continue;
    const prefijo = textoOc.match(/^(\d{1,3})\s*-\s*OCC/i);
    const co = prefijo ? cutis_normalizarCo_(prefijo[1]) : coPorDestino[falabella_limpiarCodigo_(f[colDest])];
    claves.add(`${co || "*"}|${num}`);
  }
  // Las filas sin C.O. conocido bloquean la OC en cualquier punto
  return {
    has: clave => claves.has(clave) || claves.has(`*|${clave.split("|")[1]}`),
    claves: claves
  };
}

/** Número de una OC de Cutis sin ceros a la izquierda: "OCC-860" / "002-OCC-00000860" / "860" -> "860". */
function cutis_numeroOc_(texto) {
  const s = String(texto || "").trim().toUpperCase();
  const m = s.match(/OCC\s*-?\s*0*(\d+)\s*$/) || s.match(/^0*(\d+)$/);
  return m ? m[1] : "";
}

/** C.O. con 3 dígitos ("2", "002", 2 -> "002"); "" si no es un código de punto de venta. */
function cutis_normalizarCo_(valor) {
  const s = String(valor === null || valor === undefined ? "" : valor).trim();
  return /^\d{1,3}$/.test(s) ? s.padStart(3, "0") : "";
}

/** Fecha del pedido a partir del nombre del archivo ("CROSSDOKING ISDIN - 20260907.xlsx" -> "07/09/2026"). */
function cutis_fechaDesdeNombre_(nombre) {
  const m = String(nombre || "").match(/(20\d{2})(\d{2})(\d{2})/);
  if (m && Number(m[2]) >= 1 && Number(m[2]) <= 12 && Number(m[3]) >= 1 && Number(m[3]) <= 31) return `${m[3]}/${m[2]}/${m[1]}`;
  return Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy");
}

/**
 * Destino de un C.O. sin homologar: el usuario escribe el Id_destino y se valida que exista entre los
 * destinos de Cutis en Destinatarios y tenga ciudad. No escribe en la hoja.
 */
function cutis_resolverDestinoPorId(idDestino) {
  const id = String(idDestino || "").trim();
  const configCli = CONFIG.CLIENTES["CUTIS"];
  const destino = falabella_leerDestinos_(SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID), configCli.SOLICITANTE).find(d => d.idDestino === id);
  if (!destino) {
    throw new Error(`El ID ${id} no está en Destinatarios para Cutis (Id_origen ${configCli.SOLICITANTE}). Agréguelo en la hoja, con el C.O. del punto en Cruce_cliente, y vuelva a intentar.`);
  }
  if (!destino.ciudad) throw new Error(`El ID ${id} no tiene ciudad en Destinatarios. Complétela y vuelva a intentar.`);
  return { idDestino: destino.idDestino, nombreDestino: destino.nombreDestino, ciudad: destino.ciudad };
}

/** Guarda los pedidos de Cutis confirmados (dentro del bloqueo del script). */
function guardarDefinitivoCUTIS(paquete) {
  return conBloqueoScript_(() => cutis_guardarSinBloqueo_(paquete));
}

/**
 * Igual que Falabella: revisa destinos y duplicados, asigna un consecutivo por punto, guarda el CSV,
 * escribe CONSOLIDADO (A:K), mueve el Excel a procesados y avisa a la KAM.
 */
function cutis_guardarSinBloqueo_(paquete) {
  const configCli = CONFIG.CLIENTES["CUTIS"];
  if (!configCli) throw new Error("No se encontró la configuración para CUTIS.");
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_PEDIDOS || "CONSOLIDADO");
  if (!sh) throw new Error("No se encontró la hoja CONSOLIDADO.");

  const pedidos = paquete.pedidos || [];
  const sinDestino = pedidos.filter(p => p.Destino_Pendiente || !p.Id_Destino || !p.Ciudad);
  if (sinDestino.length > 0) throw new Error("Hay pedidos sin destino confirmado: " + sinDestino.map(p => p.Etiqueta).join(", ") + ".");

  const registrados = cutis_leerRegistrados_(ss, configCli, falabella_leerDestinos_(ss, configCli.SOLICITANTE));
  const repetidos = pedidos.filter(p => registrados.has(`${p.CO}|${cutis_numeroOc_(p.OC)}`));
  if (repetidos.length > 0) {
    throw new Error("Ya están registrados en CONSOLIDADO, por eso no se guardó nada: " + repetidos.map(p => p.Etiqueta).join(", ") + ".");
  }
  // Revisión de cartera (por si bloquearon al cliente con el asistente abierto). Lanza error si hay OC no autorizadas.
  const retenerPorCartera = validarCarteraAlGuardar_(pedidos, () => configCli.SOLICITANTE, p => p.OC);

  const kam = obtenerInfoKamPorSolicitante_(configCli.SOLICITANTE) || { nombre: "SIN KAM", iniciales: "MC", correo: "" };
  const prefijo = kam.iniciales + "-" + String(new Date().getFullYear()).slice(-2);
  let consecutivo = falabella_maxConsecutivo_(sh, prefijo);
  const lineasPorPedido = falabella_lineasPorPedido_(paquete);

  const filas = [];
  const registradosAhora = [];
  const idPorPedido = {};
  pedidos.forEach(p => {
    const lineas = lineasPorPedido[p.Pedido_ID] || [];
    const unidades = lineas.reduce((s, l) => s + l.cantidad, 0);
    if (unidades === 0) return;
    const valor = lineas.reduce((s, l) => s + (l.material ? l.cantidad * l.precio : 0), 0);
    consecutivo++;
    const id = prefijo + String(consecutivo).padStart(4, "0");
    idPorPedido[p.Pedido_ID] = id;
    registradosAhora.push(p);
    const fechaEnt = paquete.fechasEntregas && paquete.fechasEntregas[p.Pedido_ID] ? paquete.fechasEntregas[p.Pedido_ID].fecha : "";
    filas.push([id, p.OC, configCli.SOLICITANTE, configCli.NOMBRE_CLIENTE, p.Fecha_Pedido, p.Id_Destino, p.Destinatario, p.Ciudad,
      falabella_isoADdMmYyyy_(fechaEnt), unidades, valor]); // Solo A:K, como los demás clientes
  });
  if (filas.length === 0) throw new Error("No hay posiciones válidas para registrar.");

  const csv = construirCsvSap_(registradosAhora.map(p => ({
    sap: configCli.SAP,
    solicitante: configCli.SOLICITANTE,
    destinatario: p.Id_Destino,
    numPedidoCliente: p.OC,
    fechaEntrega: paquete.fechasEntregas && paquete.fechasEntregas[p.Pedido_ID] ? paquete.fechasEntregas[p.Pedido_ID].fecha : "",
    lineas: lineasPorPedido[p.Pedido_ID].map(l => ({ material: l.material, cantidad: l.cantidad }))
  })));

  const ids = registradosAhora.map(p => idPorPedido[p.Pedido_ID]);
  const nombreCsv = nombreArchivoSap_(ids.length === 1 ? `Pedido_${ids[0]}.csv` : `Pedido_${ids[0]}_a_${ids[ids.length - 1]}.csv`);
  let archivoCsv;
  try {
    archivoCsv = DriveApp.getFolderById(CONFIG.FOLDER_CSV_ID).createFile(nombreCsv, csv, MimeType.PLAIN_TEXT);
  } catch (e) {
    throw new Error("No se pudo guardar el CSV en Drive (no se registró nada en CONSOLIDADO): " + e.message);
  }
  let primera;
  try {
    primera = sh.getLastRow() + 1;
    sh.getRange(primera, 1, filas.length, filas[0].length).setValues(filas);
    SpreadsheetApp.flush();
  } catch (e) {
    try { archivoCsv.setTrashed(true); } catch (ignore) {}
    throw new Error("Fallo al escribir en CONSOLIDADO; el CSV se envió a la papelera: " + e.message);
  }

  // Trazabilidad (W:Z). En Cutis la fecha de la OC es la del nombre del archivo.
  const cacheTraza = {};
  const avisoTraza = escribirTrazabilidad_(sh, primera, registradosAhora.map(p => trazabilidadFila_(p.Fecha_Pedido, p.Archivo_Id, cacheTraza)));

  // El Excel de Cutis trae varios puntos: si el cliente está bloqueado por cartera (solo se tomaron OC
  // autorizadas), el archivo se queda en la carpeta para las demás.
  const avisos = retenerPorCartera
    ? ["los Excel se quedan en la carpeta porque el cliente está bloqueado por cartera (solo se tomaron OC autorizadas)"]
    : falabella_moverArchivos_(registradosAhora, idPorPedido, configCli);
  if (avisoTraza) avisos.push(avisoTraza);
  if (paquete.notificarKAM !== false) {
    try {
      cutis_enviarCorreoKam_(registradosAhora, lineasPorPedido, idPorPedido, kam, configCli);
    } catch (e) {
      console.error("Error enviando correo a la KAM de Cutis: " + e.message);
      avisos.push("no se pudo enviar el correo a la KAM (" + e.message + ")");
    }
  }

  return {
    success: true,
    mensaje: `Se registraron ${filas.length} pedidos de Cutis (${ids[0]}${ids.length > 1 ? " a " + ids[ids.length - 1] : ""}).` +
      (avisos.length > 0 ? " AVISO: " + avisos.join("; ") : ""),
    csvData: Utilities.base64Encode(csv, Utilities.Charset.UTF_8).replace(/[\r\n]/g, ""),
    fileName: nombreCsv
  };
}

/**
 * Correo a la KAM con el formato del de CEN (Bella Piel): un bloque por pedido (punto de venta) con su estado
 * (Completada / Contiene Back Orders / EANs No Cruzados), la alerta de EAN no cruzados, el detalle por producto
 * y el valor OK y en back order. Si el envío pasa de CUTIS_MAX_PRODUCTOS_DETALLE_CORREO posiciones en total,
 * cada bloque muestra solo su resumen (como Falabella), porque Gmail limita el tamaño del correo; el detalle
 * queda en el CSV. La cabecera de cada bloque es una tabla: Gmail no respeta display:flex y el estado tapaba la OC.
 */
function cutis_enviarCorreoKam_(pedidos, lineasPorPedido, idPorPedido, kam, configCli) {
  if (!kam.correo) throw new Error("La KAM de Cutis no tiene correo en Asignacion_KAM.");
  const pesos = n => "$" + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  const totalPosiciones = pedidos.reduce((n, p) => n + (lineasPorPedido[p.Pedido_ID] || []).length, 0);
  const resumenSolo = totalPosiciones > CUTIS_MAX_PRODUCTOS_DETALLE_CORREO;
  const etiqueta = (fondo, color, borde, texto) => `<span style="background-color: ${fondo}; color: ${color}; border: 1px solid ${borde}; padding: 3px 10px; border-radius: 9999px; font-size: 11px; font-weight: bold; white-space: nowrap;">${texto}</span>`;
  const okBadge = '<span style="background-color: #D1FAE5; color: #059669; padding: 2px 8px; border-radius: 9999px; font-size: 10px; font-weight: bold; white-space: nowrap;">✅ OK</span>';
  const boBadge = '<span style="background-color: #FEF3C7; color: #D97706; padding: 2px 8px; border-radius: 9999px; font-size: 10px; font-weight: bold; white-space: nowrap;">⚠️ Back Order</span>';

  let totalOk = 0, totalBo = 0, totalUd = 0;
  let bloques = "";
  pedidos.forEach(p => {
    const lineas = lineasPorPedido[p.Pedido_ID] || [];
    const noCruzadas = lineas.filter(l => !l.material);
    const validas = lineas.filter(l => l.material);
    const ok = validas.filter(l => !l.backOrder).reduce((s, l) => s + l.cantidad * l.precio, 0);
    const bo = validas.filter(l => l.backOrder).reduce((s, l) => s + l.cantidad * l.precio, 0);
    const unidades = lineas.reduce((s, l) => s + l.cantidad, 0);
    totalOk += ok; totalBo += bo; totalUd += unidades;

    const estado = noCruzadas.length > 0 ? etiqueta("#FEE2E2", "#B91C1C", "#FCA5A5", "🚨 EANs No Cruzados")
      : validas.some(l => l.backOrder) ? etiqueta("#FEF3C7", "#D97706", "#FCD34D", "⚠️ Contiene Back Orders")
      : etiqueta("#D1FAE5", "#059669", "#6EE7B7", "✅ Completada");

    const alerta = noCruzadas.length === 0 ? "" :
      `<div style="background-color: #FEF2F2; border: 1px solid #F87171; border-radius: 8px; padding: 10px 12px; margin-bottom: 10px; font-size: 11px; color: #7F1D1D;">
        <div style="font-weight: bold; color: #991B1B; margin-bottom: 4px;">⚠️ EAN no cruzado: no está en la hoja Productos (va sin material al CSV)</div>
        ${(resumenSolo ? noCruzadas.slice(0, 10) : noCruzadas).map(l => `<div style="padding: 2px 0;"><strong>${l.descripcion}</strong> <span style="font-family: monospace;">(EAN: ${l.ean})</span> · <strong>${l.cantidad} ud.</strong></div>`).join("")}
        ${resumenSolo && noCruzadas.length > 10 ? `<div style="padding: 2px 0;">… y ${noCruzadas.length - 10} más (ver el asistente o el CSV).</div>` : ""}
      </div>`;

    const detalle = resumenSolo
      ? `<div style="padding: 6px 0; font-size: 12px; color: #4B5563;">${validas.length} posiciones (${validas.filter(l => l.backOrder).length} con back order), ${unidades} unidades en total. El detalle por posición está en el CSV guardado en Drive.</div>`
      : validas.map(l => `
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-bottom: 1px dashed #F3F4F6; font-size: 12px;"><tr>
          <td style="padding: 8px 8px 8px 0;"><strong style="color: #111827;">${l.descripcion}</strong><br>
            <span style="color: #6B7280; font-family: monospace; font-size: 11px;">EAN: ${l.ean} | Material SAP: <b>${l.material}</b> | ${l.cantidad} ud. | Subtotal: <b>${pesos(l.cantidad * l.precio)}</b></span></td>
          <td style="text-align: right; vertical-align: middle; width: 1%;">${l.backOrder ? boBadge : okBadge}</td>
        </tr></table>`).join("");

    let valores = `Valor Estimado Facturar (OK): ${pesos(ok)}${bo > 0 ? " | Valor en Back Order: " + pesos(bo) : ""}`;
    if (noCruzadas.length > 0) {
      valores += `<br><span style="color: #B91C1C; font-size: 11px;"><strong>Alerta Comercial:</strong> Hay ${noCruzadas.length} ítem(s) con EAN no cruzado.</span>`;
    }

    bloques += `
      <div style="background-color: #FAFAFA; border: 1px solid #F3F4F6; border-radius: 8px; padding: 15px; margin-bottom: 15px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-bottom: 1px solid #E5E7EB; margin-bottom: 10px;"><tr>
          <td style="padding-bottom: 8px; font-size: 14px; color: #111827;"><strong>OC: ${p.OC}</strong> · ${p.CO} ${p.Punto_Nombre}<br>
            <span style="font-size: 11px; color: #6B7280;">Consecutivo ${idPorPedido[p.Pedido_ID]} · ${unidades} ud.</span></td>
          <td style="padding-bottom: 8px; text-align: right; vertical-align: top;">${estado}</td>
        </tr></table>
        ${alerta}
        ${detalle}
        <div style="text-align: right; font-size: 13px; font-weight: bold; margin-top: 10px; color: #111827;">${valores}</div>
      </div>`;
  });

  const html = `
    <div style="font-family: 'Inter', sans-serif; color: #2B2830; max-width: 640px; margin: 0 auto; padding: 20px; border: 1px solid #E5E7EB; border-radius: 12px;">
      <div style="text-align: center; border-bottom: 2px solid #00A3E0; padding-bottom: 15px; margin-bottom: 20px;">
        <h1 style="color: #2B2830; font-size: 24px; margin: 0; font-weight: 900; letter-spacing: 2px;">ISDIN</h1>
        <p style="color: #0083B8; font-size: 11px; font-weight: 700; margin: 5px 0 0; text-transform: uppercase; letter-spacing: 1px;">Notificación Automática de Órdenes B2B - Cutis (Cross docking)</p>
      </div>
      <p style="font-size: 14px; line-height: 1.6; color: #4B5563;">Estimado/a <strong>${kam.nombre}</strong>,</p>
      <p style="font-size: 14px; line-height: 1.6; color: #4B5563;">Te informamos que se registraron ${pedidos.length} pedidos de <strong>${configCli.NOMBRE_CLIENTE}</strong>, uno por punto de venta: ${totalUd} unidades, valor estimado a facturar (OK) <strong>${pesos(totalOk)}</strong>${totalBo > 0 ? " y en back order " + pesos(totalBo) : ""}.</p>
      <h2 style="font-size: 16px; font-weight: 700; border-bottom: 1px solid #F3F4F6; padding-bottom: 8px; margin-top: 25px; color: #2B2830;">Detalle de Facturación por Orden de Compra</h2>
      <div style="margin-top: 15px;">${bloques}</div>
      <p style="font-size: 13px; color: #9CA3AF; margin-top: 25px; border-top: 1px solid #F3F4F6; padding-top: 15px; text-align: center;">Este es un correo automático generado por el Order Hub de ISDIN Colombia. Por favor no responder a este mensaje.</p>
    </div>`;

  enviarCorreoKam_({
    to: kam.correo,
    subject: `📦 Resumen Pedidos CUTIS - ${Utilities.formatDate(new Date(), "GMT-5", "dd/MM/yyyy")}`,
    htmlBody: html
  });
}
