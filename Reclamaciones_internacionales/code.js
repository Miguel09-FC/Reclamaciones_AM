// =====================================================================
// GESTIÓN DE RECLAMACIONES — Script en dos fases
// =====================================================================
// FLUJO DE TRABAJO:
//   1. Menú → "📊 Generar hojas Excel" → crea archivos en Drive y permisos.
//      Revisa las hojas y la pestaña "Cola Envío".
//   2. Menú → "📧 Enviar correos pendientes" → envía solo filas con "Enviado" en blanco.
//
// REGLAS DE EXCLUSIÓN:
//   · Pestaña "Lista No Enviar"      → Clientes que NO aparecen en ninguna hoja Excel.
//   · Pestaña "Lista AM No Enviar"   → AMs que NO generan hoja ni entran en Cola Envío.
//
// CONDICIÓN DE ENVÍO:
//   · Solo se envía un correo si la columna "Enviado" en "Cola Envío" está COMPLETAMENTE vacía.
//   · Si tiene cualquier valor (timestamp, texto, lo que sea) → NO se envía.
//
// SEPARACIÓN POR PAÍS:
//   · Si un AM tiene facturas de varios países, se genera UN ARCHIVO por cada país.
//   · Nombre del archivo: "<amRaw> - <PAIS> - <fecha>"
//   · Cada archivo usa los CCs del país correspondiente (tabla DATA).
//   · En "Cola Envío" cada combinación AM+País tiene su propia fila.
//
// TRIGGER AUTOMÁTICO (solo generación de hojas, Lunes 16:30):
//   Menú → "⚙️ Configurar trigger automático HOJAS (Lunes 16:30)"
//   Los correos se envían manualmente tras revisar.
//
// ⚠️ Zona horaria del proyecto: Europe/Madrid
// =====================================================================
const NUM_COLS = 8;
const LIMITE_EMAILS = 90;
const FOLDER_ID = "TU_FOLDER_ID_DE_GOOGLE_DRIVE";
const HOJA_COLA_ENVIO = "Cola Envío";
const HOJA_AM_NO_ENVIAR = "Lista AM No Enviar";
const ESTADO_PENDIENTE = "Pendiente envío";
const ESTADO_ENVIADO = "Enviado";
const ESTADO_ERROR = "Error envío";
const ESTADO_REEMPLAZADO = "Reemplazado";
const ESTADO_OMITIDO = "Omitido";

// Índices de columnas en "Cola Envío" (base 0)
const COL_FECHA_LOTE = 0;
const COL_AM = 1;
const COL_NOMBRE_AM = 2;
const COL_ARCHIVO = 3;
const COL_FILE_ID = 4;
const COL_URL = 5;
const COL_CC = 6;
const COL_PAIS = 7;
const COL_ESTADO = 8;
const COL_DETALLE = 9;
const COL_TS_CREACION = 10;
const COL_TS_ENVIO = 11;

// Firma HTML genérica — sustituir por la firma real al desplegar en producción
const FIRMA_HTML = `
<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#333;">
  <p style="margin:0 0 4px 0;font-weight:bold;">Departamento de Tesorería</p>
  <p style="margin:0;color:#666;">Grupo Empresarial</p>
</div>`;

// =====================================================================
// 0. HELPERS
// =====================================================================
function safeAlert(mensaje) {
  try {
    SpreadsheetApp.getUi().alert(mensaje);
  } catch (e) {
    console.log("ALERTA (ejecución automática): " + mensaje);
  }
}

function obtenerFechaStr() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
}

function formatearNombreAM(am) {
  const amRaw = am.split("@")[0];
  const amName = amRaw
    .split(/[.\-_]/)
    .map(function(w) { return w.charAt(0).toUpperCase() + w.slice(1).toLowerCase(); })
    .join(" ");
  return { amRaw: amRaw, amName: amName };
}

/**
 * Comprueba si una celda leída con getValues() está realmente vacía.
 * Cubre strings vacíos, null, undefined y objetos Date inválidos que
 * Google Sheets puede devolver en columnas con formato de fecha/hora.
 */
function celdaVacia(valor) {
  if (valor === null || valor === undefined) return true;
  if (valor === "" || valor === 0) return true;
  if (valor instanceof Date) {
    return isNaN(valor.getTime()) || valor.getFullYear() < 1900;
  }
  return String(valor).trim() === "";
}

/**
 * Normaliza el valor de una celda de fecha a string "dd-MM-yyyy".
 * Necesario porque Google Sheets puede auto-convertir strings de fecha a Date.
 */
function normalizarFechaLote(valor) {
  if (!valor) return "";
  if (valor instanceof Date) {
    if (isNaN(valor.getTime()) || valor.getFullYear() < 1900) return "";
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), "dd-MM-yyyy");
  }
  return String(valor).trim();
}

/**
 * Separa correos en celdas que usan coma, punto y coma o saltos de línea.
 * Valida el formato y elimina duplicados.
 */
function parsearListaCorreos(texto) {
  if (texto === null || texto === undefined || texto === "") return [];
  const partes = texto.toString().split(/[,;\n\r]+/);
  const correos = [];
  const visto = {};
  const regexEmail = /^[^\s@]+@[^\s@]+\.[^\s@]+$/i;
  partes.forEach(function(p) {
    const email = p.trim();
    if (!email) return;
    const clave = email.toLowerCase();
    if (!regexEmail.test(email)) return;
    if (visto[clave]) return;
    visto[clave] = true;
    correos.push(email);
  });
  return correos;
}

/**
 * Carga AMs excluidos desde "Lista AM No Enviar" (columna A).
 */
function cargarAMExcluidos(sheet) {
  const excluidos = new Set();
  if (!sheet) return excluidos;
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const celda = data[i][0];
    if (!celda || celda.toString().trim() === "") continue;
    parsearListaCorreos(celda).forEach(function(email) {
      const norm = email.toLowerCase();
      excluidos.add(norm);
      excluidos.add(norm.split("@")[0]);
    });
    celda.toString().split(/[,;\n\r]+/).forEach(function(parte) {
      const texto = parte.trim().toLowerCase();
      if (!texto || texto.indexOf("@") >= 0) return;
      excluidos.add(texto);
    });
  }
  return excluidos;
}

function amEstaExcluido(am, amExcluidos) {
  if (!am || !amExcluidos || amExcluidos.size === 0) return false;
  const norm = am.toString().trim().toLowerCase();
  if (amExcluidos.has(norm)) return true;
  return amExcluidos.has(norm.split("@")[0]);
}

function cacheCarpetasAM(mainFolder) {
  const map = {};
  const it = mainFolder.getFolders();
  while (it.hasNext()) {
    const f = it.next();
    map[f.getName()] = f;
  }
  return map;
}

function compartirSinNotificacion(fileId, email, rol, token) {
  const authToken = token || ScriptApp.getOAuthToken();
  const url = "https://www.googleapis.com/drive/v3/files/" + fileId + "/permissions?sendNotificationEmail=false";
  const response = UrlFetchApp.fetch(url, {
    method: "post",
    headers: {
      "Authorization": "Bearer " + authToken,
      "Content-Type": "application/json"
    },
    payload: JSON.stringify({ type: "user", role: rol, emailAddress: email }),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() >= 400) {
    throw new Error("Error API Drive: " + response.getContentText());
  }
}

function asegurarHojaColaEnvio(ss) {
  let sheet = ss.getSheetByName(HOJA_COLA_ENVIO);
  if (!sheet) {
    sheet = ss.insertSheet(HOJA_COLA_ENVIO);
    sheet.getRange(1, 1, 1, 12).setValues([[
      "Fecha lote", "AM", "Nombre AM", "Archivo", "File ID", "URL",
      "CC", "País", "Estado", "Detalle", "Creado", "Enviado"
    ]]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, 12).setFontWeight("bold").setBackground("#d9ead3");
  }
  return sheet;
}

/**
 * Carga datos de reclamaciones agrupados por (AM, PAIS).
 *
 * CAMBIO PRINCIPAL: en lugar de agrupar solo por AM, ahora se agrupa
 * por la clave compuesta AM + PAIS. Esto permite generar un archivo
 * independiente por cada país que tenga facturas pendientes un AM.
 *
 * Estructura devuelta:
 *   ctx.amPaisData = {
 *     "<am>|<pais>": {
 *       am: "email@dominio.com",
 *       pais: "ITALY",
 *       clientes: { ... }   (igual que antes)
 *     },
 *     ...
 *   }
 */
function cargarDatosReclamaciones() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetExtracto = ss.getSheetByName("Extracto 2");
  const sheetData = ss.getSheetByName("DATA");
  const sheetNoEnviar = ss.getSheetByName("Lista No Enviar");

  if (!sheetExtracto || !sheetData || !sheetNoEnviar) {
    safeAlert("Falta la pestaña 'Extracto 2', 'DATA' o 'Lista No Enviar'. Revisa los nombres.");
    return null;
  }

  // CC por país desde DATA (columnas D-I, índices 3-8)
  const dataCC = sheetData.getDataRange().getValues();
  const ccPorPais = {};
  for (let i = 1; i < dataCC.length; i++) {
    const pais = dataCC[i][1];
    if (!pais) continue;
    const correosCC = [];
    const vistoCC = {};
    for (let j = 3; j <= 8; j++) {
      if (dataCC[i][j] && dataCC[i][j].toString().trim() !== "") {
        parsearListaCorreos(dataCC[i][j]).forEach(function(email) {
          const clave = email.toLowerCase();
          if (!vistoCC[clave]) {
            vistoCC[clave] = true;
            correosCC.push(email);
          }
        });
      }
    }
    // Puede haber varias CompanyCode para el mismo país → combinar sin duplicados
    if (!ccPorPais[pais]) {
      ccPorPais[pais] = { set: new Set(), lista: [] };
    }
    correosCC.forEach(function(email) {
      const clave = email.toLowerCase();
      if (!ccPorPais[pais].set.has(clave)) {
        ccPorPais[pais].set.add(clave);
        ccPorPais[pais].lista.push(email);
      }
    });
  }
  // Convertir a strings finales
  const ccPorPaisStr = {};
  for (const p in ccPorPais) {
    ccPorPaisStr[p] = ccPorPais[p].lista.join(",");
  }

  // Clientes excluidos desde "Lista No Enviar" (columna A)
  const dataNoEnviar = sheetNoEnviar.getDataRange().getValues();
  const clientesExcluidos = new Set();
  for (let i = 1; i < dataNoEnviar.length; i++) {
    if (dataNoEnviar[i][0]) {
      clientesExcluidos.add(dataNoEnviar[i][0].toString().trim().toUpperCase());
    }
  }

  // AMs excluidos desde "Lista AM No Enviar" (opcional)
  const sheetAmNoEnviar = ss.getSheetByName(HOJA_AM_NO_ENVIAR);
  const amExcluidos = cargarAMExcluidos(sheetAmNoEnviar);

  const data = sheetExtracto.getDataRange().getValues();
  const headers = data[0];
  const getColIndex = function(name) { return headers.indexOf(name); };

  const idxCustomer    = getColIndex("CustomerName");
  const idxDocRef      = getColIndex("DocumentReferenceID");
  const idxNetDue      = getColIndex("NetDueDate");
  const idxAmount      = getColIndex("AmountTransCurrency");
  const idxCurrency    = getColIndex("TransactionCurrency");
  const idxDaysArr     = getColIndex("DaysinArrears");
  const idxProject     = getColIndex("YY1_Project_JEI");
  const idxProjectName = getColIndex("YY1_ProjectName_JEI");
  const idxAM          = getColIndex("AM");
  const idxPais        = getColIndex("PAIS");
  const idxCondicion   = getColIndex("CONDICION FECHA");
  const idxExcluir     = getColIndex("EXCLUIR");

  if (idxCustomer === -1 || idxCondicion === -1 || idxAM === -1) {
    safeAlert("Error: No se encontró 'CustomerName', 'CONDICION FECHA' o 'AM'. Verifica los encabezados.");
    return null;
  }
  if (idxExcluir === -1) {
    safeAlert("Error: No se encontró la columna 'EXCLUIR'. Verifica que el encabezado exista en 'Extracto 2'.");
    return null;
  }

  // ─── CAMBIO: clave de agrupación = AM + "|" + PAIS ──────────────────
  const amPaisData = {};
  const tz = Session.getScriptTimeZone();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const am       = row[idxAM];
    const pais     = row[idxPais];
    const condicion = row[idxCondicion];
    const customer = row[idxCustomer];

    if (!am || am.toString().trim() === "" || am.toString().trim().startsWith("#")) continue;
    if (amEstaExcluido(am, amExcluidos)) continue;
    if (!pais || pais.toString().trim() === "" || pais.toString().trim().startsWith("#")) continue;
    if (condicion !== "Enviar") continue;

    const excluir = row[idxExcluir];
    if (!excluir || excluir.toString().trim().toUpperCase() !== "INCLUIR") continue;
    if (customer && clientesExcluidos.has(customer.toString().trim().toUpperCase())) continue;

    let netDue = row[idxNetDue];
    if (netDue instanceof Date) {
      netDue = Utilities.formatDate(netDue, tz, "dd/MM/yyyy");
    }

    let amount = parseFloat(String(row[idxAmount]).replace(",", "."));
    if (isNaN(amount)) amount = 0;

    // Clave compuesta AM + PAIS
    const clave = am + "|" + pais;

    if (!amPaisData[clave]) {
      amPaisData[clave] = { am: am, pais: pais, clientes: {} };
    }

    if (!amPaisData[clave].clientes[customer]) {
      amPaisData[clave].clientes[customer] = {};
    }
    if (!amPaisData[clave].clientes[customer][row[idxCurrency]]) {
      amPaisData[clave].clientes[customer][row[idxCurrency]] = { invoices: [], totalAmount: 0 };
    }

    const group = amPaisData[clave].clientes[customer][row[idxCurrency]];
    group.invoices.push({
      docRef: row[idxDocRef],
      netDue: netDue,
      amount: amount,
      daysArr: row[idxDaysArr],
      project: row[idxProject],
      projectName: row[idxProjectName]
    });
    group.totalAmount += amount;
  }

  return { ss: ss, ccPorPais: ccPorPaisStr, amPaisData: amPaisData, fechaStr: obtenerFechaStr() };
}

function construirFilasInformeAM(clientes) {
  const outputData = [];
  const filasCabecera = [];
  const filasTotales = [];
  let numFilaActual = 1;
  let hayDatosValidos = false;

  for (const customer in clientes) {
    for (const currency in clientes[customer]) {
      const group = clientes[customer][currency];
      if (group.totalAmount <= 0) continue;
      hayDatosValidos = true;

      outputData.push(["Client", "Invoice (Doc Ref)", "Due date", "Import", "Currency", "Project", "Project name", "Overdue days"]);
      filasCabecera.push(numFilaActual);
      numFilaActual++;

      group.invoices.sort(function(a, b) {
        const dA = parseFloat(String(a.daysArr).replace(",", ".")) || 0;
        const dB = parseFloat(String(b.daysArr).replace(",", ".")) || 0;
        return dB - dA;
      });

      group.invoices.forEach(function(inv) {
        outputData.push([customer, inv.docRef, inv.netDue, inv.amount, currency, inv.project, inv.projectName, inv.daysArr]);
        numFilaActual++;
      });

      outputData.push(["TOTAL " + customer, "", "", group.totalAmount, currency, "", "", ""]);
      filasTotales.push(numFilaActual);
      numFilaActual++;

      outputData.push(["", "", "", "", "", "", "", ""]);
      numFilaActual++;
    }
  }

  return { outputData: outputData, filasCabecera: filasCabecera, filasTotales: filasTotales, hayDatosValidos: hayDatosValidos };
}

function aplicarFormatoHojaInforme(newSheet, filasCabecera, filasTotales) {
  filasCabecera.forEach(function(fila) {
    newSheet.getRange(fila, 1, 1, NUM_COLS).setFontWeight("bold").setBackground("#d9ead3");
  });
  filasTotales.forEach(function(fila) {
    newSheet.getRange(fila, 1, 1, NUM_COLS).setFontWeight("bold").setBackground("#fff2cc");
    newSheet.getRange(fila, 4).setNumberFormat("#,##0.00");
  });
  newSheet.autoResizeColumns(1, NUM_COLS);
}

function asignarPermisosArchivo(fileId, am, listaCC, oauthToken, logProceso) {
  try {
    compartirSinNotificacion(fileId, am, "writer", oauthToken);
  } catch (e) {
    logProceso.push("⚠️ " + am + " — No se pudo dar acceso de editor: " + e.message);
  }
  parsearListaCorreos(listaCC).forEach(function(c) {
    try {
      compartirSinNotificacion(fileId, c, "reader", oauthToken);
    } catch (e) {
      logProceso.push("⚠️ " + am + " — No se pudo dar acceso de viewer a " + c + ": " + e.message);
    }
  });
}

/**
 * Registra o actualiza una fila en Cola Envío.
 * La clave de unicidad ahora incluye el país para evitar colisiones
 * entre distintos archivos del mismo AM.
 */
function registrarEnColaEnvio(sheetCola, registro) {
  const datos = sheetCola.getDataRange().getValues();
  let filaPendiente = -1;

  for (let i = 1; i < datos.length; i++) {
    const fechaLoteNorm = normalizarFechaLote(datos[i][COL_FECHA_LOTE]);
    if (
      fechaLoteNorm === registro.fechaStr &&
      datos[i][COL_AM] === registro.am &&
      datos[i][COL_PAIS] === registro.pais &&       // ← incluye país en la clave
      datos[i][COL_ESTADO] === ESTADO_PENDIENTE
    ) {
      filaPendiente = i + 1;
      break;
    }
  }

  const filaValores = [
    registro.fechaStr,
    registro.am,
    registro.amName,
    registro.fileName,
    registro.fileId,
    registro.fileUrl,
    registro.listaCC,
    registro.pais,
    registro.estado,
    registro.detalle,
    registro.tsCreacion,
    registro.tsEnvio || ""
  ];

  if (filaPendiente > 0) {
    sheetCola.getRange(filaPendiente, 1, 1, 12).setValues([filaValores]);
    return;
  }
  sheetCola.appendRow(filaValores);
}

function construirCuerpoCorreo(amName, fileUrl, fileName) {
  return "Dear " + amName + ",<br><br>\n" +
    "    This is an internal notification to inform you of your clients' debit status. <br></br>\n" +
    "    It is at your discretion whether to contact the client. If not, please inform us of the current debt situation (payment date, existing agreements, etc.).<br></br>\n" +
    "    <br></br><a href=\"" + fileUrl + "\">" + fileName + "</a><br><br>\n" +
    "    If a client on this list is not assigned to you, please let us know and inform us who the assigned person is so our database can be updated.<br></br><br></br>\n" +
    "    <b>Important: If you are going to do a customer request, please note that this report only includes outstanding invoices in the report.</b> " +
    "Unidentified payments or those not assigned to an invoice are not included, <b>so the customer's actual debt may be lower.</b><br></br><br>\n" +
    "    <b>Please review the information</b> and proceed accordingly.<br></br><br>\n" +
    "    Best regards,<br><br>\n" +
    FIRMA_HTML;
}

// =====================================================================
// 1. MENÚ
// =====================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Gestión de Reclamaciones")
    .addItem("📊 Generar hojas Excel (revisar antes de enviar)", "generarHojasExcel")
    .addItem("📧 Enviar correos pendientes", "enviarCorreosPendientes")
    .addSeparator()
    .addItem("▶️ Generar hojas Y enviar correos (todo en uno)", "generarArchivosYEnviarCorreos")
    .addSeparator()
    .addItem("⚙️ Configurar trigger automático HOJAS (Lunes 16:30)", "configurarEnvioSemanal")
    .addItem("🗑️ Eliminar triggers automáticos", "eliminarTriggers")
    .addToUi();
}

// =====================================================================
// 2. TRIGGERS
// =====================================================================
const TRIGGERS_GESTION = [
  "generarHojasExcel",
  "generarArchivosYEnviarCorreos",
  "enviarCorreosPendientes"
];

function configurarEnvioSemanal() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let t of triggers) {
    if (TRIGGERS_GESTION.indexOf(t.getHandlerFunction()) >= 0) {
      safeAlert(
        "⚠️ Ya existe un trigger automático instalado.\n" +
        "Usa '🗑️ Eliminar triggers automáticos' primero si quieres reinstalarlo."
      );
      return;
    }
  }
  ScriptApp.newTrigger("generarHojasExcel")
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(16)
    .nearMinute(30)
    .inTimezone("Europe/Madrid")
    .create();
  safeAlert(
    "✅ Trigger instalado: generación de hojas cada lunes a las 16:30 (Madrid).\n\n" +
    "Los correos NO se envían solos. Tras revisar, usa:\n" +
    "📧 Enviar correos pendientes"
  );
}

function eliminarTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let eliminados = 0;
  triggers.forEach(function(t) {
    if (TRIGGERS_GESTION.indexOf(t.getHandlerFunction()) >= 0) {
      ScriptApp.deleteTrigger(t);
      eliminados++;
    }
  });
  if (eliminados > 0) {
    safeAlert("🗑️ Se eliminaron " + eliminados + " trigger(s).");
  } else {
    safeAlert("ℹ️ No se encontró ningún trigger automático instalado.");
  }
}

// =====================================================================
// 3. FASE 1 — SOLO CREACIÓN DE HOJAS EXCEL
// =====================================================================
function generarHojasExcel(silencioso) {
  const ctx = cargarDatosReclamaciones();
  if (!ctx) return { hojasCreadas: 0, error: true };

  const logProceso = [];
  let hojasCreadas = 0;
  let mainFolder;

  try {
    mainFolder = DriveApp.getFolderById(FOLDER_ID);
  } catch (e) {
    safeAlert("Error: No se puede acceder a la carpeta principal de Drive. Verifica FOLDER_ID.");
    return { hojasCreadas: 0, error: true };
  }

  const oauthToken = ScriptApp.getOAuthToken();
  const cacheCarpetas = cacheCarpetasAM(mainFolder);
  const sheetCola = asegurarHojaColaEnvio(ctx.ss);
  const tsAhora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");

  const amExcluidos = cargarAMExcluidos(ctx.ss.getSheetByName(HOJA_AM_NO_ENVIAR));

  // ─── CAMBIO: iterar sobre claves AM|PAIS en lugar de solo AM ────────
  for (const clave in ctx.amPaisData) {
    const entrada = ctx.amPaisData[clave];
    const am   = entrada.am;
    const pais = entrada.pais;

    if (amEstaExcluido(am, amExcluidos)) {
      logProceso.push("⏭️ " + am + " [" + pais + "] — Omitido (AM en " + HOJA_AM_NO_ENVIAR + ")");
      continue;
    }

    const nombres = formatearNombreAM(am);

    // Nombre de archivo incluye el país: "amRaw - PAIS - dd-MM-yyyy"
    const fileName = nombres.amRaw + " - " + pais + " - " + ctx.fechaStr;

    // CC según el país del archivo (no del AM)
    const listaCC = ctx.ccPorPais[pais] || "";

    const informe = construirFilasInformeAM(entrada.clientes);

    if (!informe.hayDatosValidos) {
      logProceso.push("⏭️ " + am + " [" + pais + "] — Omitido (sin facturas válidas con importe > 0)");
      continue;
    }

    // Carpeta del AM (sin cambios; los distintos países van dentro de la misma carpeta)
    let amFolder;
    if (cacheCarpetas[nombres.amRaw]) {
      amFolder = cacheCarpetas[nombres.amRaw];
    } else {
      amFolder = mainFolder.createFolder(nombres.amRaw);
      amFolder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
      cacheCarpetas[nombres.amRaw] = amFolder;
    }

    let newSpreadsheet;
    try {
      newSpreadsheet = SpreadsheetApp.create(fileName);
    } catch (e) {
      logProceso.push("❌ " + am + " [" + pais + "] — Error al crear archivo: " + e.message);
      registrarEnColaEnvio(sheetCola, {
        fechaStr: ctx.fechaStr, am: am, amName: nombres.amName,
        fileName: fileName, fileId: "", fileUrl: "", listaCC: listaCC,
        pais: pais, estado: ESTADO_ERROR,
        detalle: "Error al crear: " + e.message, tsCreacion: tsAhora, tsEnvio: ""
      });
      continue;
    }

    const newSheet = newSpreadsheet.getActiveSheet();
    newSheet.getRange(1, 1, informe.outputData.length, NUM_COLS).setValues(informe.outputData);
    aplicarFormatoHojaInforme(newSheet, informe.filasCabecera, informe.filasTotales);

    const fileId = newSpreadsheet.getId();
    DriveApp.getFileById(fileId).moveTo(amFolder);
    asignarPermisosArchivo(fileId, am, listaCC, oauthToken, logProceso);

    const fileUrl = newSpreadsheet.getUrl();
    hojasCreadas++;

    registrarEnColaEnvio(sheetCola, {
      fechaStr: ctx.fechaStr, am: am, amName: nombres.amName,
      fileName: fileName, fileId: fileId, fileUrl: fileUrl, listaCC: listaCC,
      pais: pais, estado: ESTADO_PENDIENTE,
      detalle: "Listo para revisión y envío", tsCreacion: tsAhora, tsEnvio: ""
    });

    logProceso.push("📄 " + am + " [" + pais + "] — Hoja creada: \"" + fileName + "\"");
  }

  console.log("===== LOG GENERACIÓN HOJAS =====\n" + logProceso.join("\n"));

  if (!silencioso) {
    safeAlert(
      "✅ Generación completada.\n" +
      "📄 Hojas creadas: " + hojasCreadas + "\n\n" +
      "Revisa los archivos en Drive y la pestaña \"" + HOJA_COLA_ENVIO + "\".\n" +
      "Cuando estés listo, ejecuta:\n" +
      "📧 Enviar correos pendientes"
    );
  }

  return { hojasCreadas: hojasCreadas, error: false };
}

// =====================================================================
// 4. FASE 2 — SOLO ENVÍO DE CORREOS
// =====================================================================
function enviarCorreosPendientes(silencioso) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetCola = ss.getSheetByName(HOJA_COLA_ENVIO);

  if (!sheetCola) {
    if (!silencioso) {
      safeAlert(
        "No existe la pestaña \"" + HOJA_COLA_ENVIO + "\".\n\n" +
        "Ejecuta primero: 📊 Generar hojas Excel"
      );
    }
    return { emailsEnviados: 0, pendientesEncontrados: 0, error: true };
  }

  const datos = sheetCola.getDataRange().getValues();
  if (datos.length <= 1) {
    if (!silencioso) safeAlert("No hay registros en \"" + HOJA_COLA_ENVIO + "\".");
    return { emailsEnviados: 0, pendientesEncontrados: 0, error: true };
  }

  const logProceso = [];
  let emailsEnviados = 0;
  let pendientesEncontrados = 0;

  const tsEnvio     = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss");
  const fechaAsunto = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd-MM-yyyy");
  const amExcluidos = cargarAMExcluidos(ss.getSheetByName(HOJA_AM_NO_ENVIAR));

  for (let i = 1; i < datos.length; i++) {
    if (datos[i][COL_ESTADO] !== ESTADO_PENDIENTE) continue;
    if (!celdaVacia(datos[i][COL_TS_ENVIO])) continue;

    pendientesEncontrados++;
    const filaSheet = i + 1;
    const am   = datos[i][COL_AM];
    const pais = datos[i][COL_PAIS];

    if (amEstaExcluido(am, amExcluidos)) {
      sheetCola.getRange(filaSheet, COL_ESTADO + 1).setValue(ESTADO_OMITIDO);
      sheetCola.getRange(filaSheet, COL_DETALLE + 1).setValue("AM en " + HOJA_AM_NO_ENVIAR);
      logProceso.push("⏭️ " + am + " [" + pais + "] — Omitido (AM excluido, no se envía correo)");
      continue;
    }

    if (emailsEnviados >= LIMITE_EMAILS) {
      const msg = "⚠️ Límite de " + LIMITE_EMAILS + " correos alcanzado. Reejecutar para el resto.";
      safeAlert(msg);
      logProceso.push(msg);
      break;
    }

    const amName   = datos[i][COL_NOMBRE_AM];
    const fileName = datos[i][COL_ARCHIVO];
    const fileId   = datos[i][COL_FILE_ID];
    let   fileUrl  = datos[i][COL_URL];
    const listaCC  = datos[i][COL_CC] || "";

    if (!fileId) {
      sheetCola.getRange(filaSheet, COL_ESTADO + 1).setValue(ESTADO_ERROR);
      sheetCola.getRange(filaSheet, COL_DETALLE + 1).setValue("Sin File ID — no se puede enviar");
      logProceso.push("❌ " + am + " [" + pais + "] — Sin archivo asociado en Drive");
      continue;
    }

    try {
      const file = DriveApp.getFileById(fileId);
      fileUrl = file.getUrl();
      sheetCola.getRange(filaSheet, COL_URL + 1).setValue(fileUrl);
    } catch (e) {
      sheetCola.getRange(filaSheet, COL_ESTADO + 1).setValue(ESTADO_ERROR);
      sheetCola.getRange(filaSheet, COL_DETALLE + 1).setValue("Archivo no encontrado: " + e.message);
      logProceso.push("❌ " + am + " [" + pais + "] — Archivo no encontrado en Drive");
      continue;
    }

    // El asunto incluye el país para que el AM identifique fácilmente de qué país es
    const asuntoCorreo = "Invoices overdue - " + amName + " - " + pais + " - " + fechaAsunto;
    const cuerpoCorreo = construirCuerpoCorreo(amName, fileUrl, fileName);
    const opcionesEmail = { htmlBody: cuerpoCorreo };
    const correosCC = parsearListaCorreos(listaCC);
    if (correosCC.length) opcionesEmail.cc = correosCC.join(",");

    try {
      MailApp.sendEmail(am, asuntoCorreo, "Please view this email in an HTML-supported client.", opcionesEmail);
      emailsEnviados++;
      sheetCola.getRange(filaSheet, COL_ESTADO + 1).setValue(ESTADO_ENVIADO);
      sheetCola.getRange(filaSheet, COL_DETALLE + 1).setValue("Correo enviado correctamente");
      sheetCola.getRange(filaSheet, COL_TS_ENVIO + 1).setValue(tsEnvio);
      logProceso.push("✅ " + am + " [" + pais + "] — Correo enviado (" + emailsEnviados + "/" + LIMITE_EMAILS + ")");
    } catch (e) {
      sheetCola.getRange(filaSheet, COL_ESTADO + 1).setValue(ESTADO_ERROR);
      sheetCola.getRange(filaSheet, COL_DETALLE + 1).setValue("Error al enviar: " + e.message);
      logProceso.push("❌ " + am + " [" + pais + "] — Error al enviar correo: " + e.message);
    }
  }

  console.log("===== LOG ENVÍO CORREOS =====\n" + logProceso.join("\n"));

  if (!silencioso) {
    if (pendientesEncontrados === 0) {
      safeAlert(
        "ℹ️ No hay correos pendientes de envío.\n\n" +
        "Posibles causas:\n" +
        "· No hay filas con estado \"" + ESTADO_PENDIENTE + "\" y columna \"Enviado\" vacía.\n" +
        "· Ejecuta primero: 📊 Generar hojas Excel\n" +
        "· O revisa la pestaña \"" + HOJA_COLA_ENVIO + "\"."
      );
    } else {
      safeAlert(
        "✅ Envío de correos completado.\n" +
        "📧 Correos enviados: " + emailsEnviados + " de " + pendientesEncontrados + " pendientes.\n\n" +
        "Revisa Apps Script → Registros y la pestaña \"" + HOJA_COLA_ENVIO + "\"."
      );
    }
  }

  return { emailsEnviados: emailsEnviados, pendientesEncontrados: pendientesEncontrados, error: false };
}

// =====================================================================
// 5. COMPATIBILIDAD — TODO EN UNO (genera hojas Y envía en el mismo paso)
// =====================================================================
function generarArchivosYEnviarCorreos() {
  const gen = generarHojasExcel(true);
  if (gen.error) return;
  const env = enviarCorreosPendientes(true);
  safeAlert(
    "✅ Proceso completado (generación + envío).\n" +
    "📄 Hojas creadas: " + gen.hojasCreadas + "\n" +
    "📧 Correos enviados: " + env.emailsEnviados + "\n\n" +
    "Revisa Apps Script → Registros para ver el detalle completo."
  );
}