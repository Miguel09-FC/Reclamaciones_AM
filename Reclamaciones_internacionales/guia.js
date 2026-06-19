// =====================================================================
// GUÍA DE USUARIO
// Sistema de Reclamaciones en 2 fases (Generar hojas → Revisar → Enviar correos)
// Colores de la guía: Acento (#F50057), AzulTextos (#1A237E), Blanco
// =====================================================================

function generarGuiaDeUso() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nombrePestana = "📖 Guía de Uso";

  let sheet = ss.getSheetByName(nombrePestana);
  if (sheet) {
    ss.deleteSheet(sheet);
  }
  sheet = ss.insertSheet(nombrePestana, 0);
  sheet.setHiddenGridlines(true);

  const COLOR_ACENTO = "#F50057";
  const ROSA_SUAVE = "#FCE4EC";
  const AZUL_TEXTO = "#1A237E";
  const BLANCO = "#FFFFFF";
  const GRIS_BORDE = "#EEEEEE";

  sheet.setColumnWidth(1, 40);
  sheet.setColumnWidth(2, 230);
  sheet.setColumnWidth(3, 650);
  sheet.setColumnWidth(4, 40);

  let r = 2;

  sheet.getRange(r, 2, 1, 2).merge()
    .setValue("SISTEMA DE AUTOMATIZACIÓN DE RECLAMACIONES INTERNACIONALES")
    .setBackground(COLOR_ACENTO)
    .setFontColor(BLANCO)
    .setFontSize(16)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(r, 50);
  r++;

  sheet.getRange(r, 2, 1, 2).merge()
    .setValue("Sistema en 2 fases: primero generas y revisas las hojas; después envías los correos.")
    .setBackground(ROSA_SUAVE)
    .setFontColor(AZUL_TEXTO)
    .setFontSize(10)
    .setHorizontalAlignment("center")
    .setWrap(true);
  sheet.setRowHeight(r, 28);
  r += 2;

  r = crearCabeceraSeccion(sheet, r, "💡 1. FLUJO DE TRABAJO (recomendado)", ROSA_SUAVE, AZUL_TEXTO);

  r = crearFilaPasos(sheet, r, "1️⃣", "GENERAR HOJAS", "Menú → «📊 Generar hojas Excel». Lee Extracto 2, crea un Excel por Account Manager en Drive, asigna permisos silenciosos y registra cada envío pendiente en «Cola Envío».", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "👀", "REVISAR", "Abre los archivos en Drive y comprueba datos, totales y clientes. Corrige el Extracto 2 si hace falta y vuelve a generar (actualiza la fila pendiente del mismo AM).", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "2️⃣", "ENVIAR CORREOS", "Menú → «📧 Enviar correos pendientes». Solo envía filas con estado «Pendiente envío» en Cola Envío. Máximo 90 correos por ejecución.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r++;

  r = crearCabeceraSeccion(sheet, r, "🧠 2. QUÉ HACE EL SISTEMA POR DENTRO", ROSA_SUAVE, AZUL_TEXTO);

  r = crearFilaPasos(sheet, r, "📤", "ENTRADA", "Lee «Extracto 2» con facturas en mora.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "🔍", "FILTROS", "Solo filas con CONDICION FECHA = «Enviar», EXCLUIR = «INCLUIR», sin errores #N/A, cliente no en Lista No Enviar, total por grupo > 0.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "📁", "DRIVE", "Carpeta privada por AM (nombre = parte del correo antes de @). Si el AM es nuevo, se crea la carpeta automáticamente con los mismos permisos que el resto.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "📊", "EXCEL", "Hoja por AM, facturas ordenadas por días de retraso (mayor arriba), totales en amarillo.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "🔐", "PERMISOS", "AM = editor; CC del país (DATA) = lector. Sin notificación de Google Drive.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaPasos(sheet, r, "📧", "CORREO", "Asunto y cuerpo en inglés con enlace al archivo y firma de correo. CC según país.", COLOR_ACENTO, AZUL_TEXTO, GRIS_BORDE);
  r++;

  r = crearCabeceraSeccion(sheet, r, "📊 3. MAPA DEL DOCUMENTO: cada pestaña", ROSA_SUAVE, AZUL_TEXTO);

  r = crearFilaTarjeta(sheet, r, "Extracto 2", "Base principal.\n\n• CONDICION FECHA = «Enviar»\n• EXCLUIR = «INCLUIR»\n• AM y PAIS obligatorios\n• Un AM nuevo aparece aquí como cualquier otro: no hay alta manual en el script.", AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaTarjeta(sheet, r, "DATA", "CC por país.\n\nColumna B = país. Columnas «Destinatario 2» a «Destinatario 7» = correos en copia al enviar.", AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaTarjeta(sheet, r, "Lista No Enviar", "Lista negra.\n\nClientes en columna A se ignoran siempre.", AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaTarjeta(sheet, r, "Cola Envío", "Panel de control del envío (se crea sola).\n\n• «Pendiente envío» = listo para correo tras revisar\n• «Enviado» = ya se mandó\n• «Omitido» / «Error…» = revisar columna Detalle", AZUL_TEXTO, GRIS_BORDE);
  r = crearFilaTarjeta(sheet, r, "📖 Guía de Uso", "Este documento. Regenera con el menú «📖 Generar / actualizar guía de uso».", AZUL_TEXTO, GRIS_BORDE);
  r++;

  r = crearCabeceraSeccion(sheet, r, "⚙️ 4. MENÚ «Gestión de Reclamaciones»", ROSA_SUAVE, AZUL_TEXTO);

  r = crearFilaMenu(sheet, r, "📊 Generar hojas Excel", "Paso 1 — Producción", "Crea archivos y permisos. No envía correos.", COLOR_ACENTO, AZUL_TEXTO);
  r = crearFilaMenu(sheet, r, "📧 Enviar correos pendientes", "Paso 2 — Tras revisar", "Envía solo lo pendiente en Cola Envío.", COLOR_ACENTO, AZUL_TEXTO);
  r = crearFilaMenu(sheet, r, "▶️ Generar hojas Y enviar…", "Todo en uno", "Genera y envía seguido (sin pausa de revisión).", COLOR_ACENTO, AZUL_TEXTO);
  r = crearFilaMenu(sheet, r, "⚙️ Configurar trigger… HOJAS", "Automático lunes 16:30", "Solo genera hojas. Los correos se lanzan manualmente.", COLOR_ACENTO, AZUL_TEXTO);
  r = crearFilaMenu(sheet, r, "🗑️ Eliminar triggers", "Desactivar", "Quita la programación automática.", COLOR_ACENTO, AZUL_TEXTO);
  r = crearFilaMenu(sheet, r, "📖 Generar guía de uso", "Documentación", "Recrea esta pestaña con la ayuda actualizada.", COLOR_ACENTO, AZUL_TEXTO);
  r++;

  r = crearCabeceraSeccion(sheet, r, "👤 5. ACCOUNT MANAGER NUEVO", ROSA_SUAVE, AZUL_TEXTO);
  sheet.getRange(r, 2, 1, 2).merge()
    .setValue(
      "\nSi un AM nuevo tiene filas válidas en Extracto 2:\n" +
      "✅ Se crea su carpeta en Drive (si no existía).\n" +
      "✅ Se genera su Excel del día con el mismo formato.\n" +
      "✅ Recibe permiso de editor; los CC de su país, de lector.\n" +
      "✅ Aparece en Cola Envío como «Pendiente envío» hasta que ejecutéis el paso 2.\n\n" +
      "No hace falta configurar nada extra en Apps Script."
    )
    .setFontColor(AZUL_TEXTO)
    .setWrap(true)
    .setVerticalAlignment("top");
  sheet.setRowHeight(r, 120);
  r += 2;

  r = crearCabeceraSeccion(sheet, r, "🛡️ 6. REGLAS DE SEGURIDAD", ROSA_SUAVE, AZUL_TEXTO);
  sheet.getRange(r, 2, 1, 2).merge()
    .setValue(
      "\n✅ Totales ≤ 0 no generan bloque de cliente.\n" +
      "✅ Facturas ordenadas por antigüedad (más días arriba).\n" +
      "✅ Permisos Drive sin email de notificación de Google.\n" +
      "✅ Límite de 90 correos por ejecución del paso 2 (reejecutar si hay más).\n" +
      "✅ Zona horaria del proyecto Apps Script: Europe/Madrid."
    )
    .setFontColor(AZUL_TEXTO)
    .setWrap(true)
    .setVerticalAlignment("top");
  sheet.setRowHeight(r, 95);

  sheet.getRange(sheet.getMaxRows(), 1, 1, sheet.getMaxColumns()).setBackground(BLANCO);

  SpreadsheetApp.getUi().alert("✅ Guía de uso actualizada en la pestaña «📖 Guía de Uso».");
}


// =====================================================================
// FUNCIONES HELPER DE DISEÑO
// =====================================================================

function crearCabeceraSeccion(sheet, r, titulo, fondo, colorTexto) {
  sheet.getRange(r, 2, 1, 2).merge()
    .setValue("   " + titulo)
    .setBackground(fondo)
    .setFontColor(colorTexto)
    .setFontSize(12)
    .setFontWeight("bold")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(r, 35);
  return r + 1;
}

function crearFilaPasos(sheet, r, emoji, tituloPaso, descripcionPaso, colorRosa, colorAzul, colorBorde) {
  sheet.getRange(r, 1).setValue(emoji).setFontSize(20).setHorizontalAlignment("center").setVerticalAlignment("middle");
  sheet.getRange(r, 2).setValue("   " + tituloPaso).setFontColor(colorRosa).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(r, 3).setValue(descripcionPaso).setFontColor(colorAzul).setWrap(true).setVerticalAlignment("middle");
  sheet.getRange(r, 2, 1, 2).setBorder(null, null, true, null, null, null, colorBorde, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(r, 45);
  return r + 1;
}

function crearFilaTarjeta(sheet, r, nombrePestana, descripcion, colorAzul, colorBorde) {
  sheet.getRange(r, 2).setValue("   " + nombrePestana).setFontColor(colorAzul).setFontWeight("bold").setVerticalAlignment("middle");
  sheet.getRange(r, 3).setValue(descripcion).setFontColor(colorAzul).setWrap(true).setVerticalAlignment("middle");
  sheet.getRange(r, 2, 1, 2).setBorder(null, null, true, null, null, null, colorBorde, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setRowHeight(r, 70);
  return r + 1;
}

function crearFilaMenu(sheet, r, botonMenu, subTitulo, descripcion, colorRosa, colorAzul) {
  sheet.getRange(r, 2).setValue(botonMenu + "   ").setFontColor(colorRosa).setFontWeight("bold").setHorizontalAlignment("right").setVerticalAlignment("middle");
  sheet.getRange(r, 3).setValue(" " + subTitulo + " — " + descripcion).setFontColor(colorAzul).setWrap(true).setVerticalAlignment("middle");
  sheet.setRowHeight(r, 50);
  return r + 1;
}