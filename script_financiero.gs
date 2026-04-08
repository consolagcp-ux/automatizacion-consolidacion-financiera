/**
 * PROYECTO: Automatización Consolidación Financiera
 * ENTIDAD: Unidad de Servicios Penitenciarios y Carcelarios USPEC
 * OBJETIVO: Unificar datos de las dependencias en el tablero principal.
 */

/**
 * CONFIGURACIÓN DE ENTORNO
 * IDs de carpetas de Google Drive para la gestión de archivos.
 * Nota: Reemplazar con los IDs reales antes de ejecutar.
 */
const ID_CARPETA_GENERAL = "ID_CARPETA_RAIZ_REEMPLAZAR";
const ID_CARPETA_HISTORICO = "ID_CARPETA_HISTORICO_REEMPLAZAR";
const ID_CARPETA_BANDEJA = "ID_CARPETA_BANDEJA_REEMPLAZAR";
const ID_CARPETA_ARCHIVOS = "ID_CARPETA_ARCHIVOS_REEMPLAZAR";
const ID_CARPETA_EXCEL_PROCESADOS = "ID_CARPETA_EXCEL_REEMPLAZAR";

/**
 * Crea el menú personalizado en la interfaz de usuario de la hoja de cálculo.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('ACTUALIZAR INFORMACIÓN')
    .addItem('📥 Procesar Bandeja (xlsx → Sheets)', 'procesarBandejaYConvertir')
    .addSeparator()
    .addItem('1. Traer PAC', 'consolidarPAC')
    .addSeparator()
    .addItem('2. Traer VIGENCIA PAGOS', 'sincronizarVigenciaPagos')
    .addSeparator()
    .addItem('3. Consolidar Información', 'consolidarInformeVigencia')
    .addSeparator()
    .addToUi();
}

/**
 * Automatiza la conversión de archivos Excel (.xlsx) a Google Sheets.
 * Gestiona la limpieza de versiones previas de "CEN PAGOS" y organiza archivos por mes.
 */
function procesarBandejaYConvertir() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var carpetaRaiz = DriveApp.getFolderById(ID_CARPETA_GENERAL);
  var carpetaBandeja = DriveApp.getFolderById(ID_CARPETA_BANDEJA);
  var carpetaDestinoSheets = DriveApp.getFolderById(ID_CARPETA_ARCHIVOS);
  var carpetaExcelProcesados = DriveApp.getFolderById(ID_CARPETA_EXCEL_PROCESADOS);

  // Indexar archivos existentes para evitar duplicados
  var archivosExistentes = [];
  var filesInDest = carpetaDestinoSheets.getFiles();
  while (filesInDest.hasNext()) archivosExistentes.push(filesInDest.next().getName());

  // Filtrar solo archivos de tipo hoja de cálculo en la bandeja
  var iter = carpetaBandeja.getFiles();
  var archivosExcel = [];
  while (iter.hasNext()) {
    var f = iter.next();
    if (f.getName().indexOf('~$') === 0) continue; // Ignorar temporales de Excel
    var mime = f.getMimeType();
    if (mime.indexOf('spreadsheet') > -1 || mime.indexOf('excel') > -1) archivosExcel.push(f);
  }

  if (archivosExcel.length === 0) {
    ui.alert('⚠️ Bandeja vacía', 'No hay archivos Excel nuevos.', ui.ButtonSet.OK);
    return;
  }

  ss.toast('Procesando bandeja...', '📥');
  var resumen = [], errores = [];

  archivosExcel.forEach(function (archivoXlsx) {
    var nombreOriginal = archivoXlsx.getName();
    var tempId = null;

    try {
      var esGoogleSheet = (archivoXlsx.getMimeType() === MimeType.GOOGLE_SHEETS);

      // Convertir archivo a formato nativo si es necesario (Usa Drive API v2)
      if (esGoogleSheet) {
        tempId = archivoXlsx.getId();
      } else {
        var convertido = Drive.Files.insert(
          { title: '__temp_conv__', mimeType: 'application/vnd.google-apps.spreadsheet' },
          archivoXlsx.getBlob()
        );
        tempId = convertido.id;
      }

      // Reintentos para manejar latencia de Google en la apertura del archivo
      var ssTemp = null;
      var intentos = 0;
      while (intentos < 3 && ssTemp === null) {
        try { ssTemp = SpreadsheetApp.openById(tempId); }
        catch (e) { intentos++; Utilities.sleep(1500); }
      }
      if (!ssTemp) throw new Error("Error de latencia en Google Sheets.");

      var hoja1 = ssTemp.getSheets()[0];
      var tipoEspecial = detectarNombreEspecial(hoja1, archivoXlsx);

      // Lógica específica para CEN PAGOS: Sobrescribe el archivo central en raíz
      if (tipoEspecial === "CEN PAGOS") {
        var todosLosArchivosRaiz = carpetaRaiz.getFiles();
        while (todosLosArchivosRaiz.hasNext()) {
          var fRaiz = todosLosArchivosRaiz.next();
          if (fRaiz.getName().toUpperCase().indexOf("CEN PAGOS") > -1) {
            try { Drive.Files.remove(fRaiz.getId()); } catch (e) { }
          }
        }

        if(!esGoogleSheet) archivoXlsx.setTrashed(true);
        DriveApp.getFileById(tempId).setName("CEN PAGOS").moveTo(carpetaRaiz);
        resumen.push('🔄 CEN PAGOS (Sustituido en Raíz)');
      } 
      // Lógica para archivos de PAC y Nómina: Renombrado y archivado mensual
      else {
        var mesReferencia = "";
        var nuevoNombreSheet = "";

        if (tipoEspecial === "NOMINA") {
          mesReferencia = hoja1.getRange('A3').getValue().toString();
          nuevoNombreSheet = obtenerMesNumero(mesReferencia) + "_NOMINA";
        } else {
          var valorC4 = hoja1.getRange('C4').getValue().toString().trim();
          var valorC5 = hoja1.getRange('C5').getValue().toString().trim();
          mesReferencia = valorC5;
          var nombreBase = extraerNombreDesdeC4(valorC4);
          if (nombreBase) nuevoNombreSheet = obtenerMesNumero(mesReferencia) + "_" + nombreBase;
        }

        if (!nuevoNombreSheet) throw new Error("Identificación fallida.");

        var numMes = obtenerMesNumero(mesReferencia);
        var nombreMes = calcularMesEnLetras(mesReferencia);
        var carpetaMesExcel = obtenerOCrearCarpetaMes(ID_CARPETA_EXCEL_PROCESADOS, numMes, nombreMes);
        archivoXlsx.moveTo(carpetaMesExcel);

        if (archivosExistentes.indexOf(nuevoNombreSheet) > -1) {
          try { Drive.Files.remove(tempId); } catch (e) { }
          resumen.push('⏭️ ' + nuevoNombreSheet + ' (Duplicado)');
        } else {
          DriveApp.getFileById(tempId).setName(nuevoNombreSheet).moveTo(carpetaDestinoSheets);
          resumen.push('✅ ' + nuevoNombreSheet + ' (Procesado)');
        }
      }
    } catch (e) {
      if (tempId) try { Drive.Files.remove(tempId); } catch (err) { }
      errores.push('❌ ' + nombreOriginal + ': ' + e.message);
    }
  });

  ui.alert('Proceso finalizado', resumen.concat(errores).join('\n'), ui.ButtonSet.OK);
}

/**
 * Consolida los datos de todos los archivos de la carpeta de extracción en "PacMensual".
 */
function consolidarPAC(silencioso) {
  silencioso = silencioso || false;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaDestino = ss.getSheetByName("PacMensual");
  if (!hojaDestino) hojaDestino = ss.insertSheet("PacMensual");

  var carpetaArchivos = DriveApp.getFolderById(ID_CARPETA_ARCHIVOS);
  var iterArchivos = carpetaArchivos.getFiles();
  var archivos = [];

  while (iterArchivos.hasNext()) {
    var archivo = iterArchivos.next();
    if (archivo.getMimeType() === MimeType.GOOGLE_SHEETS) archivos.push(archivo);
  }

  // Prevenir borrado de datos si no hay archivos nuevos que consolidar
  if (archivos.length === 0) {
    if (!silencioso) {
      SpreadsheetApp.getUi().alert('📋 Carpeta vacía', 'No hay archivos para procesar.', SpreadsheetApp.getUi().ButtonSet.OK);
    }
    return;
  }

  var titulos = [["NO. RP", "TIPO CUENTA", "OBJETO DEL GASTO", "No. CONTRATO", "NOMBRE BENEFICIARIO", "OBSERVACIONES", "No. FACTURA", "PERIODO A PAGAR", "VALOR A SOLICITAR", "DEPENDENCIA", "MES", "MES A COBRAR"]];
  hojaDestino.clearContents();
  hojaDestino.getRange(1, 1, 1, 12).setValues(titulos).setFontWeight("bold");

  if (!silencioso) ss.toast("Consolidando datos...", "🔄");
  var totalFilas = 0;

  archivos.forEach(function (archivo) {
    try {
      var ssOrigen = SpreadsheetApp.openById(archivo.getId());
      var hoja = ssOrigen.getSheets()[0];
      var nombreArchivo = archivo.getName();
      var datosFinales = [];

      // Diferenciación de mapeo según tipo de archivo
      if (nombreArchivo.indexOf("NOMINA") > -1) {
        var valorA3 = hoja.getRange("A3").getValue();
        var mesDetectado = calcularMesEnLetras(valorA3);
        datosFinales = extraerDatosNomina(hoja, mesDetectado);
      } else {
        var dependencia = hoja.getRange("C4").getValue().toString().trim();
        var mes = hoja.getRange("C5").getValue().toString().trim();
        var datosExtraidos = extraerDatosNuevoFormato(hoja, dependencia, mes);
        datosFinales = datosExtraidos.map(function (fila) {
          fila[11] = calcularMesEnLetras(fila[7]);
          return fila;
        });
      }

      if (datosFinales.length > 0) {
        hojaDestino.getRange(hojaDestino.getLastRow() + 1, 1, datosFinales.length, 12).setValues(datosFinales);
        totalFilas += datosFinales.length;
      }
    } catch (e) {
      console.error("Error en " + archivo.getName() + ": " + e.message);
    }
  });

  if (hojaDestino.getLastRow() > 1) {
    hojaDestino.getRange(2, 9, hojaDestino.getLastRow() - 1, 1).setNumberFormat("$ #,##0.00");
  }
  if (!silencioso) ss.toast("✅ Proceso completado.", "PAC");
}

/**
 * Extrae datos de tablas variables basándose en la ubicación de la celda "no. rp".
 */
function extraerDatosNuevoFormato(hoja, dependenciaRaw, mes) {
  var partesDep = dependenciaRaw.split("_");
  var dependencia = (partesDep.
