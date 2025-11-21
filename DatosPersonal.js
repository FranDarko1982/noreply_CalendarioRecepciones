function importarFiltradoXLSX() {
  // CONFIGURACIÓN
  const CARPETA_ID = "1mKLZ3Xvp0Nes05i7PayOLccGGTVa8dPc";
  const HOJA_XLSX = "Consolidado";
  const COLUMNA_FILTRO = 5; // E (5)
  const VALOR_FILTRO = "España";
  const COLUMNAS_A_COPIAR = [2, 6]; // B (2), F (6)
  const DESTINO_ID = "1g3K7lGBzD-KfAg8xpyW0RtbkfSYd-sAwcGo-zXSIDC0";
  const HOJA_DESTINO = "Personal";
  
  // 1. Buscar el archivo XLSX más reciente
  const folder = DriveApp.getFolderById(CARPETA_ID);
  const files = folder.getFilesByType(MimeType.MICROSOFT_EXCEL);
  let ultimoArchivo = null;
  let ultimaFecha = 0;
  while (files.hasNext()) {
    let file = files.next();
    if (file.getLastUpdated().getTime() > ultimaFecha) {
      ultimoArchivo = file;
      ultimaFecha = file.getLastUpdated().getTime();
    }
  }
  if (!ultimoArchivo) {
    throw new Error("No se encontró ningún archivo .xlsx en la carpeta.");
  }
  
  // 2. Convertir el XLSX a Google Sheets usando Drive API v3
  const blob = ultimoArchivo.getBlob();
  const resource = {
    name: ultimoArchivo.getName(),
    mimeType: MimeType.GOOGLE_SHEETS,
    parents: [CARPETA_ID]
  };
  const convertedFile = Drive.Files.create(resource, blob, {convert: true});
  const tempSheet = SpreadsheetApp.openById(convertedFile.id);
  const hojaOrigen = tempSheet.getSheetByName(HOJA_XLSX);
  if (!hojaOrigen) throw new Error("No se encontró la hoja 'Consolidado' en el archivo XLSX.");
  const datos = hojaOrigen.getDataRange().getValues();
  
  // 3. Filtrar por la columna E = "España"
  const cabecera = datos[0];
  const datosFiltrados = datos.filter((fila, i) =>
    i !== 0 && fila[COLUMNA_FILTRO - 1] && fila[COLUMNA_FILTRO - 1].toString().trim() === VALOR_FILTRO
  );
  
  // 4. Extraer columnas B y F
  const resultado = [COLUMNAS_A_COPIAR.map(i => cabecera[i-1])];
  datosFiltrados.forEach(fila => {
    resultado.push(COLUMNAS_A_COPIAR.map(i => fila[i-1]));
  });
  
  // 5. Escribir en la hoja destino y borrar contenido previo
  const ssDestino = SpreadsheetApp.openById(DESTINO_ID);
  const hojaDestino = ssDestino.getSheetByName(HOJA_DESTINO);
  hojaDestino.clearContents();
  hojaDestino.getRange(1, 1, resultado.length, resultado[0].length).setValues(resultado);

  // 6. Limpieza: borrar el archivo convertido temporal
  DriveApp.getFileById(convertedFile.id).setTrashed(true);
  
  Logger.log("¡Importación completada, picha!");
}
