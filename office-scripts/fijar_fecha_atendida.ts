/**
 * DATOS FICTICIOS — Office Script de muestra para Excel en la Web.
 *
 * Propósito:
 * Botón operativo sobre la hoja «Gestion Masiva» que fija la fecha actual
 * en la columna «Fecha atendida» únicamente en las filas cuyo «Estado» es
 * «Completada» y cuya «Fecha atendida» aún está vacía.
 *
 * Al escribir un valor fijo (número de serie de fecha de Excel) en lugar de
 * una fórmula =TODAY(), la fecha queda congelada para trazabilidad histórica.
 *
 * Nota de diseño:
 * Las columnas «Estado» y «Fecha atendida» se ubican por el título del
 * encabezado en la fila 2, no por posición fija de letra de columna.
 */

function main(workbook: ExcelScript.Workbook): void {
  const NOMBRE_HOJA = "Gestion Masiva";
  const FILA_ENCABEZADOS = 1; // Índice base 0 -> fila 2 en Excel

  const hoja = workbook.getWorksheet(NOMBRE_HOJA);
  if (!hoja) {
    console.log(`No se encontró la hoja "${NOMBRE_HOJA}".`);
    return;
  }

  const rangoUsado = hoja.getUsedRange();
  if (!rangoUsado) {
    console.log("La hoja está vacía; no hay filas por revisar.");
    return;
  }

  const valores = rangoUsado.getValues();
  const filaBase = rangoUsado.getRowIndex();
  const colBase = rangoUsado.getColumnIndex();

  // Posición relativa de la fila de encabezados dentro del rango usado
  const idxEncabezado = FILA_ENCABEZADOS - filaBase;
  if (idxEncabezado < 0 || idxEncabezado >= valores.length) {
    console.log("No se encontró la fila de encabezados (fila 2).");
    return;
  }

  // Buscar columnas por su título exacto para tolerar reordenamientos
  const encabezados = valores[idxEncabezado].map((celda) =>
    String(celda ?? "").trim().toLowerCase()
  );

  const colEstado = encabezados.indexOf("estado");
  const colFechaAtendida = encabezados.indexOf("fecha atendida");

  if (colEstado === -1 || colFechaAtendida === -1) {
    console.log(
      'Faltan encabezados requeridos ("Estado" y/o "Fecha atendida") en la fila 2.'
    );
    return;
  }

  // Número de serie de Excel para la fecha de hoy (sin hora)
  const fechaSerialHoy = convertirFechaASerialExcel(new Date());

  let filasActualizadas = 0;

  // Recorrer únicamente las filas de datos debajo de los encabezados
  for (let i = idxEncabezado + 1; i < valores.length; i++) {
    const estadoTexto = String(valores[i][colEstado] ?? "")
      .trim()
      .toLowerCase();
    const fechaActual = valores[i][colFechaAtendida];
    const fechaVacia =
      fechaActual === null ||
      fechaActual === undefined ||
      String(fechaActual).trim() === "";

    if (estadoTexto === "completada" && fechaVacia) {
      const celdaDestino = hoja.getCell(filaBase + i, colBase + colFechaAtendida);
      celdaDestino.setValue(fechaSerialHoy);
      celdaDestino.setNumberFormatLocal("yyyy-mm-dd");
      filasActualizadas++;
    }
  }

  console.log(
    `Proceso terminado: ${filasActualizadas} fila(s) marcada(s) con fecha atendida fija.`
  );
}

/**
 * Convierte una fecha JavaScript local (año, mes, día) al número de serie
 * de fecha de Excel (sistema 1900, incluyendo el ajuste histórico del 29-feb-1900).
 */
function convertirFechaASerialExcel(fecha: Date): number {
  const utcSoloFecha = Date.UTC(
    fecha.getFullYear(),
    fecha.getMonth(),
    fecha.getDate()
  );
  const epocaExcelUtc = Date.UTC(1899, 11, 30);
  return Math.round((utcSoloFecha - epocaExcelUtc) / 86400000);
}
