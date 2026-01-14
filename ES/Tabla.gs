// Generador de tabla visual tipo mapa de calor para riesgos en Google Sheets
// Crea una representación en celdas con color y ajuste automático de tamaño

function generarTablaDeRiesgosVisual() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Tabla Visual") || SpreadsheetApp.getActiveSpreadsheet().insertSheet("Tabla Visual");
  hoja.clear();

  const nivelesProb = ["Baja", "Media", "Alta", "Muy Alta"];
  const nivelesImpacto = ["Crítico", "Alto", "Medio"];

  // Nuevo mapeo de colores según riesgo (Probabilidad + Impacto)
  const colores = {
    2: "#ffffff",
    3: "#ffe5e5",
    4: "#f4cccc",
    5: "#e06666",
    6: "#cc0000",
    7: "#990000",
    8: "#660000"
  };

  // Encabezados horizontales (Probabilidad)
  hoja.getRange(1, 2, 1, nivelesProb.length).setValues([nivelesProb]);
  hoja.getRange(1, 1).setValue("Impacto →");
  hoja.getRange(1, 2, 1, nivelesProb.length).setFontWeight("bold").setHorizontalAlignment("center");

  // Encabezados verticales (Impacto)
  for (let i = 0; i < nivelesImpacto.length; i++) {
    hoja.getRange(i + 2, 1).setValue(nivelesImpacto[i]);
    hoja.getRange(i + 2, 1).setFontWeight("bold").setHorizontalAlignment("center");
  }

  // Recoger datos desde hoja fija "Datos"
  const hojaDatos = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Datos");
  const datos = hojaDatos.getDataRange().getValues();

  const mapa = {};
  for (let i = 1; i < datos.length; i++) {
    const [riesgo, probStr, impStr] = datos[i];
    const col = nivelesProb.indexOf(probStr);
    const row = nivelesImpacto.indexOf(impStr);
    if (col === -1 || row === -1) continue;
    const key = `${row},${col}`;
    if (!mapa[key]) mapa[key] = [];
    mapa[key].push(riesgo);
  }

  // Rellenar tabla visual
  for (let r = 0; r < nivelesImpacto.length; r++) {
    const visualRow = nivelesImpacto.length - r - 1;
    for (let c = 0; c < nivelesProb.length; c++) {
      const key = `${visualRow},${c}`;
      const celda = hoja.getRange(visualRow + 2, c + 2);
      const riesgos = mapa[key] ? mapa[key].join("\n") : "";
      const valorRiesgo = r + c + 2;
      celda.setValue(riesgos);
      celda.setBackground(colores[valorRiesgo] || "#dddddd");
      celda.setWrap(true).setVerticalAlignment("middle").setHorizontalAlignment("center");
      celda.setFontSize(10);
    }
  }

  // Ajustar tamaños
  hoja.setColumnWidths(2, nivelesProb.length, 130);
  hoja.setRowHeights(2, nivelesImpacto.length, 80);
}
