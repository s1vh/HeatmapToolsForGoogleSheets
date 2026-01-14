// Generador de mapa de calor de riesgos como gráfico SVG escalable
// Compatible con Google Sheets + Google Apps Script

function generarMapaDeRiesgos() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const datos = hoja.getDataRange().getValues();

  const nivelesProb = { "Baja": 1, "Media": 2, "Alta": 3, "Muy Alta": 4 };
  const nivelesImpacto = { "Medio": 1, "Alto": 2, "Crítico": 3 };

  const riesgos = {};
  let colSet = new Set();
  let maxTextWidth = 0;
  let maxItemsPerCell = 1;

  for (let i = 1; i < datos.length; i++) {
    let [riesgo, probStr, impStr] = datos[i];

    // Normalización de entrada
    probStr = (probStr || '').toString().trim().toLowerCase();
    impStr = (impStr || '').toString().trim().toLowerCase();

    // Normalización a formato esperado
    const mapaProb = { "baja": "Baja", "media": "Media", "alta": "Alta", "muy alta": "Muy Alta" };
    const mapaImp = { "medio": "Medio", "alto": "Alto", "crítico": "Crítico" };

    probStr = mapaProb[probStr];
    impStr = mapaImp[impStr];
    const x = nivelesProb[probStr];
    const y = nivelesImpacto[impStr];
    if (!x || !y) continue;

    const key = `${x},${y}`;
    if (!riesgos[key]) riesgos[key] = [];
    riesgos[key].push(riesgo);
    colSet.add(x);
    maxTextWidth = Math.max(maxTextWidth, riesgo.length);
    maxItemsPerCell = Math.max(maxItemsPerCell, riesgos[key].length);
  }

  const columnasVisibles = [...colSet].sort((a, b) => a - b);
  const cellWidth = Math.max(140, maxTextWidth * 7);
  const cellHeight = Math.max(80, 20 + maxItemsPerCell * 18);
  const offsetX = 30; // desplazamiento a la derecha para evitar solape con eje vertical
  const margin = 60;
  const svgWidth = cellWidth * columnasVisibles.length + margin * 2 + 40 + offsetX;
  const svgHeight = cellHeight * 3 + margin * 2 + 30;

  let svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${svgWidth}" height="${svgHeight}" font-family='Arial'>`;

  for (let y = 1; y <= 3; y++) {
    columnasVisibles.forEach((x, xi) => {
      const riesgoTotal = x + y;
      let color = "#ffffff";
      if (riesgoTotal <= 4) color = "#ffffff";
      else if (riesgoTotal === 5) color = "#ffe5e5";
      else if (riesgoTotal === 6) color = "#f4cccc";
      else if (riesgoTotal === 7) color = "#e06666";
      else if (riesgoTotal >= 8) color = "#990000";

      const cx = margin + xi * cellWidth + offsetX;
      const cy = margin + (3 - y) * cellHeight;
      svg += `<rect x="${cx}" y="${cy}" width="${cellWidth}" height="${cellHeight}" fill="${color}" stroke="black" />`;

      const key = `${x},${y}`;
      if (riesgos[key]) {
        riesgos[key].forEach((r, i) => {
          const textY = cy + 24 + i * 18;
          svg += `<text x="${cx + cellWidth / 2}" y="${textY}" font-size="13" text-anchor="middle" fill="black">${r}</text>`;
        });
      }
    });
  }

  // Etiquetas de ejes X (Probabilidad)
  columnasVisibles.forEach((x, xi) => {
    const etiqueta = Object.keys(nivelesProb).find(k => nivelesProb[k] === x);
    const cx = margin + xi * cellWidth + cellWidth / 2 + offsetX;
    const cy = margin + 3 * cellHeight + 20;
    svg += `<text x="${cx}" y="${cy}" font-size="13" text-anchor="middle">${etiqueta}</text>`;
  });

  // Etiquetas de ejes Y (Impacto)
  for (let y = 1; y <= 3; y++) {
    const etiqueta = Object.keys(nivelesImpacto).find(k => nivelesImpacto[k] === y);
    const cy = margin + (3 - y) * cellHeight + cellHeight / 2 + 5;
    svg += `<text x="${margin + offsetX - 10}" y="${cy}" font-size="13" text-anchor="end">${etiqueta}</text>`;
  }

  svg += `<text x="${svgWidth / 2}" y="${svgHeight - 10}" font-size="15" text-anchor="middle">Probabilidad →</text>`;
  svg += `<text x="25" y="${svgHeight / 2}" font-size="15" text-anchor="middle" transform="rotate(-90 25,${svgHeight / 2})">Impacto →</text>`;
  svg += `</svg>`;

  const hojaSVG = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("SVG Output") || SpreadsheetApp.getActiveSpreadsheet().insertSheet("SVG Output");
  hojaSVG.clear();
  hojaSVG.getRange("A1").setValue("Pegue el siguiente código SVG en un visor compatible:");
  hojaSVG.getRange("A2").setValue(svg);
}
