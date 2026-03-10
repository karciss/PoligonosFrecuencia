// Servidor local para Polígono de Frecuencias
// Sirve la página HTML y expone POST /export para generar .xlsx con gráfico embebido.
//
// Uso:
//   npm install express exceljs
//   node server.js
//
// Luego abre en el navegador: http://localhost:3000

const path    = require('path');
const fs      = require('fs');
const http    = require('http');
const express = require('express');
const Excel   = require('exceljs');

const app  = express();
const PORT = 3000;
const OUT_DIR = 'D:/Carolina-I 2026/Estadistica Comp/Excel graficas';

app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname)));

// POST /export  { rows: [[...],[...]], chartPng: "data:image/png;base64,..." }
app.post('/export', async (req, res) => {
  try {
    const { rows, chartPng } = req.body;
    if (!rows || !chartPng) return res.status(400).json({ error: 'Faltan rows o chartPng' });

    const workbook = new Excel.Workbook();
    const sheet    = workbook.addWorksheet('Polígono de Frecuencias');

    // ---- Estilos ----
    const headerFill  = { type:'pattern', pattern:'solid', fgColor:{ argb:'FFCC6E58' } };
    const headerFont  = { bold:true, color:{ argb:'FFF5E2C0' }, name:'Calibri', size:12 };
    const bodyFont    = { name:'Calibri', size:11 };
    const thinBorder  = { style:'thin', color:{ argb:'FFE0C8BC' } };
    const borders     = { top:thinBorder, left:thinBorder, bottom:thinBorder, right:thinBorder };

    // ---- Filas con estilo ----
    rows.forEach((row, ri) => {
      const exRow = sheet.addRow(row);
      exRow.eachCell(cell => {
        cell.border = borders;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        if (ri === 0) {
          cell.fill = headerFill;
          cell.font = headerFont;
        } else {
          cell.font = bodyFont;
          cell.fill = {
            type:'pattern', pattern:'solid',
            fgColor:{ argb: ri % 2 === 0 ? 'FFFEF7F3' : 'FFFFFFFF' }
          };
        }
      });
    });

    sheet.columns = [
      { key:'a', width:18 },
      { key:'b', width:18 },
      { key:'c', width:14 },
      { key:'d', width:14 }
    ];

    // ---- Imagen del gráfico ----
    const base64Data = chartPng.replace(/^data:image\/png;base64,/, '');
    const imgBuffer  = Buffer.from(base64Data, 'base64');
    const imageId    = workbook.addImage({ buffer: imgBuffer, extension: 'png' });
    const startRow   = rows.length + 2;
    sheet.addImage(imageId, {
      tl: { col: 0.2, row: startRow - 1 },
      br: { col: 7,   row: startRow + 18 }
    });

    // ---- Guardar ----
    if (!fs.existsSync(OUT_DIR)) fs.mkdirSync(OUT_DIR, { recursive: true });
    const outPath = path.join(OUT_DIR, 'poligono_frecuencias.xlsx');
    await workbook.xlsx.writeFile(outPath);
    console.log('[export] Archivo guardado en:', outPath);
    res.json({ ok: true, path: outPath });

  } catch (e) {
    console.error('[export] Error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

http.createServer(app).listen(PORT, () => {
  console.log('');
  console.log('  ✔  Servidor iniciado');
  console.log(`  ✔  Abre en el navegador: http://localhost:${PORT}`);
  console.log(`  ✔  Excel se guardará en: ${OUT_DIR}`);
  console.log('');
});
