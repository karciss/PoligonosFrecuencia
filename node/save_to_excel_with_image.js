// Crea un .xlsx con datos + imagen del gráfico embebida.
// Requiere export_data.json y chart.png en la carpeta raíz del proyecto.
// Uso:
//   npm install exceljs        (desde la carpeta raíz)
//   node node/save_to_excel_with_image.js

const fs   = require('fs');
const path = require('path');
const Excel = require('exceljs');

const rootDir  = path.join(__dirname, '..');
const jsonFile = path.join(rootDir, 'export_data.json');
const imgFile  = path.join(rootDir, 'chart.png');

if (!fs.existsSync(jsonFile)) { console.error('No se encontró export_data.json en', rootDir); process.exit(1); }
if (!fs.existsSync(imgFile))  { console.error('No se encontró chart.png en', rootDir); process.exit(1); }

let rows;
try {
  let content = fs.readFileSync(jsonFile, 'utf8').replace(/^\uFEFF/, '');
  rows = JSON.parse(content);
} catch (e) { console.error('Error leyendo export_data.json:', e.message); process.exit(1); }

(async () => {
  try {
    const workbook = new Excel.Workbook();
    const sheet    = workbook.addWorksheet('Poligono');

    console.log('Filas leídas:', rows.length);
    rows.forEach(r => sheet.addRow(r));

    sheet.columns = [
      { key: 'a', width: 18 },
      { key: 'b', width: 18 },
      { key: 'c', width: 14 },
      { key: 'd', width: 14 }
    ];

    const stat = fs.statSync(imgFile);
    console.log('chart.png tamaño (bytes):', stat.size);
    if (stat.size < 100) console.warn('Advertencia: chart.png parece un placeholder pequeño.');

    const imgBuffer = fs.readFileSync(imgFile);
    const imageId   = workbook.addImage({ buffer: imgBuffer, extension: 'png' });
    const startRow  = rows.length + 2;
    sheet.addImage(imageId, {
      tl: { col: 0.2, row: startRow - 1 },
      br: { col: 7,   row: startRow + 18 }
    });

    const outPath = 'D:/Carolina-I 2026/Estadistica Comp/Excel graficas/poligono_frecuencia_con_grafico.xlsx';
    const outDir  = path.dirname(outPath);
    if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

    await workbook.xlsx.writeFile(outPath);
    console.log('Archivo creado en:', outPath);
  } catch (e) {
    console.error('Error durante la generación del Excel:', e && e.message ? e.message : e);
    process.exit(1);
  }
})();
