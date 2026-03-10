// Script Node para guardar un archivo .xlsx en una ruta específica.
// Coloca export_data.json en la carpeta raíz del proyecto y ejecuta:
//    npm install xlsx          (desde la carpeta raíz)
//    node node/save_to_excel_node.js

const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const rootDir = path.join(__dirname, '..');
const outputPath = 'D:/Carolina-I 2026/Estadistica Comp/Excel graficas/poligono_frecuencia.xlsx';

const jsonFile = path.join(rootDir, 'export_data.json');
let dataRows = [];

if (fs.existsSync(jsonFile)) {
  try {
    let content = fs.readFileSync(jsonFile, 'utf8').replace(/^\uFEFF/, '');
    dataRows = JSON.parse(content);
  } catch (e) { console.error('Error leyendo export_data.json:', e.message); process.exit(1); }
} else {
  dataRows = [
    ['Limite inferior','Limite superior','Punto medio','Frecuencia'],
    [50,59,54.5,3],[60,69,64.5,5],[70,79,74.5,8],[80,89,84.5,6],[90,99,94.5,4]
  ];
}

const wb = XLSX.utils.book_new();
const ws = XLSX.utils.aoa_to_sheet(dataRows);
XLSX.utils.book_append_sheet(wb, ws, 'Poligono');

const outDir = path.dirname(outputPath);
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });

XLSX.writeFile(wb, outputPath);
console.log('Archivo escrito en:', outputPath);
