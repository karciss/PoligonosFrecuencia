Exportar datos del polígono de frecuencias

Opciones disponibles:

1) Exportar desde el navegador (descarga)
- Abre `index.html` en el navegador.
- Pulsa "Exportar Excel (.xlsx)" — se descargará `poligono_frecuencia.xlsx`.

2) Guardar directamente en una carpeta desde el navegador (requiere soporte del navegador)
- Pulsa "Guardar en carpeta (seleccionar)".
- El navegador pedirá que selecciones la carpeta donde guardar; confirma.
- Nota: esta opción usa File System Access API (Chromium) y no puede escribir automáticamente en una carpeta por path sin la selección del usuario.

3) Guardar automáticamente en la ruta especificada con Node.js
- Requiere Node.js y el paquete `xlsx`.
- Opcional: coloca un archivo `export_data.json` en la misma carpeta con el contenido en formato array de arrays (primera fila encabezados).

Instrucciones rápidas:

Instalar dependencias (en la carpeta del proyecto):

```powershell
npm init -y
npm install xlsx
```

Ejecutar el script (escribe el archivo en la ruta configurada dentro de `save_to_excel_node.js`):

```powershell
node save_to_excel_node.js
```

El script escribe por defecto en:

`D:/Carolina-I 2026/Estadistica Comp/Excel graficas/poligono_frecuencia.xlsx`

Si quieres que el navegador guarde automáticamente en esa ruta exacta sin selección manual, debes usar un script local (Node) como el anterior y ejecutarlo en tu equipo.

4) Generar un .xlsx que incluya el gráfico (imagen)

- Flujo recomendado (local):
	1. En la página, pulsa "Preparar para Excel (JSON + PNG)" — esto descargará `export_data.json` y `chart.png` en tu equipo.
	2. Mueve `export_data.json` y `chart.png` a la carpeta del proyecto (donde está `save_to_excel_with_image.js`).
	3. Instala dependencias y ejecuta:

```powershell
npm install exceljs
node save_to_excel_with_image.js
```

El script generará `poligono_frecuencia_con_grafico.xlsx` en:

`D:/Carolina-I 2026/Estadistica Comp/Excel graficas/poligono_frecuencia_con_grafico.xlsx`

Nota: el script espera `export_data.json` con formato de array de arrays (primera fila encabezados), y `chart.png` (imagen del gráfico).
