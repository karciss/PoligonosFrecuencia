const tbody = document.querySelector('#dataTable tbody');
const ctx = document.getElementById('chart');
let chart = null;

function createRow(lower=0, upper=0, freq=0){
  const tr = document.createElement('tr');
  tr.innerHTML = `
    <td><input type="number" step="any" class="low" value="${lower}" /></td>
    <td><input type="number" step="any" class="high" value="${upper}" /></td>
    <td><input type="number" step="any" class="freq" value="${freq}" /></td>
    <td><button class="btn rm">✕ Eliminar</button></td>
  `;
  tr.querySelector('.rm').addEventListener('click', ()=>{ tr.remove(); });
  tbody.appendChild(tr);
}

function loadExample(){
  tbody.innerHTML = '';
  createRow(50,59,3);
  createRow(60,69,5);
  createRow(70,79,8);
  createRow(80,89,6);
  createRow(90,99,4);
}

function getData(){
  const rows = Array.from(tbody.querySelectorAll('tr'));
  const data = [];
  for(const r of rows){
    const low = parseFloat(r.querySelector('.low').value);
    const high = parseFloat(r.querySelector('.high').value);
    const f = parseFloat(r.querySelector('.freq').value);
    if(Number.isFinite(low) && Number.isFinite(high) && Number.isFinite(f)){
      if(high < low) throw new Error('El límite superior debe ser >= límite inferior');
      data.push({low, high, f, mid: (low+high)/2});
    }
  }
  data.sort((a,b)=>a.mid - b.mid);
  return data;
}

function showMidpoints(data){
  const el = document.getElementById('midpoints');
  if(data.length===0){ el.innerHTML = ''; return }
  const rows = data.map(d=>`<li>Punto: (${d.mid}, ${d.f}) — intervalo ${d.low}–${d.high}</li>`).join('');
  el.innerHTML = `<strong>Puntos (punto medio, frecuencia):</strong><ul>${rows}</ul>`;
}

function plot(){
  try{
    const data = getData();
    if(data.length===0) return alert('Agrega al menos una fila con datos válidos');
    const labels = data.map(d=>d.mid);
    const freqs = data.map(d=>d.f);

    showMidpoints(data);

    const cfg = {
      type: 'line',
      data: {
        labels: labels,
        datasets: [{
          label: 'Frecuencia',
          data: freqs,
          fill: true,
          borderColor: '#cc6e58',
          backgroundColor: 'rgba(109,208,208,0.18)',
          pointBackgroundColor: '#cc6e58',
          pointBorderColor: '#ffffff',
          pointBorderWidth: 2,
          tension: 0,
          pointRadius: 7,
          pointHoverRadius: 9
        }]
      },
      options: {
        responsive: true,
        plugins: {
          legend: { labels: { font: { family: 'Nunito', size: 13 }, color: '#3d2010' } },
          tooltip: { callbacks: { label: function(context){ return ' Frecuencia: '+context.parsed.y } } }
        },
        scales: {
          x: {
            title: { display:true, text:'Punto medio del intervalo', font:{family:'Nunito',weight:'700'}, color:'#3d2010' },
            grid: { color:'rgba(204,110,88,0.1)' },
            ticks: { font:{family:'Nunito'}, color:'#3d2010' }
          },
          y: {
            title: { display:true, text:'Frecuencia', font:{family:'Nunito',weight:'700'}, color:'#3d2010' },
            beginAtZero: true,
            grid: { color:'rgba(204,110,88,0.1)' },
            ticks: { font:{family:'Nunito'}, color:'#3d2010' }
          }
        }
      }
    };

    if(chart) chart.destroy();
    chart = new Chart(ctx, cfg);
  }catch(e){ alert('Error: '+e.message) }
}

document.getElementById('addRow').addEventListener('click', ()=>createRow());
document.getElementById('plot').addEventListener('click', plot);
document.getElementById('loadExample').addEventListener('click', ()=>{ loadExample(); plot(); });
document.getElementById('reset').addEventListener('click', ()=>{ tbody.innerHTML=''; if(chart){chart.destroy();chart=null} document.getElementById('midpoints').innerHTML=''; });

// Inicializar con el ejemplo
loadExample();
plot();

// ─── Utilidades ───────────────────────────────────────────────
function buildTableArray(){
  const data = getData();
  return data.map(d=>[d.low, d.high, d.mid, d.f]);
}

function getChartPng(){
  // Chart.js v3+ dibuja directamente en el canvas con id "chart"
  const canvas = document.getElementById('chart');
  return canvas.toDataURL('image/png');
}

// ─── Exportar Excel con gráfico  (POST al servidor local) ─────
async function exportXLSX(){
  if(!chart){
    return alert('Primero genera el gráfico pulsando "Graficar".');
  }
  const btn = document.getElementById('exportXlsx');
  btn.disabled = true;
  btn.textContent = '⏳ Generando...';

  try{
    const arr      = buildTableArray();
    const header   = ['Limite inferior','Limite superior','Punto medio','Frecuencia'];
    const rows     = [header, ...arr];
    const chartPng = getChartPng();

    const res = await fetch('http://localhost:3000/export', {
      method : 'POST',
      headers: { 'Content-Type': 'application/json' },
      body   : JSON.stringify({ rows, chartPng })
    });

    if(res.ok){
      const json = await res.json();
      btn.textContent = '✔ Excel guardado';
      setTimeout(()=>{ btn.textContent = '⬇ Exportar Excel'; btn.disabled = false; }, 2500);
      alert('✔ Excel con gráfico guardado en:\n' + json.path);
    } else {
      const err = await res.json().catch(()=>({error:'Error desconocido'}));
      throw new Error(err.error);
    }
  } catch(e){
    btn.disabled = false;
    btn.textContent = '⬇ Exportar Excel';
    // Si el servidor no está corriendo, avisamos al usuario
    if(e.message && e.message.toLowerCase().includes('fetch')){
      alert('⚠ El servidor no está activo.\n\nEjecuta en PowerShell:\n  npm install\n  node server.js\n\nLuego abre http://localhost:3000 en lugar de abrir el archivo directamente.');
    } else {
      alert('Error al exportar: ' + e.message);
    }
  }
}

// ─── Guardar en carpeta (File System Access API) ─────────────
async function saveToDirectory(){
  if(!window.showDirectoryPicker){
    return alert('Tu navegador no soporta esta función. Usa "Exportar Excel" con el servidor.');
  }
  try{
    const dirHandle  = await window.showDirectoryPicker();
    const fileHandle = await dirHandle.getFileHandle('poligono_frecuencias.xlsx', {create:true});
    const arr = buildTableArray();
    const ws_data = [['Limite inferior','Limite superior','Punto medio','Frecuencia'], ...arr];
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(ws_data);
    XLSX.utils.book_append_sheet(wb, ws, 'Poligono');
    const wbout   = XLSX.write(wb, {bookType:'xlsx', type:'array'});
    const writable = await fileHandle.createWritable();
    await writable.write(wbout);
    await writable.close();
    alert('Guardado: poligono_frecuencias.xlsx');
  }catch(e){ if(e.name !== 'AbortError') alert('Error: '+e.message); }
}

document.getElementById('exportXlsx').addEventListener('click', exportXLSX);
document.getElementById('saveToDir').addEventListener('click', saveToDirectory);

// Botón legacy: preparar JSON + PNG (oculto en la nueva UI, se mantiene por compatibilidad)
const prepBtn = document.getElementById('prepareForNode');
if(prepBtn) prepBtn.addEventListener('click', exportXLSX);

