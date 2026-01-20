/* Software local – Control Operacional (v2)
   - Offline: CSV
   - XLSX: intento simple (si falla, exportar a CSV desde Excel)
*/
const REQUIRED = [
  "Fecha","Turno","Grupo","Capataz","Mina","Postura","Actividad a ejecutar","Un","Equipo",
  "Cant. POD","Cant. Real","Observaciones",
  "HH:MM Inicio Trabajos Plan","HH:MM Termino Trabajos Plan",
  "HH:MM Inicio Trabajos Real","HH:MM Termino Trabajos Real","HH:MM Efectivas",
  "Interferencias","Tipo Interferencia",
  "HH:MM Inicio Int.","HH:MM Termino Int.","HH:MM Interferencias",
  "% Cumplimiento","% PPC","Actividad"
];

let RAW = [];
let FILTERS = {};

const $ = (id)=>document.getElementById(id);

function setStatus(msg){ $("status").textContent = msg; }

function hhmmToMin(v){
  if(v===null||v===undefined) return null;
  const s = String(v).trim();
  if(!s) return null;
  // Accept HH:MM, H:MM, or decimal hours (e.g. 1.5)
  if(/^[0-9]+\.[0-9]+$/.test(s)){
    const h = Number(s);
    return Number.isFinite(h) ? Math.round(h*60) : null;
  }
  const m = s.match(/^(\d{1,2}):(\d{2})$/);
  if(!m) return null;
  const hh = Number(m[1]), mm = Number(m[2]);
  if(!Number.isFinite(hh)||!Number.isFinite(mm)) return null;
  return hh*60 + mm;
}

function minToHHmm(min){
  if(min===null||min===undefined||!Number.isFinite(min)) return "-";
  const sign = min<0 ? "-" : "";
  min = Math.abs(Math.round(min));
  const hh = Math.floor(min/60);
  const mm = min%60;
  return `${sign}${String(hh).padStart(2,"0")}:${String(mm).padStart(2,"0")}`;
}

function safeNum(v){
  if(v===null||v===undefined) return null;
  const s = String(v).replace(",",".").trim();
  if(!s) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function validateColumns(cols){
  const missing = REQUIRED.filter(h=>!cols.includes(h));
  return missing;
}

function parseCSV(text){
  // Simple CSV parser (handles quoted fields)
  const rows = [];
  let row = [];
  let cur = "";
  let inQuotes = false;

  for(let i=0;i<text.length;i++){
    const c = text[i];
    const next = text[i+1];

    if(c === '"'){
      if(inQuotes && next === '"'){ cur+='"'; i++; }
      else inQuotes = !inQuotes;
      continue;
    }
    if(c === "," && !inQuotes){
      row.push(cur);
      cur = "";
      continue;
    }
    if((c === "\n" || c === "\r") && !inQuotes){
      if(c === "\r" && next === "\n") i++;
      row.push(cur);
      cur = "";
      // Skip empty trailing row
      if(row.some(x=>String(x).trim()!== "")) rows.push(row);
      row = [];
      continue;
    }
    cur += c;
  }
  row.push(cur);
  if(row.some(x=>String(x).trim()!== "")) rows.push(row);

  if(rows.length===0) return [];
  const headers = rows[0].map(h=>String(h).trim());
  const miss = validateColumns(headers);
  if(miss.length) throw new Error("Faltan columnas: " + miss.join(" | "));
  const data = rows.slice(1).map(r=>{
    const obj = {};
    headers.forEach((h,idx)=>obj[h]= (r[idx]??"").trim());
    return obj;
  });
  return data;
}

// Minimal XLSX attempt: if the browser supports it, we will use FileReader + try to detect it is CSV-like
async function tryParseXLSX(file){
  // No external libs in offline mode. Return null to force CSV usage.
  return null;
}

function uniqueValues(data, key){
  const s = new Set();
  for(const r of data){
    const v = (r[key]??"").toString().trim();
    if(v) s.add(v);
  }
  return Array.from(s).sort((a,b)=>a.localeCompare(b,"es"));
}

function buildFilters(data){
  const filterKeys = ["Fecha","Turno","Grupo","Capataz","Mina","Equipo","Actividad","Tipo Interferencia"];
  const wrap = $("filters");
  wrap.innerHTML = "";
  FILTERS = {};
  for(const k of filterKeys){
    FILTERS[k] = "";
    const values = uniqueValues(data,k);
    const field = document.createElement("div");
    field.className = "field";
    field.innerHTML = `
      <label>${k}</label>
      <select data-key="${k}">
        <option value="">(Todos)</option>
        ${values.map(v=>`<option value="${escapeHtml(v)}">${escapeHtml(v)}</option>`).join("")}
      </select>
    `;
    wrap.appendChild(field);
  }
  wrap.querySelectorAll("select").forEach(sel=>{
    sel.addEventListener("change", ()=>{
      FILTERS[sel.dataset.key] = sel.value;
      refresh();
    });
  });
}

function applyFilters(data){
  return data.filter(r=>{
    for(const [k,v] of Object.entries(FILTERS)){
      if(!v) continue;
      if(String(r[k]??"") !== v) return false;
    }
    return true;
  });
}

function computeKPIs(data){
  const rows = data;

  let sumPlan=0, sumReal=0, sumEff=0, sumInt=0;
  let nCum=0, sumCum=0;
  let nPpc=0, sumPpc=0;

  let podSum=0, realSum=0;

  for(const r of rows){
    const planIni = hhmmToMin(r["HH:MM Inicio Trabajos Plan"]);
    const planFin = hhmmToMin(r["HH:MM Termino Trabajos Plan"]);
    const realIni = hhmmToMin(r["HH:MM Inicio Trabajos Real"]);
    const realFin = hhmmToMin(r["HH:MM Termino Trabajos Real"]);
    const eff = hhmmToMin(r["HH:MM Efectivas"]);
    const inter = hhmmToMin(r["HH:MM Interferencias"]);

    if(planIni!==null && planFin!==null) sumPlan += Math.max(0, planFin - planIni);
    if(realIni!==null && realFin!==null) sumReal += Math.max(0, realFin - realIni);
    if(eff!==null) sumEff += Math.max(0, eff);
    if(inter!==null) sumInt += Math.max(0, inter);

    const cum = safeNum(r["% Cumplimiento"]);
    if(cum!==null){ sumCum += cum; nCum++; }
    const ppc = safeNum(r["% PPC"]);
    if(ppc!==null){ sumPpc += ppc; nPpc++; }

    const pod = safeNum(r["Cant. POD"]);
    const real = safeNum(r["Cant. Real"]);
    if(pod!==null) podSum += pod;
    if(real!==null) realSum += real;
  }

  const effRate = (sumReal>0) ? (sumEff/sumReal)*100 : null;
  const podRate = (podSum>0) ? (realSum/podSum)*100 : null;

  return [
    {name:"Registros", val: rows.length.toString()},
    {name:"HH Planificadas", val: minToHHmm(sumPlan)},
    {name:"HH Reales", val: minToHHmm(sumReal)},
    {name:"HH Efectivas", val: minToHHmm(sumEff)},
    {name:"HH Interferencias", val: minToHHmm(sumInt)},
    {name:"Eficiencia (HH Efec/HH Real)", val: effRate===null? "-" : effRate.toFixed(1)+"%"},
    {name:"% Cumplimiento (prom.)", val: nCum? (sumCum/nCum).toFixed(1)+"%" : "-"},
    {name:"% PPC (prom.)", val: nPpc? (sumPpc/nPpc).toFixed(1)+"%" : "-"},
    {name:"Cumplimiento POD (Real/POD)", val: podRate===null? "-" : podRate.toFixed(1)+"%"},
  ];
}

function renderKPIs(kpis){
  const wrap = $("kpis");
  wrap.innerHTML = kpis.map(k=>`
    <div class="kpi">
      <div class="name">${escapeHtml(k.name)}</div>
      <div class="val">${escapeHtml(k.val)}</div>
    </div>
  `).join("");
}

function renderTable(data){
  const table = $("dataTable");
  table.innerHTML = "";
  if(!data.length){ table.innerHTML = "<tr><td style='padding:12px'>Sin datos para los filtros seleccionados.</td></tr>"; return; }
  const cols = Object.keys(data[0]);
  const thead = "<thead><tr>" + cols.map(c=>`<th>${escapeHtml(c)}</th>`).join("") + "</tr></thead>";
  const tbody = "<tbody>" + data.map(r=>"<tr>"+cols.map(c=>`<td>${escapeHtml(String(r[c]??""))}</td>`).join("")+"</tr>").join("") + "</tbody>";
  table.innerHTML = thead + tbody;
}

function groupAvg(data, keyGroup, keyValue){
  const m = new Map();
  for(const r of data){
    const g = String(r[keyGroup]??"").trim() || "(Sin dato)";
    const v = safeNum(r[keyValue]);
    if(v===null) continue;
    if(!m.has(g)) m.set(g,{sum:0,n:0});
    const o = m.get(g);
    o.sum += v; o.n += 1;
  }
  const arr = Array.from(m.entries()).map(([k,o])=>({k, v:o.sum/o.n}));
  arr.sort((a,b)=>b.v-a.v);
  return arr;
}

function groupSumMin(data, keyGroup, keyMin){
  const m = new Map();
  for(const r of data){
    const g = String(r[keyGroup]??"").trim() || "(Sin dato)";
    const min = hhmmToMin(r[keyMin]);
    if(min===null) continue;
    if(!m.has(g)) m.set(g,0);
    m.set(g, m.get(g) + Math.max(0,min));
  }
  const arr = Array.from(m.entries()).map(([k,v])=>({k, v}));
  arr.sort((a,b)=>b.v-a.v);
  return arr;
}

function drawBarChart(canvasId, items, valueFmt){
  const canvas = $(canvasId);
  const ctx = canvas.getContext("2d");
  const w = canvas.width = canvas.parentElement.clientWidth - 6;
  const h = canvas.height = 220;

  ctx.clearRect(0,0,w,h);

  const padL = 44, padR = 12, padT = 18, padB = 44;
  const chartW = w - padL - padR;
  const chartH = h - padT - padB;

  const top = items.slice(0,12);
  const maxV = Math.max(1, ...top.map(x=>x.v));
  const barW = chartW / Math.max(1, top.length);

  // Axes
  ctx.globalAlpha = 1;
  ctx.strokeStyle = "rgba(15,23,42,.25)";
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(padL, padT);
  ctx.lineTo(padL, padT+chartH);
  ctx.lineTo(padL+chartW, padT+chartH);
  ctx.stroke();

  // Y ticks
  ctx.fillStyle = "rgba(15,23,42,.7)";
  ctx.font = "12px system-ui";
  const ticks = 4;
  for(let i=0;i<=ticks;i++){
    const t = i/ticks;
    const y = padT + chartH - t*chartH;
    const val = t*maxV;
    ctx.strokeStyle = "rgba(15,23,42,.08)";
    ctx.beginPath();
    ctx.moveTo(padL, y);
    ctx.lineTo(padL+chartW, y);
    ctx.stroke();
    ctx.fillText(valueFmt(val), 6, y+4);
  }

  // Bars
  top.forEach((it, idx)=>{
    const x0 = padL + idx*barW + 8;
    const bw = Math.max(10, barW - 14);
    const barH = (it.v/maxV) * chartH;
    const y0 = padT + chartH - barH;

    // bar
    ctx.fillStyle = "rgba(30,64,175,.85)";
    roundRect(ctx, x0, y0, bw, barH, 8, true, false);

    // label (x)
    ctx.save();
    ctx.translate(x0 + bw/2, padT + chartH + 10);
    ctx.rotate(-Math.PI/6);
    ctx.fillStyle = "rgba(15,23,42,.8)";
    ctx.font = "11px system-ui";
    const label = it.k.length>18 ? it.k.slice(0,18)+"…" : it.k;
    ctx.fillText(label, -ctx.measureText(label).width/2, 14);
    ctx.restore();
  });
}

function roundRect(ctx, x, y, w, h, r, fill, stroke){
  if(w<2*r) r=w/2;
  if(h<2*r) r=h/2;
  ctx.beginPath();
  ctx.moveTo(x+r, y);
  ctx.arcTo(x+w, y, x+w, y+h, r);
  ctx.arcTo(x+w, y+h, x, y+h, r);
  ctx.arcTo(x, y+h, x, y, r);
  ctx.arcTo(x, y, x+w, y, r);
  ctx.closePath();
  if(fill) ctx.fill();
  if(stroke) ctx.stroke();
}

function escapeHtml(s){
  return String(s)
    .replaceAll("&","&amp;")
    .replaceAll("<","&lt;")
    .replaceAll(">","&gt;")
    .replaceAll('"',"&quot;")
    .replaceAll("'","&#039;");
}

function refresh(){
  const data = applyFilters(RAW);
  renderKPIs(computeKPIs(data));
  renderTable(data);

  // Charts
  const cum = groupAvg(data, "Equipo", "% Cumplimiento").slice(0,12);
  drawBarChart("chartCumpl", cum, (v)=>Math.round(v)+"%");

  const ints = groupSumMin(data, "Tipo Interferencia", "HH:MM Interferencias").slice(0,12);
  drawBarChart("chartInt", ints, (v)=>minToHHmm(v));

  // Buttons
  $("btnExportCSV").disabled = data.length===0;
  $("btnPrint").disabled = data.length===0;
  $("btnReset").disabled = RAW.length===0;
}

function exportFilteredCSV(){
  const data = applyFilters(RAW);
  if(!data.length) return;
  const cols = REQUIRED.slice();
  const lines = [];
  lines.push(cols.join(","));
  for(const r of data){
    const line = cols.map(c=>{
      const v = (r[c]??"").toString();
      const needsQuote = /[",\n\r]/.test(v);
      const safe = '"' + v.replaceAll('"','""') + '"';
      return needsQuote ? safe : v;
    }).join(",");
    lines.push(line);
  }
  const blob = new Blob([lines.join("\n")], {type:"text/csv;charset=utf-8"});
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "control_operacional_filtrado.csv";
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function resetFilters(){
  document.querySelectorAll("#filters select").forEach(s=>s.value="");
  Object.keys(FILTERS).forEach(k=>FILTERS[k]="");
  refresh();
}

async function loadFile(file){
  const name = file.name.toLowerCase();
  setStatus("Cargando: " + file.name);

  try{
    let data = null;
    if(name.endsWith(".csv")){
      const text = await file.text();
      data = parseCSV(text);
    } else if(name.endsWith(".xlsx")){
      data = await tryParseXLSX(file);
      if(!data){
        throw new Error("Lectura XLSX no disponible en modo offline. Exporta tu Excel a CSV y vuelve a cargar.");
      }
    } else {
      throw new Error("Formato no soportado. Usa .csv o .xlsx");
    }

    RAW = data;
    buildFilters(RAW);
    refresh();
    setStatus(`OK: ${RAW.length} registros cargados.`);
  } catch(err){
    RAW = [];
    $("filters").innerHTML = "";
    $("kpis").innerHTML = "";
    $("dataTable").innerHTML = "";
    setStatus("Error: " + err.message);
    $("btnExportCSV").disabled = true;
    $("btnPrint").disabled = true;
    $("btnReset").disabled = true;
  }
}

function setupDnD(){
  const dz = $("dropzone");
  ["dragenter","dragover"].forEach(ev=>dz.addEventListener(ev, (e)=>{
    e.preventDefault(); e.stopPropagation();
    dz.style.background = "rgba(30,64,175,.06)";
  }));
  ["dragleave","drop"].forEach(ev=>dz.addEventListener(ev, (e)=>{
    e.preventDefault(); e.stopPropagation();
    dz.style.background = "rgba(30,64,175,.03)";
  }));
  dz.addEventListener("drop", (e)=>{
    const f = e.dataTransfer.files?.[0];
    if(f) loadFile(f);
  });
}

document.addEventListener("DOMContentLoaded", ()=>{
  $("buildTime").textContent = new Date().toLocaleString();

  $("fileInput").addEventListener("change", (e)=>{
    const f = e.target.files?.[0];
    if(f) loadFile(f);
  });

  $("btnExportCSV").addEventListener("click", exportFilteredCSV);
  $("btnPrint").addEventListener("click", ()=>window.print());
  $("btnReset").addEventListener("click", resetFilters);

  setupDnD();
  setStatus("Listo. Carga un CSV (offline) o XLSX (según navegador).");
});
