import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";

const fileInput = document.getElementById("fileInput");
const tableBody = document.getElementById("tableBody");
const statusSelect = document.getElementById("statusFilter");
const countEl = document.getElementById("count");
const messageEl = document.getElementById("message");
const dataTable = document.getElementById("dataTable");

 // Assign modal elements
const exportExcelBtn = document.getElementById("exportExcelBtn");
const assignBtn = document.getElementById("assignDriverBtn");
const assignModal = document.getElementById("assignModal");
const folioSearch = document.getElementById("folioSearch");
const folioMatchIcon = document.getElementById("folioMatchIcon");
const chosenList = document.getElementById("chosenList");
const manualDriverName = document.getElementById("manualDriverName");
const applyAssignBtn = document.getElementById("applyAssignBtn");

let rows = []; // array of {a, b, c, d, e, n, p, f, l, n_eff, m}
let filtered = [];
let sortState = { key: null, dir: 1 }; // dir: 1 asc, -1 desc
let columnFilters = {}; // e.g. { a: 'value', n: 'value' }
const selectedKeys = new Set(); // store selection keys for export

// In-memory chosen folios set for the modal
const chosenFolios = new Set();

// Helpers
function showMessage(msg = "", err = false){
  messageEl.textContent = msg;
  messageEl.style.color = err ? "var(--danger)" : "var(--muted)";
}

function setCount(n){
  countEl.textContent = `Registros: ${n}`;
}

// Validate extension
function validFileName(name){
  if(!name) return false;
  return /\.xlsx$/i.test(name);
}

/*
 Compute effective driver/chofer value with manual-assignment precedence:
 - if n_manual has value -> use it (manual assignment)
 - else if n has value -> use it (existing)
 - else if p has value -> "Sin registro/Cobranza"
 - else if f has value -> "Sin registro/Ventanilla"
 - else if l has value -> "Sin registro/Embarque"
 - else -> "Sin registro/Pendiente de Carga"
*/
function computeNEff(nManual, nRaw, pRaw, fRaw, lRaw){
  const nmTrim = (nManual || "").toString().trim();
  const nTrim = (nRaw || "").toString().trim();
  const pTrim = (pRaw || "").toString().trim();
  const fTrim = (fRaw || "").toString().trim();
  const lTrim = (lRaw || "").toString().trim();
  if(nmTrim) return nmTrim;
  if(nTrim) return nTrim;
  if(pTrim) return "Sin registro/Cobranza";
  if(fTrim) return "Sin registro/Ventanilla";
  if(lTrim) return "Sin registro/Embarque";
  // If none of the auxiliary columns have data and there's no driver, mark as pending load
  return "Sin registro/Pendiente de Carga";
}

// Parse workbook arraybuffer
function handleWorkbook(data){
  try{
    const wb = XLSX.read(data, {type: "array"});
    const firstSheetName = wb.SheetNames[0];
    const ws = wb.Sheets[firstSheetName];
    const range = XLSX.utils.decode_range(ws['!ref'] || "A1");
    // Ensure there are at least 14 columns (A..N)
    if(range.e.c < 13){
      showMessage("Error: El archivo no tiene suficientes columnas (se requiere hasta la columna N).", true);
      rows = [];
      filtered = [];
      renderTable();
      populateStatusFilter();
      setCount(0);
      return;
    }

    // Convert sheet to rows (array of arrays) for speed
    const sheetData = XLSX.utils.sheet_to_json(ws, {header:1, raw:false, defval: ""});
    // Map rows: take indices 0 (A),1 (B),2 (C credito/contado),3 (D no. recibo),4 (E observaciones),12 (M time),13 (N),15 (P),11 (L)
    rows = sheetData.map(r => {
      // raw value from column M
      let rawM = (r[12] !== undefined && r[12] !== null) ? r[12] : "";
      let timeStr = "";

      // If rawM is a string that contains a time portion, extract HH:MM(:SS)
      if(typeof rawM === "string"){
        const m = rawM.match(/(\d{1,2}:\d{2}(?::\d{2})?)/);
        if(m){
          timeStr = m[1];
        } else {
          // try ISO datetime
          const isoMatch = rawM.match(/\d{4}-\d{2}-\d{2}[T\s](\d{2}:\d{2}(?::\d{2})?)/);
          if(isoMatch) timeStr = isoMatch[1];
        }
      } else if(rawM instanceof Date){
        // Date object -> format time
        const hh = String(rawM.getHours()).padStart(2,"0");
        const mm = String(rawM.getMinutes()).padStart(2,"0");
        const ss = String(rawM.getSeconds()).padStart(2,"0");
        timeStr = `${hh}:${mm}:${ss}`;
      } else if(typeof rawM === "number"){
        // Excel serial date number -> convert to JS Date (assume 1900 system)
        const date = XLSX.SSF.parse_date_code(rawM);
        if(date){
          const hh = String(date.H).padStart(2,"0");
          const mm = String(date.M).padStart(2,"0");
          const ss = String(date.S).padStart(2,"0");
          timeStr = `${hh}:${mm}:${ss}`;
        }
      }

      const nRaw = (r[13] !== undefined && r[13] !== null) ? String(r[13]) : "";
      const pRaw = (r[15] !== undefined && r[15] !== null) ? String(r[15]) : "";
      const fRaw = (r[5] !== undefined && r[5] !== null) ? String(r[5]) : "";
      const lRaw = (r[11] !== undefined && r[11] !== null) ? String(r[11]) : "";

      // New fields from columns C (index 2), D (index 3), E (index 4)
      const cRaw = (r[2] !== undefined && r[2] !== null) ? String(r[2]) : "";
      const dRaw = (r[3] !== undefined && r[3] !== null) ? String(r[3]) : "";
      const eRaw = (r[4] !== undefined && r[4] !== null) ? String(r[4]) : "";

      return {
        a: (r[0] !== undefined && r[0] !== null) ? String(r[0]) : "",
        b: (r[1] !== undefined && r[1] !== null) ? String(r[1]) : "",
        c: cRaw, // Crédito o Contado
        d: dRaw, // No. de Recibo
        e: eRaw, // Observaciones
        n: nRaw,
        n_manual: "", // manual-assigned driver (takes precedence when non-empty)
        p: pRaw,
        f: fRaw,
        l: lRaw,
        n_eff: computeNEff("", nRaw, pRaw, fRaw, lRaw),
        m: timeStr
      };
    });
    // Initialize filtered set and UI
    filtered = rows.slice();
    populateStatusFilter();
    renderTable();
    bindHeaderControls();
    setCount(filtered.length);
    showMessage("");
  }catch(e){
    console.error(e);
    showMessage("Error leyendo el archivo.", true);
    rows = [];
    filtered = [];
    renderTable();
    populateStatusFilter();
    setCount(0);
  }
}

// Render table efficiently
function makeKeyForRow(r){
  // stable-ish key built from fields (use n_eff so selection and export reflect displayed chofer)
  return `${r.a}||${r.b}||${r.n_eff}`;
}

function renderTable(){
  // Clear
  tableBody.innerHTML = "";
  if(!filtered || filtered.length === 0) return;
  const frag = document.createDocumentFragment();
  // Limit DOM ops: create rows in fragment
  for(let i=0;i<filtered.length;i++){
    const r = filtered[i];
    const tr = document.createElement("tr");
    const td1 = document.createElement("td");
    td1.textContent = r.a;
    const td2 = document.createElement("td");
    td2.textContent = r.b;
    const td3 = document.createElement("td");
    // show n_eff when present, else "Sin registro"
    td3.textContent = (r.n_eff && String(r.n_eff).trim()) ? r.n_eff : "Sin registro";
    td3.style.cursor = "pointer";
    td3.title = "Doble clic para editar chofer";
    const td4 = document.createElement("td");
    td4.textContent = r.m;
    tr.appendChild(td1);
    tr.appendChild(td2);
    tr.appendChild(td3);
    tr.appendChild(td4);

    // selection behavior
    const key = makeKeyForRow(r);
    tr.dataset.key = key;
    if(selectedKeys.has(key)) tr.classList.add('selected');

    tr.onclick = (ev)=>{
      // toggle selection
      if(tr.classList.contains('selected')){
        tr.classList.remove('selected');
        selectedKeys.delete(key);
      }else{
        tr.classList.add('selected');
        selectedKeys.add(key);
      }
    };

    // Double-click on chofer cell: open assign modal pre-filled for this row
    td3.ondblclick = (ev) => {
      ev.stopPropagation();
      // clear previous chosen folios and set this row's folio
      chosenFolios.clear();
      const folio = (r.a || "").toString();
      if(folio) chosenFolios.add(folio);
      // prefill manual driver input with current manual if present else n_eff (so user edits existing)
      const currentName = (r.n_manual && String(r.n_manual).trim()) ? r.n_manual : (r.n_eff || "");
      manualDriverName.value = currentName;
      renderChosenList();
      openAssignModal();
      // focus the input end
      setTimeout(()=> {
        try{
          manualDriverName.focus();
          manualDriverName.selectionStart = manualDriverName.value.length;
        }catch(e){}
      },50);
    };

    frag.appendChild(tr);
  }
  tableBody.appendChild(frag);
}

// Populate status filter with unique values
function populateStatusFilter(){
  // preserve current selection if possible
  const prev = statusSelect.value;
  const set = new Set();
  rows.forEach(r => set.add(r.n_eff || ""));
  // create options sorted (empty string last)
  const vals = Array.from(set).sort((a,b)=>{
    if(a===b) return 0;
    if(a === "") return 1;
    if(b === "") return -1;
    return a.localeCompare(b);
  });
  // rebuild options
  statusSelect.innerHTML = "";
  const optAll = document.createElement("option");
  optAll.value = "__all";
  optAll.textContent = "Todos los choferes";
  statusSelect.appendChild(optAll);
  vals.forEach(v=>{
    const o = document.createElement("option");
    o.value = v;
    o.textContent = v === "" ? "Sin registro" : v;
    statusSelect.appendChild(o);
  });
  // restore
  if(Array.from(statusSelect.options).some(o=>o.value===prev)){
    statusSelect.value = prev;
  }else{
    statusSelect.value = "__all";
  }
}

// Build unique values for a column key
function uniqueValuesForKey(key){
  const s = new Set();
  rows.forEach(r => {
    let v = "";
    if(key === 'n'){
      v = r.n_eff || "";
    } else {
      v = r[key] || "";
    }
    s.add(v);
  });
  return Array.from(s).sort((a,b)=>a.localeCompare(b));
}

// Apply filters: search + status + per-column
function applyFilters(){
  // Search box removed — always treat search query as empty
  const q = "";
  const status = statusSelect.value;
  filtered = rows.filter(r=>{
    if(status !== "__all"){
      // compare against effective value for chofer column
      if(status !== (r.n_eff || "")) return false;
    }
    // per-column filters
    for(const k in columnFilters){
      if(columnFilters[k] !== undefined){
        let rv = "";
        if(k === 'n'){
          rv = (r.n_eff || "").toString().trim();
        } else {
          rv = (r[k] || "").toString().trim();
        }
        const fv = (columnFilters[k] || "").toString().trim();
        if(rv !== fv) return false;
      }
    }
    // no global search active
    return true;
  });

  // Apply sorting
  if(sortState.key){
    const key = sortState.key;
    const dir = sortState.dir;
    filtered.sort((x,y)=>{
      let ax = "", ay = "";
      if(key === 'n'){
        ax = (x.n_eff || "").toLowerCase();
        ay = (y.n_eff || "").toLowerCase();
      } else {
        ax = (x[key] || "").toLowerCase();
        ay = (y[key] || "").toLowerCase();
      }
      if(ax < ay) return -1 * dir;
      if(ax > ay) return 1 * dir;
      return 0;
    });
  }

  setCount(filtered.length);
  renderTable();
}

// Header controls: sorting and filter dropdowns
function bindHeaderControls(){
  // remove existing dropdowns if any
  document.querySelectorAll('.filter-dropdown').forEach(n=>n.remove());

  const headers = dataTable.querySelectorAll('th[data-col]');
  headers.forEach(th=>{
    const key = th.getAttribute('data-col');
    const sortBtn = th.querySelector('.sort-btn');
    const filterBtn = th.querySelector('.filter-btn');

    if(sortBtn){
      sortBtn.onclick = (e)=>{
        e.stopPropagation();
        if(sortState.key === key){
          sortState.dir = -sortState.dir; // toggle
        }else{
          sortState.key = key;
          sortState.dir = 1;
        }
        // indicate simple visual: change button text
        updateSortButtons();
        applyFilters();
      };
    }

    if(filterBtn){
      filterBtn.onclick = (e)=>{
        e.stopPropagation();
        // close other dropdowns
        document.querySelectorAll('.filter-dropdown').forEach(n=>n.remove());
        // build dropdown
        const dropdown = document.createElement('div');
        dropdown.className = 'filter-dropdown';
        // position near button
        const rect = filterBtn.getBoundingClientRect();
        dropdown.style.top = (rect.bottom + window.scrollY + 6) + 'px';
        dropdown.style.left = (rect.left + window.scrollX - 80) + 'px';

        // "All" option
        const allBtn = document.createElement('button');
        allBtn.textContent = '(Todos)';
        allBtn.onclick = (ev)=>{
          ev.stopPropagation();
          delete columnFilters[key];
          dropdown.remove();
          applyFilters();
        };
        dropdown.appendChild(allBtn);

        // show unique values
        const vals = uniqueValuesForKey(key);
        vals.forEach(v=>{
          const b = document.createElement('button');
          b.textContent = v === "" ? 'Sin registro' : v;
          b.onclick = (ev)=>{
            ev.stopPropagation();
            columnFilters[key] = v || "";
            dropdown.remove();
            applyFilters();
          };
          dropdown.appendChild(b);
        });

        document.body.appendChild(dropdown);

        // click outside to close
        const onDocClick = (ev)=>{
          if(!dropdown.contains(ev.target) && ev.target !== filterBtn){
            dropdown.remove();
            document.removeEventListener('click', onDocClick);
          }
        };
        setTimeout(()=>document.addEventListener('click', onDocClick), 10);
      };
    }
  });

  updateSortButtons();
}

// Update sort button visuals
function updateSortButtons(){
  const headers = dataTable.querySelectorAll('th[data-col]');
  headers.forEach(th=>{
    const key = th.getAttribute('data-col');
    const sortBtn = th.querySelector('.sort-btn');
    if(sortBtn){
      if(sortState.key === key){
        sortBtn.textContent = sortState.dir === 1 ? '↑' : '↓';
      }else{
        sortBtn.textContent = '↕';
      }
    }
  });
}

// Event handlers
fileInput.addEventListener("change", async (e)=>{
  const f = fileInput.files && fileInput.files[0];
  if(!f) return;
  if(!validFileName(f.name)){
    showMessage("Sólo se permiten archivos .xlsx", true);
    fileInput.value = "";
    return;
  }
  showMessage("Cargando...");
  // Read as arrayBuffer
  const ab = await f.arrayBuffer();
  handleWorkbook(ab);
});



statusSelect.addEventListener("change", ()=>{
  applyFilters();
});

 // Export PDF button
const exportBtn = document.getElementById("exportPdfBtn");
exportBtn.addEventListener("click", async ()=>{
  if(!filtered || filtered.length === 0){
    showMessage("No hay registros para exportar.", true);
    return;
  }
  // If user has selected any rows, export all records that belong to that same chofer (n_eff).
  // Otherwise export all filtered rows.
  let toExport = [];
  if(selectedKeys.size > 0){
    // pick first selected key and find its row in the filtered set to determine the chofer
    const firstKey = selectedKeys.values().next().value;
    const selRow = filtered.find(r => makeKeyForRow(r) === firstKey);
    if(selRow){
      const selChofer = selRow.n_eff || "";
      // export all filtered rows that match the selected chofer (so PDF always contains everything for that driver)
      toExport = filtered.filter(r => (r.n_eff || "") === selChofer);
    } else {
      // fallback: export all filtered rows
      toExport = filtered.slice();
    }
  } else {
    toExport = filtered.slice();
  }

  // Build table data excluding Hora (m) and omitting the "Chofer" column.
  // Columns arrangement: 0 = "Crédito o Contado" (blank), 1 = "Folio / ID", 2 = "Cliente / Nombre", 3 = "No. de Recibo", 4 = "Observaciones"
  const head = [["Crédito o Contado","Folio / ID","Cliente / Nombre","No. de Recibo","Observaciones"]];
  const body = toExport.map(r => [
    // Leave Crédito o Contado empty in PDF (first column)
    "",
    // Folio
    r.a && r.a.toString().trim() ? r.a : "Sin registro",
    // Cliente
    r.b && r.b.toString().trim() ? r.b : "Sin registro",
    // Leave No. de Recibo empty in PDF
    "",
    // Observaciones - always blank per requirement
    ""
  ]);

  // Append 5 blank rows for manual registration on the printed PDF (columns match new head)
  for(let i = 0; i < 5; i++){
    body.push(["", "", "", "", ""]);
  }

  const doc = new jsPDF({unit: "pt", format: "a4"});
  // Use left margin 1 cm and right margin 1.5 cm (1 cm = 28.3465 pt, 1.5 cm = 42.51975 pt)
  const marginLeft = 28.3465;
  const marginRight = 42.51975;

  // Try to load and embed the logo in the top-left (large)
  try{
    const logoImg = new Image();
    logoImg.src = "/LOGO DSC MARCA REGISTRADA.png";
    logoImg.crossOrigin = "anonymous";
    await new Promise((resolve, reject)=>{
      logoImg.onload = ()=>resolve();
      logoImg.onerror = ()=>reject(new Error("No se pudo cargar el logo."));
    });
    // rasterize via canvas to ensure a PNG dataURL
    const c = document.createElement("canvas");
    const scale = 2; // rasterize at higher res for quality
    c.width = (logoImg.naturalWidth || logoImg.width) * scale;
    c.height = (logoImg.naturalHeight || logoImg.height) * scale;
    const ctx = c.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0,0,c.width,c.height);
    ctx.drawImage(logoImg, 0, 0, c.width, c.height);
    const logoDataUrl = c.toDataURL("image/png");
    // decide display size in points (reduced from 110)
    const logoDisplayW = 90;
    // preserve aspect
    const aspect = c.width / c.height || 1;
    const logoDisplayH = Math.round(logoDisplayW / aspect);
    // draw image at marginLeft, top ~18pt
    doc.addImage(logoDataUrl, 'PNG', marginLeft, 18, logoDisplayW, logoDisplayH);
  }catch(err){
    console.warn("Logo no agregado:", err);
  }

  // Header block as requested (shifted right to avoid overlapping the logo)
  doc.setFontSize(12);
  doc.setFont(undefined, "bold");
  const headerX = marginLeft + 130;
  doc.text("Relación de Facturas Entregadas por Reparto", headerX, 40);
  doc.setFontSize(10);
  doc.setFont(undefined, "normal");
  // Determine Chofer text: prefer header-column filter selection (columnFilters.n) if present, otherwise use status dropdown label
  let choferText = "";
  if(columnFilters && Object.prototype.hasOwnProperty.call(columnFilters, 'n')){
    // columnFilters['n'] may be "" (which should display as "Sin registro")
    choferText = columnFilters['n'] === "" ? "Sin registro" : (columnFilters['n'] || "");
  } else {
    const selectedOpt = statusSelect.options[statusSelect.selectedIndex];
    choferText = selectedOpt ? selectedOpt.textContent : "";
  }
  doc.text(`Chofer: ${choferText}`, headerX, 60);
  doc.text("Sucursal: ", headerX + 260, 60);
  doc.text("Fecha:____________________", headerX, 80);
  doc.text("Código: FOR-OPE-001", headerX + 260, 80);

  // Use autoTable (call the imported function) — render with grid borders for clear column separation
  // Reduce right printable margin to 0.5 cm (0.5 cm = 14.17325 pt) and shrink Observaciones column accordingly
  const marginRightHalfCm = 14.17325;

  autoTable(doc, {
    head: head,
    body: body,
    startY: 100,
    theme: 'grid', // draw borders around all cells/columns
    // use a darker gray for all table borders/lines
    styles: { fontSize: 10, cellPadding: 6, halign: 'left', valign: 'middle', lineColor: [60,60,60] },
    headStyles: { fillColor: [11,61,145], textColor: 255, lineColor: [60,60,60] },
    margin: { left: marginLeft, right: marginRightHalfCm },
    columnStyles: {
      0: { cellWidth: 50 },   // Crédito/Contado (first column) — reduced width
      1: { cellWidth: 60 },   // Folio (reduced)
      2: { cellWidth: 240 },  // Cliente (ampliada ligeramente)
      3: { cellWidth: 80 },   // No. de Recibo (ampliada ligeramente)
      4: { cellWidth: 110 }   // Observaciones — ajustada para mantener margen derecho reducido
    },
    // Draw an internal vertical divider inside the Crédito o Contado cells for body rows
    didDrawCell: function (data) {
      try {
        // Only operate on body rows and the Crédito/Contado column (now index 0)
        if (data.section === 'body' && data.column && data.column.index === 0) {
          const { cell, doc: pdf } = data;
          // bounding box of the cell
          const x = cell.x;
          const y = cell.y;
          const w = cell.width;
          const h = cell.height;
          // compute center x for vertical divider
          const cx = x + w / 2;
          // draw a dark-gray vertical line matching the table borders
          pdf.setDrawColor(60); // dark gray
          pdf.setLineWidth(0.5);
          pdf.line(cx, y + 4, cx, y + h - 4);
          // Render left and right placeholders (empty by default) so the cell appears visually split.
          const leftText = ""; // left half content (kept empty)
          const rightText = ""; // right half content (kept empty)
          const padding = 2; // small inset from divider
          pdf.setFontSize((data.table.settings.styles && data.table.settings.styles.fontSize) || 10);
          pdf.setTextColor(0, 0, 0);
          // left text: align left within left half
          if (leftText) {
            pdf.text(leftText, x + 6, y + h / 2 + 3, { maxWidth: (w / 2) - 10 });
          }
          // right text: align left within right half (a small offset from divider)
          if (rightText) {
            pdf.text(rightText, cx + padding + 2, y + h / 2 + 3, { maxWidth: (w / 2) - 10 });
          }
        }
      } catch (err) {
        // swallow drawing errors to avoid breaking PDF generation
        console.warn("didDrawCell error:", err);
      }
    }
  });

  // Add centered page numbers to every generated main page (exclude the later-added route-release form page)
  try {
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const mainPageCount = doc.getNumberOfPages(); // pages produced so far (table + header)

    // Use a 1.5 cm bottom margin for the main pages (1 cm = 28.3465 pt -> 1.5 cm = 42.51975 pt)
    const marginBottom = 42.51975;

    doc.setFontSize(9);
    doc.setTextColor(80);
    for (let i = 1; i <= mainPageCount; i++) {
      doc.setPage(i);
      const footerText = `Página ${i} / ${mainPageCount}`;
      // place footer centered vertically within the bottom margin area: halfway into the 1.5 cm margin
      const footerY = pageHeight - (marginBottom / 2);
      doc.text(footerText, pageWidth / 2, footerY, { align: 'center' });
    }
    // return to last page (so subsequent additions start on next page)
    doc.setPage(mainPageCount);
  } catch (err) {
    console.warn("Error adding footers:", err);
  }

  // Add a second page with the route release form image (render via canvas to preserve layout/scale)
  try{
    // load image (use the provided new asset doctfinal.png)
    const img = new Image();
    img.src = "/formato.png";
    img.crossOrigin = "anonymous";

    await new Promise((resolve, reject)=>{
      img.onload = ()=>resolve();
      img.onerror = ()=>reject(new Error("No se pudo cargar la imagen del formulario."));
    });

    // draw image into a canvas at its natural size to preserve aspect and avoid browser scaling artifacts
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext('2d');
    // ensure white background (in case image has transparency)
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0,0,canvas.width,canvas.height);
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

    // get a PNG dataURL from canvas
    const dataUrl = canvas.toDataURL('image/png');

    // Add a new page and draw the rasterized PNG, preserving aspect ratio and fitting within margins
    doc.addPage();
    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    // Use 0.2 cm left/right and larger top/bottom margins for the second page
    // left/right = 0.2 cm (5.6693 pt), top/bottom = 1.5 cm (42.51975 pt)
    const marginLR = 5.6693; // 0.2 cm
    const marginTop = 42.51975; // 1.5 cm
    const marginBottom = 42.51975; // 1.5 cm

    const maxW = pageWidth - marginLR * 2;
    // available height between the top and bottom margins
    const maxH = pageHeight - marginTop - marginBottom;

    // First, draw a solid white rectangle covering the printable area to guarantee a white background
    doc.setFillColor(255, 255, 255);
    // Draw rectangle covering the full page to be safe
    doc.rect(0, 0, pageWidth, pageHeight, 'F');

    const iw = canvas.width;
    const ih = canvas.height;
    // compute scaled size preserving aspect ratio
    let drawW = maxW;
    let drawH = (iw && ih) ? (maxW * ih / iw) : maxH;
    if(drawH > maxH){
      drawH = maxH;
      drawW = (iw && ih) ? (maxH * iw / ih) : maxW;
    }
    // position using the left/right margins and the larger top/bottom margins (center vertically within available area)
    const x = marginLR + (maxW - drawW) / 2;
    const y = marginTop + (maxH - drawH) / 2;

    // Add the rasterized PNG (use 'PNG' format)
    doc.addImage(dataUrl, 'PNG', x, y, drawW, drawH);
  }catch(err){
    console.warn("No se agregó la segunda hoja con el formulario:", err);
    // proceed without form page
  }

  doc.save("formato_mejorado.pdf");
  showMessage(`PDF generado (${toExport.length} registros).`, false);
});

// Export to Excel: uses xlsx library to create workbook from currently selected (or filtered) rows
exportExcelBtn.addEventListener("click", (ev)=>{
  ev.preventDefault();
  if(!filtered || filtered.length === 0){
    showMessage("No hay registros para exportar.", true);
    return;
  }
  // choose selected rows, otherwise all filtered
  let toExport = filtered.filter(r => selectedKeys.has(makeKeyForRow(r)));
  if(toExport.length === 0){
    toExport = filtered.slice();
  }

  // Build worksheet data (header + rows). Use same logical ordering as UI: Folio, Cliente, Chofer (efectivo), Hora captura, Crédito o Contado, No. de Recibo, Observaciones
  const header = ["Folio / ID","Cliente / Nombre","Chofer","Hora captura","Crédito o Contado","No. de Recibo","Observaciones"];
  const data = [header];
  toExport.forEach(r=>{
    data.push([
      r.a && r.a.toString().trim() ? r.a : "",
      r.b && r.b.toString().trim() ? r.b : "",
      r.n_eff && r.n_eff.toString().trim() ? r.n_eff : "",
      r.m && r.m.toString().trim() ? r.m : "",
      // Crédito o Contado
      r.c && r.c.toString().trim() ? r.c : "",
      // No. de Recibo
      r.d && r.d.toString().trim() ? r.d : "",
      // Observaciones - always blank per requirement
      ""
    ]);
  });

  // Create workbook and worksheet
  try{
    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Registros");
    // Generate binary and trigger download
    const wbout = XLSX.write(wb, {bookType:'xlsx', type:'array'});
    const blob = new Blob([wbout], {type:"application/octet-stream"});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "registros_exportados.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showMessage(`Excel generado (${toExport.length} registros).`, false);
  }catch(err){
    console.error("Error exportando Excel:", err);
    showMessage("Error al generar Excel.", true);
  }
});

// --- Assign driver modal behavior and logic ---

function openAssignModal(){
  // reset input but keep chosen folios
  assignModal.setAttribute("aria-hidden", "false");
  assignModal.style.display = "flex";
  folioSearch.focus();
  renderChosenList();
}

function closeAssignModal(){
  assignModal.setAttribute("aria-hidden", "true");
  assignModal.style.display = "none";
  // clear temporary search input
  folioSearch.value = "";
  // ensure suggestion box is closed when modal closes
  closeFolioSuggestions();
}

function renderChosenList(){
  chosenList.innerHTML = "";
  if(chosenFolios.size === 0){
    chosenList.textContent = "Ningún folio elegido";
    return;
  }
  const frag = document.createDocumentFragment();
  // build a candidates set for quick membership test
  const candidatesSet = new Set(folioCandidates());
  chosenFolios.forEach(folio=>{
    const item = document.createElement("div");
    // mark as nomatch when folio not found among loaded candidates
    const isMatch = candidatesSet.has(folio);
    item.className = "chosen-item" + (isMatch ? "" : " nomatch");
    // show the folio text
    const textSpan = document.createElement("span");
    textSpan.textContent = folio;
    item.appendChild(textSpan);

    const btn = document.createElement("button");
    btn.textContent = "✕";
    btn.title = "Quitar";
    btn.onclick = (e)=>{
      e.stopPropagation();
      chosenFolios.delete(folio);
      renderChosenList();
    };
    item.appendChild(btn);
    frag.appendChild(item);
  });
  chosenList.appendChild(frag);
}

/*
 Enhanced folio search with autocomplete suggestions.
 - Shows matching folios from loaded rows as the user types.
 - Click a suggestion to add it to chosen folios.
 - Press Enter keeps existing behavior (adds typed value).
*/
const suggestionBox = document.createElement('div');
// use fixed positioning so the suggestion box reliably appears over the modal and other elements
suggestionBox.className = 'filter-dropdown';
suggestionBox.style.position = 'fixed';
suggestionBox.style.zIndex = '99999';
suggestionBox.style.maxHeight = '160px';
suggestionBox.style.overflow = 'auto';
suggestionBox.style.display = 'none';
// append to document body
document.body.appendChild(suggestionBox);

function closeFolioSuggestions(){
  suggestionBox.style.display = 'none';
  suggestionBox.innerHTML = '';
}

// Position suggestionBox using fixed coordinates from getBoundingClientRect so it stays aligned in the viewport
function showFolioSuggestions(matches, anchorEl){
  suggestionBox.innerHTML = '';
  if(!matches || matches.length === 0){
    closeFolioSuggestions();
    return;
  }
  matches.forEach(m=>{
    const btn = document.createElement('button');
    btn.textContent = m;
    btn.onclick = (ev)=>{
      ev.stopPropagation();
      const v = m.toString().trim();
      if(v && !chosenFolios.has(v)){
        chosenFolios.add(v);
        renderChosenList();
      }
      folioSearch.value = "";
      closeFolioSuggestions();
      folioSearch.focus();
    };
    suggestionBox.appendChild(btn);
  });
  // position suggestionBox under the anchor element (folioSearch) using fixed coordinates
  const rect = anchorEl.getBoundingClientRect();
  // left and top as fixed viewport coordinates; small offset for spacing
  suggestionBox.style.left = `${rect.left}px`;
  suggestionBox.style.top = `${rect.bottom + 6}px`;
  suggestionBox.style.minWidth = `${Math.max(160, rect.width)}px`;
  suggestionBox.style.display = 'block';
  // ensure it's visible on mobile by scrolling the input into view
  try { anchorEl.scrollIntoView({block: 'nearest', inline: 'nearest'}); } catch(e){}
}

// Build unique folio list from rows (column a)
function folioCandidates(){
  const s = new Set();
  rows.forEach(r=>{
    const v = (r.a || "").toString().trim();
    if(v) s.add(v);
  });
  return Array.from(s);
}

// Update suggestions on input
folioSearch.addEventListener("input", (e)=>{
  const q = (folioSearch.value || "").toString().trim();
  const candidates = folioCandidates();
  // update exact-match icon: show check if exact match, cross if non-empty and no exact match, hide if empty
  if(!q){
    closeFolioSuggestions();
    if(folioMatchIcon){
      folioMatchIcon.style.display = 'none';
      folioMatchIcon.className = '';
      folioMatchIcon.textContent = '';
    }
    return;
  }
  const exactMatch = candidates.includes(q);
  if(folioMatchIcon){
    folioMatchIcon.style.display = 'inline-block';
    folioMatchIcon.className = exactMatch ? 'match' : 'nomatch';
    folioMatchIcon.textContent = exactMatch ? '✓' : '✕';
  }

  const qLower = q.toLowerCase();
  // prefer prefix matches first, then includes
  const prefix = [];
  const includes = [];
  candidates.forEach(c=>{
    const cl = c.toLowerCase();
    if(cl.startsWith(qLower)) prefix.push(c);
    else if(cl.includes(qLower)) includes.push(c);
  });
  const matches = prefix.concat(includes).slice(0, 30); // cap results
  if(matches.length > 0){
    showFolioSuggestions(matches, folioSearch);
  }else{
    closeFolioSuggestions();
  }
});

// Keep Enter behavior: add typed value
folioSearch.addEventListener("keydown", (e)=>{
  if(e.key === "Enter"){
    e.preventDefault();
    const v = (folioSearch.value || "").toString().trim();
    if(!v){
      return;
    }
    // Add unique
    if(!chosenFolios.has(v)){
      chosenFolios.add(v);
      renderChosenList();
    }
    folioSearch.value = "";
    closeFolioSuggestions();
    // reset icon after adding/clearing
    if(folioMatchIcon){
      folioMatchIcon.style.display = 'none';
      folioMatchIcon.className = '';
      folioMatchIcon.textContent = '';
    }
  } else if(e.key === "Escape"){
    closeFolioSuggestions();
  }
});

// Close suggestions clicking elsewhere — allow clicks inside modal panel and suggestionBox
document.addEventListener('click', (ev)=>{
  const target = ev.target;
  if(target === folioSearch) return;
  if(suggestionBox.contains(target)) return;
  // also allow clicks inside modal-panel to not immediately close if interacting with other modal controls
  const modalPanel = assignModal.querySelector('.modal-panel') || assignModal;
  if(modalPanel && modalPanel.contains(target)) return;
  closeFolioSuggestions();
});

// open modal on button click
assignBtn.addEventListener("click", (e)=>{
  e.preventDefault();
  openAssignModal();
});

// close modal on backdrop or close buttons
document.querySelectorAll('[data-close="true"]').forEach(btn=>{
  btn.addEventListener("click", (ev)=>{
    ev.preventDefault();
    closeAssignModal();
  });
});

// Clicking outside panel closes (backdrop has data-close)
assignModal.addEventListener("click", (ev)=>{
  if(ev.target && ev.target.getAttribute && ev.target.getAttribute("data-close") === "true"){
    closeAssignModal();
  }
});

// Apply assignment: assign manualDriverName to rows matching chosen folios (by column A / r.a)
applyAssignBtn.addEventListener("click", (ev)=>{
  ev.preventDefault();
  const driver = (manualDriverName.value || "").toString().trim();
  if(!driver){
    showMessage("Escribe el nombre del chofer antes de asignar.", true);
    return;
  }
  if(chosenFolios.size === 0){
    showMessage("Elige al menos un folio para asignar.", true);
    return;
  }

  // Assign: mutate rows where r.a matches any chosen folio
  const folioSet = new Set(Array.from(chosenFolios));
  let changed = 0;
  rows.forEach(r=>{
    if(folioSet.has((r.a || "").toString())){
      // store manual assignment separately so it always takes precedence
      r.n_manual = driver;
      // recompute n_eff with manual precedence
      r.n_eff = computeNEff(r.n_manual, r.n, r.p, r.f, r.l);
      changed++;
    }
  });

  // Clear chosen and inputs, update UI
  chosenFolios.clear();
  renderChosenList();
  manualDriverName.value = "";
  closeAssignModal();

  // Refresh filters/options and re-render
  populateStatusFilter();
  applyFilters();
  showMessage(`Chofer asignado a ${changed} folio(s).`, false);
});

/* Initialize UI and hide splash when ready */
showMessage("");
setCount(0);

// Hide splash after a short delay or when user interacts; ensure smooth fade
function hideSplash(delay = 1200){
  const splash = document.getElementById('splash');
  if(!splash) return;
  setTimeout(()=>{
    splash.classList.add('hidden');
    // remove from DOM after transition to avoid lingering
    setTimeout(()=>{ try{ splash.remove(); }catch(e){} }, 500);
  }, delay);
}
// start hide timer once module is initialized
hideSplash(1200);

// also hide splash early if user clicks/taps anywhere (improves perceived responsiveness)
document.addEventListener('pointerdown', ()=> hideSplash(200));