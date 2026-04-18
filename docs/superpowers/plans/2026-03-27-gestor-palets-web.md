# Gestor de Palés Web — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a single `index.html` file with a full pallet manager app (verde CBRE style, tabbed layout, localStorage persistence, Excel import/export) deployable on SharePoint.

**Architecture:** Single self-contained `index.html` with embedded CSS and JS. Data stored in `localStorage` as a JSON array. SheetJS loaded from CDN for Excel read/write. No build tools, no backend.

**Tech Stack:** Vanilla HTML5, CSS3, JavaScript (ES6+), SheetJS 0.20 (CDN), localStorage API.

**Spec:** `docs/superpowers/specs/2026-03-27-gestor-palets-web-design.md`

---

## File Structure

```
gestor_palets/
├── index.html          ← CREATE: full app (all tasks write here)
└── logo_cbre.png       ← EXISTING: referenced in header
```

All tasks edit the same `index.html`. Each task adds a complete, working section on top of the previous one.

---

### Task 1: HTML skeleton + CSS + tabs navigation

**Files:**
- Create: `index.html`

- [ ] **Step 1: Create `index.html` with full skeleton**

```html
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Gestor de Palés — CBRE</title>
<style>
* { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; background: #f4f6f8; color: #222; font-size: 14px; }

/* HEADER */
.header { background: #006747; color: #fff; padding: 12px 24px; display: flex; align-items: center; gap: 16px; box-shadow: 0 2px 6px rgba(0,0,0,0.2); }
.header .logo-text { background: #fff; color: #006747; font-weight: 900; font-size: 13px; padding: 4px 10px; border-radius: 4px; letter-spacing: 1px; }
.header img.logo-img { height: 40px; }
.header h1 { font-size: 18px; font-weight: 600; }
.header .copyright { font-size: 11px; opacity: 0.75; margin-left: auto; }

/* TABS */
.tabs { background: #004d35; display: flex; padding: 0 24px; }
.tab-btn { padding: 10px 22px; color: #a8d5c2; font-size: 13px; cursor: pointer; border: none; background: transparent; border-bottom: 3px solid transparent; transition: all 0.15s; }
.tab-btn:hover { color: #fff; }
.tab-btn.active { color: #fff; border-bottom-color: #fff; background: rgba(255,255,255,0.08); }

/* TAB PANELS */
.tab-panel { display: none; padding: 20px 24px; max-width: 1200px; margin: 0 auto; }
.tab-panel.active { display: block; }

/* FOOTER */
.footer { text-align: center; padding: 16px; font-size: 11px; color: #aaa; margin-top: 24px; border-top: 1px solid #e0e0e0; }

/* TOOLBAR */
.toolbar { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 14px; }
.btn { padding: 7px 14px; border: none; border-radius: 5px; font-size: 13px; cursor: pointer; font-weight: 500; transition: opacity 0.15s; }
.btn:disabled { opacity: 0.4; cursor: not-allowed; }
.btn-primary { background: #006747; color: #fff; }
.btn-primary:hover:not(:disabled) { background: #005238; }
.btn-secondary { background: #fff; color: #333; border: 1px solid #ccc; }
.btn-secondary:hover:not(:disabled) { background: #f5f5f5; }
.btn-danger { background: #fff; color: #c0392b; border: 1px solid #e8c8c8; }
.btn-danger:hover:not(:disabled) { background: #fdf0f0; }
.btn-warning { background: #fff; color: #856404; border: 1px solid #f0d070; }
.btn-warning:hover:not(:disabled) { background: #fffbeb; }

/* SEARCH BAR */
.search-bar { margin-left: auto; display: flex; gap: 8px; align-items: center; }
.search-bar input { padding: 7px 12px; border: 1px solid #ccc; border-radius: 5px; font-size: 13px; width: 240px; outline: none; }
.search-bar input:focus { border-color: #006747; }
.search-bar select { padding: 7px 10px; border: 1px solid #ccc; border-radius: 5px; font-size: 13px; background: #fff; cursor: pointer; }

/* TABLE */
.table-wrap { background: #fff; border-radius: 8px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); overflow: auto; }
table { width: 100%; border-collapse: collapse; font-size: 13px; }
thead tr { background: #006747; color: #fff; }
thead th { padding: 10px 12px; text-align: left; font-weight: 600; white-space: nowrap; }
tbody tr { border-bottom: 1px solid #f0f0f0; cursor: pointer; transition: background 0.1s; }
tbody tr:hover { background: #f0f9f5; }
tbody tr.selected { background: #d4edda !important; }
tbody tr.row-eliminado td { color: #999; }
tbody td { padding: 9px 12px; }
.badge { display: inline-block; padding: 2px 9px; border-radius: 12px; font-size: 11px; font-weight: 600; }
.badge-activo { background: #d4edda; color: #155724; }
.badge-eliminado { background: #f8d7da; color: #721c24; }
.table-footer { font-size: 12px; color: #888; margin-top: 8px; text-align: right; }

/* STATS */
.stats-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; margin-bottom: 24px; }
.stat-card { background: #fff; border-radius: 8px; padding: 18px 20px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); border-left: 4px solid #006747; }
.stat-card .stat-value { font-size: 32px; font-weight: 700; color: #006747; }
.stat-card .stat-label { font-size: 12px; color: #666; margin-top: 2px; }
.stat-card.stat-eliminado .stat-value { color: #c0392b; }
.stat-card.stat-eliminado { border-color: #c0392b; }
.stat-card.stat-ubicaciones .stat-value { color: #2980b9; }
.stat-card.stat-ubicaciones { border-color: #2980b9; }
.section-title { font-size: 15px; font-weight: 600; color: #333; margin-bottom: 12px; }

/* IMPORT/EXPORT */
.ie-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
.ie-card { background: #fff; border-radius: 8px; padding: 24px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); }
.ie-card h3 { color: #006747; margin-bottom: 8px; font-size: 15px; }
.ie-card p { font-size: 13px; color: #666; margin-bottom: 16px; line-height: 1.5; }
.ie-card .btn-group { display: flex; flex-direction: column; gap: 10px; }
.file-input-hidden { display: none; }

/* MODAL */
.modal-overlay { position: fixed; inset: 0; background: rgba(0,0,0,0.45); display: none; align-items: center; justify-content: center; z-index: 200; }
.modal-overlay.open { display: flex; }
.modal { background: #fff; border-radius: 10px; padding: 24px; width: 480px; max-width: 95vw; max-height: 90vh; overflow-y: auto; box-shadow: 0 8px 32px rgba(0,0,0,0.18); }
.modal h2 { font-size: 16px; color: #006747; margin-bottom: 16px; border-bottom: 2px solid #e8f5f1; padding-bottom: 10px; }
.form-group { margin-bottom: 14px; }
.form-group label { display: block; font-size: 12px; font-weight: 600; color: #555; margin-bottom: 4px; text-transform: uppercase; letter-spacing: 0.4px; }
.form-group input, .form-group select { width: 100%; padding: 8px 10px; border: 1px solid #ccc; border-radius: 5px; font-size: 13px; outline: none; }
.form-group input:focus { border-color: #006747; }
.form-group .hint { font-size: 11px; color: #888; margin-top: 3px; }
.items-list { border: 1px solid #ccc; border-radius: 5px; padding: 8px; min-height: 70px; margin-bottom: 8px; display: flex; flex-wrap: wrap; gap: 4px; align-content: flex-start; }
.item-tag { display: inline-flex; align-items: center; gap: 4px; background: #e8f5f1; color: #006747; padding: 3px 10px; border-radius: 12px; font-size: 12px; }
.item-tag .remove-item { cursor: pointer; color: #888; font-size: 15px; line-height: 1; margin-left: 2px; }
.item-tag .remove-item:hover { color: #c0392b; }
.item-add { display: flex; gap: 6px; }
.item-add input { flex: 1; padding: 7px 10px; border: 1px solid #ccc; border-radius: 5px; font-size: 13px; outline: none; }
.item-add input:focus { border-color: #006747; }
.item-add button { background: #006747; color: #fff; border: none; border-radius: 5px; padding: 7px 12px; font-size: 13px; cursor: pointer; }
.modal-footer { display: flex; justify-content: flex-end; gap: 8px; margin-top: 18px; padding-top: 14px; border-top: 1px solid #eee; }
.detail-row { display: flex; gap: 8px; margin-bottom: 10px; font-size: 13px; }
.detail-row .detail-label { font-weight: 600; color: #555; min-width: 100px; }
.detail-items { margin-top: 4px; }
.detail-items li { margin-left: 18px; margin-bottom: 3px; font-size: 13px; }
.confirm-msg { font-size: 13px; color: #333; line-height: 1.6; margin-bottom: 4px; }
.confirm-msg strong { color: #c0392b; }
</style>
</head>
<body>

<!-- HEADER -->
<div class="header">
  <img src="logo_cbre.png" alt="CBRE" class="logo-img" onerror="this.style.display='none';document.getElementById('logo-fallback').style.display='inline-block'">
  <span id="logo-fallback" class="logo-text" style="display:none">CBRE</span>
  <h1>Gestor de Palés</h1>
  <span class="copyright">© 2026 Juan José Fernández SoftWare</span>
</div>

<!-- TABS NAV -->
<div class="tabs">
  <button class="tab-btn active" onclick="showTab('palets', this)">📋 Palés</button>
  <button class="tab-btn" onclick="showTab('stats', this)">📊 Estadísticas</button>
  <button class="tab-btn" onclick="showTab('importexport', this)">🔄 Importar / Exportar</button>
</div>

<!-- TAB: PALÉS -->
<div id="tab-palets" class="tab-panel active">
  <div class="toolbar">
    <button class="btn btn-primary" onclick="openModalCrear()">+ Nuevo palé</button>
    <button class="btn btn-secondary" id="btn-editar" disabled onclick="openModalEditar()">✏️ Editar</button>
    <button class="btn btn-warning" id="btn-soft" disabled onclick="eliminarSoft()">🗂️ Eliminar (soft)</button>
    <button class="btn btn-danger" id="btn-perm" disabled onclick="eliminarPermanente()">🗑️ Eliminar</button>
    <button class="btn btn-secondary" id="btn-reactivar" disabled onclick="reactivar()">♻️ Reactivar</button>
    <div class="search-bar">
      <input type="text" id="search-input" placeholder="🔍 Buscar nombre, ubicación, info..." oninput="renderTable()">
      <select id="filter-estado" onchange="renderTable()">
        <option value="todos">Todos</option>
        <option value="activos">Solo Activos</option>
      </select>
    </div>
  </div>
  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>ID</th><th>Fecha</th><th>Nombre</th><th>Ubicación</th><th>Información</th><th>Estado</th>
        </tr>
      </thead>
      <tbody id="tabla-body"></tbody>
    </table>
  </div>
  <div class="table-footer" id="tabla-footer">0 palé(s)</div>
</div>

<!-- TAB: ESTADÍSTICAS -->
<div id="tab-stats" class="tab-panel">
  <div class="stats-grid">
    <div class="stat-card"><div class="stat-value" id="stat-total">0</div><div class="stat-label">Total palés</div></div>
    <div class="stat-card"><div class="stat-value" id="stat-activos">0</div><div class="stat-label">Activos</div></div>
    <div class="stat-card stat-eliminado"><div class="stat-value" id="stat-eliminados">0</div><div class="stat-label">Eliminados</div></div>
    <div class="stat-card stat-ubicaciones"><div class="stat-value" id="stat-ubicaciones">0</div><div class="stat-label">Ubicaciones únicas</div></div>
  </div>
  <div class="section-title">Palés activos por ubicación</div>
  <div class="table-wrap">
    <table>
      <thead><tr><th>Ubicación</th><th>Palés activos</th></tr></thead>
      <tbody id="stats-ubicaciones-body"></tbody>
    </table>
  </div>
</div>

<!-- TAB: IMPORTAR / EXPORTAR -->
<div id="tab-importexport" class="tab-panel">
  <div class="ie-grid">
    <div class="ie-card">
      <h3>📤 Exportar</h3>
      <p>Descarga todos los datos actuales. El Excel es compatible con el formato de la app Python anterior.</p>
      <div class="btn-group">
        <button class="btn btn-primary" onclick="exportarExcel()">Exportar a Excel (.xlsx)</button>
        <button class="btn btn-secondary" onclick="exportarJSON()">Exportar a JSON</button>
      </div>
    </div>
    <div class="ie-card">
      <h3>📥 Importar</h3>
      <p>Carga datos desde un fichero. <strong>Reemplaza todos los registros actuales.</strong> Haz una exportación antes si quieres conservar los datos.</p>
      <div class="btn-group">
        <button class="btn btn-secondary" onclick="document.getElementById('import-xlsx').click()">Importar desde Excel (.xlsx)</button>
        <button class="btn btn-secondary" onclick="document.getElementById('import-json').click()">Importar desde JSON</button>
        <input type="file" id="import-xlsx" class="file-input-hidden" accept=".xlsx" onchange="importarExcel(this)">
        <input type="file" id="import-json" class="file-input-hidden" accept=".json" onchange="importarJSON(this)">
      </div>
    </div>
  </div>
</div>

<!-- MODALES (vacíos por ahora, se rellenan en tareas siguientes) -->
<div id="modal-crear" class="modal-overlay"></div>
<div id="modal-editar" class="modal-overlay"></div>
<div id="modal-detalle" class="modal-overlay"></div>
<div id="modal-confirm" class="modal-overlay"></div>

<!-- FOOTER -->
<div class="footer">© 2026 Juan José Fernández SoftWare — Gestor de Palés v2.0</div>

<script>
// ── TAB NAVIGATION ──────────────────────────────────────────────
function showTab(name, btn) {
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('tab-' + name).classList.add('active');
  btn.classList.add('active');
  if (name === 'stats') renderStats();
}
</script>
</body>
</html>
```

- [ ] **Step 2: Verify in browser**

Open `index.html` in a browser. Expected:
- Green CBRE header with logo (or "CBRE" text fallback)
- 3 tabs visible, clicking switches panels
- All 3 panels render without JS errors (check browser console)
- Toolbar buttons visible in Palés tab (most disabled)

- [ ] **Step 3: Commit**

```bash
cd /Users/juanjo/gestor_palets
git add index.html
git commit -m "feat: add HTML skeleton, CSS and tab navigation"
```

---

### Task 2: Data layer (localStorage)

**Files:**
- Modify: `index.html` — add JS data functions inside `<script>` before `showTab`

- [ ] **Step 1: Add data layer functions**

Insert the following JS block inside `<script>`, before the `showTab` function:

```javascript
// ── DATA LAYER ───────────────────────────────────────────────────
const STORAGE_KEY = 'gestor_palets_data';

function loadData() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
  } catch (e) {
    return [];
  }
}

function saveData(data) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
}

function generateId(data) {
  if (data.length === 0) return 1;
  return Math.max(...data.map(p => p.id)) + 1;
}

function nowString() {
  const d = new Date();
  const pad = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function createPalet(nombre, ubicacion, informacion) {
  const data = loadData();
  const palet = { id: generateId(data), fecha: nowString(), nombre, ubicacion, informacion, estado: 'Activo' };
  data.push(palet);
  saveData(data);
  return palet;
}

function updatePalet(id, nombre, ubicacion, informacion) {
  const data = loadData();
  const idx = data.findIndex(p => p.id === id);
  if (idx === -1) return false;
  data[idx] = { ...data[idx], nombre, ubicacion, informacion };
  saveData(data);
  return true;
}

function softDelete(id) {
  const data = loadData();
  const idx = data.findIndex(p => p.id === id);
  if (idx === -1) return false;
  data[idx].estado = 'Eliminado';
  saveData(data);
  return true;
}

function permanentDelete(id) {
  const data = loadData().filter(p => p.id !== id);
  saveData(data);
}

function reactivatePalet(id) {
  const data = loadData();
  const idx = data.findIndex(p => p.id === id);
  if (idx === -1) return false;
  data[idx].estado = 'Activo';
  saveData(data);
  return true;
}

function normalizar(str) {
  return String(str).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}
```

- [ ] **Step 2: Test in browser console**

Open `index.html`, open DevTools → Console and run:

```javascript
createPalet('Palet Test', 'A-01-01', 'Cajas|plástico');
loadData(); // should show array with 1 item
updatePalet(1, 'Palet Renombrado', 'B-02-02', 'Cajas');
loadData(); // nombre should be 'Palet Renombrado'
softDelete(1);
loadData(); // estado should be 'Eliminado'
reactivatePalet(1);
loadData(); // estado should be 'Activo'
permanentDelete(1);
loadData(); // should be []
```

Expected: each call returns the correct result with no errors.

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add localStorage data layer (CRUD + soft delete)"
```

---

### Task 3: Render table + row selection + double-click detail stub

**Files:**
- Modify: `index.html` — add `renderTable()`, row selection logic, `selectedId` state

- [ ] **Step 1: Add table rendering and selection logic**

Add after the `normalizar` function, still inside `<script>`:

```javascript
// ── TABLE RENDERING ──────────────────────────────────────────────
let selectedId = null;

function infoDisplay(informacion) {
  const items = informacion ? informacion.split('|').map(s => s.trim()).filter(Boolean) : [];
  if (items.length === 0) return 'Sin información';
  if (items.length === 1) return items[0];
  return `${items.length} items`;
}

function renderTable() {
  const search = normalizar(document.getElementById('search-input').value || '');
  const filtroEstado = document.getElementById('filter-estado').value;
  let data = loadData();

  if (filtroEstado === 'activos') data = data.filter(p => p.estado === 'Activo');
  if (search) {
    data = data.filter(p =>
      normalizar(p.nombre).includes(search) ||
      normalizar(p.ubicacion).includes(search) ||
      normalizar(p.informacion).includes(search)
    );
  }

  const tbody = document.getElementById('tabla-body');
  tbody.innerHTML = '';
  data.forEach(p => {
    const tr = document.createElement('tr');
    if (p.estado === 'Eliminado') tr.classList.add('row-eliminado');
    if (p.id === selectedId) tr.classList.add('selected');
    tr.dataset.id = p.id;
    tr.innerHTML = `
      <td>${p.id}</td>
      <td>${p.fecha}</td>
      <td>${escHtml(p.nombre)}</td>
      <td>${escHtml(p.ubicacion)}</td>
      <td>${escHtml(infoDisplay(p.informacion))}</td>
      <td><span class="badge badge-${p.estado === 'Activo' ? 'activo' : 'eliminado'}">${p.estado}</span></td>
    `;
    tr.addEventListener('click', () => selectRow(p.id));
    tr.addEventListener('dblclick', () => openModalDetalle(p.id));
    tbody.appendChild(tr);
  });

  document.getElementById('tabla-footer').textContent = `Mostrando ${data.length} palé(s) · Doble clic para ver detalle`;
}

function escHtml(str) {
  return String(str).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function selectRow(id) {
  selectedId = (selectedId === id) ? null : id;
  renderTable();
  updateButtonStates();
}

function updateButtonStates() {
  const data = loadData();
  const palet = data.find(p => p.id === selectedId);
  const hasSel = !!palet;
  const isEliminado = palet && palet.estado === 'Eliminado';
  document.getElementById('btn-editar').disabled = !hasSel;
  document.getElementById('btn-soft').disabled = !hasSel || isEliminado;
  document.getElementById('btn-perm').disabled = !hasSel;
  document.getElementById('btn-reactivar').disabled = !hasSel || !isEliminado;
}

function openModalDetalle(id) {
  // stub — implemented in Task 8
  const p = loadData().find(x => x.id === id);
  if (p) alert(`ID: ${p.id}\nNombre: ${p.nombre}\nUbicación: ${p.ubicacion}\nEstado: ${p.estado}\nInfo: ${p.informacion}`);
}

// Init
document.addEventListener('DOMContentLoaded', () => { renderTable(); updateButtonStates(); });
```

- [ ] **Step 2: Verify in browser**

Reload `index.html`. Expected:
- Table renders with any existing localStorage data (or empty)
- Clicking a row highlights it and enables/disables buttons correctly
- Clicking selected row again deselects it
- Double-clicking shows an alert with pallet details
- Search input filters rows in real time
- Estado filter works

Run in console to add test data:
```javascript
createPalet('Palet A', 'A-01-01', 'Cajas|plástico'); renderTable();
createPalet('Palet B', 'B-02-02', 'Madera'); renderTable();
softDelete(1); renderTable();
```
Expected: 2 rows, first one in muted style with "Eliminado" badge. Selecting the Eliminado row enables "Reactivar" and disables "Eliminar (soft)".

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: render table with row selection and button state management"
```

---

### Task 4: Modal Crear palé

**Files:**
- Modify: `index.html` — populate `#modal-crear`, add `openModalCrear()`, `saveCrear()`

- [ ] **Step 1: Set modal HTML content and JS**

Replace `<div id="modal-crear" class="modal-overlay"></div>` with:

```html
<div id="modal-crear" class="modal-overlay">
  <div class="modal">
    <h2>✚ Nuevo palé</h2>
    <div class="form-group">
      <label>Nombre *</label>
      <input type="text" id="crear-nombre" placeholder="Ej: Palet Recepción A">
    </div>
    <div class="form-group">
      <label>Ubicación *</label>
      <input type="text" id="crear-ubicacion" placeholder="Ej: A-01-01">
      <div class="hint">Formato recomendado: ZONA-SECTOR-ALTURA</div>
    </div>
    <div class="form-group">
      <label>Información (items)</label>
      <div class="items-list" id="crear-items-list"></div>
      <div class="item-add">
        <input type="text" id="crear-item-input" placeholder="Escribe un item y pulsa Añadir o Enter">
        <button onclick="addItemToList('crear')">Añadir</button>
      </div>
    </div>
    <div class="modal-footer">
      <button class="btn btn-secondary" onclick="closeModal('modal-crear')">Cancelar</button>
      <button class="btn btn-primary" onclick="saveCrear()">Guardar</button>
    </div>
  </div>
</div>
```

Add these JS functions inside `<script>`:

```javascript
// ── MODAL HELPERS ────────────────────────────────────────────────
function closeModal(id) {
  document.getElementById(id).classList.remove('open');
}

function openModal(id) {
  document.getElementById(id).classList.add('open');
}

// Close modal when clicking outside
document.addEventListener('click', e => {
  if (e.target.classList.contains('modal-overlay')) closeModal(e.target.id);
});

// ── ITEMS LIST ───────────────────────────────────────────────────
function addItemToList(prefix) {
  const input = document.getElementById(`${prefix}-item-input`);
  const text = input.value.trim().replace(/\|/g, '');
  if (!text) return;
  const list = document.getElementById(`${prefix}-items-list`);
  const tag = document.createElement('span');
  tag.className = 'item-tag';
  tag.dataset.value = text;
  tag.innerHTML = `${escHtml(text)} <span class="remove-item" onclick="this.parentElement.remove()">×</span>`;
  list.appendChild(tag);
  input.value = '';
  input.focus();
}

function getItemsFromList(prefix) {
  return Array.from(document.querySelectorAll(`#${prefix}-items-list .item-tag`))
    .map(t => t.dataset.value).filter(Boolean).join('|');
}

function setItemsInList(prefix, informacion) {
  const list = document.getElementById(`${prefix}-items-list`);
  list.innerHTML = '';
  if (!informacion || informacion === 'Sin información') return;
  informacion.split('|').map(s => s.trim()).filter(Boolean).forEach(text => {
    const tag = document.createElement('span');
    tag.className = 'item-tag';
    tag.dataset.value = text;
    tag.innerHTML = `${escHtml(text)} <span class="remove-item" onclick="this.parentElement.remove()">×</span>`;
    list.appendChild(tag);
  });
}

// Enter key in item inputs
document.addEventListener('keydown', e => {
  if (e.key === 'Enter' && e.target.id === 'crear-item-input') addItemToList('crear');
  if (e.key === 'Enter' && e.target.id === 'editar-item-input') addItemToList('editar');
});

// ── MODAL CREAR ──────────────────────────────────────────────────
function openModalCrear() {
  document.getElementById('crear-nombre').value = '';
  document.getElementById('crear-ubicacion').value = '';
  document.getElementById('crear-items-list').innerHTML = '';
  document.getElementById('crear-item-input').value = '';
  openModal('modal-crear');
  setTimeout(() => document.getElementById('crear-nombre').focus(), 50);
}

function saveCrear() {
  const nombre = document.getElementById('crear-nombre').value.trim();
  const ubicacion = document.getElementById('crear-ubicacion').value.trim();
  const informacion = getItemsFromList('crear') || 'Sin información';
  if (!nombre) { alert('El nombre es obligatorio.'); return; }
  if (!ubicacion) { alert('La ubicación es obligatoria.'); return; }
  createPalet(nombre, ubicacion, informacion);
  closeModal('modal-crear');
  renderTable();
  updateButtonStates();
}
```

- [ ] **Step 2: Verify in browser**

Reload. Expected:
- Clicking `+ Nuevo palé` opens modal
- Clicking outside modal or "Cancelar" closes it
- Adding items with "Añadir" button or Enter key shows tags; clicking `×` removes them
- Saving with empty Nombre or Ubicación shows alert
- Saving valid data creates row in table, modal closes

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add create palet modal with dynamic items list"
```

---

### Task 5: Modal Editar palé

**Files:**
- Modify: `index.html` — populate `#modal-editar`, add `openModalEditar()`, `saveEditar()`

- [ ] **Step 1: Set modal HTML and JS**

Replace `<div id="modal-editar" class="modal-overlay"></div>` with:

```html
<div id="modal-editar" class="modal-overlay">
  <div class="modal">
    <h2>✏️ Editar palé</h2>
    <input type="hidden" id="editar-id">
    <div class="form-group">
      <label>Nombre *</label>
      <input type="text" id="editar-nombre" placeholder="Ej: Palet Recepción A">
    </div>
    <div class="form-group">
      <label>Ubicación *</label>
      <input type="text" id="editar-ubicacion" placeholder="Ej: A-01-01">
      <div class="hint">Formato recomendado: ZONA-SECTOR-ALTURA</div>
    </div>
    <div class="form-group">
      <label>Información (items)</label>
      <div class="items-list" id="editar-items-list"></div>
      <div class="item-add">
        <input type="text" id="editar-item-input" placeholder="Escribe un item y pulsa Añadir o Enter">
        <button onclick="addItemToList('editar')">Añadir</button>
      </div>
    </div>
    <div class="modal-footer">
      <button class="btn btn-secondary" onclick="closeModal('modal-editar')">Cancelar</button>
      <button class="btn btn-primary" onclick="saveEditar()">Guardar cambios</button>
    </div>
  </div>
</div>
```

Add JS functions inside `<script>`:

```javascript
// ── MODAL EDITAR ─────────────────────────────────────────────────
function openModalEditar() {
  if (!selectedId) return;
  const palet = loadData().find(p => p.id === selectedId);
  if (!palet) return;
  document.getElementById('editar-id').value = palet.id;
  document.getElementById('editar-nombre').value = palet.nombre || '';
  document.getElementById('editar-ubicacion').value = palet.ubicacion || '';
  setItemsInList('editar', palet.informacion);
  document.getElementById('editar-item-input').value = '';
  openModal('modal-editar');
  setTimeout(() => document.getElementById('editar-nombre').focus(), 50);
}

function saveEditar() {
  const id = parseInt(document.getElementById('editar-id').value);
  const nombre = document.getElementById('editar-nombre').value.trim();
  const ubicacion = document.getElementById('editar-ubicacion').value.trim();
  const informacion = getItemsFromList('editar') || 'Sin información';
  if (!nombre) { alert('El nombre es obligatorio.'); return; }
  if (!ubicacion) { alert('La ubicación es obligatoria.'); return; }
  updatePalet(id, nombre, ubicacion, informacion);
  closeModal('modal-editar');
  renderTable();
}
```

- [ ] **Step 2: Verify in browser**

Expected:
- Selecting a row and clicking "Editar" opens modal with pre-filled data
- Items list shows existing items as tags
- Saving updates the table row
- Button stays disabled when no row selected

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add edit palet modal with pre-filled items"
```

---

### Task 6: Confirm modal + Eliminar soft/permanente + Reactivar

**Files:**
- Modify: `index.html` — populate `#modal-confirm`, add `showConfirm()`, `eliminarSoft()`, `eliminarPermanente()`, `reactivar()`

- [ ] **Step 1: Set confirm modal HTML and JS**

Replace `<div id="modal-confirm" class="modal-overlay"></div>` with:

```html
<div id="modal-confirm" class="modal-overlay">
  <div class="modal" style="max-width:400px;">
    <h2 id="confirm-title">Confirmar</h2>
    <p class="confirm-msg" id="confirm-msg"></p>
    <div class="modal-footer">
      <button class="btn btn-secondary" onclick="closeModal('modal-confirm')">Cancelar</button>
      <button class="btn btn-danger" id="confirm-ok-btn" onclick="confirmCallback()">Confirmar</button>
    </div>
  </div>
</div>
```

Add JS inside `<script>`:

```javascript
// ── CONFIRM MODAL ────────────────────────────────────────────────
let _confirmCallback = null;

function showConfirm(title, msg, okLabel, callback) {
  document.getElementById('confirm-title').textContent = title;
  document.getElementById('confirm-msg').innerHTML = msg;
  document.getElementById('confirm-ok-btn').textContent = okLabel;
  _confirmCallback = callback;
  openModal('modal-confirm');
}

function confirmCallback() {
  closeModal('modal-confirm');
  if (_confirmCallback) _confirmCallback();
}

// ── OPERATIONS ───────────────────────────────────────────────────
function eliminarSoft() {
  if (!selectedId) return;
  const p = loadData().find(x => x.id === selectedId);
  if (!p) return;
  showConfirm(
    '🗂️ Eliminar palé (soft)',
    `¿Marcar como eliminado el palé <strong>${escHtml(p.nombre)}</strong> (ID ${p.id})?<br>Podrás reactivarlo después.`,
    'Eliminar (soft)',
    () => {
      softDelete(selectedId);
      selectedId = null;
      renderTable();
      updateButtonStates();
    }
  );
}

function eliminarPermanente() {
  if (!selectedId) return;
  const p = loadData().find(x => x.id === selectedId);
  if (!p) return;
  showConfirm(
    '🗑️ Eliminar permanentemente',
    `¿Eliminar <strong>de forma permanente</strong> el palé <strong>${escHtml(p.nombre)}</strong> (ID ${p.id})?<br><strong>Esta acción no se puede deshacer.</strong>`,
    'Eliminar definitivamente',
    () => {
      permanentDelete(selectedId);
      selectedId = null;
      renderTable();
      updateButtonStates();
    }
  );
}

function reactivar() {
  if (!selectedId) return;
  const p = loadData().find(x => x.id === selectedId);
  if (!p) return;
  showConfirm(
    '♻️ Reactivar palé',
    `¿Reactivar el palé <strong>${escHtml(p.nombre)}</strong> (ID ${p.id})?`,
    'Reactivar',
    () => {
      reactivatePalet(selectedId);
      renderTable();
      updateButtonStates();
    }
  );
}
```

- [ ] **Step 2: Verify in browser**

Expected:
- Clicking "Eliminar (soft)" on an active palet shows confirm modal with pallet name; confirming marks it as Eliminado
- Clicking "Eliminar" (permanente) shows confirm; confirming removes it from table
- Clicking "Reactivar" on an Eliminado palet shows confirm; confirming restores it to Activo
- All confirm modals close on "Cancelar" or clicking outside

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add confirm modal for soft delete, permanent delete and reactivate"
```

---

### Task 7: Modal Detalle (replace double-click stub)

**Files:**
- Modify: `index.html` — populate `#modal-detalle`, replace `openModalDetalle()` stub

- [ ] **Step 1: Set detalle modal HTML and replace stub function**

Replace `<div id="modal-detalle" class="modal-overlay"></div>` with:

```html
<div id="modal-detalle" class="modal-overlay">
  <div class="modal">
    <h2>📄 Detalle del palé</h2>
    <div id="detalle-content"></div>
    <div class="modal-footer">
      <button class="btn btn-secondary" onclick="closeModal('modal-detalle')">Cerrar</button>
    </div>
  </div>
</div>
```

Replace the `openModalDetalle` stub function with:

```javascript
function openModalDetalle(id) {
  const p = loadData().find(x => x.id === id);
  if (!p) return;
  const items = p.informacion ? p.informacion.split('|').map(s => s.trim()).filter(Boolean) : [];
  const itemsHtml = items.length > 0
    ? `<ol class="detail-items">${items.map(i => `<li>${escHtml(i)}</li>`).join('')}</ol>`
    : '<span style="color:#888">Sin información</span>';

  document.getElementById('detalle-content').innerHTML = `
    <div class="detail-row"><span class="detail-label">ID:</span><span>${p.id}</span></div>
    <div class="detail-row"><span class="detail-label">Fecha:</span><span>${p.fecha}</span></div>
    <div class="detail-row"><span class="detail-label">Nombre:</span><span>${escHtml(p.nombre)}</span></div>
    <div class="detail-row"><span class="detail-label">Ubicación:</span><span>${escHtml(p.ubicacion)}</span></div>
    <div class="detail-row"><span class="detail-label">Estado:</span><span class="badge badge-${p.estado === 'Activo' ? 'activo' : 'eliminado'}">${p.estado}</span></div>
    <div class="detail-row" style="flex-direction:column;">
      <span class="detail-label" style="margin-bottom:6px;">Información:</span>
      ${itemsHtml}
    </div>
  `;
  openModal('modal-detalle');
}
```

- [ ] **Step 2: Verify in browser**

Expected:
- Double-clicking any row opens the detail modal (not an alert)
- Items are shown as numbered list
- Single item shows as plain text
- Estado shows badge with correct color
- "Cerrar" and clicking outside close the modal

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add detail modal replacing alert stub"
```

---

### Task 8: Tab Estadísticas

**Files:**
- Modify: `index.html` — add `renderStats()` function

- [ ] **Step 1: Add renderStats function**

Add inside `<script>`:

```javascript
// ── STATS ────────────────────────────────────────────────────────
function renderStats() {
  const data = loadData();
  const activos = data.filter(p => p.estado === 'Activo');
  const eliminados = data.filter(p => p.estado === 'Eliminado');
  const ubicacionesUnicas = new Set(activos.map(p => p.ubicacion)).size;

  document.getElementById('stat-total').textContent = data.length;
  document.getElementById('stat-activos').textContent = activos.length;
  document.getElementById('stat-eliminados').textContent = eliminados.length;
  document.getElementById('stat-ubicaciones').textContent = ubicacionesUnicas;

  // Count by location
  const countMap = {};
  activos.forEach(p => { countMap[p.ubicacion] = (countMap[p.ubicacion] || 0) + 1; });
  const sorted = Object.entries(countMap).sort((a, b) => b[1] - a[1]);

  const tbody = document.getElementById('stats-ubicaciones-body');
  tbody.innerHTML = sorted.length === 0
    ? '<tr><td colspan="2" style="text-align:center;color:#888;padding:16px;">Sin datos</td></tr>'
    : sorted.map(([ubi, count]) => `<tr><td>${escHtml(ubi)}</td><td>${count}</td></tr>`).join('');
}
```

- [ ] **Step 2: Verify in browser**

Add a few pallets, then click "Estadísticas" tab. Expected:
- 4 stat cards show correct counts
- Table shows locations with counts sorted descending
- After marking a pallet as Eliminado and returning to Stats, numbers update

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add statistics tab with stat cards and location breakdown"
```

---

### Task 9: Importar / Exportar con SheetJS

**Files:**
- Modify: `index.html` — add SheetJS CDN script tag, add `exportarExcel()`, `exportarJSON()`, `importarExcel()`, `importarJSON()`

- [ ] **Step 1: Add SheetJS CDN**

Add inside `<head>`, before `</head>`:

```html
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.20.3/dist/xlsx.full.min.js"></script>
```

- [ ] **Step 2: Add export/import functions**

Add inside `<script>`:

```javascript
// ── EXPORT ───────────────────────────────────────────────────────
function exportarExcel() {
  const data = loadData();
  const rows = data.map(p => ({
    ID: p.id,
    Fecha: p.fecha,
    Nombre: p.nombre || '',
    'Ubicación': p.ubicacion,
    'Información': p.informacion,
    Estado: p.estado
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Palés');
  XLSX.writeFile(wb, 'palets.xlsx');
}

function exportarJSON() {
  const data = loadData();
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'palets_backup.json';
  a.click();
  URL.revokeObjectURL(a.href);
}

// ── IMPORT ───────────────────────────────────────────────────────
function importarExcel(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = '';
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const wb = XLSX.read(e.target.result, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws);
      const parsed = rows.map((r, i) => ({
        id: Number(r['ID']) || i + 1,
        fecha: String(r['Fecha'] || ''),
        nombre: String(r['Nombre'] || r['nombre'] || 'Sin nombre'),
        ubicacion: String(r['Ubicación'] || r['ubicacion'] || ''),
        informacion: String(r['Información'] || r['informacion'] || 'Sin información'),
        estado: String(r['Estado'] || r['estado'] || 'Activo')
      }));
      const current = loadData();
      showConfirm(
        '📥 Importar Excel',
        `Se importarán <strong>${parsed.length} registro(s)</strong>. Esto reemplazará los <strong>${current.length} registro(s) actuales</strong>. ¿Continuar?`,
        'Importar',
        () => { saveData(parsed); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
      );
    } catch (err) {
      alert('Error al leer el fichero Excel: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function importarJSON(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = '';
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const parsed = JSON.parse(e.target.result);
      if (!Array.isArray(parsed)) throw new Error('El fichero no contiene un array JSON válido.');
      const current = loadData();
      showConfirm(
        '📥 Importar JSON',
        `Se importarán <strong>${parsed.length} registro(s)</strong>. Esto reemplazará los <strong>${current.length} registro(s) actuales</strong>. ¿Continuar?`,
        'Importar',
        () => { saveData(parsed); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
      );
    } catch (err) {
      alert('Error al leer el fichero JSON: ' + err.message);
    }
  };
  reader.readAsText(file);
}
```

- [ ] **Step 3: Verify export in browser**

With some pallets loaded:
- Click "Exportar a Excel (.xlsx)" → file `palets.xlsx` downloads with columns ID, Fecha, Nombre, Ubicación, Información, Estado
- Click "Exportar a JSON" → file `palets_backup.json` downloads with valid JSON

- [ ] **Step 4: Verify import in browser**

- Click "Importar desde JSON", select the just-exported `palets_backup.json`
- Confirm modal shows record count; confirm imports data successfully
- Click "Importar desde Excel (.xlsx)", select `palets.xlsx`
- Confirm modal shows record count; confirm imports data successfully
- Test with the original `palets.xlsx` from the Python app (columns without `Nombre` → shows "Sin nombre")

- [ ] **Step 5: Commit**

```bash
git add index.html
git commit -m "feat: add Excel and JSON import/export via SheetJS"
```

---

### Task 10: Final polish + .gitignore

**Files:**
- Modify: `index.html` — minor UX improvements
- Modify: `.gitignore` — add `.superpowers/`

- [ ] **Step 1: Update .gitignore**

Check if `.gitignore` exists:
```bash
cat /Users/juanjo/gestor_palets/.gitignore 2>/dev/null || echo "(no .gitignore)"
```

If it exists, add `.superpowers/`. If not, create it with:
```
.superpowers/
__pycache__/
*.pyc
.DS_Store
```

- [ ] **Step 2: Add keyboard shortcut (Escape closes any open modal)**

Add inside `<script>`:

```javascript
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    ['modal-crear','modal-editar','modal-detalle','modal-confirm'].forEach(closeModal);
  }
});
```

- [ ] **Step 3: Verify full flow end to end**

Open `index.html` in browser. Run through this checklist:
1. Create 3 pallets with multiple items each
2. Search by name → table filters
3. Filter "Solo Activos" → only active show
4. Select row → edit → change name and add/remove items → save → table updates
5. Soft delete → row shows Eliminado badge in red
6. Reactivate the deleted row → back to Activo
7. Permanent delete → row disappears
8. Click Statistics tab → correct counts and location table
9. Export to Excel → open in Excel/LibreOffice, verify columns
10. Export to JSON → open file, verify structure
11. Import the exported Excel → confirm → data reloads
12. Escape key closes any open modal

- [ ] **Step 4: Commit**

```bash
git add index.html .gitignore
git commit -m "feat: add Escape key to close modals, update .gitignore"
```

---

## Self-Review

**Spec coverage check:**

| Spec requirement | Task |
|-----------------|------|
| Single `index.html` | Task 1 |
| Verde CBRE (#006747) | Task 1 |
| Logo CBRE | Task 1 |
| Copyright footer | Task 1 |
| localStorage persistence | Task 2 |
| Campo `nombre` | Task 2, 4, 5, 7 |
| Tab Palés — tabla con 6 columnas | Task 3 |
| Búsqueda texto libre (nombre+ubicación+info) | Task 3 |
| Filtro Todos/Solo Activos | Task 3 |
| Fila Eliminado en rojo, Activo en verde | Task 3 |
| Doble clic → modal detalle | Task 7 |
| Botones desactivados sin selección | Task 3 |
| Modal Crear (nombre, ubicación, items) | Task 4 |
| Modal Editar pre-rellenado | Task 5 |
| Eliminar soft con confirmación | Task 6 |
| Eliminar permanente con confirmación | Task 6 |
| Reactivar con confirmación | Task 6 |
| Tab Estadísticas — 4 cards + tabla ubicaciones | Task 8 |
| Exportar Excel + JSON | Task 9 |
| Importar Excel + JSON con confirmación | Task 9 |
| Compatibilidad Excel Python (campo Nombre → "Sin nombre") | Task 9 |
| Escape cierra modales | Task 10 |
| `.superpowers/` en .gitignore | Task 10 |

**Placeholder scan:** No TBDs, all steps contain complete code.

**Type consistency:** `selectedId` (number|null), `loadData()` returns array of `{id, fecha, nombre, ubicacion, informacion, estado}`. All tasks use same field names. `escHtml()` defined in Task 3, used in Tasks 4–9. `closeModal()`/`openModal()` defined in Task 4, used in Tasks 5–7, 9. No inconsistencies found.
