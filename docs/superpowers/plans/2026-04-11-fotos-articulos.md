# Fotos por Artículo — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Añadir una foto opcional por artículo dentro de cada palé, con gestión en los modales de crear/editar, visualización en detalle, y exportación/importación como ZIP.

**Architecture:** Los datos de artículos migran de string pipe-separated a JSON array con IDs únicos en localStorage. Las fotos se almacenan en IndexedDB (`gestor_palets_db`). La exportación genera un ZIP con el Excel + carpeta `fotos/`. Todo vive en un único `index.html`.

**Tech Stack:** Vanilla JS, IndexedDB API, JSZip (inlineado), SheetJS (ya inlineado), localStorage.

---

## Estructura de archivos

- **Modificar:** `index.html` (único archivo de la app)
- **Nuevo npm dep (solo para obtener el binario):** `jszip` — se inlinea en el HTML, no se usa en runtime como módulo

---

## Task 1: Inline JSZip

**Files:**
- Modify: `index.html` — añadir JSZip antes del `<script>` de la app

- [ ] **Step 1: Instalar jszip para obtener el fichero minificado**

```bash
cd /Users/juanjo/gestor_palets
npm install jszip
```

Esperado: aparece `node_modules/jszip/dist/jszip.min.js`

- [ ] **Step 2: Verificar que el fichero existe**

```bash
ls -lh node_modules/jszip/dist/jszip.min.js
```

Esperado: fichero de ~100KB

- [ ] **Step 3: Copiar contenido de jszip.min.js e inlinear en index.html**

Justo antes de la línea `<script>` que contiene `// ── DATA LAYER`, añadir:

```html
<script>
/* JSZip inlineado — https://stuk.github.io/jszip/ */
CONTENIDO_DE_node_modules/jszip/dist/jszip.min.js
</script>
```

Para copiar el contenido:
```bash
cat node_modules/jszip/dist/jszip.min.js
```

Pegar ese output entre los tags `<script>` y `</script>` nuevos, justo antes del script existente de la app.

- [ ] **Step 4: Verificar en el navegador**

Abrir `index.html` en el navegador. En la consola ejecutar:
```js
typeof JSZip  // esperado: "function"
```

- [ ] **Step 5: Commit**

```bash
git add index.html
git commit -m "feat: inline JSZip library"
```

---

## Task 2: Helpers del modelo de datos + migración

**Files:**
- Modify: `index.html` — añadir funciones al bloque `DATA LAYER` y actualizar `createPalet`, `updatePalet`, `infoDisplay`

- [ ] **Step 1: Añadir `generateItemId`, `parseInformacion`, `serializeInformacion` justo después de `function normalizar`**

Buscar en index.html:
```js
function normalizar(str) {
  return String(str).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}
```

Reemplazar con:
```js
function normalizar(str) {
  return String(str).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

function generateItemId() {
  return Math.random().toString(36).slice(2, 10);
}

function parseInformacion(informacion) {
  if (!informacion || informacion === 'Sin información') return [];
  if (informacion.startsWith('[')) {
    try { return JSON.parse(informacion); } catch(e) {}
  }
  // Formato legacy pipe-separated
  return informacion.split('|').map(s => s.trim()).filter(Boolean)
    .map(nombre => ({ id: generateItemId(), nombre }));
}

function serializeInformacion(items) {
  if (!items || items.length === 0) return 'Sin información';
  return JSON.stringify(items);
}
```

- [ ] **Step 2: Añadir `migrateData` justo después de `serializeInformacion`**

```js
function migrateData() {
  const data = loadData();
  let changed = false;
  data.forEach(p => {
    if (p.informacion && p.informacion !== 'Sin información' && !p.informacion.startsWith('[')) {
      p.informacion = serializeInformacion(parseInformacion(p.informacion));
      changed = true;
    }
  });
  if (changed) saveData(data);
}
```

- [ ] **Step 3: Actualizar `createPalet` para aceptar array de items**

Reemplazar:
```js
function createPalet(nombre, ubicacion, informacion) {
  const data = loadData();
  const palet = { id: generateId(data), fecha: nowString(), nombre, ubicacion, informacion, estado: 'Activo' };
  data.push(palet);
  saveData(data);
  return palet;
}
```

Con:
```js
function createPalet(nombre, ubicacion, items) {
  const data = loadData();
  const palet = { id: generateId(data), fecha: nowString(), nombre, ubicacion,
    informacion: serializeInformacion(items), estado: 'Activo' };
  data.push(palet);
  saveData(data);
  return palet;
}
```

- [ ] **Step 4: Actualizar `updatePalet` para aceptar array de items**

Reemplazar:
```js
function updatePalet(id, nombre, ubicacion, informacion) {
  const data = loadData();
  const idx = data.findIndex(p => p.id === id);
  if (idx === -1) return false;
  data[idx] = { ...data[idx], nombre, ubicacion, informacion };
  saveData(data);
  return true;
}
```

Con:
```js
function updatePalet(id, nombre, ubicacion, items) {
  const data = loadData();
  const idx = data.findIndex(p => p.id === id);
  if (idx === -1) return false;
  data[idx] = { ...data[idx], nombre, ubicacion, informacion: serializeInformacion(items) };
  saveData(data);
  return true;
}
```

- [ ] **Step 5: Actualizar `infoDisplay` para leer el nuevo formato**

Reemplazar:
```js
function infoDisplay(informacion) {
  const items = informacion ? informacion.split('|').map(s => s.trim()).filter(Boolean) : [];
  if (items.length === 0) return 'Sin información';
  if (items.length === 1) return items[0];
  return `${items.length} items`;
}
```

Con:
```js
function infoDisplay(informacion) {
  const items = parseInformacion(informacion);
  if (items.length === 0) return 'Sin información';
  if (items.length === 1) return items[0].nombre;
  return `${items.length} artículos`;
}
```

- [ ] **Step 6: Llamar a `migrateData` en el init**

Reemplazar:
```js
document.addEventListener('DOMContentLoaded', () => { renderTable(); updateButtonStates(); });
```

Con:
```js
document.addEventListener('DOMContentLoaded', () => { migrateData(); renderTable(); updateButtonStates(); });
```

- [ ] **Step 7: Verificar migración en el navegador**

Con datos existentes en localStorage, recargar la página y ejecutar en consola:
```js
JSON.parse(localStorage.getItem('gestor_palets_data'))[0].informacion
// esperado: string que empieza por "[{"id":
```

- [ ] **Step 8: Commit**

```bash
git add index.html
git commit -m "feat: migrate informacion field to JSON array with item IDs"
```

---

## Task 3: Capa IndexedDB

**Files:**
- Modify: `index.html` — añadir funciones IndexedDB en el bloque DATA LAYER

- [ ] **Step 1: Añadir funciones IndexedDB justo después de `migrateData`**

```js
// ── INDEXED DB (FOTOS) ───────────────────────────────────────────
let _db = null;

function openDB() {
  return new Promise((resolve, reject) => {
    if (_db) { resolve(_db); return; }
    if (!window.indexedDB) { reject(new Error('IndexedDB no soportado')); return; }
    const req = indexedDB.open('gestor_palets_db', 1);
    req.onupgradeneeded = e => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains('fotos')) {
        const store = db.createObjectStore('fotos', { keyPath: 'itemId' });
        store.createIndex('paletId', 'paletId', { unique: false });
      }
    };
    req.onsuccess = e => { _db = e.target.result; resolve(_db); };
    req.onerror = e => reject(e.target.error);
  });
}

async function getFoto(itemId) {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('fotos', 'readonly');
      const req = tx.objectStore('fotos').get(itemId);
      req.onsuccess = e => resolve(e.target.result || null);
      req.onerror = e => reject(e.target.error);
    });
  } catch(e) { return null; }
}

async function setFoto(itemId, paletId, blob, nombreArchivo) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('fotos', 'readwrite');
    const req = tx.objectStore('fotos').put({ itemId, paletId, blob, nombreArchivo });
    req.onsuccess = () => resolve();
    req.onerror = e => reject(e.target.error);
  });
}

async function deleteFoto(itemId) {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('fotos', 'readwrite');
      const req = tx.objectStore('fotos').delete(itemId);
      req.onsuccess = () => resolve();
      req.onerror = e => reject(e.target.error);
    });
  } catch(e) {}
}

async function deleteFotosByPaletId(paletId) {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('fotos', 'readwrite');
      const store = tx.objectStore('fotos');
      const idx = store.index('paletId');
      const req = idx.openCursor(IDBKeyRange.only(paletId));
      req.onsuccess = e => {
        const cursor = e.target.result;
        if (cursor) { cursor.delete(); cursor.continue(); }
        else resolve();
      };
      req.onerror = e => reject(e.target.error);
    });
  } catch(e) {}
}

async function getAllFotos() {
  try {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction('fotos', 'readonly');
      const req = tx.objectStore('fotos').getAll();
      req.onsuccess = e => resolve(e.target.result || []);
      req.onerror = e => reject(e.target.error);
    });
  } catch(e) { return []; }
}

async function limpiarFotosHuerfanas() {
  const data = loadData();
  const validIds = new Set();
  data.forEach(p => {
    parseInformacion(p.informacion).forEach(i => validIds.add(i.id));
  });
  const fotos = await getAllFotos();
  for (const f of fotos) {
    if (!validIds.has(f.itemId)) await deleteFoto(f.itemId);
  }
}
```

- [ ] **Step 2: Verificar en consola del navegador**

```js
// Abrir o crear la BD
openDB().then(db => console.log('DB ok:', db.name));
// Esperado: "DB ok: gestor_palets_db"

// Verificar el objectStore
openDB().then(db => console.log('Stores:', [...db.objectStoreNames]));
// Esperado: "Stores: ['fotos']"
```

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add IndexedDB layer for photo storage"
```

---

## Task 4: CSS para fotos

**Files:**
- Modify: `index.html` — añadir estilos al bloque `<style>`

- [ ] **Step 1: Añadir estilos de photo-btn, lightbox y detail-items-table**

Buscar el cierre del bloque de estilos de `.item-add input:focus`:
```css
.item-add input:focus { border-color: #006747; }
```

Reemplazar con:
```css
.item-add input:focus { border-color: #006747; }

/* FOTO BUTTONS EN ITEM TAGS */
.photo-btn { cursor: pointer; font-size: 13px; margin: 0 2px; opacity: 0.5; user-select: none; }
.photo-btn:hover { opacity: 1; }
.photo-btn.has-photo { opacity: 1; }

/* PHOTO MENU POPUP */
.photo-menu { background: #fff; border: 1px solid #ccc; border-radius: 6px; box-shadow: 0 4px 12px rgba(0,0,0,0.15); padding: 6px; display: flex; flex-direction: column; gap: 4px; min-width: 140px; }
.photo-menu button { padding: 6px 12px; border: none; border-radius: 4px; cursor: pointer; font-size: 12px; text-align: left; background: transparent; }
.photo-menu button:hover { background: #f0f0f0; }
.photo-menu .photo-menu-danger { color: #c0392b; }
.photo-menu .photo-menu-danger:hover { background: #fdf0f0; }

/* LIGHTBOX */
.lightbox-overlay { position: fixed; inset: 0; background: rgba(0,0,0,0.85); display: flex; align-items: center; justify-content: center; z-index: 500; cursor: zoom-out; }
.lightbox-img { max-width: 90vw; max-height: 90vh; object-fit: contain; border-radius: 4px; box-shadow: 0 8px 32px rgba(0,0,0,0.5); }

/* DETAIL ITEMS TABLE WITH PHOTOS */
.detail-items-table { width: 100%; border-collapse: collapse; margin-top: 4px; }
.detail-items-table td { padding: 6px 8px; vertical-align: middle; border-bottom: 1px solid #f0f0f0; }
.detail-items-table tr:last-child td { border-bottom: none; }
.detail-foto-cell { width: 72px; }
.detail-thumb { width: 60px; height: 60px; object-fit: cover; border-radius: 4px; cursor: zoom-in; border: 1px solid #e0e0e0; display: block; }
.detail-thumb-placeholder { width: 60px; height: 60px; background: #f0f0f0; border-radius: 4px; border: 1px dashed #ccc; display: flex; align-items: center; justify-content: center; color: #bbb; font-size: 20px; }
.detail-item-name { font-size: 13px; color: #333; }
```

- [ ] **Step 2: Verificar estilos cargados en el navegador**

Abrir DevTools > Elements y buscar `.lightbox-overlay` en los estilos. Confirmar que aparece.

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: add CSS for photo buttons, lightbox, and detail items table"
```

---

## Task 5: Sistema de item tags actualizado

**Files:**
- Modify: `index.html` — reescribir funciones de gestión de items

- [ ] **Step 1: Reemplazar `addItemToList`**

Reemplazar:
```js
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
```

Con:
```js
function createItemTag(prefix, itemId, nombre, hasFoto) {
  const tag = document.createElement('span');
  tag.className = 'item-tag';
  tag.dataset.id = itemId;
  tag.dataset.value = nombre;
  const fotoIcon = hasFoto ? '🖼️' : '📷';
  const fotoClass = hasFoto ? 'photo-btn has-photo' : 'photo-btn';
  const fotoTitle = hasFoto ? 'Foto asignada' : 'Sin foto';
  tag.innerHTML = `${escHtml(nombre)} <span class="${fotoClass}" title="${fotoTitle}" onclick="handlePhotoBtn('${escHtml(itemId)}','${prefix}')">${fotoIcon}</span><span class="remove-item" onclick="removeItemTag(this,'${escHtml(itemId)}','${prefix}')">×</span>`;
  return tag;
}

function addItemToList(prefix) {
  const input = document.getElementById(`${prefix}-item-input`);
  const text = input.value.trim().replace(/[\|]/g, '');
  if (!text) return;
  const itemId = generateItemId();
  const list = document.getElementById(`${prefix}-items-list`);
  list.appendChild(createItemTag(prefix, itemId, text, false));
  input.value = '';
  input.focus();
}
```

- [ ] **Step 2: Reemplazar `getItemsFromList`**

Reemplazar:
```js
function getItemsFromList(prefix) {
  return Array.from(document.querySelectorAll(`#${prefix}-items-list .item-tag`))
    .map(t => t.dataset.value).filter(Boolean).join('|');
}
```

Con:
```js
function getItemsFromList(prefix) {
  return Array.from(document.querySelectorAll(`#${prefix}-items-list .item-tag`))
    .map(t => ({ id: t.dataset.id, nombre: t.dataset.value }))
    .filter(i => i.id && i.nombre);
}
```

- [ ] **Step 3: Reemplazar `setItemsInList` (ahora async)**

Reemplazar:
```js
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
```

Con:
```js
async function setItemsInList(prefix, informacion) {
  const list = document.getElementById(`${prefix}-items-list`);
  list.innerHTML = '';
  const items = parseInformacion(informacion);
  for (const item of items) {
    const foto = await getFoto(item.id);
    list.appendChild(createItemTag(prefix, item.id, item.nombre, !!foto));
  }
}
```

- [ ] **Step 4: Añadir `removeItemTag` junto a las funciones de items**

Justo después de `setItemsInList`, añadir:
```js
function removeItemTag(el, itemId, prefix) {
  el.parentElement.remove();
  // Marcar foto para eliminación si existe (se ejecuta al guardar)
  pendingPhotos[prefix] = pendingPhotos[prefix] || {};
  pendingPhotos[prefix][itemId] = { action: 'delete' };
}
```

- [ ] **Step 5: Verificar en el navegador**

Abrir la app, click en "Nuevo palé", añadir un artículo. Verificar que aparece con el icono 📷 y el botón ×.

En consola:
```js
document.querySelectorAll('#crear-items-list .item-tag')[0]?.dataset
// esperado: {id: "xxxxxxxx", value: "nombre del artículo"}
```

- [ ] **Step 6: Commit**

```bash
git add index.html
git commit -m "feat: update item tags to carry IDs and photo buttons"
```

---

## Task 6: Estado pendiente de fotos y handlers

**Files:**
- Modify: `index.html` — añadir pendingPhotos y funciones de gestión de fotos

- [ ] **Step 1: Añadir `pendingPhotos` y funciones de foto justo antes del bloque `MODAL HELPERS`**

Buscar:
```js
// ── MODAL HELPERS ────────────────────────────────────────────────
```

Insertar antes:
```js
// ── PHOTO MANAGEMENT ─────────────────────────────────────────────
const pendingPhotos = { crear: {}, editar: {} };

function handlePhotoBtn(itemId, prefix) {
  const tag = document.querySelector(`#${prefix}-items-list .item-tag[data-id="${itemId}"]`);
  const btn = tag ? tag.querySelector('.photo-btn') : null;
  const hasFoto = btn && btn.classList.contains('has-photo');

  // Cerrar menú abierto si existe
  const existing = document.getElementById('photo-menu-popup');
  if (existing) { existing.remove(); if (hasFoto) return; }

  if (!hasFoto) {
    pickPhotoFile(itemId, prefix);
  } else {
    const menu = document.createElement('div');
    menu.id = 'photo-menu-popup';
    menu.className = 'photo-menu';
    menu.innerHTML = `
      <button onclick="viewPendingPhoto('${itemId}','${prefix}');document.getElementById('photo-menu-popup')?.remove()">👁 Ver</button>
      <button onclick="pickPhotoFile('${itemId}','${prefix}');document.getElementById('photo-menu-popup')?.remove()">🔄 Reemplazar</button>
      <button class="photo-menu-danger" onclick="clearPhotoFromTag('${itemId}','${prefix}');document.getElementById('photo-menu-popup')?.remove()">🗑 Quitar foto</button>
    `;
    document.body.appendChild(menu);
    const rect = btn.getBoundingClientRect();
    menu.style.cssText = `position:fixed;top:${rect.bottom + 4}px;left:${rect.left}px;z-index:300`;
    setTimeout(() => {
      document.addEventListener('click', function closeMenu(e) {
        if (!menu.contains(e.target) && e.target !== btn) {
          menu.remove();
          document.removeEventListener('click', closeMenu);
        }
      });
    }, 0);
  }
}

function pickPhotoFile(itemId, prefix) {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/*';
  input.onchange = e => {
    const file = e.target.files[0];
    if (!file) return;
    pendingPhotos[prefix] = pendingPhotos[prefix] || {};
    pendingPhotos[prefix][itemId] = { action: 'add', file };
    const tag = document.querySelector(`#${prefix}-items-list .item-tag[data-id="${itemId}"]`);
    if (tag) {
      const btn = tag.querySelector('.photo-btn');
      btn.textContent = '🖼️';
      btn.classList.add('has-photo');
      btn.title = 'Foto asignada';
    }
  };
  input.click();
}

function clearPhotoFromTag(itemId, prefix) {
  pendingPhotos[prefix] = pendingPhotos[prefix] || {};
  pendingPhotos[prefix][itemId] = { action: 'delete' };
  const tag = document.querySelector(`#${prefix}-items-list .item-tag[data-id="${itemId}"]`);
  if (tag) {
    const btn = tag.querySelector('.photo-btn');
    btn.textContent = '📷';
    btn.classList.remove('has-photo');
    btn.title = 'Sin foto';
  }
}

async function viewPendingPhoto(itemId, prefix) {
  const pending = (pendingPhotos[prefix] || {})[itemId];
  let url;
  if (pending && pending.action === 'add' && pending.file) {
    url = URL.createObjectURL(pending.file);
  } else {
    const foto = await getFoto(itemId);
    if (!foto) return;
    url = URL.createObjectURL(foto.blob);
  }
  openLightbox(url, true);
}

function openLightbox(url, revokeOnClose = false) {
  const overlay = document.createElement('div');
  overlay.className = 'lightbox-overlay';
  const img = document.createElement('img');
  img.className = 'lightbox-img';
  img.src = url;
  overlay.appendChild(img);
  overlay.addEventListener('click', () => {
    overlay.remove();
    if (revokeOnClose) URL.revokeObjectURL(url);
  });
  document.body.appendChild(overlay);
}
```

- [ ] **Step 2: Actualizar el handler de Escape para cerrar lightbox y menú**

Reemplazar:
```js
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    ['modal-crear','modal-editar','modal-detalle','modal-confirm'].forEach(closeModal);
  }
});
```

Con:
```js
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    ['modal-crear','modal-editar','modal-detalle','modal-confirm'].forEach(closeModal);
    document.querySelector('.lightbox-overlay')?.remove();
    document.getElementById('photo-menu-popup')?.remove();
  }
});
```

- [ ] **Step 3: Verificar en el navegador**

Abrir "Nuevo palé", añadir un artículo, hacer clic en 📷. Debe abrirse el selector de archivo. Seleccionar una imagen. El botón debe cambiar a 🖼️. Hacer clic en 🖼️ debe mostrar el menú con "Ver / Reemplazar / Quitar foto".

- [ ] **Step 4: Commit**

```bash
git add index.html
git commit -m "feat: add photo pending state, camera button handlers and lightbox"
```

---

## Task 7: Conectar fotos a los modales de crear y editar

**Files:**
- Modify: `index.html` — actualizar `openModalCrear`, `openModalEditar`, `saveCrear`, `saveEditar`, `confirmCallback`

- [ ] **Step 1: Actualizar `openModalCrear` para resetear fotos pendientes**

Reemplazar:
```js
function openModalCrear() {
  document.getElementById('crear-nombre').value = '';
  document.getElementById('crear-ubicacion').value = '';
  document.getElementById('crear-items-list').innerHTML = '';
  document.getElementById('crear-item-input').value = '';
  openModal('modal-crear');
  setTimeout(() => document.getElementById('crear-nombre').focus(), 50);
}
```

Con:
```js
function openModalCrear() {
  document.getElementById('crear-nombre').value = '';
  document.getElementById('crear-ubicacion').value = '';
  document.getElementById('crear-items-list').innerHTML = '';
  document.getElementById('crear-item-input').value = '';
  pendingPhotos.crear = {};
  openModal('modal-crear');
  setTimeout(() => document.getElementById('crear-nombre').focus(), 50);
}
```

- [ ] **Step 2: Actualizar `saveCrear` para persistir fotos (convertir a async)**

Reemplazar:
```js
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

Con:
```js
async function saveCrear() {
  const nombre = document.getElementById('crear-nombre').value.trim();
  const ubicacion = document.getElementById('crear-ubicacion').value.trim();
  const items = getItemsFromList('crear');
  if (!nombre) { alert('El nombre es obligatorio.'); return; }
  if (!ubicacion) { alert('La ubicación es obligatoria.'); return; }
  const palet = createPalet(nombre, ubicacion, items);
  // Persistir fotos pendientes
  for (const [itemId, pending] of Object.entries(pendingPhotos.crear)) {
    if (pending.action === 'add' && pending.file) {
      try { await setFoto(itemId, palet.id, pending.file, pending.file.name); } catch(e) { console.warn('No se pudo guardar foto:', e); }
    }
  }
  pendingPhotos.crear = {};
  closeModal('modal-crear');
  renderTable();
  updateButtonStates();
}
```

- [ ] **Step 3: Actualizar `openModalEditar` para cargar estado de fotos (convertir a async)**

Reemplazar:
```js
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
```

Con:
```js
async function openModalEditar() {
  if (!selectedId) return;
  const palet = loadData().find(p => p.id === selectedId);
  if (!palet) return;
  document.getElementById('editar-id').value = palet.id;
  document.getElementById('editar-nombre').value = palet.nombre || '';
  document.getElementById('editar-ubicacion').value = palet.ubicacion || '';
  document.getElementById('editar-item-input').value = '';
  pendingPhotos.editar = {};
  await setItemsInList('editar', palet.informacion);
  openModal('modal-editar');
  setTimeout(() => document.getElementById('editar-nombre').focus(), 50);
}
```

- [ ] **Step 4: Actualizar `saveEditar` para persistir/eliminar fotos (convertir a async)**

Reemplazar:
```js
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
  updateButtonStates();
}
```

Con:
```js
async function saveEditar() {
  const id = parseInt(document.getElementById('editar-id').value);
  const nombre = document.getElementById('editar-nombre').value.trim();
  const ubicacion = document.getElementById('editar-ubicacion').value.trim();
  const items = getItemsFromList('editar');
  if (!nombre) { alert('El nombre es obligatorio.'); return; }
  if (!ubicacion) { alert('La ubicación es obligatoria.'); return; }
  updatePalet(id, nombre, ubicacion, items);
  // Persistir/eliminar fotos pendientes
  for (const [itemId, pending] of Object.entries(pendingPhotos.editar)) {
    if (pending.action === 'add' && pending.file) {
      try { await setFoto(itemId, id, pending.file, pending.file.name); } catch(e) { console.warn('No se pudo guardar foto:', e); }
    } else if (pending.action === 'delete') {
      await deleteFoto(itemId);
    }
  }
  pendingPhotos.editar = {};
  await limpiarFotosHuerfanas();
  closeModal('modal-editar');
  renderTable();
  updateButtonStates();
}
```

- [ ] **Step 5: Hacer `confirmCallback` async-compatible**

Reemplazar:
```js
function confirmCallback() {
  closeModal('modal-confirm');
  const cb = _confirmCallback;
  _confirmCallback = null;
  if (cb) cb();
}
```

Con:
```js
async function confirmCallback() {
  closeModal('modal-confirm');
  const cb = _confirmCallback;
  _confirmCallback = null;
  if (cb) await cb();
}
```

- [ ] **Step 6: Verificar flujo completo crear palé con foto**

1. Click "Nuevo palé"
2. Rellenar nombre y ubicación
3. Añadir un artículo
4. Click en 📷 del artículo, seleccionar imagen → botón cambia a 🖼️
5. Click "Guardar"
6. Doble clic en el palé → modal de detalle (aún sin foto, se implementa en Task 8)
7. En consola: `getAllFotos().then(f => console.log(f))` → debe mostrar la foto guardada

- [ ] **Step 7: Commit**

```bash
git add index.html
git commit -m "feat: wire photo persistence to crear/editar modal save actions"
```

---

## Task 8: Modal de detalle con fotos y lightbox

**Files:**
- Modify: `index.html` — actualizar `openModalDetalle`, gestionar Object URLs

- [ ] **Step 1: Añadir gestión de Object URLs del detalle**

Buscar:
```js
// ── MODAL HELPERS ────────────────────────────────────────────────
function closeModal(id) {
  document.getElementById(id).classList.remove('open');
}
```

Reemplazar con:
```js
// ── MODAL HELPERS ────────────────────────────────────────────────
let _detailBlobUrls = [];

function closeModal(id) {
  document.getElementById(id).classList.remove('open');
  if (id === 'modal-detalle') {
    _detailBlobUrls.forEach(u => URL.revokeObjectURL(u));
    _detailBlobUrls = [];
  }
}
```

- [ ] **Step 2: Reemplazar `openModalDetalle` con versión async que carga fotos**

Reemplazar:
```js
function openModalDetalle(id) {
  const p = loadData().find(x => x.id === id);
  if (!p) return;
  const items = p.informacion ? p.informacion.split('|').map(s => s.trim()).filter(Boolean) : [];
  const itemsHtml = items.length > 0
    ? `<ol class="detail-items">${items.map(i => `<li>${escHtml(i)}</li>`).join('')}</ol>`
    : '<span style="color:#888">Sin información</span>';

  document.getElementById('detalle-content').innerHTML = `
    <div class="detail-row"><span class="detail-label">ID:</span><span>${p.id}</span></div>
    <div class="detail-row"><span class="detail-label">Fecha:</span><span>${escHtml(p.fecha)}</span></div>
    <div class="detail-row"><span class="detail-label">Nombre:</span><span>${escHtml(p.nombre)}</span></div>
    <div class="detail-row"><span class="detail-label">Ubicación:</span><span>${escHtml(p.ubicacion)}</span></div>
    <div class="detail-row"><span class="detail-label">Estado:</span><span class="badge badge-${p.estado === 'Activo' ? 'activo' : 'eliminado'}">${escHtml(p.estado)}</span></div>
    <div class="detail-row" style="flex-direction:column;">
      <span class="detail-label" style="margin-bottom:6px;">Información:</span>
      ${itemsHtml}
    </div>
  `;
  openModal('modal-detalle');
}
```

Con:
```js
async function openModalDetalle(id) {
  const p = loadData().find(x => x.id === id);
  if (!p) return;
  const items = parseInformacion(p.informacion);

  let itemsHtml;
  if (items.length === 0) {
    itemsHtml = '<span style="color:#888">Sin artículos</span>';
  } else {
    _detailBlobUrls.forEach(u => URL.revokeObjectURL(u));
    _detailBlobUrls = [];
    const rows = await Promise.all(items.map(async item => {
      const foto = await getFoto(item.id);
      let imgHtml;
      if (foto) {
        const url = URL.createObjectURL(foto.blob);
        _detailBlobUrls.push(url);
        imgHtml = `<img src="${url}" class="detail-thumb" onclick="openLightbox('${url}')" title="Ver foto">`;
      } else {
        imgHtml = '<div class="detail-thumb-placeholder">🖼</div>';
      }
      return `<tr><td class="detail-foto-cell">${imgHtml}</td><td class="detail-item-name">${escHtml(item.nombre)}</td></tr>`;
    }));
    itemsHtml = `<table class="detail-items-table">${rows.join('')}</table>`;
  }

  document.getElementById('detalle-content').innerHTML = `
    <div class="detail-row"><span class="detail-label">ID:</span><span>${p.id}</span></div>
    <div class="detail-row"><span class="detail-label">Fecha:</span><span>${escHtml(p.fecha)}</span></div>
    <div class="detail-row"><span class="detail-label">Nombre:</span><span>${escHtml(p.nombre)}</span></div>
    <div class="detail-row"><span class="detail-label">Ubicación:</span><span>${escHtml(p.ubicacion)}</span></div>
    <div class="detail-row"><span class="detail-label">Estado:</span><span class="badge badge-${p.estado === 'Activo' ? 'activo' : 'eliminado'}">${escHtml(p.estado)}</span></div>
    <div class="detail-row" style="flex-direction:column;">
      <span class="detail-label" style="margin-bottom:6px;">Artículos:</span>
      ${itemsHtml}
    </div>
  `;
  openModal('modal-detalle');
}
```

- [ ] **Step 3: Verificar flujo completo**

1. Crear un palé con artículos y fotos (Task 7)
2. Doble clic en el palé → modal de detalle
3. Los artículos con foto deben mostrar miniatura de 60×60px
4. Los artículos sin foto deben mostrar placeholder gris con 🖼
5. Clic en miniatura → abre lightbox con foto a tamaño completo
6. Clic en overlay o Escape → cierra lightbox

- [ ] **Step 4: Commit**

```bash
git add index.html
git commit -m "feat: show photos in detail modal with lightbox"
```

---

## Task 9: Limpieza al eliminar permanentemente

**Files:**
- Modify: `index.html` — actualizar callback de `eliminarPermanente`

- [ ] **Step 1: Actualizar el callback de `eliminarPermanente` para borrar fotos**

Reemplazar:
```js
    () => {
      permanentDelete(selectedId);
      selectedId = null;
      renderTable();
      updateButtonStates();
    }
  );
}
```

Nota: hay dos callbacks similares en el archivo (soft delete y permanent delete). Buscar el que está dentro de `eliminarPermanente`. Identificarlo por el contexto:

```js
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
```

Reemplazar el callback `() => { permanentDelete...` con:
```js
    async () => {
      await deleteFotosByPaletId(selectedId);
      permanentDelete(selectedId);
      await limpiarFotosHuerfanas();
      selectedId = null;
      renderTable();
      updateButtonStates();
    }
```

- [ ] **Step 2: Verificar**

1. Crear un palé con artículos y fotos
2. Seleccionar el palé → Eliminar permanentemente → Confirmar
3. En consola: `getAllFotos().then(f => console.log(f.length))` → debe ser 0 (o menos que antes)

- [ ] **Step 3: Commit**

```bash
git add index.html
git commit -m "feat: delete photos from IndexedDB on permanent palet deletion"
```

---

## Task 10: Exportar ZIP

**Files:**
- Modify: `index.html` — añadir `exportarZIP`, actualizar HTML del botón, actualizar `exportarExcel` para el ZIP

- [ ] **Step 1: Añadir función `exportarZIP` justo después de `exportarJSON`**

```js
async function exportarZIP() {
  const data = loadData();

  // Generar Excel con informacion como pipe-separated (compat legacy) + columna JSON para restore
  const rows = data.map(p => {
    const items = parseInformacion(p.informacion);
    return {
      ID: p.id,
      Fecha: p.fecha,
      Nombre: p.nombre || '',
      'Ubicación': p.ubicacion,
      'Información': items.map(i => i.nombre).join('|'),
      'InformaciónJSON': p.informacion,
      Estado: p.estado
    };
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Palés');
  const xlsxBuffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  // Obtener todas las fotos
  const fotos = await getAllFotos();

  // Construir ZIP
  const zip = new JSZip();
  zip.file('palets.xlsx', xlsxBuffer);

  if (fotos.length > 0) {
    const fotosFolder = zip.folder('fotos');
    for (const foto of fotos) {
      const safeName = foto.nombreArchivo.replace(/[^a-zA-Z0-9._-]/g, '_');
      fotosFolder.file(`${foto.paletId}_${foto.itemId}_${safeName}`, foto.blob);
    }
  }

  const blob = await zip.generateAsync({ type: 'blob' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  const today = new Date().toISOString().slice(0, 10);
  a.download = `palets_backup_${today}.zip`;
  a.click();
  URL.revokeObjectURL(a.href);
}
```

- [ ] **Step 2: Actualizar el botón de exportar Excel en el HTML**

Buscar:
```html
<button class="btn btn-primary" onclick="exportarExcel()">Exportar a Excel (.xlsx)</button>
```

Reemplazar con:
```html
<button class="btn btn-primary" onclick="exportarZIP()">Exportar ZIP (datos + fotos)</button>
```

- [ ] **Step 3: Verificar**

1. Crear un palé con artículos y al menos una foto
2. Click "Exportar ZIP (datos + fotos)"
3. Se descarga un fichero `.zip`
4. Abrir el ZIP — debe contener `palets.xlsx` y carpeta `fotos/` con las imágenes

- [ ] **Step 4: Commit**

```bash
git add index.html
git commit -m "feat: export ZIP with Excel data and photos folder"
```

---

## Task 11: Importar ZIP

**Files:**
- Modify: `index.html` — añadir `importarZIP`, añadir botón en HTML, actualizar imports existentes para limpiar fotos huérfanas

- [ ] **Step 1: Añadir función `importarZIP` justo después de `importarJSON`**

```js
async function importarZIP(input) {
  const file = input.files[0];
  if (!file) return;
  input.value = '';

  try {
    const zip = await JSZip.loadAsync(file);

    // Leer Excel
    const xlsxFile = zip.file('palets.xlsx');
    if (!xlsxFile) throw new Error('No se encontró palets.xlsx en el ZIP');
    const xlsxBuffer = await xlsxFile.async('arraybuffer');
    const wb = XLSX.read(xlsxBuffer, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws);

    const parsed = rows.map((r, i) => ({
      id: Number(r['ID']) || i + 1,
      fecha: String(r['Fecha'] || ''),
      nombre: String(r['Nombre'] || 'Sin nombre'),
      ubicacion: String(r['Ubicación'] || r['ubicacion'] || ''),
      informacion: r['InformaciónJSON']
        ? String(r['InformaciónJSON'])
        : serializeInformacion(
            String(r['Información'] || r['informacion'] || '')
              .split('|').map(s => s.trim()).filter(Boolean)
              .map(nombre => ({ id: generateItemId(), nombre }))
          ),
      estado: String(r['Estado'] || r['estado'] || 'Activo')
    }));

    // Leer fotos
    const fotoFiles = Object.values(zip.files)
      .filter(f => f.name.startsWith('fotos/') && !f.dir);

    const current = loadData();
    showConfirm(
      '📥 Importar ZIP',
      `Se importarán <strong>${parsed.length} palé(s)</strong> y <strong>${fotoFiles.length} foto(s)</strong>.<br>Esto reemplazará los <strong>${current.length} registro(s) actuales</strong>. ¿Continuar?`,
      'Importar',
      async () => {
        selectedId = null;
        // Eliminar todas las fotos existentes
        const existingFotos = await getAllFotos();
        for (const f of existingFotos) await deleteFoto(f.itemId);
        // Guardar nuevos datos
        saveData(parsed);
        // Guardar nuevas fotos
        for (const zipFile of fotoFiles) {
          // Nombre: fotos/{paletId}_{itemId}_{nombreOriginal}
          const basename = zipFile.name.replace('fotos/', '');
          const firstUs = basename.indexOf('_');
          const secondUs = basename.indexOf('_', firstUs + 1);
          if (firstUs === -1 || secondUs === -1) continue;
          const paletId = parseInt(basename.slice(0, firstUs));
          const itemId = basename.slice(firstUs + 1, secondUs);
          const nombreArchivo = basename.slice(secondUs + 1);
          if (!itemId || !nombreArchivo) continue;
          const blob = await zipFile.async('blob');
          await setFoto(itemId, paletId, blob, nombreArchivo);
        }
        renderTable();
        updateButtonStates();
        showTab('palets', document.querySelector('.tab-btn'));
      }
    );
  } catch (err) {
    alert('Error al leer el fichero ZIP: ' + err.message);
  }
}
```

- [ ] **Step 2: Actualizar imports de Excel y JSON para limpiar fotos huérfanas**

En `importarExcel`, localizar la callback del `showConfirm`:
```js
() => { selectedId = null; saveData(parsed); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
```

Reemplazar con:
```js
async () => { selectedId = null; saveData(parsed); await limpiarFotosHuerfanas(); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
```

En `importarJSON`, localizar la callback del `showConfirm`:
```js
() => { selectedId = null; saveData(parsed); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
```

Reemplazar con:
```js
async () => { selectedId = null; saveData(parsed); await limpiarFotosHuerfanas(); renderTable(); updateButtonStates(); showTab('palets', document.querySelector('.tab-btn')); }
```

- [ ] **Step 3: Añadir input y botón de importar ZIP en el HTML**

Buscar:
```html
        <button class="btn btn-secondary" onclick="document.getElementById('import-json').click()">Importar desde JSON</button>
        <input type="file" id="import-json" class="file-input-hidden" accept=".json" onchange="importarJSON(this)">
```

Reemplazar con:
```html
        <button class="btn btn-secondary" onclick="document.getElementById('import-json').click()">Importar desde JSON</button>
        <input type="file" id="import-json" class="file-input-hidden" accept=".json" onchange="importarJSON(this)">
        <button class="btn btn-secondary" onclick="document.getElementById('import-zip').click()">Importar desde ZIP (datos + fotos)</button>
        <input type="file" id="import-zip" class="file-input-hidden" accept=".zip" onchange="importarZIP(this)">
```

- [ ] **Step 4: Verificar ciclo completo exportar → importar**

1. Crear palés con artículos y fotos
2. Exportar ZIP
3. Borrar los palés (eliminar permanente) o limpiar localStorage manualmente
4. Importar el ZIP generado
5. Verificar que los palés aparecen con sus artículos
6. Doble clic → modal detalle → las fotos deben aparecer correctamente

- [ ] **Step 5: Verificar que importar Excel/JSON borra fotos huérfanas**

1. Tener palés con fotos en la app
2. Importar un Excel con datos distintos (IDs diferentes)
3. En consola: `getAllFotos().then(f => console.log(f.length))` → debe ser 0 (fotos huérfanas eliminadas)

- [ ] **Step 6: Commit final**

```bash
git add index.html
git commit -m "feat: import ZIP with photos restoration and cleanup orphaned photos on import"
```

---

## Verificación final de la feature completa

- [ ] Crear un palé con 3 artículos: 2 con foto, 1 sin foto
- [ ] Editar el palé: añadir foto al artículo 3, quitar foto del artículo 1, renombrar artículo 2
- [ ] Verificar en detalle: 2 fotos (artículos 2 y 3), 1 placeholder (artículo 1)
- [ ] Exportar ZIP, descomprimir, verificar estructura (`palets.xlsx` + `fotos/`)
- [ ] Vaciar localStorage y IndexedDB desde DevTools (Application > Storage > Clear site data)
- [ ] Importar el ZIP
- [ ] Verificar que los palés y fotos se restauran correctamente
- [ ] Eliminar el palé permanentemente y verificar `getAllFotos()` → array vacío
