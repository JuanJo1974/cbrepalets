# Mejoras campo Información y búsqueda — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Reemplazar el campo Información por una lista de items y añadir búsqueda por contenido de Información en la GUI.

**Architecture:** Solo se modifica `gui.py`. El campo `Información` se almacena en Excel como items separados por `|`. La GUI parsea y muestra los items apropiadamente. No hay cambios en `main.py` ni en el modelo de datos.

**Tech Stack:** Python 3, PyQt6, pandas, openpyxl (Excel)

---

## File Map

| File | Action | Responsibility |
|------|--------|---------------|
| `gui.py` | Modify | Toda la lógica de UI — diálogo de items, visualización en tabla, búsqueda por información |

---

### Task 1: Actualizar `DialogoPalet` — lista de items

**Files:**
- Modify: `gui.py` (clase `DialogoPalet`, líneas 67–102)

- [ ] **Step 1: Añadir `QListWidget` al import**

En `gui.py` línea 3, añadir `QListWidget` a la lista de imports:

```python
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QTableWidget, QTableWidgetItem, QLineEdit, QLabel,
    QDialog, QFormLayout, QDialogButtonBox, QMessageBox, QGroupBox,
    QStatusBar, QHeaderView, QComboBox, QListWidget
)
```

- [ ] **Step 2: Reescribir `DialogoPalet.__init__`**

Reemplazar todo el `__init__` de `DialogoPalet` con:

```python
def __init__(self, parent=None, palet=None, modo="crear"):
    super().__init__(parent)
    self.palet = palet
    self.modo = modo
    self.setWindowTitle("Crear Palé" if modo == "crear" else "Editar Palé")
    self.setMinimumWidth(400)

    layout = QVBoxLayout(self)

    # Campo Ubicación
    form = QFormLayout()
    self.input_ubicacion = QLineEdit()
    self.input_ubicacion.setPlaceholderText("Ej: A-01-01")
    form.addRow("Ubicación:", self.input_ubicacion)
    layout.addLayout(form)

    # Campo Información — lista de items
    lbl_info = QLabel("Información (items):")
    layout.addWidget(lbl_info)

    fila_add = QHBoxLayout()
    self.input_item = QLineEdit()
    self.input_item.setPlaceholderText("Escribe un item y pulsa Añadir")
    self.input_item.returnPressed.connect(self._añadir_item)
    btn_add = QPushButton("Añadir")
    btn_add.clicked.connect(self._añadir_item)
    fila_add.addWidget(self.input_item)
    fila_add.addWidget(btn_add)
    layout.addLayout(fila_add)

    self.lista_items = QListWidget()
    self.lista_items.setMinimumHeight(120)
    layout.addWidget(self.lista_items)

    btn_del = QPushButton("Eliminar item seleccionado")
    btn_del.clicked.connect(self._eliminar_item)
    layout.addWidget(btn_del)

    # Cargar datos existentes al editar
    if modo == "editar" and palet is not None:
        self.input_ubicacion.setText(str(palet.get("Ubicación", "")))
        info = str(palet.get("Información", ""))
        items = info.split("|") if info and info != "Sin información" else ([info] if info else [])
        for item in items:
            item = item.strip()
            if item:
                self.lista_items.addItem(item)

    botones = QDialogButtonBox(
        QDialogButtonBox.StandardButton.Ok |
        QDialogButtonBox.StandardButton.Cancel
    )
    botones.accepted.connect(self.accept)
    botones.rejected.connect(self.reject)
    layout.addWidget(botones)
```

- [ ] **Step 3: Añadir métodos `_añadir_item` y `_eliminar_item`**

Añadir dentro de la clase `DialogoPalet`, después de `__init__`:

```python
def _añadir_item(self):
    texto = self.input_item.text().strip().replace("|", "")
    if texto:
        self.lista_items.addItem(texto)
        self.input_item.clear()

def _eliminar_item(self):
    fila = self.lista_items.currentRow()
    if fila >= 0:
        self.lista_items.takeItem(fila)
```

- [ ] **Step 4: Actualizar `obtener_datos`**

Reemplazar el método `obtener_datos`:

```python
def obtener_datos(self):
    items = [self.lista_items.item(i).text() for i in range(self.lista_items.count())]
    informacion = "|".join(items) if items else "Sin información"
    return {
        "ubicacion": self.input_ubicacion.text().strip(),
        "informacion": informacion
    }
```

- [ ] **Step 5: Verificar manualmente**

Lanzar la app y probar:
- Crear un palé → se puede añadir varios items, eliminar uno, guardar
- Editar un palé con items → los items se cargan en la lista correctamente
- Guardar sin items → se guarda `"Sin información"`
- Escribir `|` en un item → el carácter se elimina automáticamente

```bash
cd /Users/juanjo/gestor_palets && python3 gui.py
```

- [ ] **Step 6: Commit**

```bash
cd /Users/juanjo/gestor_palets
git add gui.py
git commit -m "feat: reemplazar campo Información por lista de items en DialogoPalet"
```

---

### Task 2: Actualizar visualización en la tabla y doble clic

**Files:**
- Modify: `gui.py` (métodos `actualizar_tabla`, `_mostrar_detalle_palet`, `__init__` de `VentanaPrincipal`)

- [ ] **Step 1: Actualizar `actualizar_tabla` — columna Información**

En el método `actualizar_tabla`, localizar el bloque donde se rellena cada fila. Reemplazar la línea que escribe la columna de Información (índice 3):

Antes:
```python
self.tabla.setItem(i, 3, QTableWidgetItem(str(row["Información"])))
```

Después:
```python
info_raw = str(row["Información"])
items_info = [x.strip() for x in info_raw.split("|") if x.strip()]
info_display = f"{len(items_info)} items" if len(items_info) > 1 else (items_info[0] if items_info else "Sin información")
self.tabla.setItem(i, 3, QTableWidgetItem(info_display))
```

- [ ] **Step 2: Actualizar `_mostrar_detalle_palet` para lista numerada**

Reemplazar el método completo:

```python
def _mostrar_detalle_palet(self, palet):
    info_raw = str(palet['Información'])
    items = [x.strip() for x in info_raw.split("|") if x.strip()]
    if len(items) > 1:
        info_str = "\n".join(f"{i+1}. {item}" for i, item in enumerate(items))
    else:
        info_str = info_raw

    mensaje = f"""ID: {palet['ID']}
Fecha: {palet['Fecha']}
Ubicación: {palet['Ubicación']}
Estado: {palet['Estado']}

Información:
{info_str}"""
    QMessageBox.information(self, "Detalles del Palé", mensaje)
```

- [ ] **Step 3: Conectar señal `cellDoubleClicked` en `__init__`**

En `VentanaPrincipal.__init__`, después de `self.actualizar_tabla()`, añadir:

```python
self.tabla.cellDoubleClicked.connect(self._on_celda_doble_clic)
```

- [ ] **Step 4: Añadir manejador `_on_celda_doble_clic`**

Añadir el método en `VentanaPrincipal`:

```python
def _on_celda_doble_clic(self, fila, col):
    if col != 3:
        return
    id_item = self.tabla.item(fila, 0)
    if id_item is None:
        return
    try:
        id_palet = int(id_item.text())
    except ValueError:
        return
    palet = self.gestor.buscar_por_id(id_palet)
    if palet is not None:
        self._mostrar_detalle_palet(palet)
```

- [ ] **Step 5: Verificar manualmente**

```bash
cd /Users/juanjo/gestor_palets && python3 gui.py
```

Comprobar:
- Palé con varios items → columna muestra "N items" (ej: "3 items")
- Palé con un item → columna muestra el texto completo
- Doble clic en columna Información → abre QMessageBox con items numerados
- Doble clic en otras columnas → no pasa nada

- [ ] **Step 6: Commit**

```bash
cd /Users/juanjo/gestor_palets
git add gui.py
git commit -m "feat: visualización de items en tabla y doble clic para detalle"
```

---

### Task 3: Añadir búsqueda por contenido de Información

**Files:**
- Modify: `gui.py` (métodos `__init__`, `crear_widgets`, `actualizar_tabla`, handler de "Mostrar Todos" de `VentanaPrincipal`)

- [ ] **Step 1: Añadir `self._filtro_info` en `VentanaPrincipal.__init__`**

En `VentanaPrincipal.__init__`, antes de `self.crear_widgets()`, añadir:

```python
self._filtro_info = ""
```

- [ ] **Step 2: Añadir barra de búsqueda de información en `crear_widgets`**

Al final del grupo de búsqueda (`grupo_busqueda`), antes de `layout_busqueda.addStretch()`, añadir:

```python
self.input_buscar_info = QLineEdit()
self.input_buscar_info.setPlaceholderText("Buscar en información...")
self.input_buscar_info.setMinimumWidth(200)
btn_buscar_info = QPushButton("Buscar info")
btn_buscar_info.clicked.connect(self._buscar_por_info)
layout_busqueda.addWidget(self.input_buscar_info)
layout_busqueda.addWidget(btn_buscar_info)
```

- [ ] **Step 3: Añadir método `_buscar_por_info`**

```python
def _buscar_por_info(self):
    self._filtro_info = self.input_buscar_info.text().strip()
    self.actualizar_tabla()
```

- [ ] **Step 4: Actualizar `actualizar_tabla` para aplicar `_filtro_info`**

Localizar el inicio del método `actualizar_tabla`. Después de obtener el DataFrame (`df`), añadir el filtro:

```python
def actualizar_tabla(self):
    filtro = self.combo_filtro.currentText()
    df = self.gestor.listar_activos() if filtro == "Solo Activos" else self.gestor.listar_todos()

    if self._filtro_info:
        termino = self._filtro_info.lower()
        df = df[df["Información"].str.lower().str.contains(termino, na=False)]

    self.tabla.setRowCount(len(df))
    # ... resto del método sin cambios ...
```

- [ ] **Step 5: Actualizar botón "Mostrar Todos" para limpiar el filtro**

Localizar en `crear_widgets` el botón `btn_mostrar_todos`. Cambiar su conexión:

Antes:
```python
self.btn_mostrar_todos.clicked.connect(lambda: self.filtro_tabla("todos"))
```

Después:
```python
self.btn_mostrar_todos.clicked.connect(self._mostrar_todos)
```

Añadir el método:

```python
def _mostrar_todos(self):
    self._filtro_info = ""
    self.input_buscar_info.clear()
    self.combo_filtro.blockSignals(True)
    self.combo_filtro.setCurrentText("Todos")
    self.combo_filtro.blockSignals(False)
    self.actualizar_tabla()
```

- [ ] **Step 6: Verificar manualmente**

```bash
cd /Users/juanjo/gestor_palets && python3 gui.py
```

Comprobar:
- Escribir un término en "Buscar en información..." y pulsar "Buscar info" → la tabla filtra
- El filtro es case-insensitive (buscar "tornillos" encuentra "Tornillos M8")
- Pulsar "Mostrar Todos" → limpia el filtro, resetea combo a "Todos", muestra todo
- Buscar por ubicación y luego buscar por info → la tabla muestra el filtro de info

- [ ] **Step 7: Commit**

```bash
cd /Users/juanjo/gestor_palets
git add gui.py
git commit -m "feat: añadir búsqueda por contenido de Información con filtro en tabla"
```

---

## Verificación final

- [ ] Lanzar la app y hacer una prueba completa de extremo a extremo:
  1. Crear un palé con 3 items
  2. Verificar que la tabla muestra "3 items"
  3. Doble clic en esa celda → ver lista numerada
  4. Buscar por info → filtrar la tabla
  5. Editar el palé → los items se cargan correctamente
  6. "Mostrar Todos" → limpiar todo
