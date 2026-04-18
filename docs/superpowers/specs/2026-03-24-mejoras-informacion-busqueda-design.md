# Diseño: Mejoras campo Información y búsqueda

**Fecha:** 2026-03-24
**Proyecto:** gestor_palets
**Autor:** Juan José Fernández SoftWare

## Resumen

Dos mejoras sobre la GUI (`gui.py`):
1. El campo "Información" pasa a ser una lista de items libres (añadir/eliminar)
2. Nueva búsqueda por contenido del campo Información en el grupo de Búsqueda

---

## Cambio 1: Diálogo Crear/Editar — Lista de items

### Componentes
- `QLineEdit` para escribir un item + botón **"Añadir"**
- `QListWidget` que muestra los items acumulados
- Botón **"Eliminar item"** para quitar el seleccionado de la lista

### Reglas de input
- Si el campo está vacío o solo tiene espacios al pulsar "Añadir", se ignora (no se añade nada)
- El carácter `|` se elimina del texto del item antes de añadirlo (`item.replace("|", "")`)

### Almacenamiento
- Los items se unen con `|` al guardar: `"Tornillos M8|Tuercas|Arandelas"`
- Si la lista está vacía, se guarda `"Sin información"`
- Palés anteriores (texto sin `|`) se cargan como un único item al editar

### Compatibilidad con `_mostrar_detalle_palet()`
- El método parsea el valor por `|` y muestra la lista numerada con este formato:
  ```
  1. Tornillos M8
  2. Tuercas
  3. Arandelas
  ```
- Si el valor es `"Sin información"` (un único item sin `|`), se muestra tal cual como texto plano

---

## Cambio 2: Tabla principal — Visualización de items

- La columna "Información" muestra:
  - `"N items"` (número literal) si hay **más de 1 item** (ej: `"3 items"`)
  - El texto completo si hay exactamente 1 item (incluyendo `"Sin información"`)
- **Doble clic en columna Información** usa la señal `cellDoubleClicked(row, col)`:
  - Si `col == 3`: abre `QMessageBox` con los items numerados (mismo formato que `_mostrar_detalle_palet`)
  - Si `col != 3`: no hace nada

---

## Cambio 3: Búsqueda por contenido de Información

### Ubicación
En el grupo "Búsqueda" existente, como nueva fila debajo de los botones actuales.

### Componentes
- `QLineEdit` con placeholder `"Buscar en información..."` + botón **"Buscar info"**

### Estado interno
Se añade `self._filtro_info = ""` en `VentanaPrincipal.__init__` para rastrear el filtro activo.

### Comportamiento de `actualizar_tabla()`
La lógica de filtrado unificada en `actualizar_tabla()`:
1. Partir del dataset completo o solo activos según `combo_filtro`
2. Si `self._filtro_info` no está vacío, filtrar filas cuyo campo Información contenga el término (case-insensitive, buscando en el string completo con `|`)
3. Mostrar el resultado

### Botón "Buscar info"
- Guarda el texto en `self._filtro_info`
- Llama `actualizar_tabla()`

### Botón "Mostrar Todos"
- Limpia `self._filtro_info = ""`
- Limpia el `QLineEdit` de búsqueda de información
- Bloquea señales del combo (`combo_filtro.blockSignals(True)`), lo resetea a "Todos", y desbloquea (`blockSignals(False)`) — evita doble disparo
- Llama `actualizar_tabla()`

### Búsqueda por ubicación (`buscar_palet("ubicacion")`)
- Comportamiento actual mantenido: escribe directamente en la tabla **sin llamar** `actualizar_tabla()`
- Cuando el usuario use "Buscar info" o "Mostrar Todos" después, `actualizar_tabla()` recarga desde el dataset completo, sobrescribiendo el resultado de ubicación

---

## Imports a actualizar

Añadir `QListWidget` al import existente de `PyQt6.QtWidgets` en la línea 3 de `gui.py`.

---

## Archivos afectados

- `gui.py` — único archivo a modificar:
  - Línea 3: añadir `QListWidget` al import
  - Clase `DialogoPalet`: reemplazar campo Información por lista de items con `QListWidget`
  - Clase `VentanaPrincipal`:
    - `__init__()`: añadir `self._filtro_info = ""`
    - `crear_widgets()`: añadir barra de búsqueda por información; actualizar botón "Mostrar Todos" con `blockSignals`
    - `actualizar_tabla()`: mostrar "N items", aplicar `self._filtro_info`
    - `cellDoubleClicked`: conectar señal, abrir detalle si col==3
    - `_mostrar_detalle_palet()`: parsear `|` y mostrar lista numerada
    - `buscar_palet("ubicacion")`: escribe directamente en tabla, sin llamar `actualizar_tabla()`
    - `filtro_tabla()`: llamar `actualizar_tabla()` (sin cambios adicionales)
