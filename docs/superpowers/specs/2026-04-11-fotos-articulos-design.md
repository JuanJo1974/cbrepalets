# Diseño: Fotos por artículo de palé

**Fecha:** 2026-04-11  
**Proyecto:** Gestor de Palés — CBRE  
**Archivo principal:** `index.html`

---

## Objetivo

Permitir adjuntar una foto por cada artículo dentro de un palé. Las fotos son opcionales (algunos artículos la tendrán, otros no). Se visualizan en el modal de detalle y se incluyen en la exportación ZIP.

---

## 1. Modelo de datos

### 1.1 Campo `informacion` (localStorage)

**Formato actual (pipe-separated):**
```
"Mesa|Silla|Caja"
```

**Formato nuevo (JSON serializado):**
```json
"[{\"id\":\"a1b2c3d4\",\"nombre\":\"Mesa\"},{\"id\":\"e5f6g7h8\",\"nombre\":\"Silla\"},{\"id\":\"i9j0k1l2\",\"nombre\":\"Caja\"}]"
```

- Cada artículo tiene un `id` de 8 caracteres alfanuméricos generado aleatoriamente al crear el artículo.
- El campo `informacion` del palé sigue siendo un string en localStorage (JSON.stringify del array).
- El resto del modelo de palé (`id`, `fecha`, `nombre`, `ubicacion`, `estado`) no cambia.

### 1.2 Migración automática

Al arrancar la app (`DOMContentLoaded`), se ejecuta una migración única:
- Por cada palé, si `informacion` es un string en formato antiguo (contiene `|` o no empieza por `[`), se convierte al nuevo formato asignando IDs nuevos a cada artículo.
- Si ya está en formato nuevo, no se toca.
- Se guarda el resultado en localStorage inmediatamente.

### 1.3 IndexedDB — fotos

Base de datos: `gestor_palets_db` (versión 1)  
ObjectStore: `fotos`

```
{
  itemId:        string   // keyPath — ID del artículo (8 chars)
  paletId:       number   // ID del palé al que pertenece
  blob:          Blob     // imagen original
  nombreArchivo: string   // nombre del fichero original (ej: "foto_mesa.jpg")
}
```

- Una entrada por artículo que tenga foto.
- Se accede por `itemId` (lookup O(1)).
- Al eliminar un palé permanentemente, se eliminan todas sus fotos de IndexedDB.
- Al eliminar un artículo de la lista, se elimina su foto de IndexedDB.
- Renombrar un artículo no afecta a su foto (la asociación es por `itemId`, no por nombre).

---

## 2. Interfaz de usuario

### 2.1 Modales Crear / Editar — gestión de artículos

Cada artículo en la lista de items muestra un botón de cámara junto al texto y el botón de eliminar:

```
[Mesa 📷 ×]   [Silla 🖼️ ×]   [Caja 📷 ×]
```

- `📷` (gris): artículo sin foto. Clic → abre `<input type="file" accept="image/*">` para seleccionar imagen.
- `🖼️` (verde): artículo con foto pendiente/asignada. Clic → menú inline con opciones:
  - **Ver** — abre la foto en lightbox
  - **Reemplazar** — abre selector de archivo
  - **Eliminar foto** — quita la foto del artículo

Las fotos seleccionadas se almacenan temporalmente en un Map en memoria (`{itemId → File}`) durante la edición. Solo se persisten en IndexedDB al pulsar **Guardar**.

Si se cancela el modal, los cambios de fotos pendientes se descartan (no se escriben en IndexedDB).

### 2.2 Modal Detalle — visualización

Los artículos se muestran en una tabla de dos columnas:

```
┌──────────┬─────────────────┐
│ [thumb]  │  Mesa           │
├──────────┼─────────────────┤
│ [grey]   │  Silla          │
├──────────┼─────────────────┤
│ [thumb]  │  Caja           │
└──────────┴─────────────────┘
```

- Artículos con foto: miniatura de 60×60px (object-fit: cover). Clic → lightbox.
- Artículos sin foto: placeholder gris 60×60px con icono de imagen.
- Lightbox: overlay oscuro con imagen a tamaño completo, clic o tecla `Escape` para cerrar.

---

## 3. Exportación e Importación

### 3.1 Exportar ZIP

Botón: **"Exportar ZIP (datos + fotos)"** (reemplaza "Exportar a Excel")

Genera `palets_backup_YYYY-MM-DD.zip` con esta estructura:
```
palets_backup_2026-04-11.zip
├── palets.xlsx          ← datos de todos los palés (artículos como texto)
└── fotos/
    ├── 3_a1b2c3d4_foto_mesa.jpg    ← {paletId}_{itemId}_{nombreOriginal}
    ├── 3_i9j0k1l2_caja.png
    └── 7_x1y2z3w4_imagen.jpg
```

- En el Excel, el campo `Información` muestra los nombres de artículos separados por `|` (compatible con el formato legacy).
- Si no hay fotos, el ZIP solo contiene `palets.xlsx`.
- Librería: **JSZip** inlineada en el HTML (sin CDN).

### 3.2 Importar desde ZIP

Nuevo botón: **"Importar desde ZIP"**

Proceso:
1. Lee el `.zip`.
2. Extrae y procesa `palets.xlsx` (igual que la importación Excel actual).
3. Lee los archivos de `fotos/`, parsea el nombre para extraer `paletId` e `itemId`.
4. Almacena cada imagen en IndexedDB vinculándola al `itemId` correcto.
5. Muestra confirmación con número de palés y fotos a importar antes de proceder.

### 3.3 Importaciones existentes (sin cambios de comportamiento)

- **Importar Excel (.xlsx):** funciona igual que antes, importa solo datos. Las fotos no se restauran.
- **Importar JSON:** funciona igual que antes, importa solo datos.
- **Exportar JSON:** funciona igual que antes, exporta solo datos (sin fotos).

---

## 4. Limpieza de datos huérfanos

Al importar o eliminar palés/artículos, pueden quedar fotos huérfanas en IndexedDB. Se implementa una función `limpiarFotosHuerfanas()` que:
- Lee todos los `itemId` válidos del localStorage.
- Elimina de IndexedDB cualquier foto cuyo `itemId` no esté en la lista.
- Se llama tras importaciones y eliminaciones permanentes.

---

## 5. Librería adicional

**JSZip** (~100KB minificado) se inlinea en el `<script>` del HTML, igual que SheetJS. No se usa CDN.

---

## 6. Compatibilidad

- La migración del formato `informacion` es transparente para el usuario.
- Los Excel exportados siguen siendo compatibles con la app Python legacy (artículos como texto `|`-separado).
- Si el navegador no soporta IndexedDB (raro en 2026), la app funciona sin fotos y muestra un aviso.
