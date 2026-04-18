# Gestor de Palés — Diseño Web

**Fecha:** 2026-03-27
**Autor:** Juan José Fernández SoftWare
**Versión:** 2.0

## Resumen

Migración de la aplicación Python (PyQt6 + Excel) a una aplicación web estática (HTML + CSS + JS) desplegable en SharePoint. Un único fichero `index.html` autocontenido, sin backend, sin configuración de Azure.

---

## Arquitectura

- **Fichero:** `index.html` (único, autocontenido — HTML + CSS + JS embebidos)
- **Librerías via CDN:**
  - SheetJS (`xlsx`) — para exportar e importar ficheros `.xlsx`
- **Almacenamiento:** `localStorage` del navegador, clave `gestor_palets_data`
- **Sin framework JS** — vanilla JavaScript puro
- **Despliegue:** subir el fichero `index.html` a una biblioteca de documentos de SharePoint

---

## Modelo de datos

Array JSON en `localStorage`:

```json
[
  {
    "id": 1,
    "fecha": "2026-03-27 10:00:00",
    "nombre": "Palet Recepción A",
    "ubicacion": "A-01-01",
    "informacion": "Cajas cartón|plástico|papel",
    "estado": "Activo"
  }
]
```

**Campos:**
| Campo | Tipo | Obligatorio | Notas |
|-------|------|-------------|-------|
| `id` | número | sí | Autoincrmental: `max(id) + 1` |
| `fecha` | string | sí | `YYYY-MM-DD HH:MM:SS`, generado automáticamente |
| `nombre` | string | sí | Nombre descriptivo del palé |
| `ubicacion` | string | sí | Formato recomendado: `ZONA-SECTOR-ALTURA` (ej: A-01-01) |
| `informacion` | string | no | Items separados por `\|`. Ej: `"Cajas cartón\|plástico"` |
| `estado` | string | sí | `"Activo"` o `"Eliminado"` |

El separador `|` mantiene compatibilidad con el Excel generado por la app Python.

---

## Interfaz — Pestañas

### Pestaña 1: Palés

**Barra de herramientas:**
- `+ Nuevo palé` (botón primario verde)
- `Editar` — activo solo si hay fila seleccionada
- `Eliminar (soft)` — marca como "Eliminado", pide confirmación
- `Eliminar (permanente)` — borra del array, pide confirmación
- `Reactivar` — cambia estado a "Activo", activo solo si fila seleccionada tiene estado "Eliminado"

**Búsqueda y filtro:**
- Input de texto libre: busca en nombre, ubicación e información (normalizado, sin tildes, case-insensitive)
- Selector: `Todos` / `Solo Activos`

**Tabla:**
| Columna | Notas |
|---------|-------|
| ID | |
| Fecha | |
| Nombre | |
| Ubicación | |
| Información | Muestra "X items" si hay más de 1; el texto completo si es 1 |
| Estado | Badge verde (Activo) / rojo (Eliminado) |

- Filas "Eliminado": fondo rojo suave, texto gris
- Clic en fila: selecciona (resalta)
- Doble clic en fila: abre modal de detalle
- Contador al pie: "Mostrando X palé(s)"

### Pestaña 2: Estadísticas

4 tarjetas de métricas:
- Total palés
- Activos
- Eliminados
- Ubicaciones únicas

Tabla de palés activos por ubicación (ordenada por cantidad descendente).

### Pestaña 3: Importar / Exportar

Dos paneles en grid:

**Exportar:**
- `Exportar a Excel (.xlsx)` — descarga `palets.xlsx` con todas las columnas
- `Exportar a JSON` — descarga `palets_backup.json`

**Importar:**
- `Importar desde Excel (.xlsx)` — lee el fichero, muestra confirmación ("Esto reemplazará X registros actuales. ¿Continuar?"), luego carga
- `Importar desde JSON` — igual con fichero `.json`

---

## Modales

### Modal Crear / Editar palé
Campos:
1. **Nombre** (input texto, obligatorio)
2. **Ubicación** (input texto, obligatorio, placeholder "Ej: A-01-01")
3. **Información — items** (lista dinámica: añadir item con input + botón "Añadir" o Enter; eliminar item con `×`)

### Modal Detalle
Muestra todos los campos del palé. La información se muestra como lista numerada.

### Modal Confirmación
Para: eliminar permanente, importar. Mensaje descriptivo + botones "Cancelar" / "Confirmar".

---

## Estilo visual

- **Color primario:** `#006747` (verde CBRE)
- **Color oscuro:** `#004d35` (tabs, hover)
- **Color acento activo:** `#d4edda` / `#155724`
- **Color acento eliminado:** `#f8d7da` / `#721c24`
- **Tipografía:** `-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif`
- **Logo:** texto "CBRE" en bloque blanco sobre fondo verde (imagen `logo_cbre.png` si está disponible)
- **Copyright:** "© 2026 Juan José Fernández SoftWare" en footer y header

---

## Comportamiento de datos

- Al cargar la página: leer `localStorage['gestor_palets_data']` → parsear JSON → renderizar tabla
- Toda operación (crear, editar, eliminar, reactivar) escribe inmediatamente en `localStorage`
- Sin "guardar" manual — los cambios son instantáneos
- Si `localStorage` está vacío: iniciar con array vacío `[]`

---

## Compatibilidad con app Python

- El Excel exportado tendrá las mismas columnas que el `.xlsx` de la app Python: `ID, Fecha, Ubicación, Información, Estado` + la nueva columna `Nombre`
- Al importar un Excel de la app Python (sin columna Nombre), el campo nombre se rellenará con "Sin nombre"
- El separador `|` en Información es compatible en ambas direcciones

---

## Ficheros resultantes

```
gestor_palets/
├── index.html          ← aplicación completa (nuevo)
├── logo_cbre.png       ← logo existente (referenciado en index.html)
├── palets.xlsx         ← solo para compatibilidad / importación
└── ...                 ← resto de ficheros Python (sin tocar)
```
