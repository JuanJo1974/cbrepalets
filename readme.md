# Gestor de Palés - Almacén

Programa Python para gestionar la ubicación de palés en un almacén.

## Estructura

```
gestor_palets/
├── main.py                  # Programa principal
├── requirements.txt         # Dependencias
├── crear_excel_ejemplo.py   # Script para generar datos de ejemplo
├── palets.xlsx             # Archivo de datos (se crea automáticamente)
└── README.md               # Este archivo
```

## Instalación

```bash
cd gestor_palets
pip install -r requirements.txt
```

## Uso

```bash
python main.py
```

### Menú principal

1. **Crear nuevo palé** - Añadir un nuevo palé con ubicación e información
2. **Listar todos los palés** - Ver todos los registros
3. **Listar palés activos** - Ver solo palés no eliminados
4. **Buscar palé por ID** - Buscar por identificador
5. **Buscar por ubicación** - Filtrar por ubicación
6. **Actualizar palé** - Modificar ubicación o información
7. **Eliminar palé (soft)** - Marcar como eliminado (no se borra)
8. **Eliminar palé (permanente)** - Borrar definitivamente
9. **Ver estadísticas** - Resumen de palés y ubicaciones
0. **Salir** - Cerrar programa

### Formato de ubicación

Se recomienda usar formato: **ZONA-SECTOR-ALTURA** (ej: A-01-01, B-02-03)

## Datos

Los datos se guardan en un archivo Excel `palets.xlsx` con las columnas:
- ID (automático)
- Fecha (automático)
- Ubicación
- Información
- Estado (Activo/Eliminado)