import pandas as pd
from datetime import datetime, timedelta
import random

# Datos de ejemplo
datos_ejemplo = [
    {"ID": 1, "Fecha": "2024-03-15 10:30:00", "Ubicación": "A-01-01", "Información": "Palé con electrónica - Caja 1", "Estado": "Activo"},
    {"ID": 2, "Fecha": "2024-03-15 11:45:00", "Ubicación": "A-01-02", "Información": "Palé con repuestos mecánicos", "Estado": "Activo"},
    {"ID": 3, "Fecha": "2024-03-16 09:00:00", "Ubicación": "B-02-01", "Información": "Palé con textiles - lote 2024-A", "Estado": "Activo"},
    {"ID": 4, "Fecha": "2024-03-16 14:20:00", "Ubicación": "B-02-02", "Información": "Palé vacío - disponible", "Estado": "Activo"},
    {"ID": 5, "Fecha": "2024-03-17 08:15:00", "Ubicación": "C-03-01", "Información": "Palé con mobiliario - sillas", "Estado": "Eliminado"},
]

df = pd.DataFrame(datos_ejemplo)
df.to_excel("palets.xlsx", index=False)
print("Archivo Excel de ejemplo creado: palets.xlsx")