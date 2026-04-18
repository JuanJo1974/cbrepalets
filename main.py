import pandas as pd
from datetime import datetime
import os

EXCEL_FILE = "palets.xlsx"
COLUMNAS = ["ID", "Fecha", "Ubicación", "Información", "Estado"]

# Información del programa
CREADOR = "Juan José Fernández SoftWare"
VERSION = "1.0"
COPYRIGHT = "© 2026 Juan José Fernández SoftWare"


class GestorPalets:
    def __init__(self):
        self.df = self._cargar_datos()

    def _cargar_datos(self):
        if os.path.exists(EXCEL_FILE):
            return pd.read_excel(EXCEL_FILE)
        else:
            df = pd.DataFrame(columns=COLUMNAS)
            df.to_excel(EXCEL_FILE, index=False)
            return df

    def _guardar_datos(self):
        self.df.to_excel(EXCEL_FILE, index=False)

    def _generar_id(self):
        if self.df.empty:
            return 1
        return int(self.df["ID"].max()) + 1

    def crear_palet(self, ubicacion, informacion):
        nuevo_palet = {
            "ID": self._generar_id(),
            "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Ubicación": ubicacion,
            "Información": informacion,
            "Estado": "Activo"
        }
        self.df = pd.concat([self.df, pd.DataFrame([nuevo_palet])], ignore_index=True)
        self._guardar_datos()
        print(f"\n✓ Palé creado con ID: {nuevo_palet['ID']}")

    def listar_palets(self, solo_activos=False):
        df_mostrar = self.df.copy()
        if solo_activos:
            df_mostrar = df_mostrar[df_mostrar["Estado"] == "Activo"]

        if df_mostrar.empty:
            print("\nNo hay palés registrados.")
            return

        print("\n" + "=" * 80)
        print(f"{'ID':<6} {'Fecha':<20} {'Ubicación':<15} {'Información':<25} {'Estado':<10}")
        print("=" * 80)
        for _, fila in df_mostrar.iterrows():
            print(f"{fila['ID']:<6} {fila['Fecha']:<20} {fila['Ubicación']:<15} {fila['Información'][:24]:<25} {fila['Estado']:<10}")
        print("=" * 80)
        print(f"Total: {len(df_mostrar)} palé(s)")

    def buscar_palet(self, id_palet):
        resultado = self.df[self.df["ID"] == id_palet]
        if resultado.empty:
            print(f"\n✗ No se encontró el palé con ID {id_palet}")
            return None
        return resultado.iloc[0]

    def actualizar_palet(self, id_palet, nueva_ubicacion=None, nueva_informacion=None):
        idx = self.df[self.df["ID"] == id_palet].index
        if idx.empty:
            print(f"\n✗ No se encontró el palé con ID {id_palet}")
            return

        if nueva_ubicacion:
            self.df.loc[idx, "Ubicación"] = nueva_ubicacion
        if nueva_informacion:
            self.df.loc[idx, "Información"] = nueva_informacion

        self._guardar_datos()
        print(f"\n✓ Palé {id_palet} actualizado correctamente")

    def eliminar_palet(self, id_palet, suaves=True):
        idx = self.df[self.df["ID"] == id_palet].index
        if idx.empty:
            print(f"\n✗ No se encontró el palé con ID {id_palet}")
            return

        if suaves:
            self.df.loc[idx, "Estado"] = "Eliminado"
            self._guardar_datos()
            print(f"\n✓ Palé {id_palet} marcado como eliminado (soft delete)")
        else:
            self.df = self.df[self.df["ID"] != id_palet]
            self._guardar_datos()
            print(f"\n✓ Palé {id_palet} eliminado permanentemente")

    def reactivar_palet(self, id_palet):
        idx = self.df[self.df["ID"] == id_palet].index
        if idx.empty:
            print(f"\n✗ No se encontró el palé con ID {id_palet}")
            return
        self.df.loc[idx, "Estado"] = "Activo"
        self._guardar_datos()
        print(f"\n✓ Palé {id_palet} reactivado")

    def buscar_por_ubicacion(self, ubicacion):
        resultados = self.df[self.df["Ubicación"].str.contains(ubicacion, case=False, na=False)]
        if resultados.empty:
            print(f"\nNo se encontraron palés en la ubicación: {ubicacion}")
            return
        self._mostrar_dataframe(resultados)

    def _mostrar_dataframe(self, df):
        print("\n" + "=" * 80)
        print(f"{'ID':<6} {'Fecha':<20} {'Ubicación':<15} {'Información':<25} {'Estado':<10}")
        print("=" * 80)
        for _, fila in df.iterrows():
            print(f"{fila['ID']:<6} {fila['Fecha']:<20} {fila['Ubicación']:<15} {fila['Información'][:24]:<25} {fila['Estado']:<10}")
        print("=" * 80)


def menu():
    gestor = GestorPalets()

    while True:
        print("\n" + "=" * 50)
        print("  GESTOR DE PALÉS - ALMACÉN")
        print(f"  Creado por: {CREADOR}")
        print(f"  {COPYRIGHT}")
        print("=" * 50)
        print("1. Crear nuevo palé")
        print("2. Listar todos los palés")
        print("3. Listar palés activos")
        print("4. Buscar palé por ID")
        print("5. Buscar por ubicación")
        print("6. Actualizar palé")
        print("7. Eliminar palé (soft)")
        print("8. Eliminar palé (permanente)")
        print("9. Ver estadísticas")
        print("0. Salir")
        print("=" * 50)
        print("g. Abrir interfaz gráfica (GUI)")
        print("=" * 50)

        opcion = input("\nSelecciona una opción: ").strip()

        if opcion.lower() == "g":
            try:
                from gui import iniciar_gui
                print("Iniciando interfaz gráfica...")
                iniciar_gui()
                # Recargar datos al volver de la GUI
                gestor = GestorPalets()
                continue
            except ImportError as e:
                print(f"Error al importar GUI: {e}")
                print("Instala PyQt6 con: pip install PyQt6")
                continue

        if opcion == "1":
            print("\n--- CREAR NUEVO PALÉ ---")
            ubicacion = input("Ubicación (ej: A-01-01): ").strip()
            if not ubicacion:
                print("✗ La ubicación es obligatoria")
                continue
            informacion = input("Información (descripción, contenido, etc.): ").strip()
            gestor.crear_palet(ubicacion, informacion or "Sin información")

        elif opcion == "2":
            print("\n--- LISTAR TODOS LOS PALÉS ---")
            gestor.listar_palets(solo_activos=False)

        elif opcion == "3":
            print("\n--- LISTAR PALÉS ACTIVOS ---")
            gestor.listar_palets(solo_activos=True)

        elif opcion == "4":
            print("\n--- BUSCAR PALÉ POR ID ---")
            try:
                id_palet = int(input("ID del palé: "))
                palet = gestor.buscar_palet(id_palet)
                if palet is not None:
                    print("\n--- DATOS DEL PALÉ ---")
                    print(f"ID:          {palet['ID']}")
                    print(f"Fecha:       {palet['Fecha']}")
                    print(f"Ubicación:   {palet['Ubicación']}")
                    print(f"Información: {palet['Información']}")
                    print(f"Estado:      {palet['Estado']}")
            except ValueError:
                print("✗ ID inválido")

        elif opcion == "5":
            print("\n--- BUSCAR POR UBICACIÓN ---")
            ubicacion = input("Ubicación a buscar: ").strip()
            if ubicacion:
                gestor.buscar_por_ubicacion(ubicacion)

        elif opcion == "6":
            print("\n--- ACTUALIZAR PALÉ ---")
            try:
                id_palet = int(input("ID del palé: "))
                palet = gestor.buscar_palet(id_palet)
                if palet is not None:
                    print(f"Ubicación actual: {palet['Ubicación']}")
                    print(f"Información actual: {palet['Información']}")
                    nueva_ubicacion = input("Nueva ubicación (Enter para mantener): ").strip()
                    nueva_informacion = input("Nueva información (Enter para mantener): ").strip()
                    gestor.actualizar_palet(
                        id_palet,
                        nueva_ubicacion or None,
                        nueva_informacion or None
                    )
            except ValueError:
                print("✗ ID inválido")

        elif opcion == "7":
            print("\n--- ELIMINAR PALÉ (SOFT) ---")
            try:
                id_palet = int(input("ID del palé: "))
                gestor.eliminar_palet(id_palet, suaves=True)
            except ValueError:
                print("✗ ID inválido")

        elif opcion == "8":
            print("\n--- ELIMINAR PALÉ (PERMANENTE) ---")
            try:
                id_palet = int(input("ID del palé: "))
                confirmar = input(f"¿Seguro que quieres eliminar permanentemente el palé {id_palet}? (s/n): ").lower()
                if confirmar == "s":
                    gestor.eliminar_palet(id_palet, suaves=False)
                else:
                    print("Operación cancelada")
            except ValueError:
                print("✗ ID inválido")

        elif opcion == "9":
            print("\n--- ESTADÍSTICAS ---")
            total = len(gestor.df)
            activos = len(gestor.df[gestor.df["Estado"] == "Activo"])
            eliminados = len(gestor.df[gestor.df["Estado"] == "Eliminado"])
            ubicaciones = gestor.df["Ubicación"].nunique()

            print(f"\nTotal de palés:     {total}")
            print(f"Palés activos:      {activos}")
            print(f"Palés eliminados:   {eliminados}")
            print(f"Ubicaciones usadas: {ubicaciones}")

            if not gestor.df.empty:
                print("\n--- PALÉS POR UBICACIÓN ---")
                ubicaciones_count = gestor.df[gestor.df["Estado"] == "Activo"]["Ubicación"].value_counts()
                for ubi, count in ubicaciones_count.items():
                    print(f"  {ubi}: {count} palé(s)")

        elif opcion == "0":
            print("\n¡Hasta luego!")
            break

        else:
            print("\n✗ Opción no válida")


if __name__ == "__main__":
    menu()