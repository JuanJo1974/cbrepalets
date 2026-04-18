import sys
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QTableWidget, QTableWidgetItem, QLineEdit, QLabel,
    QDialog, QFormLayout, QDialogButtonBox, QMessageBox, QGroupBox,
    QStatusBar, QHeaderView, QComboBox, QListWidget
)
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QIcon, QPixmap
import pandas as pd
from datetime import datetime
import os
import unicodedata
import main as gestor_main

EXCEL_FILE = "palets.xlsx"
COLUMNAS = ["ID", "Fecha", "Ubicación", "Información", "Estado"]


def _normalizar(texto):
    return unicodedata.normalize("NFD", str(texto)).encode("ascii", "ignore").decode("utf-8").lower()


class GestorPaletsGUI:
    def __init__(self):
        self.gestor = gestor_main.GestorPalets()
        self.actualizar_datos()

    def actualizar_datos(self):
        self.gestor = gestor_main.GestorPalets()

    def crear_palet(self, ubicacion, informacion):
        self.gestor.crear_palet(ubicacion, informacion)

    def listar_todos(self):
        return self.gestor.df.copy()

    def listar_activos(self):
        return self.gestor.df[self.gestor.df["Estado"] == "Activo"].copy()

    def buscar_por_id(self, id_palet):
        return self.gestor.buscar_palet(id_palet)

    def buscar_por_ubicacion(self, ubicacion):
        resultados = self.gestor.df[self.gestor.df["Ubicación"].str.contains(ubicacion, case=False, na=False)]
        return resultados if not resultados.empty else None

    def actualizar_palet(self, id_palet, nueva_ubicacion, nueva_informacion):
        self.gestor.actualizar_palet(id_palet, nueva_ubicacion, nueva_informacion)

    def eliminar_palet(self, id_palet, suave=True):
        self.gestor.eliminar_palet(id_palet, suaves=suave)

    def reactivar_palet(self, id_palet):
        self.gestor.reactivar_palet(id_palet)

    def obtener_estadisticas(self):
        df = self.gestor.df
        total = len(df)
        activos = len(df[df["Estado"] == "Activo"])
        eliminados = len(df[df["Estado"] == "Eliminado"])
        ubicaciones = df["Ubicación"].nunique() if not df.empty else 0

        ubicaciones_count = df[df["Estado"] == "Activo"]["Ubicación"].value_counts().to_dict() if not df.empty else {}

        return {
            "total": total,
            "activos": activos,
            "eliminados": eliminados,
            "ubicaciones": ubicaciones,
            "ubicaciones_count": ubicaciones_count
        }


class DialogoPalet(QDialog):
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
        self.input_item.returnPressed.connect(self._anadir_item)
        btn_add = QPushButton("Añadir")
        btn_add.clicked.connect(self._anadir_item)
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

    def _anadir_item(self):
        texto = self.input_item.text().strip().replace("|", "")
        if texto:
            self.lista_items.addItem(texto)
            self.input_item.clear()

    def _eliminar_item(self):
        fila = self.lista_items.currentRow()
        if fila >= 0:
            self.lista_items.takeItem(fila)

    def obtener_datos(self):
        items = [self.lista_items.item(i).text() for i in range(self.lista_items.count())]
        informacion = "|".join(items) if items else "Sin información"
        return {
            "ubicacion": self.input_ubicacion.text().strip(),
            "informacion": informacion
        }


class DialogoBuscar(QDialog):
    def __init__(self, parent=None, tipo="id"):
        super().__init__(parent)
        self.tipo = tipo
        self.setWindowTitle("Buscar por ID" if tipo == "id" else "Buscar por Ubicación")
        self.setMinimumWidth(300)

        layout = QFormLayout(self)

        if tipo == "id":
            self.input_buscar = QLineEdit()
            self.input_buscar.setPlaceholderText("Ingrese el ID del palé")
            layout.addRow("ID:", self.input_buscar)
        else:
            self.input_buscar = QLineEdit()
            self.input_buscar.setPlaceholderText("Ingrese la ubicación")
            layout.addRow("Ubicación:", self.input_buscar)

        botones = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok |
            QDialogButtonBox.StandardButton.Cancel
        )
        botones.accepted.connect(self.accept)
        botones.rejected.connect(self.reject)
        layout.addRow(botones)

    def obtener_valor(self):
        return self.input_buscar.text().strip()


class VentanaPrincipal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.gestor = GestorPaletsGUI()
        self.setWindowTitle("Gestor de Palés - Juan José Fernández SoftWare")
        self.setMinimumSize(900, 600)
        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_cbre.png")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.layout_principal = QVBoxLayout(self.central_widget)

        self._filtro_info = ""
        self._anadir_logo()
        self.crear_widgets()
        self.actualizar_tabla()
        self.tabla.cellDoubleClicked.connect(self._on_celda_doble_clic)

    def _anadir_logo(self):
        icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_cbre.png")
        if not os.path.exists(icon_path):
            return
        lbl_logo = QLabel()
        pixmap = QPixmap(icon_path).scaledToHeight(60, Qt.TransformationMode.SmoothTransformation)
        lbl_logo.setPixmap(pixmap)
        lbl_logo.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.layout_principal.addWidget(lbl_logo)

    def crear_widgets(self):
        # Grupo de botones principales
        grupo_botones = QGroupBox("Operaciones")
        layout_botones = QHBoxLayout()

        self.btn_crear = QPushButton("Crear Palé")
        self.btn_crear.clicked.connect(self.crear_palet)
        layout_botones.addWidget(self.btn_crear)

        self.btn_actualizar = QPushButton("Editar Palé")
        self.btn_actualizar.clicked.connect(self.editar_palet)
        layout_botones.addWidget(self.btn_actualizar)

        self.btn_eliminar_soft = QPushButton("Eliminar (Soft)")
        self.btn_eliminar_soft.clicked.connect(lambda: self.eliminar_palet(suave=True))
        layout_botones.addWidget(self.btn_eliminar_soft)

        self.btn_eliminar_duro = QPushButton("Eliminar (Permanente)")
        self.btn_eliminar_duro.clicked.connect(lambda: self.eliminar_palet(suave=False))
        layout_botones.addWidget(self.btn_eliminar_duro)

        self.btn_recargar = QPushButton("Recargar")
        self.btn_recargar.clicked.connect(self._recargar_datos)
        layout_botones.addWidget(self.btn_recargar)

        grupo_botones.setLayout(layout_botones)
        self.layout_principal.addWidget(grupo_botones)

        # Grupo de búsqueda
        grupo_busqueda = QGroupBox("Búsqueda")
        layout_busqueda = QHBoxLayout()

        self.btn_buscar_id = QPushButton("Buscar por ID")
        self.btn_buscar_id.clicked.connect(lambda: self.buscar_palet("id"))
        layout_busqueda.addWidget(self.btn_buscar_id)

        self.btn_buscar_ubi = QPushButton("Buscar por Ubicación")
        self.btn_buscar_ubi.clicked.connect(lambda: self.buscar_palet("ubicacion"))
        layout_busqueda.addWidget(self.btn_buscar_ubi)

        self.btn_mostrar_todos = QPushButton("Mostrar Todos")
        self.btn_mostrar_todos.clicked.connect(self._mostrar_todos)
        layout_busqueda.addWidget(self.btn_mostrar_todos)

        self.btn_mostrar_activos = QPushButton("Solo Activos")
        self.btn_mostrar_activos.clicked.connect(lambda: self.filtro_tabla("activos"))
        layout_busqueda.addWidget(self.btn_mostrar_activos)

        self.combo_filtro = QComboBox()
        self.combo_filtro.addItems(["Todos", "Solo Activos"])
        self.combo_filtro.currentTextChanged.connect(lambda t: self.filtro_tabla("activos" if t == "Solo Activos" else "todos"))
        layout_busqueda.addWidget(QLabel("Filtro:"))
        layout_busqueda.addWidget(self.combo_filtro)

        self.input_buscar_info = QLineEdit()
        self.input_buscar_info.setPlaceholderText("Buscar en información...")
        self.input_buscar_info.setMinimumWidth(200)
        btn_buscar_info = QPushButton("Buscar info")
        btn_buscar_info.clicked.connect(self._buscar_por_info)
        layout_busqueda.addWidget(self.input_buscar_info)
        layout_busqueda.addWidget(btn_buscar_info)

        layout_busqueda.addStretch()
        grupo_busqueda.setLayout(layout_busqueda)
        self.layout_principal.addWidget(grupo_busqueda)

        # Tabla de palés
        self.tabla = QTableWidget()
        self.tabla.setColumnCount(5)
        self.tabla.setHorizontalHeaderLabels(["ID", "Fecha", "Ubicación", "Información", "Estado"])
        self.tabla.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        self.tabla.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.tabla.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.tabla.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.tabla.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.layout_principal.addWidget(self.tabla)

        # Grupo de estadísticas
        grupo_estadisticas = QGroupBox("Estadísticas")
        self.layout_estadisticas = QHBoxLayout()

        self.lbl_total = QLabel("Total: 0")
        self.lbl_activos = QLabel("Activos: 0")
        self.lbl_eliminados = QLabel("Eliminados: 0")
        self.lbl_ubicaciones = QLabel("Ubicaciones: 0")

        self.layout_estadisticas.addWidget(self.lbl_total)
        self.layout_estadisticas.addWidget(self.lbl_activos)
        self.layout_estadisticas.addWidget(self.lbl_eliminados)
        self.layout_estadisticas.addWidget(self.lbl_ubicaciones)
        self.layout_estadisticas.addStretch()

        grupo_estadisticas.setLayout(self.layout_estadisticas)
        self.layout_principal.addWidget(grupo_estadisticas)

        # Barra de estado
        self.statusBar = QStatusBar()
        self.setStatusBar(self.statusBar)
        self.label_copyright = QLabel("© 2026 Juan José Fernández SoftWare")
        self.label_copyright.setStyleSheet("color: gray; font-size: 10px;")
        self.statusBar.addPermanentWidget(self.label_copyright)
        self.statusBar.showMessage("Listo")

    def _recargar_datos(self):
        self.gestor.actualizar_datos()
        self.actualizar_tabla()

    def _buscar_por_info(self):
        self._filtro_info = self.input_buscar_info.text().strip()
        self.actualizar_tabla()

    def _mostrar_todos(self):
        self._filtro_info = ""
        self.input_buscar_info.clear()
        self.combo_filtro.blockSignals(True)
        self.combo_filtro.setCurrentText("Todos")
        self.combo_filtro.blockSignals(False)
        self.actualizar_tabla()

    def actualizar_tabla(self):
        filtro = self.combo_filtro.currentText()
        df = self.gestor.listar_activos() if filtro == "Solo Activos" else self.gestor.listar_todos()

        if self._filtro_info:
            termino = _normalizar(self._filtro_info)
            df = df[df["Información"].apply(_normalizar).str.contains(termino, regex=False, na=False)]

        self.tabla.setRowCount(len(df))

        for i, (_, row) in enumerate(df.iterrows()):
            self.tabla.setItem(i, 0, QTableWidgetItem(str(row["ID"])))
            self.tabla.setItem(i, 1, QTableWidgetItem(str(row["Fecha"])))
            self.tabla.setItem(i, 2, QTableWidgetItem(str(row["Ubicación"])))
            info_raw = str(row["Información"])
            items_info = [x.strip() for x in info_raw.split("|") if x.strip()]
            info_display = f"{len(items_info)} items" if len(items_info) > 1 else (items_info[0] if items_info else "Sin información")
            self.tabla.setItem(i, 3, QTableWidgetItem(info_display))

            item_estado = QTableWidgetItem(str(row["Estado"]))
            if row["Estado"] == "Eliminado":
                item_estado.setBackground(QColor(255, 200, 200))
            elif row["Estado"] == "Activo":
                item_estado.setBackground(QColor(200, 255, 200))
            self.tabla.setItem(i, 4, item_estado)

        self.actualizar_estadisticas()
        self.statusBar.showMessage(f"Mostrando {len(df)} palé(s)")

    def actualizar_estadisticas(self):
        stats = self.gestor.obtener_estadisticas()
        self.lbl_total.setText(f"Total: {stats['total']}")
        self.lbl_activos.setText(f"Activos: {stats['activos']}")
        self.lbl_eliminados.setText(f"Eliminados: {stats['eliminados']}")
        self.lbl_ubicaciones.setText(f"Ubicaciones: {stats['ubicaciones']}")

    def filtro_tabla(self, tipo):
        self.combo_filtro.blockSignals(True)
        self.combo_filtro.setCurrentText("Solo Activos" if tipo == "activos" else "Todos")
        self.combo_filtro.blockSignals(False)
        self.actualizar_tabla()

    def crear_palet(self):
        dialogo = DialogoPalet(self, modo="crear")
        if dialogo.exec() == QDialog.DialogCode.Accepted:
            datos = dialogo.obtener_datos()
            if not datos["ubicacion"]:
                QMessageBox.warning(self, "Error", "La ubicación es obligatoria")
                return

            self.gestor.crear_palet(datos["ubicacion"], datos["informacion"])
            self.actualizar_tabla()
            self.statusBar.showMessage("Palé creado correctamente")
            QMessageBox.information(self, "Éxito", "Palé creado correctamente")

    def editar_palet(self):
        fila = self.tabla.currentRow()
        if fila < 0:
            QMessageBox.warning(self, "Seleccionar", "Por favor selecciona un palé de la tabla")
            return

        id_palet = int(self.tabla.item(fila, 0).text())
        palet = self.gestor.buscar_por_id(id_palet)

        if palet is None:
            QMessageBox.warning(self, "Error", "No se encontró el palé")
            return

        dialogo = DialogoPalet(self, palet=palet, modo="editar")
        if dialogo.exec() == QDialog.DialogCode.Accepted:
            datos = dialogo.obtener_datos()
            if not datos["ubicacion"]:
                QMessageBox.warning(self, "Error", "La ubicación es obligatoria")
                return

            self.gestor.actualizar_palet(id_palet, datos["ubicacion"], datos["informacion"])
            self.actualizar_tabla()
            self.statusBar.showMessage(f"Palé {id_palet} actualizado")
            QMessageBox.information(self, "Éxito", "Palé actualizado correctamente")

    def eliminar_palet(self, suave=True):
        fila = self.tabla.currentRow()
        if fila < 0:
            QMessageBox.warning(self, "Seleccionar", "Por favor selecciona un palé de la tabla")
            return

        id_palet = int(self.tabla.item(fila, 0).text())

        if suave:
            respuesta = QMessageBox.question(
                self, "Confirmar",
                f"¿Marcar como eliminado el palé {id_palet}?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
        else:
            respuesta = QMessageBox.question(
                self, "Confirmar",
                f"¿ELIMINAR PERMANENTEMENTE el palé {id_palet}? Esta acción no se puede deshacer.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )

        if respuesta == QMessageBox.StandardButton.Yes:
            self.gestor.eliminar_palet(id_palet, suave=suave)
            self.actualizar_tabla()
            self.statusBar.showMessage(f"Palé {id_palet} eliminado")
            QMessageBox.information(self, "Éxito", "Palé eliminado correctamente")

    def buscar_palet(self, tipo):
        dialogo = DialogoBuscar(self, tipo=tipo)
        if dialogo.exec() == QDialog.DialogCode.Accepted:
            valor = dialogo.obtener_valor()
            if not valor:
                return

            if tipo == "id":
                try:
                    id_palet = int(valor)
                    palet = self.gestor.buscar_por_id(id_palet)
                    if palet is not None:
                        self._mostrar_detalle_palet(palet)
                    else:
                        QMessageBox.information(self, "Resultado", f"No se encontró el palé con ID {id_palet}")
                except ValueError:
                    QMessageBox.warning(self, "Error", "El ID debe ser un número")
            else:
                resultados = self.gestor.gestor.buscar_por_ubicacion(valor)
                if resultados is not None and len(resultados) > 0:
                    self.tabla.setRowCount(len(resultados))
                    for i, (_, row) in enumerate(resultados.iterrows()):
                        self.tabla.setItem(i, 0, QTableWidgetItem(str(row["ID"])))
                        self.tabla.setItem(i, 1, QTableWidgetItem(str(row["Fecha"])))
                        self.tabla.setItem(i, 2, QTableWidgetItem(str(row["Ubicación"])))
                        self.tabla.setItem(i, 3, QTableWidgetItem(str(row["Información"])))
                        self.tabla.setItem(i, 4, QTableWidgetItem(str(row["Estado"])))
                    self.statusBar.showMessage(f"Encontrados {len(resultados)} resultado(s)")
                else:
                    QMessageBox.information(self, "Resultado", f"No se encontraron palés en '{valor}'")

    def _on_celda_doble_clic(self, fila, col):
        id_item = self.tabla.item(fila, 0)
        if id_item is None:
            return
        try:
            id_palet = int(id_item.text())
        except ValueError:
            return

        if col == 4:
            estado_item = self.tabla.item(fila, 4)
            if estado_item and estado_item.text() == "Eliminado":
                respuesta = QMessageBox.question(
                    self, "Reactivar palé",
                    f"¿Reactivar el palé {id_palet}?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
                )
                if respuesta == QMessageBox.StandardButton.Yes:
                    self.gestor.reactivar_palet(id_palet)
                    self.actualizar_tabla()
                    self.statusBar.showMessage(f"Palé {id_palet} reactivado")
            return

        if col != 3:
            return
        palet = self.gestor.buscar_por_id(id_palet)
        if palet is not None:
            self._mostrar_detalle_palet(palet)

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


def iniciar_gui():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    icon_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_cbre.png")
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    ventana = VentanaPrincipal()
    ventana.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(iniciar_gui())