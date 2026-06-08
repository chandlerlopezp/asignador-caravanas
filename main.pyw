#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Asignador de Caravanas - Aplicación Principal v2.0
==================================================

Sistema para gestión de pedidos de caravanas electrónicas.
Versión mejorada con búsqueda, reportes, gestor CUIG y más.
"""

import sys
import os
import logging
import traceback
import threading

# ==================== LOGGING ROBUSTO - ANTES DE CUALQUIER OTRA COSA ====================

# Determinar ruta del log (siempre al lado del .exe)
if getattr(sys, 'frozen', False):
    base_dir = os.path.dirname(sys.executable)      # En .exe
else:
    base_dir = os.path.dirname(os.path.abspath(__file__))

log_path = os.path.join(base_dir, "caravanas.log")

# --- Handler con flush + fsync ---
# flush() vacía el buffer de Python hacia el SO.
# fsync() fuerza al SO a escribir sus buffers al disco/red físicamente.
# Ambos son necesarios cuando el log está en una ruta de red (\\servidor\...),
# porque sin fsync el SO puede mantener los datos en su caché y perderlos
# si el proceso muere antes de que el SO decida escribirlos.
class _HandlerConFsync(logging.FileHandler):
    def emit(self, record):
        super().emit(record)
        try:
            self.flush()
            os.fsync(self.stream.fileno())
        except (OSError, AttributeError):
            # fsync puede fallar en rutas de red (no todas lo soportan),
            # en ese caso al menos el flush() de Python ya se hizo.
            try:
                self.flush()
            except Exception:
                pass

_log_handler = _HandlerConFsync(log_path, mode='a', encoding='utf-8', delay=False)
_log_handler.setFormatter(logging.Formatter('%(asctime)s | %(levelname)-8s | %(name)s | %(message)s'))
logging.root.setLevel(logging.DEBUG)
logging.root.addHandler(_log_handler)

logger = logging.getLogger("caravanas")
logger.info("=== INICIO DEL PROGRAMA - Logging activado desde el primer milisegundo ===")
logger.info(f"Ruta del .exe: {sys.executable if getattr(sys, 'frozen', False) else 'desarrollo'}")
logger.info(f"Directorio base: {base_dir}")

# Hook para excepciones en hilos (incluye el monitor de Google Sheets)
def thread_excepthook(args):
    logger.critical("🚨 CRASH EN HILO SECUNDARIO", exc_info=args.exc_info)

threading.excepthook = thread_excepthook

# Hook para excepciones en el hilo principal (incluso si crashea muy temprano)
def global_excepthook(exc_type, exc_value, exc_tb):
    logger.critical(
        f"🚨 CRASH FATAL EN HILO PRINCIPAL - {exc_type.__name__}: {exc_value}",
        exc_info=(exc_type, exc_value, exc_tb)
    )
    try:
        # Intentar mostrar mensaje (puede fallar si tkinter no cargó)
        import tkinter.messagebox as mb
        mb.showerror("Error Crítico", 
                     f"El programa se cerró inesperadamente.\n\n"
                     f"{exc_type.__name__}: {exc_value}\n\n"
                     f"Revisa el archivo caravanas.log en la carpeta del .exe")
    except:
        pass
    sys.__excepthook__(exc_type, exc_value, exc_tb)

sys.excepthook = global_excepthook

import tkinter as tk
from tkinter import ttk, filedialog
from datetime import datetime, date
import os
import sys
from monitor_pedidos import MonitorPedidos, WidgetAlertaPedidos

# Agregar directorio actual al path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import (
    EXCEL_FILE, VENTANA_PRINCIPAL, VENTANA_VETES, VENTANA_VERDES, VENTANA_INCORPORAR,
    VENTANA_BUSQUEDA, VENTANA_REPORTES, VENTANA_GESTOR_CUIG, VENTANA_CONFIGURACION,
    FUENTES, COLORES, VALIDACION_COLORES, REPORTES_DIR
)
from logger import setup_logger, get_logger
from maestro_cuig import (
    cargar_maestro_cuig, obtener_cuig, existe_cuig, agregar_cuig,
    buscar_cuigs, eliminar_cuig, get_maestro, exportar_maestro_excel,
    importar_maestro_excel, obtener_todos_cuigs, contar_cuigs, actualizar_cuig
)
from maestro_renspa import (
    existe_renspa, obtener_renspa, agregar_renspa,
    obtener_sugerencias_renspa
)
from validaciones import (
    validar_pedido_completo, validar_pedido_vetes,
    validate_cuit, validate_renspa, validate_cv, validate_cuig
)
from excel_utils import (
    verificar_archivo_excel, obtener_lista_backups, restaurar_backup,
    restaurar_ultimo_backup
)
from pedido_manager import PedidoManager
from buscador_pedidos import BuscadorPedidos
from generador_reportes import GeneradorReportes
from historial_clientes import (
    cargar_historial, agregar_cliente_historial, obtener_sugerencias_cliente,
    obtener_ultimos_clientes
)
from user_config import (
    cargar_configuracion, guardar_configuracion, obtener_config,
    establecer_config, get_config, restaurar_defaults
)
from gui_components import (
    crear_boton, crear_label, crear_entry, crear_combobox,
    centrar_ventana, mostrar_error, mostrar_info, mostrar_advertencia,
    confirmar, crear_campo_formulario, VentanaModal, DialogoProcesando,
    agregar_atajos_teclado, EntryConValidacion, EntryConAutocompletado,
    mostrar_notificacion
)

# Inicializar logger
logger = setup_logger()


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE BÚSQUEDA DE PEDIDOS
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaBusqueda(VentanaModal):
    """Ventana para buscar pedidos"""
    
    def __init__(self, parent):
        super().__init__(
            parent,
            VENTANA_BUSQUEDA["titulo"],
            VENTANA_BUSQUEDA["ancho"],
            VENTANA_BUSQUEDA["alto"]
        )
        
        self.buscador = BuscadorPedidos()
        self._crear_widgets()
    
    def _crear_widgets(self):
        # Frame superior - Filtros
        frame_filtros = tk.LabelFrame(self.ventana, text="Filtros de Búsqueda", padx=10, pady=10)
        frame_filtros.pack(fill="x", padx=10, pady=10)
        
        # Fila 1: Tipo de búsqueda y sucursal
        tk.Label(frame_filtros, text="Buscar por:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.tipo_busqueda = tk.StringVar(value="cliente")
        ttk.Combobox(
            frame_filtros, textvariable=self.tipo_busqueda,
            values=["cliente", "cuig", "cuit", "fecha"], state="readonly", width=15
        ).grid(row=0, column=1, padx=5, pady=5)
        
        tk.Label(frame_filtros, text="Sucursal:").grid(row=0, column=2, sticky="e", padx=5, pady=5)
        self.sucursal_var = tk.StringVar(value="Todas")
        ttk.Combobox(
            frame_filtros, textvariable=self.sucursal_var,
            values=["Todas", "GV", "BA"], state="readonly", width=10
        ).grid(row=0, column=3, padx=5, pady=5)
        
        # Fila 2: Término de búsqueda
        tk.Label(frame_filtros, text="Buscar:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.termino_entry = tk.Entry(frame_filtros, width=30)
        self.termino_entry.grid(row=1, column=1, columnspan=2, padx=5, pady=5, sticky="w")
        
        # Fila 3: Fechas
        tk.Label(frame_filtros, text="Fecha desde:").grid(row=2, column=0, sticky="e", padx=5, pady=5)
        self.fecha_desde_entry = tk.Entry(frame_filtros, width=12)
        self.fecha_desde_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")
        self.fecha_desde_entry.insert(0, date.today().strftime("%d/%m/%Y"))
        
        tk.Label(frame_filtros, text="Fecha hasta:").grid(row=2, column=2, sticky="e", padx=5, pady=5)
        self.fecha_hasta_entry = tk.Entry(frame_filtros, width=12)
        self.fecha_hasta_entry.grid(row=2, column=3, padx=5, pady=5, sticky="w")
        self.fecha_hasta_entry.insert(0, date.today().strftime("%d/%m/%Y"))
        
        # Botón buscar
        crear_boton(frame_filtros, "Buscar", self._buscar, "verde", 12, 1).grid(
            row=1, column=3, padx=10, pady=5
        )
        
        # Frame de resultados
        frame_resultados = tk.LabelFrame(self.ventana, text="Resultados", padx=10, pady=10)
        frame_resultados.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Treeview
        columnas = ("sucursal", "fecha", "cliente", "cuig", "cantidad", "cuit")
        self.tree = ttk.Treeview(frame_resultados, columns=columnas, show="headings", height=15)
        
        self.tree.heading("sucursal", text="Suc.")
        self.tree.heading("fecha", text="Fecha")
        self.tree.heading("cliente", text="Cliente")
        self.tree.heading("cuig", text="CUIG")
        self.tree.heading("cantidad", text="Cantidad")
        self.tree.heading("cuit", text="CUIT")
        
        self.tree.column("sucursal", width=50)
        self.tree.column("fecha", width=90)
        self.tree.column("cliente", width=200)
        self.tree.column("cuig", width=70)
        self.tree.column("cantidad", width=80)
        self.tree.column("cuit", width=130)
        
        scrollbar = ttk.Scrollbar(frame_resultados, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        self.label_conteo = tk.Label(self.ventana, text="")
        self.label_conteo.pack(pady=5)
        
        self.termino_entry.bind('<Return>', lambda e: self._buscar())
    
    def _buscar(self):
        tipo = self.tipo_busqueda.get()
        termino = self.termino_entry.get().strip()
        sucursal = self.sucursal_var.get()
        if sucursal == "Todas":
            sucursal = None
        
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        resultados = []
        error = None
        
        if tipo == "cliente":
            resultados, error = self.buscador.buscar_por_cliente(termino, sucursal)
        elif tipo == "cuig":
            resultados, error = self.buscador.buscar_por_cuig(termino, sucursal)
        elif tipo == "cuit":
            resultados, error = self.buscador.buscar_por_cuit(termino, sucursal)
        elif tipo == "fecha":
            try:
                fecha_desde = datetime.strptime(self.fecha_desde_entry.get(), "%d/%m/%Y").date()
                fecha_hasta = datetime.strptime(self.fecha_hasta_entry.get(), "%d/%m/%Y").date()
                resultados, error = self.buscador.buscar_por_fecha(fecha_desde, fecha_hasta, sucursal)
            except ValueError:
                mostrar_error("Formato de fecha inválido. Use DD/MM/YYYY", self.ventana)
                return
        
        if error:
            mostrar_error(error, self.ventana)
            return
        
        for pedido in resultados:
            self.tree.insert("", "end", values=(
                pedido.get("sucursal", ""),
                pedido.get("fecha", ""),
                pedido.get("cliente", ""),
                pedido.get("cuig", ""),
                pedido.get("cantidad", 0),
                pedido.get("cuit", "")
            ))
        
        total_caravanas = sum(p.get("cantidad", 0) or 0 for p in resultados)
        self.label_conteo.config(
            text=f"Encontrados: {len(resultados)} pedidos | Total caravanas: {total_caravanas}"
        )


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE REPORTES
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaReportes(VentanaModal):
    """Ventana para generar reportes"""
    
    def __init__(self, parent):
        super().__init__(
            parent,
            VENTANA_REPORTES["titulo"],
            VENTANA_REPORTES["ancho"],
            VENTANA_REPORTES["alto"]
        )
        
        self.generador = GeneradorReportes()
        self._crear_widgets()
    
    def _crear_widgets(self):
        frame_tipo = tk.LabelFrame(self.ventana, text="Tipo de Reporte", padx=15, pady=10)
        frame_tipo.pack(fill="x", padx=15, pady=10)
        
        self.tipo_reporte = tk.StringVar(value="pedidos")
        
        tk.Radiobutton(frame_tipo, text="Listado de Pedidos", variable=self.tipo_reporte, value="pedidos").pack(anchor="w")
        tk.Radiobutton(frame_tipo, text="Estadísticas (por cliente y mes)", variable=self.tipo_reporte, value="estadisticas").pack(anchor="w")
        tk.Radiobutton(frame_tipo, text="Pedidos Vetes", variable=self.tipo_reporte, value="vetes").pack(anchor="w")
        
        frame_filtros = tk.LabelFrame(self.ventana, text="Filtros (opcional)", padx=15, pady=10)
        frame_filtros.pack(fill="x", padx=15, pady=10)
        
        tk.Label(frame_filtros, text="Sucursal:").grid(row=0, column=0, sticky="e", padx=5, pady=5)
        self.sucursal_var = tk.StringVar(value="Todas")
        ttk.Combobox(frame_filtros, textvariable=self.sucursal_var, values=["Todas", "GV", "BA"], state="readonly", width=12).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        
        tk.Label(frame_filtros, text="Cliente:").grid(row=0, column=2, sticky="e", padx=5, pady=5)
        self.cliente_entry = tk.Entry(frame_filtros, width=20)
        self.cliente_entry.grid(row=0, column=3, sticky="w", padx=5, pady=5)
        
        tk.Label(frame_filtros, text="Fecha desde:").grid(row=1, column=0, sticky="e", padx=5, pady=5)
        self.fecha_desde_entry = tk.Entry(frame_filtros, width=12)
        self.fecha_desde_entry.grid(row=1, column=1, sticky="w", padx=5, pady=5)
        
        tk.Label(frame_filtros, text="Fecha hasta:").grid(row=1, column=2, sticky="e", padx=5, pady=5)
        self.fecha_hasta_entry = tk.Entry(frame_filtros, width=12)
        self.fecha_hasta_entry.grid(row=1, column=3, sticky="w", padx=5, pady=5)
        
        frame_botones = tk.Frame(self.ventana)
        frame_botones.pack(pady=20)
        
        crear_boton(frame_botones, "Generar Reporte", self._generar, "verde", 18, 2).pack(side="left", padx=10)
        crear_boton(frame_botones, "Abrir Carpeta", self._abrir_carpeta, "azul", 18, 2).pack(side="left", padx=10)
    
    def _generar(self):
        tipo = self.tipo_reporte.get()
        sucursal = self.sucursal_var.get()
        if sucursal == "Todas":
            sucursal = None
        
        cliente = self.cliente_entry.get().strip() or None
        fecha_desde = fecha_hasta = None
        
        if self.fecha_desde_entry.get().strip():
            try:
                fecha_desde = datetime.strptime(self.fecha_desde_entry.get(), "%d/%m/%Y").date()
            except ValueError:
                mostrar_error("Formato de fecha 'desde' inválido", self.ventana)
                return
        
        if self.fecha_hasta_entry.get().strip():
            try:
                fecha_hasta = datetime.strptime(self.fecha_hasta_entry.get(), "%d/%m/%Y").date()
            except ValueError:
                mostrar_error("Formato de fecha 'hasta' inválido", self.ventana)
                return
        
        dialogo = DialogoProcesando(self.ventana, "Generando reporte...")
        
        try:
            if tipo == "pedidos":
                ruta, error = self.generador.generar_reporte_pedidos(fecha_desde, fecha_hasta, sucursal, cliente)
            elif tipo == "estadisticas":
                ruta, error = self.generador.generar_reporte_estadisticas(fecha_desde, fecha_hasta, sucursal)
            elif tipo == "vetes":
                ruta, error = self.generador.generar_reporte_vetes(fecha_desde, fecha_hasta, sucursal, cliente)
            
            dialogo.cerrar()
            
            if error:
                mostrar_error(error, self.ventana)
            else:
                if confirmar("Reporte Generado", f"Reporte guardado en:\n{ruta}\n\n¿Desea abrir el archivo?", self.ventana):
                    os.startfile(ruta) if os.name == 'nt' else os.system(f'xdg-open "{ruta}"')
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error al generar reporte: {e}", self.ventana)
    
    def _abrir_carpeta(self):
        if not os.path.exists(REPORTES_DIR):
            os.makedirs(REPORTES_DIR)
        os.startfile(REPORTES_DIR) if os.name == 'nt' else os.system(f'xdg-open "{REPORTES_DIR}"')


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA GESTOR DE CUIG
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaGestorCUIG(VentanaModal):
    """Ventana para gestionar el maestro CUIG"""
    
    def __init__(self, parent):
        super().__init__(parent, VENTANA_GESTOR_CUIG["titulo"], VENTANA_GESTOR_CUIG["ancho"], VENTANA_GESTOR_CUIG["alto"])
        self._crear_widgets()
        self._cargar_lista()
    
    def _crear_widgets(self):
        frame_busqueda = tk.Frame(self.ventana)
        frame_busqueda.pack(fill="x", padx=10, pady=10)
        
        tk.Label(frame_busqueda, text="Buscar:").pack(side="left", padx=5)
        self.busqueda_entry = tk.Entry(frame_busqueda, width=30)
        self.busqueda_entry.pack(side="left", padx=5)
        self.busqueda_entry.bind('<KeyRelease>', lambda e: self._filtrar_lista())
        
        tk.Label(frame_busqueda, text="Total: ").pack(side="left", padx=20)
        self.label_total = tk.Label(frame_busqueda, text="0")
        self.label_total.pack(side="left")
        
        frame_lista = tk.Frame(self.ventana)
        frame_lista.pack(fill="both", expand=True, padx=10, pady=5)
        
        columnas = ("cuig", "cliente", "razon_social", "cuit")
        self.tree = ttk.Treeview(frame_lista, columns=columnas, show="headings", height=15)
        
        self.tree.heading("cuig", text="CUIG")
        self.tree.heading("cliente", text="Cliente")
        self.tree.heading("razon_social", text="Razón Social")
        self.tree.heading("cuit", text="CUIT")
        
        self.tree.column("cuig", width=80)
        self.tree.column("cliente", width=200)
        self.tree.column("razon_social", width=250)
        self.tree.column("cuit", width=130)
        
        scrollbar = ttk.Scrollbar(frame_lista, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.tree.bind('<Double-1>', self._editar_seleccionado)
        
        frame_botones = tk.Frame(self.ventana)
        frame_botones.pack(fill="x", padx=10, pady=10)
        
        crear_boton(frame_botones, "Nuevo", self._nuevo_cuig, "verde", 10, 1).pack(side="left", padx=5)
        crear_boton(frame_botones, "Editar", self._editar_seleccionado, "azul", 10, 1).pack(side="left", padx=5)
        crear_boton(frame_botones, "Eliminar", self._eliminar_seleccionado, "rojo", 10, 1).pack(side="left", padx=5)
        ttk.Separator(frame_botones, orient="vertical").pack(side="left", fill="y", padx=15)
        crear_boton(frame_botones, "Exportar Excel", self._exportar, "gris", 12, 1).pack(side="left", padx=5)
        crear_boton(frame_botones, "Importar Excel", self._importar, "gris", 12, 1).pack(side="left", padx=5)
    
    def _cargar_lista(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        maestro = get_maestro()
        for cuig in sorted(maestro.keys()):
            datos = maestro[cuig]
            self.tree.insert("", "end", values=(cuig, datos.get("cliente", ""), datos.get("razon_social", ""), datos.get("cuit", "")))
        self.label_total.config(text=str(len(maestro)))
    
    def _filtrar_lista(self):
        termino = self.busqueda_entry.get().strip().upper()
        for item in self.tree.get_children():
            self.tree.delete(item)
        resultados = buscar_cuigs(termino) if termino else get_maestro()
        for cuig in sorted(resultados.keys()):
            datos = resultados[cuig]
            self.tree.insert("", "end", values=(cuig, datos.get("cliente", ""), datos.get("razon_social", ""), datos.get("cuit", "")))
        self.label_total.config(text=str(len(resultados)))
    
    def _nuevo_cuig(self):
        VentanaEditarCUIG(self.ventana, None, self._cargar_lista)
    
    def _editar_seleccionado(self, event=None):
        seleccion = self.tree.selection()
        if not seleccion:
            mostrar_error("Seleccione un CUIG para editar", self.ventana)
            return
        cuig = self.tree.item(seleccion[0])["values"][0]
        VentanaEditarCUIG(self.ventana, cuig, self._cargar_lista)
    
    def _eliminar_seleccionado(self):
        seleccion = self.tree.selection()
        if not seleccion:
            mostrar_error("Seleccione un CUIG para eliminar", self.ventana)
            return
        cuig = self.tree.item(seleccion[0])["values"][0]
        if confirmar("Confirmar eliminación", f"¿Eliminar el CUIG '{cuig}'?", self.ventana):
            exito, error = eliminar_cuig(cuig)
            if exito:
                mostrar_info("Éxito", f"CUIG '{cuig}' eliminado", self.ventana)
                self._cargar_lista()
            else:
                mostrar_error(error, self.ventana)
    
    def _exportar(self):
        ruta = filedialog.asksaveasfilename(parent=self.ventana, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], initialfile="maestro_cuig_export.xlsx")
        if ruta:
            exito, error = exportar_maestro_excel(ruta)
            if exito:
                mostrar_info("Éxito", f"Exportado a:\n{ruta}", self.ventana)
            else:
                mostrar_error(error, self.ventana)
    
    def _importar(self):
        ruta = filedialog.askopenfilename(parent=self.ventana, filetypes=[("Excel", "*.xlsx")])
        if not ruta:
            return
        modo = "actualizar" if confirmar("Modo", "¿Actualizar CUIGs existentes?\n\nSÍ = Actualizar y agregar\nNO = Solo agregar nuevos", self.ventana) else "agregar"
        exito, mensaje = importar_maestro_excel(ruta, modo)
        if exito:
            mostrar_info("Completado", mensaje, self.ventana)
            self._cargar_lista()
        else:
            mostrar_error(mensaje, self.ventana)


class VentanaEditarCUIG(VentanaModal):
    """Ventana para crear/editar un CUIG"""
    
    def __init__(self, parent, cuig=None, callback=None):
        self.cuig_original = cuig
        self.callback = callback
        self.es_nuevo = cuig is None
        titulo = "Nuevo CUIG" if self.es_nuevo else f"Editar: {cuig}"
        super().__init__(parent, titulo, 500, 400)
        self._crear_widgets()
        if not self.es_nuevo:
            self._cargar_datos()
    
    def _crear_widgets(self):
        frame = tk.Frame(self.ventana, padx=30, pady=20)
        frame.pack(fill="both", expand=True)
        
        row = 0
        tk.Label(frame, text="CUIG:", width=15, anchor="e").grid(row=row, column=0, pady=8, sticky="e")
        self.cuig_entry = tk.Entry(frame, width=30)
        self.cuig_entry.grid(row=row, column=1, pady=8, sticky="w")
        if not self.es_nuevo:
            self.cuig_entry.insert(0, self.cuig_original)
            self.cuig_entry.config(state="disabled")
        
        for campo in [("Cliente:", "cliente"), ("Razón Social:", "razon_social"), ("Establecimiento:", "establecimiento"), ("CUIT:", "cuit"), ("RENSPA:", "renspa"), ("CV:", "cv")]:
            row += 1
            tk.Label(frame, text=campo[0], width=15, anchor="e").grid(row=row, column=0, pady=8, sticky="e")
            entry = tk.Entry(frame, width=30)
            entry.grid(row=row, column=1, pady=8, sticky="w")
            setattr(self, f"{campo[1]}_entry", entry)
        
        row += 1
        frame_btn = tk.Frame(frame)
        frame_btn.grid(row=row, column=0, columnspan=2, pady=20)
        crear_boton(frame_btn, "Guardar", self._guardar, "verde", 12, 1).pack(side="left", padx=10)
        crear_boton(frame_btn, "Cancelar", self.cerrar, "gris", 12, 1).pack(side="left", padx=10)
    
    def _cargar_datos(self):
        datos = obtener_cuig(self.cuig_original)
        if datos:
            self.cliente_entry.insert(0, datos.get("cliente", ""))
            self.razon_social_entry.insert(0, datos.get("razon_social", ""))
            self.establecimiento_entry.insert(0, datos.get("establecimiento", ""))
            self.cuit_entry.insert(0, datos.get("cuit", ""))
            self.renspa_entry.insert(0, datos.get("renspa", ""))
            self.cv_entry.insert(0, datos.get("cv", ""))
    
    def _guardar(self):
        cuig = self.cuig_entry.get().strip().upper()
        if self.es_nuevo:
            if not validate_cuig(cuig):
                mostrar_error("CUIG inválido (5 caracteres alfanuméricos)", self.ventana)
                return
            if existe_cuig(cuig):
                mostrar_error(f"El CUIG '{cuig}' ya existe", self.ventana)
                return
        
        datos = {
            "cliente": self.cliente_entry.get().strip().upper(),
            "razon_social": self.razon_social_entry.get().strip().upper(),
            "establecimiento": self.establecimiento_entry.get().strip().upper(),
            "cuit": self.cuit_entry.get().strip(),
            "renspa": self.renspa_entry.get().strip(),
            "cv": self.cv_entry.get().strip()
        }
        
        exito, error = agregar_cuig(cuig, datos) if self.es_nuevo else actualizar_cuig(self.cuig_original, datos)
        if exito:
            mostrar_info("Éxito", f"CUIG '{cuig}' guardado", self.ventana)
            if self.callback:
                self.callback()
            self.cerrar()
        else:
            mostrar_error(error, self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE CONFIGURACIÓN
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaConfiguracion(VentanaModal):
    """Ventana de configuración"""
    
    def __init__(self, parent):
        super().__init__(parent, VENTANA_CONFIGURACION["titulo"], VENTANA_CONFIGURACION["ancho"] + 50, VENTANA_CONFIGURACION["alto"] + 50)
        self._crear_widgets()
        self._cargar_valores()
    
    def _crear_widgets(self):
        notebook = ttk.Notebook(self.ventana)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Tab General
        tab_general = tk.Frame(notebook, padx=20, pady=20)
        notebook.add(tab_general, text="General")
        
        self.var_confirmar = tk.BooleanVar()
        tk.Checkbutton(tab_general, text="Confirmar antes de guardar pedidos", variable=self.var_confirmar).pack(anchor="w", pady=5)
        
        self.var_backup = tk.BooleanVar()
        tk.Checkbutton(tab_general, text="Crear backup automático", variable=self.var_backup).pack(anchor="w", pady=5)
        
        self.var_validacion = tk.BooleanVar()
        tk.Checkbutton(tab_general, text="Validación en tiempo real", variable=self.var_validacion).pack(anchor="w", pady=5)
        
        self.var_notif = tk.BooleanVar()
        tk.Checkbutton(tab_general, text="Mostrar notificaciones", variable=self.var_notif).pack(anchor="w", pady=5)
        
        frame_suc = tk.Frame(tab_general)
        frame_suc.pack(anchor="w", pady=10)
        tk.Label(frame_suc, text="Sucursal por defecto:").pack(side="left")
        self.var_sucursal = tk.StringVar()
        ttk.Combobox(frame_suc, textvariable=self.var_sucursal, values=["", "GV", "BA"], width=10, state="readonly").pack(side="left", padx=10)
        
        # Tab Archivo Excel
        tab_excel = tk.Frame(notebook, padx=20, pady=20)
        notebook.add(tab_excel, text="Archivo Excel")
        
        # Archivo Principal
        tk.Label(tab_excel, text="Archivo Excel Principal:", font=("Arial", 10, "bold")).pack(anchor="w", pady=(0, 5))
        
        frame_ruta = tk.Frame(tab_excel)
        frame_ruta.pack(fill="x", pady=5)
        
        self.ruta_excel_var = tk.StringVar()
        self.ruta_entry = tk.Entry(frame_ruta, textvariable=self.ruta_excel_var, width=50, state="readonly")
        self.ruta_entry.pack(side="left", fill="x", expand=True)
        
        crear_boton(frame_ruta, "Cambiar...", self._cambiar_ruta_excel, "azul", 10, 1).pack(side="left", padx=(10, 0))
        
        tk.Label(tab_excel, text="Archivo donde se guardan todos los datos del programa.", 
                 fg="gray", font=("Arial", 9)).pack(anchor="w", pady=(5, 15))
        
        # Archivo COPIA BA para sincronización
        tk.Label(tab_excel, text="Archivo Excel COPIA BA (para sincronizar):", font=("Arial", 10, "bold")).pack(anchor="w", pady=(10, 5))
        
        frame_ruta_copia = tk.Frame(tab_excel)
        frame_ruta_copia.pack(fill="x", pady=5)
        
        self.ruta_copia_ba_var = tk.StringVar()
        self.ruta_copia_entry = tk.Entry(frame_ruta_copia, textvariable=self.ruta_copia_ba_var, width=50, state="readonly")
        self.ruta_copia_entry.pack(side="left", fill="x", expand=True)
        
        crear_boton(frame_ruta_copia, "Cambiar...", self._cambiar_ruta_copia_ba, "azul", 10, 1).pack(side="left", padx=(10, 0))
        
        tk.Label(tab_excel, text="Archivo destino para sincronizar datos de BA (Herramientas > Sincronizar con BA).", 
                 fg="gray", font=("Arial", 9)).pack(anchor="w", pady=(5, 0))
        
        # Tab Backups
        tab_backups = tk.Frame(notebook, padx=20, pady=20)
        notebook.add(tab_backups, text="Backups")
        
        frame_max = tk.Frame(tab_backups)
        frame_max.pack(anchor="w", pady=10)
        tk.Label(frame_max, text="Máximo de backups:").pack(side="left")
        self.var_max_backups = tk.StringVar()
        tk.Spinbox(frame_max, textvariable=self.var_max_backups, from_=5, to=50, width=5).pack(side="left", padx=10)
        
        tk.Label(tab_backups, text="Backups disponibles:", font=("Arial", 10, "bold")).pack(anchor="w", pady=(20, 5))
        
        frame_lista = tk.Frame(tab_backups)
        frame_lista.pack(fill="both", expand=True)
        self.lista_backups = tk.Listbox(frame_lista, height=6)
        self.lista_backups.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(frame_lista, orient="vertical", command=self.lista_backups.yview)
        scrollbar.pack(side="right", fill="y")
        self.lista_backups.configure(yscrollcommand=scrollbar.set)
        
        crear_boton(tab_backups, "Restaurar seleccionado", self._restaurar_backup, "azul", 20, 1).pack(pady=10)
        
        # Botones
        frame_btn = tk.Frame(self.ventana)
        frame_btn.pack(pady=15)
        crear_boton(frame_btn, "Guardar", self._guardar, "verde", 12, 1).pack(side="left", padx=10)
        crear_boton(frame_btn, "Restaurar Defaults", self._restaurar_defaults, "gris", 14, 1).pack(side="left", padx=10)
        crear_boton(frame_btn, "Cancelar", self.cerrar, "gris", 12, 1).pack(side="left", padx=10)
    
    def _cargar_valores(self):
        config = get_config()
        self.var_confirmar.set(config.get("confirmar_antes_guardar", True))
        self.var_backup.set(config.get("crear_backup_automatico", True))
        self.var_validacion.set(config.get("validacion_tiempo_real", True))
        self.var_notif.set(config.get("mostrar_notificaciones", True))
        self.var_sucursal.set(config.get("sucursal_default", ""))
        self.var_max_backups.set(str(config.get("max_backups", 10)))
        
        # Cargar ruta de Excel principal
        ruta_guardada = config.get("ruta_excel_guardada", "")
        if ruta_guardada:
            self.ruta_excel_var.set(ruta_guardada)
        else:
            import config as cfg
            self.ruta_excel_var.set(cfg.EXCEL_FILE)
        
        # Cargar ruta de Excel COPIA BA
        ruta_copia = config.get("ruta_excel_copia_ba", "")
        self.ruta_copia_ba_var.set(ruta_copia)
        
        self._actualizar_lista_backups()
    
    def _cambiar_ruta_excel(self):
        """Permite cambiar la ruta del archivo Excel principal"""
        archivo = filedialog.askopenfilename(
            parent=self.ventana,
            title="Seleccionar archivo Excel de Caravanas",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )
        
        if archivo:
            self.ruta_excel_var.set(archivo)
    
    def _cambiar_ruta_copia_ba(self):
        """Permite cambiar la ruta del archivo Excel COPIA BA"""
        archivo = filedialog.askopenfilename(
            parent=self.ventana,
            title="Seleccionar archivo Excel COPIA BA para sincronizar",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )
        
        if archivo:
            self.ruta_copia_ba_var.set(archivo)
    
    def _actualizar_lista_backups(self):
        self.lista_backups.delete(0, tk.END)
        for b in obtener_lista_backups():
            self.lista_backups.insert(tk.END, f"{b['fecha_str']} - {b['nombre']}")
    
    def _restaurar_backup(self):
        sel = self.lista_backups.curselection()
        if not sel:
            mostrar_error("Seleccione un backup", self.ventana)
            return
        backups = obtener_lista_backups()
        backup = backups[sel[0]]
        if confirmar("Confirmar", f"¿Restaurar backup?\n\n{backup['fecha_str']}", self.ventana):
            exito, msg = restaurar_backup(backup["ruta"])
            mostrar_info("Resultado", msg, self.ventana) if exito else mostrar_error(msg, self.ventana)
            self._actualizar_lista_backups()
    
    def _guardar(self):
        import config as cfg
        from user_config import actualizar_configuracion
        
        nueva_ruta = self.ruta_excel_var.get()
        nueva_ruta_copia = self.ruta_copia_ba_var.get()
        
        # Verificar que la ruta principal exista
        if nueva_ruta and not os.path.exists(nueva_ruta):
            mostrar_error(f"El archivo principal no existe:\n{nueva_ruta}", self.ventana)
            return
        
        # Verificar que la ruta copia exista (si se especificó)
        if nueva_ruta_copia and not os.path.exists(nueva_ruta_copia):
            mostrar_error(f"El archivo COPIA BA no existe:\n{nueva_ruta_copia}", self.ventana)
            return
        
        nuevos = {
            "confirmar_antes_guardar": self.var_confirmar.get(),
            "crear_backup_automatico": self.var_backup.get(),
            "validacion_tiempo_real": self.var_validacion.get(),
            "mostrar_notificaciones": self.var_notif.get(),
            "sucursal_default": self.var_sucursal.get(),
            "max_backups": int(self.var_max_backups.get()),
            "ruta_excel_guardada": nueva_ruta,
            "ruta_excel_copia_ba": nueva_ruta_copia
        }
        
        exito, error = actualizar_configuracion(nuevos)
        
        if exito:
            # Actualizar la ruta en config si cambió
            if nueva_ruta:
                cfg.EXCEL_FILE = nueva_ruta
            
            mostrar_info("Éxito", "Configuración guardada.\n\nLos cambios en las rutas se aplicarán.", self.ventana)
            self.cerrar()
        else:
            mostrar_error(error, self.ventana)
    
    def _restaurar_defaults(self):
        if confirmar("Confirmar", "¿Restaurar configuración por defecto?\n\nEsto también borrará la ruta guardada del Excel.", self.ventana):
            restaurar_defaults()
            self._cargar_valores()
            mostrar_info("Éxito", "Configuración restaurada", self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE GESTIÓN DE FACTURACIÓN
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaGestionFacturacion(VentanaModal):
    """Ventana para gestionar pedidos pendientes de cargar al CRM"""
    
    def __init__(self, parent):
        super().__init__(parent, "Gestión de Facturación", 1200, 650)
        self.pedidos_pendientes = []
        self.formularios = {}  # Diccionario para guardar nº formulario por item
        self._crear_widgets()
        self._cargar_pendientes()
    
    def _crear_widgets(self):
        # Frame superior - Filtros
        frame_filtros = tk.LabelFrame(self.ventana, text="Filtros", padx=10, pady=5)
        frame_filtros.pack(fill="x", padx=10, pady=(10, 5))
        
        tk.Label(frame_filtros, text="Tipo:").pack(side="left", padx=5)
        self.tipo_var = tk.StringVar(value="Datos")
        combo_tipo = ttk.Combobox(frame_filtros, textvariable=self.tipo_var, 
                     values=["Datos", "Vetes"], state="readonly", width=8)
        combo_tipo.pack(side="left", padx=5)
        combo_tipo.bind('<<ComboboxSelected>>', lambda e: self._cargar_pendientes())
        
        tk.Label(frame_filtros, text="Sucursal:").pack(side="left", padx=(15, 5))
        self.sucursal_var = tk.StringVar(value="Todas")
        ttk.Combobox(frame_filtros, textvariable=self.sucursal_var, 
                     values=["Todas", "GV", "BA"], state="readonly", width=10).pack(side="left", padx=5)
        
        tk.Label(frame_filtros, text="Cliente:").pack(side="left", padx=(15, 5))
        self.cliente_entry = tk.Entry(frame_filtros, width=20)
        self.cliente_entry.pack(side="left", padx=5)
        
        crear_boton(frame_filtros, "Filtrar", self._cargar_pendientes, "azul", 10, 1).pack(side="left", padx=20)
        crear_boton(frame_filtros, "Actualizar", self._cargar_pendientes, "gris", 10, 1).pack(side="left", padx=5)
        
        # Instrucciones
        tk.Label(frame_filtros, text="| Doble click en celda = Copiar", 
                 font=("Arial", 9, "italic"), fg="#666666").pack(side="right", padx=10)
        
        # Frame de la tabla
        frame_tabla = tk.LabelFrame(self.ventana, text="Pedidos pendientes de cargar (doble click para copiar)", padx=10, pady=5)
        frame_tabla.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Treeview con todas las columnas necesarias
        columnas = ("seleccionar", "sucursal", "fecha", "cliente", "razon_social", 
                    "cuit", "establecimiento", "cv", "cuig", "renspa", "cantidad", "formulario")
        self.tree = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=15)
        
        # Configurar encabezados
        self.tree.heading("seleccionar", text="✓")
        self.tree.heading("sucursal", text="Suc.")
        self.tree.heading("fecha", text="Fecha")
        self.tree.heading("cliente", text="Cliente")
        self.tree.heading("razon_social", text="Razón Social")
        self.tree.heading("cuit", text="CUIT")
        self.tree.heading("establecimiento", text="Establecimiento")
        self.tree.heading("cv", text="CV")
        self.tree.heading("cuig", text="CUIG")
        self.tree.heading("renspa", text="RENSPA")
        self.tree.heading("cantidad", text="Cant.")
        self.tree.heading("formulario", text="Nº Formulario")
        
        # Configurar anchos
        self.tree.column("seleccionar", width=30, anchor="center")
        self.tree.column("sucursal", width=40, anchor="center")
        self.tree.column("fecha", width=80, anchor="center")
        self.tree.column("cliente", width=100)
        self.tree.column("razon_social", width=180)
        self.tree.column("cuit", width=110, anchor="center")
        self.tree.column("establecimiento", width=120)
        self.tree.column("cv", width=50, anchor="center")
        self.tree.column("cuig", width=60, anchor="center")
        self.tree.column("renspa", width=140, anchor="center")
        self.tree.column("cantidad", width=50, anchor="center")
        self.tree.column("formulario", width=100, anchor="center")
        
        # Configurar estilo para selección de celda
        style = ttk.Style()
        style.configure("Treeview", rowheight=25)
        self.tree.tag_configure('celda_seleccionada', background='#cce5ff')
        
        # Scrollbars
        scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar_y.pack(side="right", fill="y")
        
        # Frame para scrollbar horizontal
        scrollbar_x.pack(side="bottom", fill="x")
        
        # Bindings
        self.tree.bind('<Button-1>', self._on_click)
        self.tree.bind('<Double-1>', self._on_doble_click)
        self.tree.bind('<Button-3>', self._mostrar_menu_contextual)  # Click derecho
        self.ventana.bind('<Control-c>', self._copiar_con_ctrl_c)
        self.ventana.bind('<Control-C>', self._copiar_con_ctrl_c)
        
        # Set para rastrear items seleccionados
        self.seleccionados = set()
        
        # Variables para tracking de celda actual
        self.celda_actual = None
        self.item_actual = None
        self.fila_datos = {}  # Guardar fila Excel por item
        
        # Menú contextual
        self.menu_contextual = tk.Menu(self.ventana, tearoff=0)
        self.menu_contextual.add_command(label="Copiar celda", command=self._copiar_celda_seleccionada)
        self.menu_contextual.add_command(label="Copiar fila completa", command=self._copiar_fila_completa)
        self.menu_contextual.add_separator()
        self.menu_contextual.add_command(label="Editar Nº Formulario", command=self._editar_formulario)
        
        # Frame inferior - Acciones
        frame_acciones = tk.LabelFrame(self.ventana, text="Acciones", padx=10, pady=10)
        frame_acciones.pack(fill="x", padx=10, pady=10)
        
        frame_izq = tk.Frame(frame_acciones)
        frame_izq.pack(side="left", fill="x", expand=True)
        
        tk.Label(frame_izq, text="Nº Formulario para seleccionados:").pack(side="left", padx=5)
        self.formulario_entry = tk.Entry(frame_izq, width=15, font=("Arial", 11))
        self.formulario_entry.pack(side="left", padx=5)
        crear_boton(frame_izq, "Aplicar a seleccionados", self._aplicar_formulario_masivo, "azul", 18, 1).pack(side="left", padx=5)
        
        frame_der = tk.Frame(frame_acciones)
        frame_der.pack(side="right")
        
        crear_boton(frame_der, "Seleccionar Todos", self._seleccionar_todos, "gris", 14, 1).pack(side="left", padx=5)
        crear_boton(frame_der, "Deseleccionar", self._deseleccionar_todos, "gris", 12, 1).pack(side="left", padx=5)
        crear_boton(frame_der, "Marcar CARGADOS", self._marcar_cargados, "verde", 16, 1).pack(side="left", padx=10)
        
        # Label de conteo
        self.label_conteo = tk.Label(self.ventana, text="", font=("Arial", 10))
        self.label_conteo.pack(pady=5)
    
    def _cargar_pendientes(self):
        """Carga los pedidos pendientes de cargar según el tipo seleccionado"""
        import openpyxl
        import config
        from config import HOJAS
        from datetime import datetime, timedelta
        
        # Limpiar tabla
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.seleccionados.clear()
        self.pedidos_pendientes = []
        self.formularios = {}
        self.fila_datos = {}
        
        tipo = self.tipo_var.get()
        
        try:
            wb = openpyxl.load_workbook(config.EXCEL_FILE, data_only=True)
            
            sucursal_filtro = self.sucursal_var.get()
            cliente_filtro = self.cliente_entry.get().strip().upper()
            
            sucursales = ["GV", "BA"] if sucursal_filtro == "Todas" else [sucursal_filtro]
            
            if tipo == "Datos":
                # Cargar desde hojas Datos GV / Datos BA
                for suc in sucursales:
                    ws = wb[HOJAS[suc]["resumen"]]
                    
                    for row in range(2, ws.max_row + 1):
                        # Columna C = estado (columna 3)
                        estado = ws.cell(row=row, column=3).value
                        
                        # Solo mostrar si NO está cargado
                        if estado and str(estado).strip().upper() == "CARGADO":
                            continue
                        
                        # Obtener datos
                        fecha = ws.cell(row=row, column=1).value
                        cliente = ws.cell(row=row, column=2).value
                        razon_social = ws.cell(row=row, column=4).value
                        cuit = ws.cell(row=row, column=5).value
                        establecimiento = ws.cell(row=row, column=6).value
                        cuig = ws.cell(row=row, column=7).value
                        cv = ws.cell(row=row, column=8).value
                        renspa = ws.cell(row=row, column=9).value
                        cantidad = ws.cell(row=row, column=10).value
                        
                        if not cliente and not fecha:
                            continue
                        
                        if cliente_filtro and cliente_filtro not in str(cliente or "").upper():
                            continue
                        
                        # Formatear fecha
                        if isinstance(fecha, datetime):
                            fecha_str = fecha.strftime("%d/%m/%Y")
                        elif isinstance(fecha, (int, float)):
                            fecha_dt = datetime(1899, 12, 30) + timedelta(days=int(fecha))
                            fecha_str = fecha_dt.strftime("%d/%m/%Y")
                        else:
                            fecha_str = str(fecha) if fecha else ""
                        
                        item_id = self.tree.insert("", "end", values=(
                            "☐", suc, fecha_str, cliente or "", razon_social or "",
                            cuit or "", establecimiento or "", cv or "", cuig or "",
                            renspa or "", cantidad or 0, ""
                        ))
                        self.formularios[item_id] = ""
                        self.fila_datos[item_id] = row
                        self.pedidos_pendientes.append({"item_id": item_id, "fila": row, "sucursal": suc})
            
            else:  # Vetes
                # Cargar desde hojas Vetes GV / Vetes BA
                hojas_vetes = {"GV": "Vetes GV", "BA": "Vetes BA"}
                
                for suc in sucursales:
                    if hojas_vetes[suc] not in wb.sheetnames:
                        continue
                    ws = wb[hojas_vetes[suc]]
                    
                    for row in range(3, ws.max_row + 1):  # Vetes empieza en fila 3
                        # Columna B = PEDIDO (estado)
                        estado = ws.cell(row=row, column=2).value
                        
                        # Solo mostrar si NO está cargado
                        if estado and str(estado).strip().upper() == "CARGADO":
                            continue
                        
                        # Obtener datos de Vetes
                        # A=Fecha, B=Pedido, C=Cliente, D=Cantidad, E-F=Caja, G-H=Bolsa, I-J=Rango, K=CantBolsas, L=NroForm
                        fecha = ws.cell(row=row, column=1).value
                        cliente = ws.cell(row=row, column=3).value
                        cantidad = ws.cell(row=row, column=4).value
                        caja_desde = ws.cell(row=row, column=5).value
                        caja_hasta = ws.cell(row=row, column=6).value
                        rango_desde = ws.cell(row=row, column=9).value
                        rango_hasta = ws.cell(row=row, column=10).value
                        nro_formulario = ws.cell(row=row, column=12).value or ""
                        
                        if not cliente and not fecha:
                            continue
                        
                        if cliente_filtro and cliente_filtro not in str(cliente or "").upper():
                            continue
                        
                        # Formatear fecha
                        if isinstance(fecha, datetime):
                            fecha_str = fecha.strftime("%d/%m/%Y")
                        elif isinstance(fecha, (int, float)):
                            fecha_dt = datetime(1899, 12, 30) + timedelta(days=int(fecha))
                            fecha_str = fecha_dt.strftime("%d/%m/%Y")
                        else:
                            fecha_str = str(fecha) if fecha else ""
                        
                        # Para Vetes, mostramos info diferente en las columnas
                        # Usamos las mismas columnas pero con datos diferentes
                        caja_info = f"{caja_desde}-{caja_hasta}" if caja_desde else ""
                        rango_info = f"{rango_desde}-{rango_hasta}" if rango_desde else ""
                        
                        item_id = self.tree.insert("", "end", values=(
                            "☐", suc, fecha_str, cliente or "", 
                            f"Caja: {caja_info}",  # En lugar de razón social
                            f"Rango: {rango_info}",  # En lugar de CUIT
                            "", "", "",  # Establecimiento, CV, CUIG vacíos
                            cantidad or 0,
                            nro_formulario
                        ))
                        self.formularios[item_id] = nro_formulario
                        self.fila_datos[item_id] = row
                        self.pedidos_pendientes.append({"item_id": item_id, "fila": row, "sucursal": suc})
            
            wb.close()
            
            # Actualizar conteo
            total = len(self.pedidos_pendientes)
            tipo_texto = "pedidos" if tipo == "Datos" else "pedidos Vetes"
            self.label_conteo.config(text=f"Total pendientes: {total} {tipo_texto}")
            
        except Exception as e:
            mostrar_error(f"Error al cargar pedidos: {e}", self.ventana)
    
    def _on_click(self, event):
        """Maneja click simple - toggle selección en checkbox, o seleccionar celda"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        
        item = self.tree.identify_row(event.y)
        if not item:
            return
        
        columna = self.tree.identify_column(event.x)
        col_index = int(columna.replace("#", "")) - 1
        
        # Si click en checkbox (columna 0), toggle selección
        if col_index == 0:
            valores = list(self.tree.item(item, "values"))
            if item in self.seleccionados:
                self.seleccionados.remove(item)
                valores[0] = "☐"
            else:
                self.seleccionados.add(item)
                valores[0] = "☑"
            self.tree.item(item, values=valores)
            self._actualizar_conteo_seleccion()
        else:
            # Guardar celda seleccionada para Ctrl+C
            self.item_actual = item
            self.celda_actual = col_index
            
            # Resaltar la fila seleccionada
            self.tree.selection_set(item)
            
            # Mostrar qué celda está seleccionada
            valores = self.tree.item(item, "values")
            if col_index < len(valores):
                columnas = ("✓", "Suc.", "Fecha", "Cliente", "Razón Social", 
                           "CUIT", "Establecimiento", "CV", "CUIG", "RENSPA", "Cant.", "Nº Form.")
                nombre_col = columnas[col_index] if col_index < len(columnas) else ""
                self.label_conteo.config(text=f"Celda seleccionada: {nombre_col} | Ctrl+C para copiar")
    
    def _on_doble_click(self, event):
        """Maneja doble click - copiar contenido de celda"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        
        item = self.tree.identify_row(event.y)
        if not item:
            return
        
        columna = self.tree.identify_column(event.x)
        col_index = int(columna.replace("#", "")) - 1
        
        # Si es la columna de formulario, permitir editar
        if col_index == 11:  # Columna formulario (índice 11 sin columna fila)
            self._editar_formulario_item(item)
            return
        
        # Copiar valor al portapapeles
        valores = self.tree.item(item, "values")
        if col_index < len(valores):
            valor = str(valores[col_index])
            self.ventana.clipboard_clear()
            self.ventana.clipboard_append(valor)
            
            # Mostrar feedback visual
            columnas = ("✓", "Suc.", "Fecha", "Cliente", "Razón Social", 
                       "CUIT", "Establecimiento", "CV", "CUIG", "Cant.", "Nº Form.")
            nombre_col = columnas[col_index] if col_index < len(columnas) else ""
            self.label_conteo.config(text=f"Copiado: {valor} ({nombre_col})")
            self.ventana.after(2000, self._actualizar_conteo_seleccion)
    
    def _copiar_con_ctrl_c(self, event=None):
        """Copia la celda seleccionada con Ctrl+C"""
        if self.item_actual and self.celda_actual is not None:
            valores = self.tree.item(self.item_actual, "values")
            if self.celda_actual < len(valores):
                valor = str(valores[self.celda_actual])
                self.ventana.clipboard_clear()
                self.ventana.clipboard_append(valor)
                
                columnas = ("✓", "Suc.", "Fecha", "Cliente", "Razón Social", 
                           "CUIT", "Establecimiento", "CV", "CUIG", "RENSPA", "Cant.", "Nº Form.")
                nombre_col = columnas[self.celda_actual] if self.celda_actual < len(columnas) else ""
                self.label_conteo.config(text=f"Copiado: {valor} ({nombre_col})")
                self.ventana.after(2000, self._actualizar_conteo_seleccion)
    
    def _mostrar_menu_contextual(self, event):
        """Muestra menú contextual con click derecho"""
        item = self.tree.identify_row(event.y)
        if not item:
            return
        
        columna = self.tree.identify_column(event.x)
        col_index = int(columna.replace("#", "")) - 1
        
        self.item_actual = item
        self.celda_actual = col_index
        
        self.tree.selection_set(item)
        self.menu_contextual.post(event.x_root, event.y_root)
    
    def _copiar_celda_seleccionada(self):
        """Copia la celda actual al portapapeles"""
        if self.item_actual and self.celda_actual is not None:
            valores = self.tree.item(self.item_actual, "values")
            if self.celda_actual < len(valores):
                valor = str(valores[self.celda_actual])
                self.ventana.clipboard_clear()
                self.ventana.clipboard_append(valor)
                self.label_conteo.config(text=f"Copiado: {valor}")
                self.ventana.after(2000, self._actualizar_conteo_seleccion)
    
    def _copiar_fila_completa(self):
        """Copia toda la fila al portapapeles (separado por tabs)"""
        if self.item_actual:
            valores = self.tree.item(self.item_actual, "values")
            # Excluir checkbox, copiar datos útiles (desde sucursal)
            datos = valores[1:]  # Desde sucursal en adelante
            texto = "\t".join(str(v) for v in datos)
            self.ventana.clipboard_clear()
            self.ventana.clipboard_append(texto)
            self.label_conteo.config(text="Fila copiada al portapapeles")
            self.ventana.after(2000, self._actualizar_conteo_seleccion)
    
    def _editar_formulario(self):
        """Edita el número de formulario de la fila actual"""
        if self.item_actual:
            self._editar_formulario_item(self.item_actual)
    
    def _editar_formulario_item(self, item):
        """Abre diálogo para editar número de formulario"""
        valores = list(self.tree.item(item, "values"))
        actual = valores[11] if len(valores) > 11 else ""  # Índice 11 sin columna fila
        
        # Crear ventana de edición
        dialog = tk.Toplevel(self.ventana)
        dialog.title("Nº Formulario")
        dialog.geometry("300x100")
        dialog.transient(self.ventana)
        dialog.grab_set()
        
        # Centrar
        dialog.update_idletasks()
        x = self.ventana.winfo_x() + (self.ventana.winfo_width() - 300) // 2
        y = self.ventana.winfo_y() + (self.ventana.winfo_height() - 100) // 2
        dialog.geometry(f"+{x}+{y}")
        
        tk.Label(dialog, text=f"Cliente: {valores[3]}", font=("Arial", 10)).pack(pady=5)  # Índice 3 = cliente
        
        frame = tk.Frame(dialog)
        frame.pack(pady=10)
        tk.Label(frame, text="Nº Formulario:").pack(side="left", padx=5)
        entry = tk.Entry(frame, width=20, font=("Arial", 11))
        entry.pack(side="left", padx=5)
        entry.insert(0, actual)
        entry.select_range(0, tk.END)
        entry.focus()
        
        def guardar():
            nuevo_valor = entry.get().strip()
            valores[11] = nuevo_valor  # Índice 11 sin columna fila
            self.tree.item(item, values=valores)
            self.formularios[item] = nuevo_valor
            dialog.destroy()
        
        def cancelar():
            dialog.destroy()
        
        entry.bind('<Return>', lambda e: guardar())
        entry.bind('<Escape>', lambda e: cancelar())
        
        frame_btn = tk.Frame(dialog)
        frame_btn.pack(pady=5)
        tk.Button(frame_btn, text="Guardar", command=guardar, width=10).pack(side="left", padx=5)
        tk.Button(frame_btn, text="Cancelar", command=cancelar, width=10).pack(side="left", padx=5)
    
    def _aplicar_formulario_masivo(self):
        """Aplica el número de formulario a todos los seleccionados"""
        if not self.seleccionados:
            mostrar_error("No hay pedidos seleccionados", self.ventana)
            return
        
        num_formulario = self.formulario_entry.get().strip()
        if not num_formulario:
            mostrar_error("Ingrese un número de formulario", self.ventana)
            return
        
        for item in self.seleccionados:
            valores = list(self.tree.item(item, "values"))
            valores[11] = num_formulario  # Índice 11 sin columna fila
            self.tree.item(item, values=valores)
            self.formularios[item] = num_formulario
        
        self.label_conteo.config(text=f"Formulario '{num_formulario}' aplicado a {len(self.seleccionados)} pedido(s)")
        self.ventana.after(2000, self._actualizar_conteo_seleccion)
    
    def _seleccionar_todos(self):
        """Selecciona todos los items"""
        for item in self.tree.get_children():
            self.seleccionados.add(item)
            valores = list(self.tree.item(item, "values"))
            valores[0] = "☑"
            self.tree.item(item, values=valores)
        self._actualizar_conteo_seleccion()
    
    def _deseleccionar_todos(self):
        """Deselecciona todos los items"""
        for item in self.tree.get_children():
            self.seleccionados.discard(item)
            valores = list(self.tree.item(item, "values"))
            valores[0] = "☐"
            self.tree.item(item, values=valores)
        self._actualizar_conteo_seleccion()
    
    def _actualizar_conteo_seleccion(self):
        """Actualiza el label con el conteo de seleccionados"""
        total = len(self.pedidos_pendientes)
        selec = len(self.seleccionados)
        self.label_conteo.config(text=f"Total pendientes: {total} pedido(s) | Seleccionados: {selec}")
    
    def _marcar_cargados(self):
        """Marca los pedidos seleccionados como CARGADO"""
        if not self.seleccionados:
            mostrar_error("No hay pedidos seleccionados", self.ventana)
            return
        
        # Confirmar
        cant_selec = len(self.seleccionados)
        tipo = self.tipo_var.get()
        if not confirmar("Confirmar", 
                        f"¿Marcar {cant_selec} pedido(s) {tipo} como CARGADO?", 
                        self.ventana):
            return
        
        try:
            import openpyxl
            import config
            from config import HOJAS
            
            wb = openpyxl.load_workbook(config.EXCEL_FILE)
            
            marcados = 0
            hojas_vetes = {"GV": "Vetes GV", "BA": "Vetes BA"}
            
            for item in self.seleccionados:
                valores = self.tree.item(item, "values")
                sucursal = valores[1]
                fila = self.fila_datos.get(item)
                num_formulario = valores[11] if len(valores) > 11 else ""
                
                if not fila:
                    continue
                
                if tipo == "Datos":
                    # Hoja Datos GV / Datos BA
                    ws = wb[HOJAS[sucursal]["resumen"]]
                    # Columna C (3) = "CARGADO"
                    ws.cell(row=fila, column=3).value = "CARGADO"
                    # Columna K (11) = número de formulario (si existe)
                    if num_formulario:
                        ws.cell(row=fila, column=11).value = num_formulario
                else:
                    # Hoja Vetes GV / Vetes BA
                    ws = wb[hojas_vetes[sucursal]]
                    # Columna B (2) = "CARGADO"
                    ws.cell(row=fila, column=2).value = "CARGADO"
                    # Columna L (12) = número de formulario (si existe)
                    if num_formulario:
                        ws.cell(row=fila, column=12).value = num_formulario
                
                marcados += 1
            
            _ruta_tmp = config.EXCEL_FILE + ".tmp"
            wb.save(_ruta_tmp)
            wb.close()
            os.replace(_ruta_tmp, config.EXCEL_FILE)
            
            mostrar_info("Éxito", f"Se marcaron {marcados} pedido(s) {tipo} como CARGADO", self.ventana)
            
            # Recargar lista
            self._cargar_pendientes()
            self.formulario_entry.delete(0, tk.END)
            
        except PermissionError:
            mostrar_error("No se pudo guardar. El archivo Excel está abierto.\nCiérrelo e intente nuevamente.", self.ventana)
        except Exception as e:
            mostrar_error(f"Error al marcar pedidos: {e}", self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA COMPLETAR DATOS VETES
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaCompletarDatosVetes(VentanaModal):
    """Ventana para completar datos faltantes en pedidos Vetes"""
    
    def __init__(self, parent):
        super().__init__(parent, "Completar Datos Vetes", 1200, 700)
        self.seleccionados = set()
        self._crear_widgets()
        self._cargar_pendientes()
    
    def _crear_widgets(self):
        # Frame superior - Filtros
        frame_filtros = tk.LabelFrame(self.ventana, text="Filtros", padx=10, pady=5)
        frame_filtros.pack(fill="x", padx=10, pady=(10, 5))
        
        tk.Label(frame_filtros, text="Sucursal:").pack(side="left", padx=5)
        self.sucursal_var = tk.StringVar(value="TODAS")
        combo_suc = ttk.Combobox(frame_filtros, textvariable=self.sucursal_var,
                     values=["TODAS", "GV", "BA"], state="readonly", width=8)
        combo_suc.pack(side="left", padx=5)
        combo_suc.bind('<<ComboboxSelected>>', lambda e: self._cargar_pendientes())

        tk.Label(frame_filtros, text="Cliente:").pack(side="left", padx=(20, 5))
        self.cliente_filtro = tk.Entry(frame_filtros, width=15)
        self.cliente_filtro.pack(side="left", padx=5)
        self.cliente_filtro.bind("<Return>", lambda e: self._cargar_pendientes())

        crear_boton(frame_filtros, "Filtrar", self._cargar_pendientes, "azul", 10, 1).pack(side="left", padx=10)
        crear_boton(frame_filtros, "Actualizar", self._cargar_pendientes, "gris", 10, 1).pack(side="left", padx=5)
        
        # Instrucciones
        tk.Label(frame_filtros, text="| Click en ✓ para seleccionar | Cantidad = total caravanas (se calculan bolsas)", 
                 font=("Arial", 9, "italic"), fg="#666666").pack(side="right", padx=10)
        
        # Frame de la tabla
        frame_tabla = tk.LabelFrame(self.ventana, text="Bolsas pendientes de completar datos", padx=10, pady=5)
        frame_tabla.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Treeview con checkbox
        columnas = ("sel", "fila", "cliente", "bolsa", "desde", "hasta", "razon", "cuit", "estab", "cuig", "cv", "renspa", "cant")
        self.tree = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=12)
        
        # Encabezados
        self.tree.heading("sel", text="✓")
        self.tree.heading("fila", text="Fila")
        self.tree.heading("cliente", text="Cliente")
        self.tree.heading("bolsa", text="Bolsa")
        self.tree.heading("desde", text="Desde")
        self.tree.heading("hasta", text="Hasta")
        self.tree.heading("razon", text="Razón Social")
        self.tree.heading("cuit", text="CUIT")
        self.tree.heading("estab", text="Establecimiento")
        self.tree.heading("cuig", text="CUIG")
        self.tree.heading("cv", text="CV")
        self.tree.heading("renspa", text="RENSPA")
        self.tree.heading("cant", text="Cant.")
        
        # Anchos
        self.tree.column("sel", width=30, anchor="center")
        self.tree.column("fila", width=45, anchor="center")
        self.tree.column("cliente", width=80)
        self.tree.column("bolsa", width=45, anchor="center")
        self.tree.column("desde", width=75, anchor="center")
        self.tree.column("hasta", width=75, anchor="center")
        self.tree.column("razon", width=140)
        self.tree.column("cuit", width=95, anchor="center")
        self.tree.column("estab", width=95)
        self.tree.column("cuig", width=50, anchor="center")
        self.tree.column("cv", width=40, anchor="center")
        self.tree.column("renspa", width=110, anchor="center")
        self.tree.column("cant", width=40, anchor="center")
        
        # Scrollbars
        scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar_y.pack(side="right", fill="y")
        
        # Bind click para seleccionar
        self.tree.bind('<Button-1>', self._on_click)
        
        # Frame inferior - Formulario de datos
        frame_datos = tk.LabelFrame(self.ventana, text="Completar datos", padx=10, pady=10)
        frame_datos.pack(fill="x", padx=10, pady=10)
        
        # Info de selección
        frame_info = tk.Frame(frame_datos)
        frame_info.pack(fill="x", pady=(0, 10))
        
        self.label_seleccion = tk.Label(frame_info, text="Seleccione bolsas de la lista (click en ✓) o ingrese cantidad total", 
                                         font=("Arial", 10, "bold"), fg="#666666")
        self.label_seleccion.pack(side="left")
        
        # Botones de selección rápida
        frame_sel = tk.Frame(frame_info)
        frame_sel.pack(side="right")
        crear_boton(frame_sel, "Seleccionar mismo cliente", self._seleccionar_mismo_cliente, "gris", 20, 1).pack(side="left", padx=2)
        crear_boton(frame_sel, "Deseleccionar", self._deseleccionar_todos, "gris", 12, 1).pack(side="left", padx=2)
        
        # Fila 1 de campos - RENSPA y CUIG (ambos con autocompletado)
        frame_campos1 = tk.Frame(frame_datos)
        frame_campos1.pack(fill="x", pady=2)
        
        # RENSPA con autocompletado (PRIMERO - campo principal de búsqueda)
        tk.Label(frame_campos1, text="RENSPA:", width=10, anchor="e").pack(side="left")
        from entry_renspa import EntryRENSPA
        self.renspa_entry = EntryRENSPA(frame_campos1, self._on_renspa_seleccionado_vetes, width=20, font=("Arial", 11))
        self.renspa_entry.pack(side="left", padx=5)
        
        # CUIG con autocompletado
        tk.Label(frame_campos1, text="CUIG:", width=6, anchor="e").pack(side="left", padx=(10, 0))
        self.cuig_entry = tk.Entry(frame_campos1, width=8, font=("Arial", 11))
        self.cuig_entry.pack(side="left", padx=5)
        self.cuig_entry.bind('<KeyRelease>', self._autocompletar_cuig)
        
        tk.Label(frame_campos1, text="Razón Social:", width=10, anchor="e").pack(side="left", padx=(10, 0))
        self.razon_entry = tk.Entry(frame_campos1, width=25, font=("Arial", 11))
        self.razon_entry.pack(side="left", padx=5)
        
        tk.Label(frame_campos1, text="CUIT:", width=6, anchor="e").pack(side="left", padx=(10, 0))
        self.cuit_entry = tk.Entry(frame_campos1, width=14, font=("Arial", 11))
        self.cuit_entry.pack(side="left", padx=5)
        
        # Fila 2 de campos
        frame_campos2 = tk.Frame(frame_datos)
        frame_campos2.pack(fill="x", pady=2)
        
        tk.Label(frame_campos2, text="Establecimiento:", width=10, anchor="e").pack(side="left")
        self.estab_entry = tk.Entry(frame_campos2, width=20, font=("Arial", 11))
        self.estab_entry.pack(side="left", padx=5)
        
        tk.Label(frame_campos2, text="CV:", width=6, anchor="e").pack(side="left", padx=(10, 0))
        self.cv_entry = tk.Entry(frame_campos2, width=8, font=("Arial", 11))
        self.cv_entry.pack(side="left", padx=5)
        
        tk.Label(frame_campos2, text="Cantidad TOTAL:", width=14, anchor="e").pack(side="left", padx=(10, 0))
        self.cantidad_entry = tk.Entry(frame_campos2, width=8, font=("Arial", 11, "bold"))
        self.cantidad_entry.pack(side="left", padx=5)
        self.cantidad_entry.bind('<KeyRelease>', self._calcular_bolsas)
        
        self.label_bolsas = tk.Label(frame_campos2, text="= 0 bolsas", font=("Arial", 10), fg="#0066cc")
        self.label_bolsas.pack(side="left", padx=5)
        
        # Botones de acción
        frame_botones = tk.Frame(frame_datos)
        frame_botones.pack(fill="x", pady=(10, 0))
        
        crear_boton(frame_botones, "Guardar en seleccionadas", self._guardar_seleccionadas, "verde", 20, 1).pack(side="left", padx=5)
        crear_boton(frame_botones, "Guardar por cantidad", self._guardar_por_cantidad, "azul", 18, 1).pack(side="left", padx=5)
        crear_boton(frame_botones, "Limpiar Campos", self._limpiar_campos, "gris", 12, 1).pack(side="left", padx=20)
        
        # Label de conteo
        self.label_conteo = tk.Label(self.ventana, text="", font=("Arial", 10))
        self.label_conteo.pack(pady=5)
        
        # Variables
        self.fila_seleccionada = None
        self.item_seleccionado = None
    
    def _cargar_pendientes(self):
        """Carga las bolsas que tienen cliente pero faltan datos"""
        import openpyxl
        import config

        # Limpiar tabla
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.seleccionados.clear()

        sucursal = self.sucursal_var.get()
        cliente_filtro = self.cliente_filtro.get().strip().upper()

        # Determinar qué sucursales procesar
        if sucursal == "TODAS":
            sucursales = ["GV", "BA"]
        else:
            sucursales = [sucursal]

        pendientes = 0

        try:
            wb = openpyxl.load_workbook(config.get_ruta_excel(), data_only=True)

            for suc in sucursales:
                try:
                    ws = wb[suc]
                except KeyError:
                    continue

                start_row = 3 if suc == "GV" else 4

                for row in range(start_row, ws.max_row + 1):
                    cliente = ws.cell(row=row, column=11).value  # K = Cliente
                    razon = ws.cell(row=row, column=13).value    # M = Razón Social

                    # Solo mostrar si tiene cliente pero NO tiene razón social
                    if not cliente or razon:
                        continue

                    # Aplicar filtro de cliente
                    if cliente_filtro and cliente_filtro not in str(cliente).upper():
                        continue

                    # Obtener datos de la fila
                    bolsa = ws.cell(row=row, column=2).value     # B = Bolsa
                    desde = ws.cell(row=row, column=5).value     # E = Desde
                    hasta = ws.cell(row=row, column=6).value     # F = Hasta

                    # Si Desde/Hasta están vacíos, calcular desde código de bolsa (columna C)
                    if desde is None or hasta is None:
                        bolsa_codigo = ws.cell(row=row, column=3).value
                        if bolsa_codigo:
                            try:
                                codigo_str = str(int(bolsa_codigo)).zfill(14) if isinstance(bolsa_codigo, (int, float)) else str(bolsa_codigo)
                                if len(codigo_str) >= 13:
                                    desde_calc = codigo_str[5:13]
                                    desde = int(desde_calc) if desde_calc.isdigit() else desde_calc
                                    hasta = desde + 24 if isinstance(desde, int) else None
                            except Exception:
                                pass

                    cuit  = ws.cell(row=row, column=14).value
                    estab = ws.cell(row=row, column=15).value
                    cuig  = ws.cell(row=row, column=16).value
                    cv    = ws.cell(row=row, column=17).value
                    renspa= ws.cell(row=row, column=18).value
                    cant  = ws.cell(row=row, column=19).value

                    self.tree.insert("", "end", iid=f"{suc}_{row}", values=(
                        "☐",
                        row,
                        cliente or "",
                        bolsa or "",
                        desde or "",
                        hasta or "",
                        razon or "",
                        cuit or "",
                        estab or "",
                        cuig or "",
                        cv or "",
                        renspa or "",
                        cant or 25
                    ), tags=(suc,))
                    pendientes += 1

            wb.close()
            self.label_conteo.config(text=f"Total bolsas pendientes: {pendientes}")

        except Exception as e:
            mostrar_error(f"Error al cargar datos: {e}", self.ventana)
    
    def _on_click(self, event):
        """Maneja click - toggle checkbox o seleccionar fila"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        
        item = self.tree.identify_row(event.y)
        if not item:
            return
        
        columna = self.tree.identify_column(event.x)
        col_index = int(columna.replace("#", "")) - 1
        
        valores = list(self.tree.item(item, "values"))
        
        # Si click en checkbox (columna 0)
        if col_index == 0:
            if item in self.seleccionados:
                self.seleccionados.remove(item)
                valores[0] = "☐"
            else:
                self.seleccionados.add(item)
                valores[0] = "☑"
            self.tree.item(item, values=valores)
            self._actualizar_seleccion()
        else:
            # Click en otra columna - seleccionar visualmente
            self.item_seleccionado = item
            self.fila_seleccionada = int(valores[1])
            self.tree.selection_set(item)
            
            # Actualizar label
            cliente = valores[2]
            bolsa = valores[3]
            desde = valores[4]
            hasta = valores[5]
            self.label_seleccion.config(
                text=f"Fila {self.fila_seleccionada} | Cliente: {cliente} | Bolsa {bolsa} | Rango: {desde} - {hasta}",
                fg="#000000"
            )
    
    def _actualizar_seleccion(self):
        """Actualiza el label con info de selección"""
        cant = len(self.seleccionados)
        if cant > 0:
            self.label_seleccion.config(
                text=f"{cant} bolsa(s) seleccionada(s) = {cant * 25} caravanas",
                fg="#006600"
            )
        else:
            self.label_seleccion.config(
                text="Seleccione bolsas de la lista (click en ✓) o ingrese cantidad total",
                fg="#666666"
            )
    
    def _seleccionar_mismo_cliente(self):
        """Selecciona todas las bolsas del mismo cliente que la fila actual"""
        if not self.item_seleccionado:
            mostrar_error("Primero haga click en una fila para seleccionar un cliente", self.ventana)
            return
        
        valores = self.tree.item(self.item_seleccionado, "values")
        cliente_sel = valores[2]
        
        for item in self.tree.get_children():
            item_valores = list(self.tree.item(item, "values"))
            if item_valores[2] == cliente_sel:
                self.seleccionados.add(item)
                item_valores[0] = "☑"
                self.tree.item(item, values=item_valores)
        
        self._actualizar_seleccion()
    
    def _deseleccionar_todos(self):
        """Deselecciona todas las filas"""
        for item in self.tree.get_children():
            valores = list(self.tree.item(item, "values"))
            valores[0] = "☐"
            self.tree.item(item, values=valores)
        self.seleccionados.clear()
        self._actualizar_seleccion()
    
    def _calcular_bolsas(self, event=None):
        """Calcula cuántas bolsas corresponden a la cantidad ingresada"""
        try:
            cantidad = int(self.cantidad_entry.get().strip())
            bolsas = cantidad // 25
            resto = cantidad % 25
            if resto > 0:
                self.label_bolsas.config(text=f"= {bolsas} bolsas + {resto} (debe ser múltiplo de 25)", fg="#cc0000")
            else:
                self.label_bolsas.config(text=f"= {bolsas} bolsas", fg="#006600")
        except:
            self.label_bolsas.config(text="= 0 bolsas", fg="#0066cc")
    
    def _autocompletar_cuig(self, event=None):
        """Autocompleta los datos cuando se ingresa un CUIG"""
        cuig = self.cuig_entry.get().strip().upper()
        if len(cuig) != 5:
            return
        
        if existe_cuig(cuig):
            datos = obtener_cuig(cuig)
            
            self.razon_entry.delete(0, tk.END)
            self.cuit_entry.delete(0, tk.END)
            self.estab_entry.delete(0, tk.END)
            self.cv_entry.delete(0, tk.END)
            self.renspa_entry.delete(0, tk.END)
            
            if datos.get('razon_social'):
                self.razon_entry.insert(0, datos['razon_social'])
            if datos.get('cuit'):
                self.cuit_entry.insert(0, datos['cuit'])
            if datos.get('establecimiento'):
                self.estab_entry.insert(0, datos['establecimiento'])
            if datos.get('cv'):
                self.cv_entry.insert(0, datos['cv'])
            if datos.get('renspa'):
                self.renspa_entry.set(datos['renspa'])
            
            self.cuig_entry.config(bg="#90EE90")  # Verde - existe
        else:
            # CUIG no existe - preguntar si quiere incorporarlo
            self.cuig_entry.config(bg="#FFE082")  # Amarillo
            
            if confirmar("CUIG no encontrado", 
                        f"El CUIG '{cuig}' no está registrado en el maestro.\n\n"
                        f"¿Desea incorporarlo ahora?",
                        self.ventana):
                # Abrir ventana para incorporar CUIG
                ventana = VentanaIncorporarCUIG(self.ventana, cuig)
                if ventana.esperar() and ventana.resultado:
                    # Autocompletar con los datos ingresados
                    datos = ventana.resultado
                    self.razon_entry.delete(0, tk.END)
                    self.razon_entry.insert(0, datos.get('razon_social', ''))
                    self.cuit_entry.delete(0, tk.END)
                    self.cuit_entry.insert(0, datos.get('cuit', ''))
                    self.estab_entry.delete(0, tk.END)
                    self.estab_entry.insert(0, datos.get('establecimiento', ''))
                    self.cv_entry.delete(0, tk.END)
                    self.cv_entry.insert(0, datos.get('cv', ''))
                    self.renspa_entry.delete(0, tk.END)
                    if datos.get('renspa'):
                        self.renspa_entry.set(datos.get('renspa', ''))
                    self.cuig_entry.config(bg="#90EE90")  # Verde - ya incorporado
            else:
                self.cuig_entry.delete(0, tk.END)
                self.cuig_entry.config(bg="white")
    
    def _verificar_renspa_existe(self, event=None):
        """Verifica si el RENSPA existe cuando se pierde el foco o se presiona Enter"""
        renspa = self.renspa_entry.get().strip().upper()
        if not renspa or len(renspa) < 10:
            return
        
        if not existe_renspa(renspa):
            # RENSPA no existe - avisar al usuario
            mostrar_info("RENSPA no encontrado", 
                        f"El RENSPA '{renspa}' no está registrado en el maestro.\n\n"
                        f"Complete los datos del formulario y al guardar\n"
                        f"se incorporará automáticamente.",
                        self.ventana)
    
    def _on_renspa_seleccionado_vetes(self, renspa, datos):
        """Se ejecuta cuando se selecciona un RENSPA en Vetes - llena todos los campos"""
        if datos:
            self.razon_entry.delete(0, tk.END)
            self.razon_entry.insert(0, datos.get('razon_social', ''))
            
            self.cuit_entry.delete(0, tk.END)
            self.cuit_entry.insert(0, datos.get('cuit', ''))
            
            self.estab_entry.delete(0, tk.END)
            self.estab_entry.insert(0, datos.get('establecimiento', ''))
            
            self.cuig_entry.delete(0, tk.END)
            self.cuig_entry.insert(0, datos.get('cuig', ''))
            self.cuig_entry.config(bg="white")  # Resetear color
            
            self.cv_entry.delete(0, tk.END)
            self.cv_entry.insert(0, datos.get('cv', ''))
    
    def _incorporar_a_maestros(self, datos):
        """Incorpora los datos nuevos a los maestros CUIG y RENSPA si no existen"""
        cuig = datos.get('cuig', '').strip().upper()
        renspa = datos.get('renspa', '').strip().upper()
        incorporados = []
        
        # Incorporar a maestro CUIG si no existe
        if cuig and len(cuig) == 5 and not existe_cuig(cuig):
            datos_cuig = {
                'cliente': datos.get('cliente', ''),
                'razon_social': datos.get('razon_social', ''),
                'cuit': datos.get('cuit', ''),
                'establecimiento': datos.get('establecimiento', ''),
                'cv': datos.get('cv', ''),
                'renspa': renspa
            }
            exito, msg = agregar_cuig(cuig, datos_cuig)
            if exito:
                incorporados.append(f"CUIG '{cuig}' agregado al maestro")
        
        # Incorporar a maestro RENSPA si no existe
        if renspa and len(renspa) >= 10 and not existe_renspa(renspa):
            datos_renspa = {
                'cliente': datos.get('cliente', ''),
                'razon_social': datos.get('razon_social', ''),
                'cuit': datos.get('cuit', ''),
                'establecimiento': datos.get('establecimiento', ''),
                'cuig': cuig,
                'cv': datos.get('cv', ''),
                'localidad': '',
                'provincia': ''
            }
            exito, msg = agregar_renspa(renspa, datos_renspa)
            if exito:
                incorporados.append(f"RENSPA '{renspa}' agregado al maestro")
        
        return incorporados

    
    def _limpiar_campos(self):
        """Limpia todos los campos del formulario"""
        self.cuig_entry.delete(0, tk.END)
        self.cuig_entry.config(bg="white")  # Resetear color
        self.razon_entry.delete(0, tk.END)
        self.cuit_entry.delete(0, tk.END)
        self.estab_entry.delete(0, tk.END)
        self.cv_entry.delete(0, tk.END)
        self.renspa_entry.delete(0, tk.END)  # EntryRENSPA tiene método delete
        self.cantidad_entry.delete(0, tk.END)
        self.label_bolsas.config(text="= 0 bolsas", fg="#0066cc")
    
    def _obtener_datos_formulario(self):
        """Obtiene y valida los datos del formulario"""
        razon = self.razon_entry.get().strip().upper()
        cuit = self.cuit_entry.get().strip()
        estab = self.estab_entry.get().strip().upper()
        renspa = self.renspa_entry.get().strip()  # EntryRENSPA tiene método get()
        cuig = self.cuig_entry.get().strip().upper()
        cv = self.cv_entry.get().strip()
        
        if not razon:
            mostrar_error("Ingrese la Razón Social", self.ventana)
            return None
        
        return {
            'razon_social': razon,
            'cuit': cuit,
            'establecimiento': estab,
            'cuig': cuig,
            'cv': cv,
            'renspa': renspa
        }
    
    def _guardar_seleccionadas(self):
        """Guarda datos en las filas seleccionadas con checkbox"""
        if not self.seleccionados:
            mostrar_error("No hay bolsas seleccionadas.\nHaga click en ✓ para seleccionar.", self.ventana)
            return
        
        datos = self._obtener_datos_formulario()
        if not datos:
            return
        
        # Obtener filas, cliente y sucursal
        filas = []
        cliente = None
        sucursal_item = None
        for item in self.seleccionados:
            valores = self.tree.item(item, "values")
            filas.append(int(valores[1]))
            if not cliente:
                cliente = valores[2]
            if not sucursal_item:
                tags = self.tree.item(item, "tags")
                sucursal_item = tags[0] if tags else self.sucursal_var.get()

        filas.sort()
        cantidad_total = len(filas) * 25
        # Usar sucursal del item (importante cuando el filtro es "TODAS")
        sucursal_guardar = sucursal_item or self.sucursal_var.get()
        
        if not confirmar("Confirmar", 
                        f"¿Guardar datos en {len(filas)} bolsas?\n\n"
                        f"Cliente: {cliente}\n"
                        f"Filas: {filas[0]} a {filas[-1]}\n"
                        f"Cantidad total: {cantidad_total} caravanas\n\n"
                        f"Se guardará también en hoja Datos.",
                        self.ventana):
            return
        
        self._guardar_en_excel(filas, datos, cantidad_total, cliente, sucursal_guardar)
    
    def _guardar_por_cantidad(self):
        """Guarda datos en N filas según la cantidad ingresada"""
        if not self.fila_seleccionada:
            mostrar_error("Primero haga click en una fila de inicio", self.ventana)
            return
        
        datos = self._obtener_datos_formulario()
        if not datos:
            return
        
        try:
            cantidad_total = int(self.cantidad_entry.get().strip())
        except:
            mostrar_error("Ingrese la cantidad total de caravanas", self.ventana)
            return
        
        if cantidad_total % 25 != 0:
            mostrar_error("La cantidad debe ser múltiplo de 25", self.ventana)
            return
        
        num_bolsas = cantidad_total // 25
        
        # Obtener cliente y sucursal de la fila seleccionada
        valores = self.tree.item(self.item_seleccionado, "values")
        cliente = valores[2]
        tags = self.tree.item(self.item_seleccionado, "tags")
        sucursal_guardar = tags[0] if tags else self.sucursal_var.get()
        
        # Calcular filas a actualizar (desde la seleccionada hacia abajo)
        filas = []
        fila_inicio = self.fila_seleccionada
        
        # Buscar las siguientes filas del mismo cliente
        for item in self.tree.get_children():
            item_valores = self.tree.item(item, "values")
            fila = int(item_valores[1])
            item_cliente = item_valores[2]
            
            if fila >= fila_inicio and item_cliente == cliente and len(filas) < num_bolsas:
                filas.append(fila)
        
        if len(filas) < num_bolsas:
            mostrar_error(f"Solo hay {len(filas)} bolsas disponibles para {cliente} desde la fila {fila_inicio}.\n"
                         f"Se necesitan {num_bolsas} bolsas para {cantidad_total} caravanas.", self.ventana)
            return
        
        if not confirmar("Confirmar", 
                        f"¿Guardar datos en {len(filas)} bolsas?\n\n"
                        f"Cliente: {cliente}\n"
                        f"Filas: {filas[0]} a {filas[-1]}\n"
                        f"Cantidad total: {cantidad_total} caravanas\n\n"
                        f"Se guardará también en hoja Datos.",
                        self.ventana):
            return
        
        self._guardar_en_excel(filas, datos, cantidad_total, cliente, sucursal_guardar)
    
    def _guardar_en_excel(self, filas, datos, cantidad_total, cliente, sucursal_override=None):
        """
        Guarda datos de completar vetes.
        Flujo: 1) Actualiza BD siempre. 2) Intenta Excel. 3) Encola si falla.
        """
        import openpyxl
        import config
        from config import HOJAS
        from datetime import datetime, date
        import database as db_mod

        sucursal = sucursal_override if sucursal_override and sucursal_override != "TODAS" else self.sucursal_var.get()
        fecha_hoy = date.today()

        # ── 1. GUARDAR EN BD (siempre) ────────────────────────────────────────

        # Metodo simple y confiable: UPDATE por numero de fila (columna en Excel = indice en BD)
        try:
            with db_mod.transaccion() as conn:
                # Obtener todos los ids ordenados para mapear fila Excel → id BD
                rows = conn.execute(
                    "SELECT id FROM bolsas_stock WHERE sucursal = ? ORDER BY caja, bolsa_num",
                    (sucursal,)
                ).fetchall()
                start_row = 2  # Las hojas GV/BA arrancan en fila 2 del Excel con datos
                for fila in filas:
                    idx = fila - start_row  # indice 0-based
                    if 0 <= idx < len(rows):
                        bolsa_id = rows[idx][0]
                        conn.execute("""
                            UPDATE bolsas_stock
                            SET razon_social    = ?,
                                cuit            = ?,
                                establecimiento = ?,
                                cuig            = ?,
                                cv              = ?,
                                renspa          = ?,
                                cant_asig       = 25,
                                fecha_asig      = ?,
                                updated_at      = CURRENT_TIMESTAMP
                            WHERE id = ?
                        """, (
                            datos['razon_social'], datos['cuit'], datos['establecimiento'],
                            datos['cuig'], datos['cv'], datos['renspa'],
                            fecha_hoy.strftime('%Y-%m-%d'),
                            bolsa_id
                        ))
        except Exception as e_bd:
            mostrar_error(f"Error al guardar en base de datos: {e_bd}", self.ventana)
            return

        # Incorporar a maestros (no depende del Excel)
        datos_para_maestros = {
            'cliente': cliente, 'razon_social': datos['razon_social'],
            'cuit': datos['cuit'], 'establecimiento': datos['establecimiento'],
            'cuig': datos['cuig'], 'cv': datos['cv'], 'renspa': datos['renspa']
        }
        incorporados = self._incorporar_a_maestros(datos_para_maestros)

        # ── 2. INTENTAR ESCRIBIR AL EXCEL ─────────────────────────────────────
        datos_cola = {
            'sucursal': sucursal, 'filas': filas, 'datos': datos,
            'cantidad_total': cantidad_total, 'cliente': cliente,
            'fecha': fecha_hoy.strftime('%Y-%m-%d'),
        }

        excel_ok = False
        excel_msg = ""
        try:
            wb = openpyxl.load_workbook(config.get_ruta_excel())
            ws = wb[sucursal]
            ws_datos = wb[HOJAS[sucursal]["resumen"]]

            for fila in filas:
                ws.cell(row=fila, column=13).value = datos['razon_social']
                ws.cell(row=fila, column=14).value = datos['cuit']
                ws.cell(row=fila, column=15).value = datos['establecimiento']
                ws.cell(row=fila, column=16).value = datos['cuig']
                ws.cell(row=fila, column=17).value = datos['cv']
                ws.cell(row=fila, column=18).value = datos['renspa']
                ws.cell(row=fila, column=19).value = 25

            fila_datos = 2
            while ws_datos.cell(row=fila_datos, column=1).value:
                fila_datos += 1

            from excel_utils import excel_date
            ws_datos.cell(row=fila_datos, column=1).value = excel_date(fecha_hoy)
            ws_datos.cell(row=fila_datos, column=1).number_format = 'DD/MM/YYYY'
            ws_datos.cell(row=fila_datos, column=2).value = cliente
            ws_datos.cell(row=fila_datos, column=3).value = "CARGADO"
            ws_datos.cell(row=fila_datos, column=4).value = datos['razon_social']
            ws_datos.cell(row=fila_datos, column=5).value = datos['cuit']
            ws_datos.cell(row=fila_datos, column=6).value = datos['establecimiento']
            ws_datos.cell(row=fila_datos, column=7).value = datos['cuig']
            ws_datos.cell(row=fila_datos, column=8).value = datos['cv']
            ws_datos.cell(row=fila_datos, column=9).value = datos['renspa']
            ws_datos.cell(row=fila_datos, column=10).value = cantidad_total
            ws_datos.cell(row=fila_datos, column=11).value = "STOCK"

            _ruta_tmp = config.get_ruta_excel() + ".tmp"
            wb.save(_ruta_tmp)
            wb.close()
            os.replace(_ruta_tmp, config.get_ruta_excel())
            excel_ok = True

        except PermissionError:
            excel_msg = "El archivo Excel estaba ocupado."
            # Limpiar temporal si quedó
            _ruta_tmp_exc = config.get_ruta_excel() + ".tmp"
            if os.path.exists(_ruta_tmp_exc):
                try: os.remove(_ruta_tmp_exc)
                except: pass
        except Exception as e:
            excel_msg = str(e)
            _ruta_tmp_exc = config.get_ruta_excel() + ".tmp"
            if os.path.exists(_ruta_tmp_exc):
                try: os.remove(_ruta_tmp_exc)
                except: pass

        if not excel_ok:
            # Encolar para aplicar despues
            try:
                db_mod.encolar_excel_pendiente(None, 'completar_vetes', sucursal, datos_cola)
            except Exception:
                pass

        # ── 3. MENSAJE Y RESET ────────────────────────────────────────────────
        if excel_ok:
            mensaje = (f"Datos guardados correctamente:\n\n"
                       f"Hoja {sucursal}: {len(filas)} filas actualizadas\n"
                       f"Hoja Datos {sucursal}: fila {fila_datos} agregada\n"
                       f"Cantidad total: {cantidad_total} caravanas")
        else:
            mensaje = (f"⚠ El archivo Excel está abierto en otro programa.\n\n"
                       f"Los datos NO se guardaron en el Excel.\n"
                       f"Cerrá el archivo Excel y volvé a intentarlo.")

        if incorporados:
            mensaje += "\n\nMaestros actualizados:\n" + "\n".join(f"  {m}" for m in incorporados)

        if excel_ok:
            mostrar_info("Exito", mensaje, self.ventana)
        else:
            mostrar_advertencia(mensaje, self.ventana)

        self.cuig_entry.config(bg="white")
        self._cargar_pendientes()
        self._limpiar_campos()
        self.fila_seleccionada = None
        self.item_seleccionado = None
        self.label_seleccion.config(
            text="Seleccione bolsas de la lista (click en v) o ingrese cantidad total", fg="#666666"
        )


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE CONSULTA DE PEDIDOS - VERSIÓN CORREGIDA
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaConsultaPedidos:
    """Ventana para consultar pedidos ya cargados - NO hereda de VentanaModal para evitar freeze"""
    
    def __init__(self, parent):
        self.parent = parent
        
        # Crear ventana Toplevel directamente (sin VentanaModal)
        self.ventana = tk.Toplevel(parent)
        self.ventana.title("Consulta de Pedidos")
        self.ventana.geometry("1300x700")
        
        # Centrar ventana
        self.ventana.update_idletasks()
        x = (self.ventana.winfo_screenwidth() // 2) - 650
        y = (self.ventana.winfo_screenheight() // 2) - 350
        self.ventana.geometry(f"+{x}+{y}")
        
        # Hacer transient pero SIN grab_set (esto evita el freeze)
        self.ventana.transient(parent)
        # NO usar grab_set() - es lo que causa el freeze cuando se cierra mal
        
        # Protocolo de cierre
        self.ventana.protocol("WM_DELETE_WINDOW", self.cerrar)
        self.ventana.bind('<Escape>', lambda e: self.cerrar())
        
        self._crear_widgets()
    
    def _crear_widgets(self):
        # Frame superior - Filtros
        frame_filtros = tk.LabelFrame(self.ventana, text="Filtros de búsqueda", padx=10, pady=5)
        frame_filtros.pack(fill="x", padx=10, pady=(10, 5))
        
        # Fila 1: Sucursal, Cliente, CUIG, RENSPA, botones
        fila1 = tk.Frame(frame_filtros)
        fila1.pack(fill="x", pady=(2, 4))

        tk.Label(fila1, text="Sucursal:").pack(side="left", padx=5)
        self.sucursal_var = tk.StringVar(value="TODAS")
        combo_suc = ttk.Combobox(fila1, textvariable=self.sucursal_var,
                     values=["TODAS", "GV", "BA"], state="readonly", width=8)
        combo_suc.pack(side="left", padx=5)

        tk.Label(fila1, text="Cliente:").pack(side="left", padx=(15, 5))
        self.cliente_filtro = tk.Entry(fila1, width=18)
        self.cliente_filtro.pack(side="left", padx=5)
        self.cliente_filtro.bind('<Return>', lambda e: self._buscar())

        tk.Label(fila1, text="CUIG:").pack(side="left", padx=(10, 5))
        self.cuig_filtro = tk.Entry(fila1, width=8)
        self.cuig_filtro.pack(side="left", padx=5)
        self.cuig_filtro.bind('<Return>', lambda e: self._buscar())

        tk.Label(fila1, text="RENSPA:").pack(side="left", padx=(10, 5))
        self.renspa_filtro = tk.Entry(fila1, width=18)
        self.renspa_filtro.pack(side="left", padx=5)
        self.renspa_filtro.bind('<Return>', lambda e: self._buscar())

        crear_boton(fila1, "Buscar", self._buscar, "azul", 10, 1).pack(side="left", padx=12)
        crear_boton(fila1, "Limpiar", self._limpiar_filtros, "gris", 10, 1).pack(side="left", padx=5)

        # Fila 2: Fecha Desde / Hasta
        fila2 = tk.Frame(frame_filtros)
        fila2.pack(fill="x", pady=(0, 2))

        tk.Label(fila2, text="Fecha desde:").pack(side="left", padx=5)
        self.fecha_desde_filtro = tk.Entry(fila2, width=12)
        self.fecha_desde_filtro.pack(side="left", padx=5)
        self.fecha_desde_filtro.bind('<Return>', lambda e: self._buscar())
        tk.Label(fila2, text="(dd/mm/aaaa)", font=("Arial", 8), fg="gray").pack(side="left")

        tk.Label(fila2, text="Fecha hasta:").pack(side="left", padx=(20, 5))
        self.fecha_hasta_filtro = tk.Entry(fila2, width=12)
        self.fecha_hasta_filtro.pack(side="left", padx=5)
        self.fecha_hasta_filtro.bind('<Return>', lambda e: self._buscar())
        tk.Label(fila2, text="(dd/mm/aaaa)", font=("Arial", 8), fg="gray").pack(side="left")
        
        # Frame de la tabla
        frame_tabla = tk.LabelFrame(self.ventana, text="Resultados (doble click en Lectora para copiar)", padx=10, pady=5)
        frame_tabla.pack(fill="both", expand=True, padx=10, pady=5)
        
        # Treeview
        columnas = ("fila", "fecha", "cliente", "bolsa", "desde", "hasta", "lectora", "razon", "cuit", "estab", "cuig", "cv", "renspa", "cant")
        self.tree = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=20)
        
        # Encabezados
        self.tree.heading("fila", text="Fila")
        self.tree.heading("fecha", text="Fecha")
        self.tree.heading("cliente", text="Cliente")
        self.tree.heading("bolsa", text="Bolsa")
        self.tree.heading("desde", text="Desde")
        self.tree.heading("hasta", text="Hasta")
        self.tree.heading("lectora", text="Lectora")
        self.tree.heading("razon", text="Razón Social")
        self.tree.heading("cuit", text="CUIT")
        self.tree.heading("estab", text="Establecimiento")
        self.tree.heading("cuig", text="CUIG")
        self.tree.heading("cv", text="CV")
        self.tree.heading("renspa", text="RENSPA")
        self.tree.heading("cant", text="Cant.")
        
        # Anchos
        self.tree.column("fila", width=45, anchor="center")
        self.tree.column("fecha", width=75, anchor="center")
        self.tree.column("cliente", width=85)
        self.tree.column("bolsa", width=40, anchor="center")
        self.tree.column("desde", width=70, anchor="center")
        self.tree.column("hasta", width=70, anchor="center")
        self.tree.column("lectora", width=130, anchor="center")
        self.tree.column("razon", width=140)
        self.tree.column("cuit", width=95, anchor="center")
        self.tree.column("estab", width=90)
        self.tree.column("cuig", width=50, anchor="center")
        self.tree.column("cv", width=35, anchor="center")
        self.tree.column("renspa", width=115, anchor="center")
        self.tree.column("cant", width=35, anchor="center")
        
        # Scrollbars
        scrollbar_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar_y.pack(side="right", fill="y")
        
        # Colores alternados
        self.tree.tag_configure('par', background='#f0f0f0')
        self.tree.tag_configure('impar', background='#ffffff')
        
        # Doble click para copiar lectora
        self.tree.bind('<Double-1>', self._on_double_click)
        
        # Menú contextual
        self.menu_contextual = tk.Menu(self.tree, tearoff=0)
        self.menu_contextual.add_command(label="Copiar Lectora", command=self._copiar_lectora)
        self.menu_contextual.add_command(label="Copiar Fila completa", command=self._copiar_fila)
        self.tree.bind('<Button-3>', self._mostrar_menu)
        
        # Frame inferior - Resumen
        frame_resumen = tk.Frame(self.ventana)
        frame_resumen.pack(fill="x", padx=10, pady=10)
        
        self.label_resumen = tk.Label(frame_resumen, text="Ingrese un filtro y presione Buscar", 
                                       font=("Arial", 10))
        self.label_resumen.pack(side="left")
        
        crear_boton(frame_resumen, "Cerrar", self.cerrar, "gris", 10, 1).pack(side="right", padx=5)
    
    def _buscar(self):
        """Busca pedidos segun filtros (sucursal, cliente, cuig, renspa, fecha desde/hasta)"""
        import openpyxl
        import config
        from datetime import datetime

        # Limpiar tabla
        for item in self.tree.get_children():
            self.tree.delete(item)

        sucursal       = self.sucursal_var.get()
        cliente_filtro = self.cliente_filtro.get().strip().upper()
        cuig_filtro    = self.cuig_filtro.get().strip().upper()
        renspa_filtro  = self.renspa_filtro.get().strip().upper()
        desde_str      = self.fecha_desde_filtro.get().strip()
        hasta_str      = self.fecha_hasta_filtro.get().strip()

        # Parsear fechas
        fecha_desde = fecha_hasta = None
        for val, attr in [(desde_str, 'desde'), (hasta_str, 'hasta')]:
            if val:
                for fmt in ('%d/%m/%Y', '%d/%m/%y', '%d-%m-%Y'):
                    try:
                        parsed = datetime.strptime(val, fmt).date()
                        if attr == 'desde':
                            fecha_desde = parsed
                        else:
                            fecha_hasta = parsed
                        break
                    except ValueError:
                        pass
                else:
                    mostrar_error(f"Fecha {'desde' if attr == 'desde' else 'hasta'} invalida. Use dd/mm/aaaa", self.ventana)
                    return

        # Validar al menos un filtro
        if not cliente_filtro and not cuig_filtro and not renspa_filtro and not fecha_desde and not fecha_hasta:
            mostrar_error("Ingrese al menos un criterio de busqueda", self.ventana)
            return

        sucursales = ["GV", "BA"] if sucursal == "TODAS" else [sucursal]

        resultados = 0
        total_caravanas = 0

        try:
            wb = openpyxl.load_workbook(config.get_ruta_excel(), data_only=True)

            for suc in sucursales:
                if suc not in wb.sheetnames:
                    continue
                ws = wb[suc]
                start_row = 3 if suc == "GV" else 4

                for row in range(start_row, min(ws.max_row + 1, 25000)):
                    cliente = ws.cell(row=row, column=11).value
                    if not cliente:
                        continue

                    cuig   = ws.cell(row=row, column=16).value
                    renspa = ws.cell(row=row, column=18).value
                    fecha  = ws.cell(row=row, column=10).value

                    # Convertir fecha de celda a date para comparar
                    fecha_date = None
                    if fecha:
                        if hasattr(fecha, 'date'):
                            fecha_date = fecha.date()
                        elif hasattr(fecha, 'year'):
                            fecha_date = fecha

                    # Aplicar filtros
                    cliente_str = str(cliente).upper()
                    cuig_str    = str(cuig).upper() if cuig else ""
                    renspa_str  = str(renspa).upper() if renspa else ""

                    if cliente_filtro and cliente_filtro not in cliente_str:
                        continue
                    if cuig_filtro and cuig_filtro not in cuig_str:
                        continue
                    if renspa_filtro and renspa_filtro not in renspa_str:
                        continue
                    if fecha_desde and (not fecha_date or fecha_date < fecha_desde):
                        continue
                    if fecha_hasta and (not fecha_date or fecha_date > fecha_hasta):
                        continue

                    # Obtener datos
                    bolsa   = ws.cell(row=row, column=2).value
                    desde   = ws.cell(row=row, column=5).value
                    hasta   = ws.cell(row=row, column=6).value
                    lectora = ws.cell(row=row, column=9).value
                    razon   = ws.cell(row=row, column=13).value
                    cuit    = ws.cell(row=row, column=14).value
                    estab   = ws.cell(row=row, column=15).value
                    cv      = ws.cell(row=row, column=17).value
                    cant    = ws.cell(row=row, column=19).value

                    if desde is None or hasta is None:
                        bolsa_codigo = ws.cell(row=row, column=3).value
                        if bolsa_codigo:
                            try:
                                codigo_str = str(int(bolsa_codigo)).zfill(14) if isinstance(bolsa_codigo, (int, float)) else str(bolsa_codigo)
                                if len(codigo_str) >= 13:
                                    desde_calc = codigo_str[5:13]
                                    desde = int(desde_calc) if desde_calc.isdigit() else desde_calc
                                    hasta = desde + 24 if isinstance(desde, int) else None
                            except Exception:
                                pass

                    fecha_str = ""
                    if fecha:
                        if hasattr(fecha, 'strftime'):
                            fecha_str = fecha.strftime("%d/%m/%Y")
                        else:
                            fecha_str = str(fecha)[:10]

                    lectora_str = ""
                    if lectora:
                        try:
                            lectora_str = str(int(lectora)) if isinstance(lectora, float) else str(lectora)
                        except Exception:
                            lectora_str = str(lectora)

                    tag = 'par' if resultados % 2 == 0 else 'impar'
                    self.tree.insert("", "end", values=(
                        row, fecha_str, cliente or "", bolsa or "",
                        desde or "", hasta or "", lectora_str,
                        razon or "", cuit or "", estab or "",
                        cuig or "", cv or "", renspa or "", cant or 25
                    ), tags=(tag,))

                    resultados += 1
                    total_caravanas += int(cant) if cant else 25

            wb.close()

            if resultados > 0:
                self.label_resumen.config(
                    text=f"Encontrados: {resultados} registros | Total caravanas: {total_caravanas}",
                    fg="green"
                )
            else:
                self.label_resumen.config(
                    text="No se encontraron resultados con los filtros especificados",
                    fg="red"
                )

        except Exception as e:
            mostrar_error(f"Error al buscar: {e}", self.ventana)
    
    def _on_double_click(self, event):
        """Doble click para copiar valor de lectora"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        
        item = self.tree.identify_row(event.y)
        if not item:
            return
        
        columna = self.tree.identify_column(event.x)
        col_index = int(columna.replace("#", "")) - 1
        
        valores = self.tree.item(item, "values")
        
        # Columna 6 es Lectora (índice desde 0)
        if col_index == 6:
            self._copiar_al_portapapeles(valores[6])
            mostrar_info("Copiado", f"Lectora copiada al portapapeles:\n{valores[6]}", self.ventana)
        else:
            # Copiar cualquier otra celda
            valor = valores[col_index] if col_index < len(valores) else ""
            if valor:
                self._copiar_al_portapapeles(str(valor))
                mostrar_info("Copiado", f"Valor copiado al portapapeles:\n{valor}", self.ventana)
    
    def _mostrar_menu(self, event):
        """Muestra menú contextual"""
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.menu_contextual.post(event.x_root, event.y_root)
    
    def _copiar_lectora(self):
        """Copia el valor de lectora de la fila seleccionada"""
        seleccion = self.tree.selection()
        if not seleccion:
            return
        valores = self.tree.item(seleccion[0], "values")
        lectora = valores[6]  # Índice de Lectora
        if lectora:
            self._copiar_al_portapapeles(str(lectora))
            mostrar_info("Copiado", f"Lectora copiada:\n{lectora}", self.ventana)
    
    def _copiar_fila(self):
        """Copia toda la fila seleccionada"""
        seleccion = self.tree.selection()
        if not seleccion:
            return
        valores = self.tree.item(seleccion[0], "values")
        texto = "\t".join(str(v) for v in valores)
        self._copiar_al_portapapeles(texto)
        mostrar_info("Copiado", "Fila copiada al portapapeles", self.ventana)
    
    def _copiar_al_portapapeles(self, texto):
        """Copia texto al portapapeles"""
        self.ventana.clipboard_clear()
        self.ventana.clipboard_append(texto)
        self.ventana.update()
    
    def _limpiar_filtros(self):
        """Limpia los filtros y resultados"""
        self.cliente_filtro.delete(0, tk.END)
        self.cuig_filtro.delete(0, tk.END)
        self.renspa_filtro.delete(0, tk.END)
        self.fecha_desde_filtro.delete(0, tk.END)
        self.fecha_hasta_filtro.delete(0, tk.END)
        self.sucursal_var.set("TODAS")
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.label_resumen.config(text="Ingrese un filtro y presione Buscar", fg="black")
    
    def cerrar(self):
        """Cierra la ventana correctamente SIN dejar freeze el parent"""
        # NO necesitamos rehabilitar el parent porque NO usamos grab_set
        # ni deshabilitamos el parent en esta implementación
        self.ventana.destroy()


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA DE VETES
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaVetes(VentanaModal):
    """Ventana para pedidos Vetes"""
    
    def __init__(self, parent, callback_actualizar_stock=None):
        super().__init__(parent, VENTANA_VETES["titulo"], VENTANA_VETES["ancho"], VENTANA_VETES["alto"])
        self.pedido_manager = PedidoManager()
        self.callback_actualizar_stock = callback_actualizar_stock
        self._crear_widgets()
        agregar_atajos_teclado(self.ventana, {'<Control-s>': self._guardar, '<Return>': self._guardar})
    
    def _crear_widgets(self):
        crear_label(self.ventana, "Pedido Vetes", fuente=FUENTES["titulo"]).pack(pady=(20, 25))
        
        frame = tk.Frame(self.ventana, padx=40, pady=10)
        frame.pack(fill="both", expand=True)
        
        crear_label(frame, "Sucursal:", anchor="e", width=12).grid(row=0, column=0, sticky="e", padx=(0, 10), pady=10)
        self.sucursal_var = tk.StringVar(value=obtener_config("sucursal_default", ""))
        crear_combobox(frame, ["GV", "BA"], self.sucursal_var, ancho=25).grid(row=0, column=1, sticky="w", pady=10)
        
        crear_label(frame, "Cliente:", anchor="e", width=12).grid(row=1, column=0, sticky="e", padx=(0, 10), pady=10)
        self.cliente_entry = EntryConAutocompletado(frame, obtener_sugerencias_cliente, width=28, font=FUENTES["pequeña"])
        self.cliente_entry.grid(row=1, column=1, sticky="w", pady=10)
        
        crear_label(frame, "Cantidad:", anchor="e", width=12).grid(row=2, column=0, sticky="e", padx=(0, 10), pady=10)
        self.cantidad_entry = crear_entry(frame, ancho=28)
        self.cantidad_entry.grid(row=2, column=1, sticky="w", pady=10)
        crear_label(frame, "(múltiplos de 25)", fg="gray").grid(row=3, column=1, sticky="w")
        
        crear_label(frame, "Observaciones:", anchor="e", width=12).grid(row=4, column=0, sticky="e", padx=(0, 10), pady=10)
        self.observaciones_entry = crear_entry(frame, ancho=28)
        self.observaciones_entry.grid(row=4, column=1, sticky="w", pady=10)
        crear_label(frame, "(opcional)", fg="gray").grid(row=5, column=1, sticky="w")
        
        btn_frame = tk.Frame(frame)
        btn_frame.grid(row=6, column=0, columnspan=2, pady=20)
        crear_boton(btn_frame, "Guardar", self._guardar, "verde", 15, 2).pack(side="left", padx=15)
        crear_boton(btn_frame, "Cancelar", self.cerrar, "gris", 15, 2).pack(side="left", padx=15)
        
        btn_frame2 = tk.Frame(frame)
        btn_frame2.grid(row=7, column=0, columnspan=2, pady=10)
        crear_boton(btn_frame2, "Borrar Último Pedido", self._borrar_ultimo, "rojo", 20, 2).pack()
    
    def _guardar(self):
        datos = {
            'sucursal': self.sucursal_var.get(), 
            'cliente': self.cliente_entry.get(), 
            'cantidad': self.cantidad_entry.get(),
            'observaciones': self.observaciones_entry.get()
        }
        valido, errores = validar_pedido_vetes(datos)
        if not valido:
            mostrar_error("\n".join(errores), self.ventana)
            return
        
        if obtener_config("confirmar_antes_guardar", True):
            if not confirmar("Confirmar", f"¿Registrar pedido Vetes?\n\nSucursal: {datos['sucursal']}\nCliente: {datos['cliente']}\nCantidad: {datos['cantidad']}", self.ventana):
                return
        
        dialogo = DialogoProcesando(self.ventana, "Registrando...")
        try:
            exito, msg, info = self.pedido_manager.registrar_pedido_vetes(datos)
            dialogo.cerrar()
            if exito:
                agregar_cliente_historial(datos['cliente'])
                if obtener_config("mostrar_notificaciones", True):
                    mostrar_notificacion("Pedido Vetes", f"{datos['cantidad']} caravanas")
                mostrar_info("Éxito", f"¡Pedido registrado!\n\nDetalle: {info['num_bolsas']} bolsas desde fila {info['fila_detalle_inicio']}\nVetes: fila {info['fila_vetes']}\n\nCAJA: {info['caja_desde']} - {info['caja_hasta']}\nBOLSA: {info['bolsa_desde']} - {info['bolsa_hasta']}\nRANGO: {info['rango_desde']} - {info['rango_hasta']}", self.ventana)
                if self.callback_actualizar_stock:
                    self.callback_actualizar_stock()  # Actualizar indicadores de stock
                self.cerrar()
            else:
                mostrar_error(msg, self.ventana)
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error: {e}", self.ventana)
    
    def _borrar_ultimo(self):
        sucursal = self.sucursal_var.get()
        if not sucursal:
            mostrar_error("Seleccione sucursal", self.ventana)
            return
        exito, msg, info = self.pedido_manager.borrar_ultimo_pedido_vetes(sucursal)
        if not exito:
            mostrar_info("Sin datos", msg, self.ventana)
            return
        if confirmar("Confirmar borrado", f"Último pedido:\n\nFecha: {info['fecha']}\nCliente: {info['cliente']}\nCantidad: {info['cantidad']}\n\n¿Borrar?", self.ventana):
            exito, msg, filas = self.pedido_manager.confirmar_borrar_ultimo_pedido_vetes(sucursal)
            if exito:
                mostrar_info("Borrado", f"Se limpiaron {filas} filas", self.ventana)
                if self.callback_actualizar_stock:
                    self.callback_actualizar_stock()  # Actualizar indicadores de stock
            else:
                mostrar_error(msg, self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA VERDES
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaVerdes(VentanaModal):
    """Ventana para registrar pedidos en hojas VERDES / Datos VERDES."""

    def __init__(self, parent, callback_actualizar_stock=None):
        super().__init__(parent, VENTANA_VERDES["titulo"], VENTANA_VERDES["ancho"], VENTANA_VERDES["alto"])
        self.pedido_manager = PedidoManager()
        self.callback_actualizar_stock = callback_actualizar_stock
        self._crear_widgets()
        agregar_atajos_teclado(self.ventana, {'<Control-s>': self._guardar, '<Return>': self._guardar})

    def _crear_widgets(self):
        crear_label(self.ventana, "Pedido VERDES", fuente=FUENTES["titulo"]).pack(pady=(15, 20))

        frame = tk.Frame(self.ventana, padx=40, pady=5)
        frame.pack(fill="both", expand=True)

        fila = 0
        def lbl(texto):
            nonlocal fila
            crear_label(frame, texto, anchor="e", width=14).grid(row=fila, column=0, sticky="e", padx=(0, 10), pady=7)

        lbl("Cliente:")
        self.cliente_entry = EntryConAutocompletado(frame, obtener_sugerencias_cliente, width=28, font=FUENTES["pequeña"])
        self.cliente_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("Razon Social:")
        self.razon_social_entry = crear_entry(frame, ancho=28)
        self.razon_social_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("CUIT:")
        self.cuit_entry = crear_entry(frame, ancho=28)
        self.cuit_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("Establecimiento:")
        self.establecimiento_entry = crear_entry(frame, ancho=28)
        self.establecimiento_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("CUIG:")
        self.cuig_entry = crear_entry(frame, ancho=28)
        self.cuig_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("CV:")
        self.cv_entry = crear_entry(frame, ancho=28)
        self.cv_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("RENSPA:")
        self.renspa_entry = crear_entry(frame, ancho=28)
        self.renspa_entry.grid(row=fila, column=1, sticky="w", pady=7); fila += 1

        lbl("Cantidad:")
        self.cantidad_entry = crear_entry(frame, ancho=28)
        self.cantidad_entry.grid(row=fila, column=1, sticky="w", pady=7)
        crear_label(frame, "(multiplos de 25)", fg="gray").grid(row=fila, column=2, sticky="w"); fila += 1

        lbl("Observaciones:")
        self.observaciones_entry = crear_entry(frame, ancho=28)
        self.observaciones_entry.grid(row=fila, column=1, sticky="w", pady=7)
        crear_label(frame, "(opcional)", fg="gray").grid(row=fila, column=2, sticky="w"); fila += 1

        btn_frame = tk.Frame(frame)
        btn_frame.grid(row=fila, column=0, columnspan=3, pady=15)
        crear_boton(btn_frame, "Guardar", self._guardar, "verde", 15, 2).pack(side="left", padx=15)
        crear_boton(btn_frame, "Cancelar", self.cerrar, "gris", 15, 2).pack(side="left", padx=15)
        fila += 1

        btn_frame2 = tk.Frame(frame)
        btn_frame2.grid(row=fila, column=0, columnspan=3, pady=5)
        crear_boton(btn_frame2, "Borrar Ultimo Pedido", self._borrar_ultimo, "rojo", 22, 2).pack()

    def _guardar(self):
        datos = {
            'cliente':         self.cliente_entry.get(),
            'razon_social':    self.razon_social_entry.get(),
            'cuit':            self.cuit_entry.get(),
            'establecimiento': self.establecimiento_entry.get(),
            'cuig':            self.cuig_entry.get(),
            'cv':              self.cv_entry.get(),
            'renspa':          self.renspa_entry.get(),
            'cantidad':        self.cantidad_entry.get(),
            'observaciones':   self.observaciones_entry.get(),
        }

        # Validaciones básicas
        errores = []
        if not datos['cliente'].strip():
            errores.append("Cliente es obligatorio")
        if not datos['cantidad'].strip():
            errores.append("Cantidad es obligatoria")
        else:
            try:
                cant = int(datos['cantidad'])
                if cant <= 0 or cant % 25 != 0:
                    errores.append("Cantidad debe ser multiplo de 25")
            except ValueError:
                errores.append("Cantidad debe ser un numero entero")
        if errores:
            mostrar_error("\n".join(errores), self.ventana)
            return

        if obtener_config("confirmar_antes_guardar", True):
            if not confirmar("Confirmar", f"Registrar pedido VERDES?\n\nCliente: {datos['cliente']}\nCantidad: {datos['cantidad']}", self.ventana):
                return

        dialogo = DialogoProcesando(self.ventana, "Registrando...")
        try:
            exito, msg, info = self.pedido_manager.registrar_pedido_verdes(datos)
            dialogo.cerrar()
            if exito:
                agregar_cliente_historial(datos['cliente'])
                if obtener_config("mostrar_notificaciones", True):
                    mostrar_notificacion("Pedido VERDES", f"{datos['cantidad']} caravanas")
                mostrar_info("Exito", f"Pedido VERDES registrado!\n\nFila resumen: {info['fila_resumen']} | Bolsas: {info['num_bolsas']}", self.ventana)
                if self.callback_actualizar_stock:
                    self.callback_actualizar_stock()
                self.cerrar()
            else:
                mostrar_error(msg, self.ventana)
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error: {e}", self.ventana)

    def _borrar_ultimo(self):
        exito, msg, info = self.pedido_manager.borrar_ultimo_pedido_verdes()
        if not exito:
            mostrar_info("Sin datos", msg, self.ventana)
            return
        if confirmar("Confirmar borrado", f"Ultimo pedido VERDES:\n\nFecha: {info['fecha']}\nCliente: {info['cliente']}\nCantidad: {info['cantidad']}\n\nBorrar?", self.ventana):
            exito, msg, filas = self.pedido_manager.confirmar_borrar_ultimo_pedido_verdes()
            if exito:
                mostrar_info("Borrado", f"Se limpiaron {filas} filas", self.ventana)
                if self.callback_actualizar_stock:
                    self.callback_actualizar_stock()
            else:
                mostrar_error(msg, self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA INCORPORAR CUIG
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaIncorporarCUIG(VentanaModal):
    """Ventana para incorporar nuevo CUIG"""
    
    def __init__(self, parent, cuig, datos_iniciales=None):
        super().__init__(parent, VENTANA_INCORPORAR["titulo"], VENTANA_INCORPORAR["ancho"], VENTANA_INCORPORAR["alto"])
        self.cuig = cuig.upper()
        self.datos_iniciales = datos_iniciales or {}
        self._crear_widgets()
    
    def _crear_widgets(self):
        crear_label(self.ventana, f"CUIG: {self.cuig} (nuevo)", fuente=FUENTES["subtitulo"]).pack(pady=(15, 20))
        
        frame = tk.Frame(self.ventana, padx=30, pady=10)
        frame.pack(fill="both", expand=True)
        
        campos = [("Cliente:", "cliente", None), ("Razón Social:", "razon_social", None), ("Establecimiento:", "establecimiento", None), ("CUIT:", "cuit", validate_cuit), ("RENSPA:", "renspa", validate_renspa), ("CV:", "cv", validate_cv)]
        
        self.entradas = {}
        for i, (label, key, validador) in enumerate(campos):
            tk.Label(frame, text=label, anchor="e", width=15).grid(row=i, column=0, sticky="e", padx=(0, 12), pady=8)
            if validador and obtener_config("validacion_tiempo_real", True):
                entry = EntryConValidacion(frame, validador, width=38, font=FUENTES["pequeña"])
            else:
                entry = tk.Entry(frame, width=38, font=FUENTES["pequeña"])
            entry.insert(0, self.datos_iniciales.get(key, ""))
            entry.grid(row=i, column=1, sticky="w", pady=8)
            self.entradas[key] = entry
        
        btn_frame = tk.Frame(frame, pady=40)
        btn_frame.grid(row=len(campos)+1, column=0, columnspan=2, pady=40)
        crear_boton(btn_frame, "Guardar en Maestro", self._guardar, "verde", 24, 2).pack(side="left", padx=25)
        crear_boton(btn_frame, "Cancelar", self.cerrar, "gris", 24, 2).pack(side="left", padx=10)
    
    def _guardar(self):
        datos = {k: self.entradas[k].get().strip().upper() if k not in ['cuit', 'renspa', 'cv'] else self.entradas[k].get().strip() for k in self.entradas}
        
        errores = []
        if datos['cuit'] and not validate_cuit(datos['cuit']):
            errores.append("CUIT inválido")
        if datos['renspa'] and not validate_renspa(datos['renspa']):
            errores.append("RENSPA inválido")
        if datos['cv'] and not validate_cv(datos['cv']):
            errores.append("CV inválido")
        
        if errores:
            mostrar_error("\n".join(errores), self.ventana)
            return
        
        exito, error = agregar_cuig(self.cuig, datos)
        if exito:
            mostrar_info("Éxito", f"CUIG '{self.cuig}' incorporado", self.ventana)
            self.resultado = datos
            self.cerrar()
        else:
            mostrar_error(error, self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# VENTANA INCORPORAR RENSPA
# ═══════════════════════════════════════════════════════════════════════════════

class VentanaIncorporarRENSPA(VentanaModal):
    """Ventana para incorporar nuevo RENSPA al maestro"""
    
    def __init__(self, parent, renspa, datos_iniciales=None):
        super().__init__(parent, "Incorporar nuevo RENSPA", 500, 450)
        self.renspa = renspa.upper()
        self.datos_iniciales = datos_iniciales or {}
        self._crear_widgets()
    
    def _crear_widgets(self):
        crear_label(self.ventana, f"RENSPA: {self.renspa} (nuevo)", fuente=FUENTES["subtitulo"]).pack(pady=(15, 20))
        
        frame = tk.Frame(self.ventana, padx=30, pady=10)
        frame.pack(fill="both", expand=True)
        
        campos = [
            ("Cliente:", "cliente", None), 
            ("Razón Social:", "razon_social", None), 
            ("Establecimiento:", "establecimiento", None), 
            ("CUIT:", "cuit", validate_cuit), 
            ("CV:", "cv", validate_cv),
            ("CUIG:", "cuig", validate_cuig)
        ]
        
        self.entradas = {}
        for i, (label, key, validador) in enumerate(campos):
            tk.Label(frame, text=label, anchor="e", width=15).grid(row=i, column=0, sticky="e", padx=(0, 12), pady=8)
            if validador and obtener_config("validacion_tiempo_real", True):
                entry = EntryConValidacion(frame, validador, width=38, font=FUENTES["pequeña"])
            else:
                entry = tk.Entry(frame, width=38, font=FUENTES["pequeña"])
            entry.insert(0, self.datos_iniciales.get(key, ""))
            entry.grid(row=i, column=1, sticky="w", pady=8)
            self.entradas[key] = entry
        
        btn_frame = tk.Frame(frame, pady=30)
        btn_frame.grid(row=len(campos)+1, column=0, columnspan=2, pady=30)
        crear_boton(btn_frame, "Guardar en Maestro", self._guardar, "verde", 20, 2).pack(side="left", padx=15)
        crear_boton(btn_frame, "Cancelar", self.cerrar, "gris", 15, 2).pack(side="left", padx=15)
    
    def _guardar(self):
        datos = {}
        for k in self.entradas:
            valor = self.entradas[k].get().strip()
            if k not in ['cuit', 'cv', 'cuig']:
                valor = valor.upper()
            datos[k] = valor
        
        # Validaciones
        errores = []
        if datos['cuit'] and not validate_cuit(datos['cuit']):
            errores.append("CUIT inválido (formato: XX-XXXXXXXX-X)")
        if datos['cv'] and not validate_cv(datos['cv']):
            errores.append("CV inválido (3 dígitos)")
        if datos['cuig'] and not validate_cuig(datos['cuig']):
            errores.append("CUIG inválido (5 caracteres)")
        
        if errores:
            mostrar_error("\n".join(errores), self.ventana)
            return
        
        # Guardar en maestro RENSPA
        exito, mensaje = agregar_renspa(self.renspa, datos)
        if exito:
            mostrar_info("Éxito", f"RENSPA '{self.renspa}' incorporado al maestro", self.ventana)
            self.resultado = datos
            self.resultado['renspa'] = self.renspa  # Agregar el RENSPA a los datos
            self.cerrar()
        else:
            mostrar_error(mensaje, self.ventana)


# ═══════════════════════════════════════════════════════════════════════════════
# APLICACIÓN PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

def sincronizar_ba_con_copia():
    """
    Sincroniza los datos de BA del archivo principal al archivo COPIA.
    Solo copia las filas NUEVAS (sincronización incremental).
    
    Mapeo de columnas:
    - Hoja BA:         Principal K,M,N,O,P,Q,R      -> Copia J,K,L,M,N,O,P
    - Hoja Datos BA:   Principal A,B,D,E,F,G,H,I,J,K -> Copia A,B,C,D,E,F,G,H,I,J
                       (columna K = PCA ahora se copia a columna J del destino)
    - Hoja Vetes BA:   Se copian solo filas nuevas (todas las columnas)
    - Hoja VERDES:     Principal K,M,N,O,P,Q,R      -> Copia J,K,L,M,N,O,P
                       Stock físico A,B,C,D,E,F,G,H -> mismas columnas
    - Hoja Datos VERDES: Principal A,B,D,E,F,G,H,I,J -> Copia A,B,C,D,E,F,G,H,I
    
    Retorna: (exito, mensaje)
    """
    try:
        import openpyxl
        import config
        from user_config import obtener_config
        
        # Obtener rutas
        ruta_principal = config.EXCEL_FILE
        ruta_copia = obtener_config("ruta_excel_copia_ba", "")
        
        if not ruta_copia:
            return False, "No se ha configurado el archivo COPIA BA.\n\nVaya a Archivo > Configuración > Archivo Excel\npara configurar la ruta del archivo COPIA."
        
        if not os.path.exists(ruta_principal):
            return False, f"No se encontró el archivo principal:\n{ruta_principal}"
        
        if not os.path.exists(ruta_copia):
            return False, f"No se encontró el archivo COPIA:\n{ruta_copia}"
        
        # Cargar archivos
        wb_principal = openpyxl.load_workbook(ruta_principal)
        wb_copia = openpyxl.load_workbook(ruta_copia)
        
        def encontrar_ultima_fila_con_datos(ws, columna_referencia, fila_inicio=2, max_filas=15000):
            """Encuentra la última fila con datos en una columna específica"""
            ultima = fila_inicio - 1
            limite = min(ws.max_row + 1, fila_inicio + max_filas)
            for row in range(fila_inicio, limite):
                if ws.cell(row=row, column=columna_referencia).value is not None:
                    ultima = row
            return ultima

        def _crear_hoja_si_no_existe(wb, nombre_hoja, ws_origen):
            """Crea la hoja en wb si no existe, copiando anchos de columna del origen."""
            if nombre_hoja not in wb.sheetnames:
                ws_nueva = wb.create_sheet(title=nombre_hoja)
                for col_letter, dim in ws_origen.column_dimensions.items():
                    if dim.width:
                        ws_nueva.column_dimensions[col_letter].width = dim.width
                logger.info(f"Sincronización: hoja '{nombre_hoja}' creada en COPIA")
                return ws_nueva
            return wb[nombre_hoja]

        def _sincronizar_hoja_detalle(ws_principal, ws_copia, mapeo_stock, mapeo_cliente,
                                      col_ref_stock=1, col_ref_cliente=11, col_ref_copia_cliente=10,
                                      fila_inicio=2):
            """
            Sincroniza una hoja de detalle tipo BA/VERDES (stock físico + datos de cliente).
            Retorna (filas_stock, filas_cliente).
            """
            ultima_fila_stock = encontrar_ultima_fila_con_datos(ws_principal, col_ref_stock, fila_inicio, 15000)
            ultima_fila_cliente = encontrar_ultima_fila_con_datos(ws_principal, col_ref_cliente, fila_inicio, 15000)

            # Stock físico: copiar filas donde COPIA no tiene dato en col A
            cnt_stock = 0
            for row in range(fila_inicio, ultima_fila_stock + 1):
                if ws_principal.cell(row=row, column=col_ref_stock).value is None:
                    continue
                if ws_copia.cell(row=row, column=col_ref_stock).value is not None:
                    continue
                for col_o, col_d in mapeo_stock:
                    valor = ws_principal.cell(row=row, column=col_o).value
                    celda_d = ws_copia.cell(row=row, column=col_d)
                    celda_d.value = valor
                    if col_d == 3:  # Código bolsa: evitar notación científica
                        celda_d.number_format = '0'
                cnt_stock += 1

            # Datos de cliente: copiar filas donde COPIA no tiene cliente
            cnt_cliente = 0
            for row in range(fila_inicio, ultima_fila_cliente + 1):
                if ws_principal.cell(row=row, column=col_ref_cliente).value is None:
                    continue
                if ws_copia.cell(row=row, column=col_ref_copia_cliente).value is not None:
                    continue
                for col_o, col_d in mapeo_cliente:
                    ws_copia.cell(row=row, column=col_d).value = ws_principal.cell(row=row, column=col_o).value
                cnt_cliente += 1

            return cnt_stock, cnt_cliente

        def _sincronizar_hoja_datos(ws_principal, ws_copia, mapeo_datos, fila_inicio=2):
            """
            Sincroniza una hoja tipo 'Datos BA' / 'Datos VERDES' (resumen de pedidos).
            Copia solo las filas nuevas al final (incremental por posición).
            Retorna cantidad de filas copiadas.
            """
            ultima_copia = encontrar_ultima_fila_con_datos(ws_copia, 1, fila_inicio)
            ultima_principal = encontrar_ultima_fila_con_datos(ws_principal, 1, fila_inicio)
            cnt = 0
            for row in range(ultima_copia + 1, ultima_principal + 1):
                tiene_datos = False
                for col_o, col_d in mapeo_datos:
                    valor = ws_principal.cell(row=row, column=col_o).value
                    if valor is not None:
                        tiene_datos = True
                    celda_d = ws_copia.cell(row=row, column=col_d)
                    celda_d.value = valor
                    if col_o == 1 and ws_principal.cell(row=row, column=col_o).number_format:
                        celda_d.number_format = ws_principal.cell(row=row, column=col_o).number_format
                if tiene_datos:
                    cnt += 1
            return cnt

        # ═══════════════════════════════════════════════════
        # HOJA BA
        # ═══════════════════════════════════════════════════
        ws_ba_principal = wb_principal["BA"]
        ws_ba_copia = _crear_hoja_si_no_existe(wb_copia, "BA", ws_ba_principal)

        mapeo_ba_stock = [
            (1, 1), (2, 2), (3, 3), (4, 4), (5, 5), (6, 6), (7, 7), (8, 8),
        ]
        mapeo_ba_cliente = [
            (11, 10),  # K -> J (Cliente)
            (13, 11),  # M -> K (Razón Social)
            (14, 12),  # N -> L (CUIT)
            (15, 13),  # O -> M (Establecimiento)
            (16, 14),  # P -> N (CUIG)
            (17, 15),  # Q -> O (CV)
            (18, 16),  # R -> P (RENSPA)
        ]

        filas_stock, filas_ba = _sincronizar_hoja_detalle(
            ws_ba_principal, ws_ba_copia, mapeo_ba_stock, mapeo_ba_cliente
        )
        logger.info(f"Sincronización BA: {filas_stock} filas stock, {filas_ba} filas clientes")

        # ═══════════════════════════════════════════════════
        # HOJA DATOS BA
        # Ahora incluye columna K (PCA) -> J del destino
        # ═══════════════════════════════════════════════════
        ws_datos_ba_principal = wb_principal["Datos BA"]
        nombre_datos_ba_copia = next(
            (n for n in wb_copia.sheetnames if n.lower() == "datos ba"), None
        )
        if not nombre_datos_ba_copia:
            wb_principal.close()
            wb_copia.close()
            return False, "No se encontró la hoja 'Datos BA' en el archivo COPIA"
        ws_datos_ba_copia = wb_copia[nombre_datos_ba_copia]

        mapeo_datos_ba = [
            (1,  1),   # A -> A (Fecha)
            (2,  2),   # B -> B (Cliente)
            (4,  3),   # D -> C (Razón Social)
            (5,  4),   # E -> D (CUIT)
            (6,  5),   # F -> E (Establecimiento)
            (7,  6),   # G -> F (CUIG)
            (8,  7),   # H -> G (CV)
            (9,  8),   # I -> H (RENSPA)
            (10, 9),   # J -> I (CANTIDAD)
            (11, 10),  # K -> J (PCA)  ← NUEVO
        ]

        filas_datos = _sincronizar_hoja_datos(ws_datos_ba_principal, ws_datos_ba_copia, mapeo_datos_ba)
        logger.info(f"Sincronización Datos BA: {filas_datos} filas nuevas")

        # ── Actualizar PCA en filas ya existentes ──────────────────────────────
        # Filas copiadas en sincronizaciones anteriores pueden tener col J vacía
        # porque en ese momento el principal todavía no tenía PCA cargado.
        # Se recorren todas las filas donde principal tiene PCA (col 11) y la
        # copia no (col 10), independientemente de si la fila es "nueva" o no.
        ultima_principal_datos = encontrar_ultima_fila_con_datos(ws_datos_ba_principal, 1, 2)
        pca_actualizados = 0
        for row in range(2, ultima_principal_datos + 1):
            pca_principal = ws_datos_ba_principal.cell(row=row, column=11).value
            pca_copia     = ws_datos_ba_copia.cell(row=row, column=10).value
            if pca_principal is not None and pca_copia is None:
                ws_datos_ba_copia.cell(row=row, column=10).value = pca_principal
                pca_actualizados += 1
        if pca_actualizados:
            logger.info(f"Sincronización Datos BA: {pca_actualizados} celdas PCA actualizadas")

        # ═══════════════════════════════════════════════════
        # HOJA VETES BA
        # ═══════════════════════════════════════════════════
        ws_vetes_principal = wb_principal["Vetes BA"]
        ws_vetes_copia = _crear_hoja_si_no_existe(wb_copia, "Vetes BA", ws_vetes_principal)

        ultima_copia_vetes = encontrar_ultima_fila_con_datos(ws_vetes_copia, 1, 3)
        ultima_principal_vetes = encontrar_ultima_fila_con_datos(ws_vetes_principal, 1, 3)

        filas_vetes = 0
        for row in range(ultima_copia_vetes + 1, ultima_principal_vetes + 1):
            tiene_datos = False
            for col in range(1, ws_vetes_principal.max_column + 1):
                valor = ws_vetes_principal.cell(row=row, column=col).value
                if valor is not None:
                    tiene_datos = True
                celda_d = ws_vetes_copia.cell(row=row, column=col)
                celda_d.value = valor
                if ws_vetes_principal.cell(row=row, column=col).number_format:
                    celda_d.number_format = ws_vetes_principal.cell(row=row, column=col).number_format
            if tiene_datos:
                filas_vetes += 1

        # ═══════════════════════════════════════════════════
        # HOJA VERDES  ← NUEVO
        # Misma estructura que BA: stock físico + datos de cliente
        # ═══════════════════════════════════════════════════
        ws_verdes_principal = wb_principal["VERDES"]
        ws_verdes_copia = _crear_hoja_si_no_existe(wb_copia, "VERDES", ws_verdes_principal)

        # Mismo mapeo que BA (estructura idéntica)
        mapeo_verdes_stock = [
            (1, 1), (2, 2), (3, 3), (4, 4), (5, 5), (6, 6), (7, 7), (8, 8),
        ]
        mapeo_verdes_cliente = [
            (11, 10),  # K -> J (Cliente)
            (13, 11),  # M -> K (Razón Social)
            (14, 12),  # N -> L (CUIT)
            (15, 13),  # O -> M (Establecimiento)
            (16, 14),  # P -> N (CUIG)
            (17, 15),  # Q -> O (CV)
            (18, 16),  # R -> P (RENSPA)
        ]

        filas_verdes_stock, filas_verdes_cliente = _sincronizar_hoja_detalle(
            ws_verdes_principal, ws_verdes_copia, mapeo_verdes_stock, mapeo_verdes_cliente
        )
        logger.info(f"Sincronización VERDES: {filas_verdes_stock} filas stock, {filas_verdes_cliente} filas clientes")

        # ═══════════════════════════════════════════════════
        # HOJA DATOS VERDES  ← NUEVO
        # Misma estructura que Datos BA pero sin PCA ni CARRETELES
        # ═══════════════════════════════════════════════════
        ws_datos_verdes_principal = wb_principal["Datos VERDES"]
        ws_datos_verdes_copia = _crear_hoja_si_no_existe(wb_copia, "Datos VERDES", ws_datos_verdes_principal)

        mapeo_datos_verdes = [
            (1,  1),   # A -> A (Fecha)
            (2,  2),   # B -> B (Cliente)
            (3,  3),   # C -> C (Pedido)   — en Datos VERDES col C = PEDIDO directamente
            (4,  4),   # D -> D (Razón Social)
            (5,  5),   # E -> E (CUIT)
            (6,  6),   # F -> F (Establecimiento)
            (7,  7),   # G -> G (CUIG)
            (8,  8),   # H -> H (CV)
            (9,  9),   # I -> I (RENSPA)
            (10, 10),  # J -> J (CANTIDAD)
        ]

        filas_datos_verdes = _sincronizar_hoja_datos(
            ws_datos_verdes_principal, ws_datos_verdes_copia, mapeo_datos_verdes
        )
        logger.info(f"Sincronización Datos VERDES: {filas_datos_verdes} filas nuevas")

        # ── Actualizar PCA en Datos VERDES (filas ya existentes sin PCA) ───────
        # Misma lógica que Datos BA: col 11 principal -> col 11 copia
        # Datos VERDES en el original no tiene col PCA, pero en la copia
        # la escribimos en col 11 para mantener consistencia con Datos BA.
        ultima_principal_dv = encontrar_ultima_fila_con_datos(ws_datos_verdes_principal, 1, 2)
        pca_actualizados_verdes = 0
        for row in range(2, ultima_principal_dv + 1):
            pca_principal = ws_datos_verdes_principal.cell(row=row, column=11).value
            pca_copia     = ws_datos_verdes_copia.cell(row=row, column=11).value
            if pca_principal is not None and pca_copia is None:
                ws_datos_verdes_copia.cell(row=row, column=11).value = pca_principal
                pca_actualizados_verdes += 1
        if pca_actualizados_verdes:
            logger.info(f"Sincronización Datos VERDES: {pca_actualizados_verdes} celdas PCA actualizadas")

        # ═══════════════════════════════════════════════════
        # GUARDAR Y CERRAR
        # ═══════════════════════════════════════════════════
        # Escritura atomica: guardar en .tmp y renombrar solo si el save fue exitoso
        ruta_copia_tmp = ruta_copia + ".tmp"
        wb_copia.save(ruta_copia_tmp)
        wb_principal.close()
        wb_copia.close()
        os.replace(ruta_copia_tmp, ruta_copia)

        # Totales para mensaje
        total_nuevo = (filas_stock + filas_ba + filas_datos + filas_vetes
                       + filas_verdes_stock + filas_verdes_cliente + filas_datos_verdes
                       + pca_actualizados + pca_actualizados_verdes)

        if total_nuevo == 0:
            mensaje = "No hay datos nuevos para sincronizar.\n\nEl archivo COPIA ya está actualizado."
        else:
            mensaje  = "Sincronización completada:\n\n"
            mensaje += f"• Hoja BA (stock):          {filas_stock} filas nuevas\n"
            mensaje += f"• Hoja BA (clientes):       {filas_ba} filas nuevas\n"
            mensaje += f"• Hoja Datos BA:            {filas_datos} filas nuevas\n"
            if pca_actualizados:
                mensaje += f"• Hoja Datos BA (PCA):      {pca_actualizados} celdas actualizadas\n"
            mensaje += f"• Hoja Vetes BA:            {filas_vetes} filas nuevas\n"
            mensaje += f"• Hoja VERDES (stock):      {filas_verdes_stock} filas nuevas\n"
            mensaje += f"• Hoja VERDES (clientes):   {filas_verdes_cliente} filas nuevas\n"
            mensaje += f"• Hoja Datos VERDES:        {filas_datos_verdes} filas nuevas\n"
            if pca_actualizados_verdes:
                mensaje += f"• Hoja Datos VERDES (PCA):  {pca_actualizados_verdes} celdas actualizadas\n"
            mensaje += f"\nArchivo actualizado:\n{ruta_copia}"

        logger.info(
            f"Sincronización BA completada: Stock={filas_stock}, Clientes={filas_ba}, "
            f"DatosBA={filas_datos}, PCA_BA={pca_actualizados}, VetesBA={filas_vetes}, "
            f"VERDES stock={filas_verdes_stock}, VERDES cli={filas_verdes_cliente}, "
            f"DatosVERDES={filas_datos_verdes}, PCA_VERDES={pca_actualizados_verdes}"
        )
        return True, mensaje

    except PermissionError:
        # Limpiar temporal si quedó
        try:
            _tmp = ruta_copia + ".tmp"
            if os.path.exists(_tmp): os.remove(_tmp)
        except Exception: pass
        return False, "No se pudo guardar. El archivo COPIA está abierto en otro programa.\nCiérrelo e intente nuevamente."
    except Exception as e:
        logger.error(f"Error en sincronización: {e}")
        try:
            _tmp = ruta_copia + ".tmp"
            if os.path.exists(_tmp): os.remove(_tmp)
        except Exception: pass
        return False, f"Error durante la sincronización:\n{e}"


def obtener_stock_sucursal(sucursal):
    """
    Obtiene el stock disponible de una sucursal.
    Stock = SUM(columna G) - SUM(columna S)
    Nota: La columna S ya incluye tanto pedidos normales como Vetes
    Retorna: (stock_disponible, compradas, asignadas) o (None, None, None) si hay error
    """
    try:
        import openpyxl
        import config  # Importar el módulo completo para obtener valor actual
        from config import HOJAS
        
        # Usar config.EXCEL_FILE directamente (puede haber sido modificado en runtime)
        excel_path = config.EXCEL_FILE
        
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        ws_detalle = wb[HOJAS[sucursal.upper()]["detalle"]]
        
        # Calcular SUM de columna G (cantidad por bolsa) desde fila 3
        compradas = 0
        for row in range(3, ws_detalle.max_row + 1):
            valor = ws_detalle.cell(row=row, column=7).value  # Columna G
            if valor and isinstance(valor, (int, float)):
                compradas += int(valor)
        
        # Calcular SUM de columna S (cantidad asignada - incluye normales y vetes) desde fila 3
        asignadas = 0
        for row in range(3, ws_detalle.max_row + 1):
            valor = ws_detalle.cell(row=row, column=19).value  # Columna S
            if valor and isinstance(valor, (int, float)):
                asignadas += int(valor)
        
        wb.close()
        
        stock_disponible = compradas - asignadas
        return stock_disponible, compradas, asignadas
    except Exception as e:
        logger.error(f"Error al obtener stock de {sucursal}: {e}")
        return None, None, None


class AplicacionCaravanas:
    """Aplicación principal"""
    
    def __init__(self):
        self.root = tk.Tk()
        self.root.title(VENTANA_PRINCIPAL["titulo"])

        # Registrar el hook de excepciones de tkinter lo antes posible,
        # antes de crear widgets o hacer cualquier otra cosa. Si se registra
        # después (como estaba antes, en main()), cualquier excepción durante
        # __init__ queda sin capturar en el log.
        def _tk_excepthook(tipo, valor, tb):
            logger.critical(
                f"CRASH en callback de tkinter:\n"
                f"  Tipo:  {tipo.__name__}\n"
                f"  Error: {valor}\n"
                f"  Traceback:\n" +
                "".join(traceback.format_tb(tb))
            )
            try:
                mostrar_error(
                    f"Error inesperado:\n{tipo.__name__}: {valor}\n\n"
                    f"El detalle fue guardado en caravanas.log"
                )
            except Exception:
                pass
        self.root.report_callback_exception = _tk_excepthook

        self.pedido_manager = PedidoManager()
        
        cargar_configuracion()
        cargar_historial()
        centrar_ventana(self.root, VENTANA_PRINCIPAL["ancho"], VENTANA_PRINCIPAL["alto"])
        self.root.resizable(True, True)
        
        if not self._verificar_excel():
            return
        
        cargar_maestro_cuig()
        self._crear_menu()
        self._iniciar_monitor()
        self._crear_widgets()
        self._configurar_atajos()
    
    def _verificar_excel(self):
        import config
        
        # Primero intentar cargar la ruta guardada en la configuración
        ruta_guardada = obtener_config("ruta_excel_guardada", "")
        
        if ruta_guardada and os.path.exists(ruta_guardada):
            # Usar la ruta guardada
            config.EXCEL_FILE = ruta_guardada
            logger.info(f"Usando ruta de Excel guardada: {ruta_guardada}")
            return True
        
        # Si no hay ruta guardada o no existe, verificar la ruta por defecto
        existe, msg = verificar_archivo_excel()
        
        if not existe:
            # Pedir al usuario que seleccione el archivo
            mostrar_info(
                "Seleccionar archivo",
                "No se encontró el archivo Excel.\n\nPor favor, seleccione la ubicación del archivo.",
                self.root
            )
            
            archivo = filedialog.askopenfilename(
                title="Seleccionar archivo Excel de Caravanas",
                filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
            )
            
            if archivo:
                # Guardar la ruta en la configuración
                config.EXCEL_FILE = archivo
                establecer_config("ruta_excel_guardada", archivo)
                logger.info(f"Ruta de Excel guardada: {archivo}")
                return True
            else:
                mostrar_error(
                    "No se puede continuar sin el archivo Excel.\n"
                    "La aplicación se cerrará.",
                    self.root
                )
                self.root.destroy()
                return False
        
        return True
    
    def _crear_menu(self):
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)
        
        menu_archivo = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Archivo", menu=menu_archivo)
        menu_archivo.add_command(label="Buscar Pedidos", command=self._abrir_busqueda, accelerator="Ctrl+B")
        menu_archivo.add_command(label="Generar Reportes", command=self._abrir_reportes, accelerator="Ctrl+R")
        menu_archivo.add_separator()
        menu_archivo.add_command(label="Configuración", command=self._abrir_config)
        menu_archivo.add_separator()
        menu_archivo.add_command(label="Salir", command=self.root.quit)
        
        menu_herram = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Herramientas", menu=menu_herram)
        menu_herram.add_command(label="Gestor de CUIG", command=self._abrir_gestor_cuig, accelerator="Ctrl+G")
        menu_herram.add_command(label="Gestor de RENSPA", command=self._abrir_gestor_renspa, accelerator="Ctrl+P")
        menu_herram.add_command(label="Cargar Pedidos Vetes", command=self._abrir_vetes, accelerator="Ctrl+T")
        menu_herram.add_command(label="Pedido VERDES", command=self._abrir_verdes, accelerator="Ctrl+Shift+V")
        menu_herram.add_command(label="Completar Datos Vetes", command=self._abrir_completar_vetes, accelerator="Ctrl+D")
        menu_herram.add_command(label="Consulta de Pedidos", command=self._abrir_consulta_pedidos, accelerator="Ctrl+Q")
        menu_herram.add_separator()
        menu_herram.add_command(label="Gestión de Facturación", command=self._abrir_facturacion, accelerator="Ctrl+F")
        menu_herram.add_command(label="Sincronizar con BA", command=self._sincronizar_ba)
        menu_herram.add_separator()
        menu_herram.add_command(label="Carga de Stock Físico", command=self._abrir_carga_stock)
        menu_herram.add_command(label="Renombrador de Escaneos", command=self._abrir_renombrador)
        menu_herram.add_command(label="Sincronizador de Excel", command=self._abrir_sincronizador)
        menu_herram.add_separator()
        menu_herram.add_command(label="Base de Datos - Ver datos", command=self._abrir_visor_bd, accelerator="Ctrl+W")
        menu_herram.add_command(label="Base de Datos - Migrar desde Excel", command=self._migrar_bd)
        menu_herram.add_command(label="Base de Datos - Migrar Excel completo", command=self._migrar_bd_completo)
        menu_herram.add_command(label="Base de Datos - Estadísticas", command=self._estadisticas_bd)
        menu_herram.add_separator()
        menu_herram.add_command(label="Deshacer última acción", command=self._deshacer, accelerator="Ctrl+Z")
        
        menu_ayuda = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="Ayuda", menu=menu_ayuda)
        menu_ayuda.add_command(label="Acerca de", command=self._acerca_de)
    
    def _crear_widgets(self):
        # ═══ PANEL DE STOCK (parte superior) ═══
        self.frame_stock = tk.Frame(self.root, bg="#f0f0f0", pady=8)
        self.frame_stock.pack(fill="x", padx=10, pady=(5, 10))
        
        # Stock GV
        frame_gv = tk.Frame(self.frame_stock, bg="#f0f0f0")
        frame_gv.pack(side="left", expand=True)
        tk.Label(frame_gv, text="Stock GV:", font=("Arial", 10, "bold"), bg="#f0f0f0").pack(side="left", padx=(0, 5))
        self.label_stock_gv = tk.Label(frame_gv, text="Cargando...", font=("Arial", 12, "bold"), bg="#f0f0f0", fg="#333")
        self.label_stock_gv.pack(side="left")
        
        # Separador
        tk.Label(self.frame_stock, text="|", font=("Arial", 12), bg="#f0f0f0", fg="#999").pack(side="left", padx=20)
        
        # Stock BA
        frame_ba = tk.Frame(self.frame_stock, bg="#f0f0f0")
        frame_ba.pack(side="left", expand=True)
        tk.Label(frame_ba, text="Stock BA:", font=("Arial", 10, "bold"), bg="#f0f0f0").pack(side="left", padx=(0, 5))
        self.label_stock_ba = tk.Label(frame_ba, text="Cargando...", font=("Arial", 12, "bold"), bg="#f0f0f0", fg="#333")
        self.label_stock_ba.pack(side="left")
        
        # Botón actualizar
        btn_refresh = tk.Button(self.frame_stock, text="Actualizar", font=("Arial", 9), bg="#e0e0e0",
                                relief="raised", cursor="hand2", command=self._actualizar_stock, padx=8)
        btn_refresh.pack(side="right", padx=10)

        # ── Segunda fila: alertas debajo del stock ────────────────────────────
        frame_alertas = tk.Frame(self.root, bg="#f0f0f0", pady=3)
        frame_alertas.pack(fill="x", padx=10, pady=(0, 4))

        # Widget de alerta de pedidos web (izquierda)
        self.widget_pedidos = WidgetAlertaPedidos(
            frame_alertas,
            comando_ver=self._ver_pedidos_web,
            monitor=self.monitor
        )
        self.widget_pedidos.pack(side="left", padx=10)

        # Indicador de pedidos pendientes de escribir al Excel (junto al widget)
        self.label_pendientes = tk.Label(
            frame_alertas, text="", font=("Arial", 9, "bold"),
            bg="#f0f0f0", fg="#cc6600", cursor="hand2"
        )
        self.label_pendientes.pack(side="left", padx=15)
        self.label_pendientes.bind("<Button-1>", lambda e: self._aplicar_pendientes())

        # Cargar stock inicial
        self._actualizar_stock()

        
        # ═══ RESTO DEL FORMULARIO ═══
        crear_label(self.root, "Registro de Pedidos de Caravanas", fuente=FUENTES["titulo"]).pack(pady=10)
        
        # Sucursal
        crear_label(self.root, "Sucursal:").pack(pady=5)
        self.sucursal_var = tk.StringVar(value=obtener_config("sucursal_default", ""))
        crear_combobox(self.root, ["GV", "BA"], self.sucursal_var).pack()

        # RENSPA — primer campo
        crear_label(self.root, "RENSPA (ej: 01.006.0.01022/00):").pack(pady=5)
        from entry_renspa import EntryRENSPAConValidacion
        self.renspa_entry = EntryRENSPAConValidacion(self.root, self._on_renspa_seleccionado, width=50)
        self.renspa_entry.pack()

        # Cliente
        crear_label(self.root, "Cliente:").pack(pady=5)
        self.cliente_entry = EntryConAutocompletado(self.root, obtener_sugerencias_cliente, width=50, font=FUENTES["pequeña"])
        self.cliente_entry.pack()

        # Razón Social
        crear_label(self.root, "Razón Social:").pack(pady=5)
        self.razon_social_entry = crear_entry(self.root)
        self.razon_social_entry.pack()

        # CUIT
        crear_label(self.root, "CUIT (ej: 20-12345678-9):").pack(pady=5)
        self.cuit_entry = EntryConValidacion(self.root, validate_cuit, width=50) if obtener_config("validacion_tiempo_real", True) else crear_entry(self.root)
        self.cuit_entry.pack()

        # Establecimiento
        crear_label(self.root, "Establecimiento:").pack(pady=5)
        self.establecimiento_entry = crear_entry(self.root)
        self.establecimiento_entry.pack()

        # Cantidad
        crear_label(self.root, "Cantidad total de caravanas:").pack(pady=5)
        self.cantidad_entry = crear_entry(self.root)
        self.cantidad_entry.pack()

        # Observaciones
        crear_label(self.root, "Observaciones (opcional):").pack(pady=5)
        self.observaciones_entry = crear_entry(self.root, ancho=50)
        self.observaciones_entry.pack()

        # ── Campos opcionales: CUIG y CV ──────────────────────────────────────
        self._campos_opcionales_visibles = tk.BooleanVar(value=False)
        self._frame_toggle = tk.Frame(self.root, bg="#f0f0f0")
        self._frame_toggle.pack(pady=(8, 0))
        self._btn_toggle_opcionales = tk.Button(
            self._frame_toggle, text="▶  CUIG / CV  (opcional)",
            font=("Arial", 9), bg="#e8e8e8", relief="flat",
            cursor="hand2", command=self._toggle_campos_opcionales
        )
        self._btn_toggle_opcionales.pack()

        self._frame_opcionales = tk.Frame(self.root, bg="#f0f0f0")
        # Arranca oculto

        crear_label(self._frame_opcionales, "CUIG (5 caracteres):").pack(pady=5)
        self.cuig_entry = EntryConValidacion(self._frame_opcionales, validate_cuig, width=50) if obtener_config("validacion_tiempo_real", True) else crear_entry(self._frame_opcionales)
        self.cuig_entry.pack()
        self.cuig_entry.bind("<FocusOut>", self._autocompletar_cuig)
        self.cuig_entry.bind("<Return>", self._autocompletar_cuig)

        crear_label(self._frame_opcionales, "CV (3 dígitos):").pack(pady=5)
        self.cv_entry = EntryConValidacion(self._frame_opcionales, validate_cv, width=50) if obtener_config("validacion_tiempo_real", True) else crear_entry(self._frame_opcionales)
        self.cv_entry.pack()
        # ──────────────────────────────────────────────────────────────────────

        # Enter en cualquier campo registra el pedido
        for widget in [self.renspa_entry, self.cliente_entry, self.razon_social_entry,
                       self.cuit_entry, self.establecimiento_entry,
                       self.cantidad_entry, self.observaciones_entry]:
            try:
                widget.bind("<Return>", lambda e: self._registrar())
            except Exception:
                pass

        # Botones — tamaño adaptado a la resolución
        import config as _cfg
        _bw = max(14, round(22 * _cfg.ESCALA))  # ancho escalado
        _bh = max(1,  round(2  * _cfg.ESCALA))  # alto escalado
        _px = max(8,  round(20 * _cfg.ESCALA))  # padding escalado

        frame1 = tk.Frame(self.root)
        frame1.pack(pady=max(8, round(20 * _cfg.ESCALA)))
        self.btn_registrar = crear_boton(frame1, "Registrar Pedido", self._registrar, "verde", _bw, _bh, FUENTES["boton_grande"])
        self.btn_registrar.pack(side="left", padx=_px)
        crear_boton(frame1, "Limpiar Campos",   self._limpiar,   "gris",  _bw, _bh, FUENTES["boton_grande"]).pack(side="left", padx=_px)

        frame2 = tk.Frame(self.root)
        frame2.pack(pady=(0, max(4, round(10 * _cfg.ESCALA))))
        crear_boton(frame2, "Pedido Vetes",        self._abrir_vetes,   "azul",    _bw, _bh, FUENTES["boton_grande"]).pack(side="left", padx=_px)
        crear_boton(frame2, "Borrar Último Pedido", self._borrar_ultimo, "rojo",    _bw, _bh, FUENTES["boton_grande"]).pack(side="left", padx=_px)

        frame3 = tk.Frame(self.root)
        frame3.pack(pady=(0, max(10, round(25 * _cfg.ESCALA))))
        crear_boton(frame3, "Pedido VERDES",       self._abrir_verdes,  "verde",   _bw, _bh, FUENTES["boton_grande"]).pack(side="left", padx=_px)
    
    def _toggle_campos_opcionales(self):
        """Muestra u oculta el bloque de CUIG y CV."""
        if self._campos_opcionales_visibles.get():
            self._frame_opcionales.pack_forget()
            self._campos_opcionales_visibles.set(False)
            self._btn_toggle_opcionales.config(text="▶  CUIG / CV  (opcional)")
        else:
            self._frame_opcionales.pack(after=self._frame_toggle)
            self._campos_opcionales_visibles.set(True)
            self._btn_toggle_opcionales.config(text="▼  CUIG / CV  (opcional)")

    def _configurar_atajos(self):
        # Nota: <Control-V> (VERDES) excluido del dict y registrado por separado
        # para cubrir todas las variantes que tkinter puede generar en el .exe.
        atajos = {
            '<Control-s>': self._registrar, '<Control-l>': self._limpiar, '<Control-t>': self._abrir_vetes, '<Control-d>': self._abrir_completar_vetes,
            '<Control-q>': self._abrir_consulta_pedidos, '<Control-b>': self._abrir_busqueda, '<Control-r>': self._abrir_reportes, '<Control-g>': self._abrir_gestor_cuig,
            '<Control-f>': self._abrir_facturacion, '<Control-p>': self._abrir_gestor_renspa, '<Control-z>': self._deshacer, '<Control-w>': self._abrir_visor_bd
        }
        for k, v in atajos.items():
            self.root.bind(k, lambda e, f=v: f())
            # Bind también con mayúscula (Control-S, Control-L, etc.)
            k_mayus = k.replace('-s>', '-S>').replace('-l>', '-L>').replace('-t>', '-T>').replace('-d>', '-D>').replace('-q>', '-Q>').replace('-b>', '-B>').replace('-r>', '-R>').replace('-g>', '-G>').replace('-f>', '-F>').replace('-p>', '-P>').replace('-z>', '-Z>').replace('-w>', '-W>')
            self.root.bind(k_mayus, lambda e, f=v: f())

        # Ctrl+Shift+V → Pedido VERDES
        # Se registran las tres variantes que tkinter puede reportar según el .exe
        # y la plataforma: <Control-V>, <Control-Shift-v>, <Control-Shift-V>
        for _seq in ('<Control-Shift-v>', '<Control-Shift-V>'):
            self.root.bind(_seq, lambda e: self._abrir_verdes())
    
    def _autocompletar_cuig(self, event=None):
        cuig = self.cuig_entry.get().strip().upper()
        if len(cuig) != 5:
            return
        if existe_cuig(cuig):
            datos = obtener_cuig(cuig)
            self._llenar_campos(datos)
            self.cantidad_entry.focus_set()
        elif confirmar("CUIG no registrado", f"'{cuig}' no está en el maestro.\n\n¿Incorporarlo?"):
            datos_init = {
                'cliente': self.cliente_entry.get(), 'razon_social': self.razon_social_entry.get(),
                'establecimiento': self.establecimiento_entry.get(), 'cuit': self.cuit_entry.get(),
                'renspa': self.renspa_entry.get(), 'cv': self.cv_entry.get()
            }
            ventana = VentanaIncorporarCUIG(self.root, cuig, datos_init)
            if ventana.esperar():
                self._llenar_campos(ventana.resultado)
                self.cantidad_entry.focus_set()
    
    def _llenar_campos(self, datos):
        for entry, key in [(self.cliente_entry, 'cliente'), (self.razon_social_entry, 'razon_social'), (self.establecimiento_entry, 'establecimiento'), (self.cuit_entry, 'cuit'), (self.renspa_entry, 'renspa'), (self.cv_entry, 'cv')]:
            entry.delete(0, tk.END)
            entry.insert(0, datos.get(key, ''))
    
    def _on_renspa_seleccionado(self, renspa, datos):
        """Se ejecuta cuando se selecciona un RENSPA del autocompletado"""
        if datos:
            # Autocompletar los demás campos con los datos del RENSPA
            self.cliente_entry.delete(0, tk.END)
            self.cliente_entry.insert(0, datos.get('cliente', ''))
            
            self.razon_social_entry.delete(0, tk.END)
            self.razon_social_entry.insert(0, datos.get('razon_social', ''))
            
            self.cuit_entry.delete(0, tk.END)
            self.cuit_entry.insert(0, datos.get('cuit', ''))
            
            self.establecimiento_entry.delete(0, tk.END)
            self.establecimiento_entry.insert(0, datos.get('establecimiento', ''))
            
            self.cuig_entry.delete(0, tk.END)
            self.cuig_entry.insert(0, datos.get('cuig', ''))
            
            self.cv_entry.delete(0, tk.END)
            self.cv_entry.insert(0, datos.get('cv', ''))
            
            # Mover foco a cantidad
            self.cantidad_entry.focus_set()
    
    def _limpiar(self):
        for entry in [self.cliente_entry, self.razon_social_entry, self.cuit_entry, self.establecimiento_entry, self.cuig_entry, self.cv_entry, self.renspa_entry, self.cantidad_entry, self.observaciones_entry]:
            entry.delete(0, tk.END)
            if hasattr(entry, 'configure'):
                entry.configure(bg=VALIDACION_COLORES["neutral"])
    
    def _registrar(self):
        # Evitar doble disparo (Enter + click simultáneo)
        if hasattr(self, 'btn_registrar'):
            if str(self.btn_registrar['state']) == 'disabled':
                return
            self.btn_registrar.config(state='disabled')
        datos = {
            'sucursal': self.sucursal_var.get(), 'cliente': self.cliente_entry.get(),
            'razon_social': self.razon_social_entry.get(), 'cuit': self.cuit_entry.get(),
            'establecimiento': self.establecimiento_entry.get(), 'cuig': self.cuig_entry.get(),
            'cv': self.cv_entry.get(), 'renspa': self.renspa_entry.get(), 'cantidad': self.cantidad_entry.get(),
            'observaciones': self.observaciones_entry.get()
        }
        
        valido, errores = validar_pedido_completo(datos)
        if not valido:
            if hasattr(self, 'btn_registrar'):
                self.btn_registrar.config(state='normal')
            mostrar_error("\n".join(errores))
            return
        
        if obtener_config("confirmar_antes_guardar", True):
            if not confirmar("Confirmar", f"¿Registrar pedido?\n\nSucursal: {datos['sucursal']}\nCliente: {datos['cliente']}\nCUIG: {datos['cuig']}\nCantidad: {datos['cantidad']}"):
                if hasattr(self, 'btn_registrar'):
                    self.btn_registrar.config(state='normal')
                return
        
        dialogo = DialogoProcesando(self.root, "Registrando...")
        try:
            exito, msg, info = self.pedido_manager.registrar_pedido(datos)
            dialogo.cerrar()
            if exito:
                agregar_cliente_historial(datos['cliente'])
                if obtener_config("mostrar_notificaciones", True):
                    mostrar_notificacion("Pedido registrado", f"{datos['cantidad']} caravanas")
                mostrar_info("Exito", f"Pedido registrado en {info['sucursal']}!\n\nResumen fila {info['fila_resumen']}\nDetalle desde fila {info['fila_detalle_inicio']} ({info['num_bolsas']} bolsas)", self.root)
                self._limpiar()
                self._actualizar_stock()
            else:
                mostrar_error(msg, self.root)
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error: {e}", self.root)
        finally:
            if hasattr(self, 'btn_registrar'):
                self.btn_registrar.config(state='normal')
    
    def _abrir_vetes(self):
        VentanaVetes(self.root, self._actualizar_stock)

    def _abrir_verdes(self):
        VentanaVerdes(self.root, self._actualizar_stock)
    
    def _borrar_ultimo(self):
        sucursal = self.sucursal_var.get()
        if not sucursal:
            mostrar_error("Seleccione sucursal")
            return
        exito, msg, info = self.pedido_manager.borrar_ultimo_pedido(sucursal)
        if not exito:
            mostrar_info("Sin datos", msg)
            return
        if confirmar("Confirmar", f"Último pedido:\n\nFecha: {info['fecha']}\nCliente: {info['cliente']}\nCUIG: {info['cuig']}\nCantidad: {info['cantidad']}\n\n¿Borrar?"):
            exito, msg, filas = self.pedido_manager.confirmar_borrar_ultimo_pedido(sucursal)
            if exito:
                mostrar_info("Borrado", f"Se limpiaron {filas} filas")
                self._actualizar_stock()  # Actualizar indicadores de stock
            else:
                mostrar_error(msg)
    
    def _abrir_busqueda(self):
        VentanaBusqueda(self.root)
    
    def _abrir_reportes(self):
        VentanaReportes(self.root)

    def _abrir_visor_bd(self):
        from visor_excel import VentanaVisorExcel
        VentanaVisorExcel(self.root)

    def _migrar_bd_completo(self):
        """Migra el Excel completo a SQLite: bolsas + pedidos de todas las hojas."""
        import database as db
        try:
            import config
            ruta = config.get_ruta_excel()
        except Exception:
            mostrar_error("No se encontro la ruta del archivo Excel.\nConfigurala en Configuracion.")
            return

        if not confirmar(
            "Migracion completa",
            f"Esto va a importar TODAS las hojas del Excel a la base de datos:\n"
            f"  Hojas GV y BA (bolsas fisicas)\n"
            f"  Datos GV, Datos BA (pedidos normales)\n"
            f"  Vetes GV, Vetes BA (pedidos Vetes)\n\n"
            f"Los datos existentes en la BD seran reemplazados.\n\n"
            f"El archivo Excel debe estar CERRADO.\n\n"
            f"Continuar?"
        ):
            return

        ventana_prog = tk.Toplevel(self.root)
        ventana_prog.title("Migrando...")
        ventana_prog.geometry("420x130")
        ventana_prog.grab_set()
        ventana_prog.resizable(False, False)
        label_msg = tk.Label(ventana_prog, text="Iniciando migracion...", font=("Arial", 10), pady=10)
        label_msg.pack()
        barra = ttk.Progressbar(ventana_prog, length=380, mode="determinate", maximum=100)
        barra.pack(padx=20, pady=5)
        label_pct = tk.Label(ventana_prog, text="0%", font=("Arial", 9), fg="#555")
        label_pct.pack()

        def actualizar_prog(msg, pct):
            label_msg.config(text=msg)
            barra["value"] = pct
            label_pct.config(text=f"{pct}%")
            ventana_prog.update_idletasks()

        def ejecutar():
            ok, resultado = db.migrar_excel_completo(ruta, actualizar_prog)
            ventana_prog.destroy()
            if ok:
                r = resultado
                mostrar_info(
                    "Migracion completada",
                    f"Exitosa:\n\n"
                    f"  Bolsas GV:  {r.get('bolsas_gv', 0)}\n"
                    f"  Bolsas BA:  {r.get('bolsas_ba', 0)}\n"
                    f"  Pedidos GV: {r.get('gv', 0)}\n"
                    f"  Pedidos BA: {r.get('ba', 0)}\n"
                    f"  Vetes GV:   {r.get('vetes_gv', 0)}\n"
                    f"  Vetes BA:   {r.get('vetes_ba', 0)}"
                )
            else:
                mostrar_error(f"Error en la migracion:\n{resultado}")

        self.root.after(100, ejecutar)

    def _abrir_gestor_cuig(self):
        VentanaGestorCUIG(self.root)
    
    def _abrir_gestor_renspa(self):
        from ventana_gestor_renspa import VentanaGestorRENSPA
        VentanaGestorRENSPA(self.root)
    
    def _abrir_facturacion(self):
        VentanaGestionFacturacion(self.root)
    
    def _abrir_completar_vetes(self):
        VentanaCompletarDatosVetes(self.root)
    
    def _abrir_consulta_pedidos(self):
        VentanaConsultaPedidos(self.root)
    
    def _abrir_config(self):
        VentanaConfiguracion(self.root)
    
    def _abrir_carga_stock(self):
        """Abre la ventana de carga de stock físico"""
        try:
            from ventana_carga_stock import abrir_ventana_carga_stock
            import config
            abrir_ventana_carga_stock(self.root, config.EXCEL_FILE)
        except ImportError as e:
            mostrar_error(f"No se pudo cargar el módulo de carga de stock:\n{e}")
    
    def _abrir_renombrador(self):
        """Abre la ventana renombrador de escaneos"""
        try:
            from ventana_renombrador import abrir_ventana_renombrador
            abrir_ventana_renombrador(self.root)
        except ImportError as e:
            mostrar_error(f"No se pudo cargar el módulo renombrador:\n{e}")
    
    def _abrir_sincronizador(self):
        """Abre la ventana sincronizador de Excel"""
        try:
            from ventana_sincronizador import abrir_ventana_sincronizador
            abrir_ventana_sincronizador(self.root)
        except ImportError as e:
            mostrar_error(f"No se pudo cargar el módulo sincronizador:\n{e}")
    
    def _sincronizar_ba(self):
        """Sincroniza los datos de BA con el archivo COPIA"""
        if not confirmar("Sincronizar con BA", 
                        "¿Sincronizar datos de BA al archivo COPIA?\n\n"
                        "Esto copiará:\n"
                        "• Hoja BA (columnas cliente, razón social, etc.)\n"
                        "• Hoja Datos BA\n"
                        "• Hoja Vetes BA (completa)\n\n"
                        "El archivo COPIA será sobrescrito."):
            return
        
        dialogo = DialogoProcesando(self.root, "Sincronizando...")
        try:
            exito, mensaje = sincronizar_ba_con_copia()
            dialogo.cerrar()
            
            if exito:
                mostrar_info("Sincronización Completada", mensaje)
            else:
                mostrar_error(mensaje)
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error durante la sincronización:\n{e}")
    
    def _migrar_bd(self):
        """Migra los datos del Excel a la base de datos"""
        try:
            import database as db
        except ImportError:
            mostrar_error("El módulo de base de datos no está disponible.\nAsegúrese de tener el archivo database.py")
            return
        
        if not confirmar("Migrar a Base de Datos", 
                        "¿Migrar todos los datos del Excel a la base de datos?\n\n"
                        "Esto importará:\n"
                        "• Pedidos de GV y BA\n"
                        "• Pedidos Vetes\n"
                        "• Maestro CUIG\n\n"
                        "Los datos existentes en la BD NO se borrarán,\n"
                        "solo se agregarán los nuevos."):
            return
        
        import config
        
        dialogo = DialogoProcesando(self.root, "Migrando datos...")
        try:
            # Migrar maestro CUIG
            ruta_json = os.path.join(os.path.dirname(os.path.abspath(__file__)), "maestro_cuig.json")
            if os.path.exists(ruta_json):
                exito_cuig, resultado_cuig = db.migrar_maestro_cuig(ruta_json)
            else:
                exito_cuig, resultado_cuig = False, "No se encontró maestro_cuig.json"
            
            # Migrar desde Excel
            exito_excel, resultado_excel = db.migrar_desde_excel(config.EXCEL_FILE)
            
            dialogo.cerrar()
            
            if exito_excel:
                mensaje = f"Migración completada:\n\n"
                if exito_cuig:
                    mensaje += f"• Maestro CUIG: {resultado_cuig} clientes\n"
                mensaje += f"• Pedidos GV: {resultado_excel['gv']}\n"
                mensaje += f"• Pedidos BA: {resultado_excel['ba']}\n"
                mensaje += f"• Vetes GV: {resultado_excel['vetes_gv']}\n"
                mensaje += f"• Vetes BA: {resultado_excel['vetes_ba']}\n"
                mensaje += f"\nTotal: {resultado_excel['total']} registros"
                mostrar_info("Migración Exitosa", mensaje)
            else:
                mostrar_error(f"Error en migración:\n{resultado_excel}")
                
        except Exception as e:
            dialogo.cerrar()
            mostrar_error(f"Error durante la migración:\n{e}")
    
    def _estadisticas_bd(self):
        """Muestra estadísticas de la base de datos"""
        try:
            import database as db
        except ImportError:
            mostrar_error("El módulo de base de datos no está disponible.\nAsegúrese de tener el archivo database.py")
            return
        
        try:
            # Obtener estadísticas
            stats = db.obtener_estadisticas()
            stock_gv = db.obtener_stock_total("GV")
            stock_ba = db.obtener_stock_total("BA")
            
            # Construir mensaje
            mensaje = "═══ ESTADÍSTICAS DE BASE DE DATOS ═══\n\n"
            
            mensaje += f"📊 PEDIDOS TOTALES: {stats['total_pedidos']}\n"
            mensaje += f"📦 CARAVANAS TOTALES: {stats['total_caravanas']:,}\n\n".replace(",", ".")
            
            mensaje += "Por estado:\n"
            for estado, cantidad in stats['por_estado'].items():
                mensaje += f"  • {estado}: {cantidad}\n"
            
            mensaje += "\nPor tipo:\n"
            for tipo, datos in stats['por_tipo'].items():
                mensaje += f"  • {tipo.upper()}: {datos['pedidos']} pedidos ({datos['caravanas']:,} caravanas)\n".replace(",", ".")
            
            mensaje += f"\n═══ STOCK (según BD) ═══\n"
            mensaje += f"GV: {stock_gv['disponible']:,} disponibles\n".replace(",", ".")
            mensaje += f"    ({stock_gv['comprado']:,} compradas - {stock_gv['asignado']:,} asignadas)\n".replace(",", ".")
            mensaje += f"BA: {stock_ba['disponible']:,} disponibles\n".replace(",", ".")
            mensaje += f"    ({stock_ba['comprado']:,} compradas - {stock_ba['asignado']:,} asignadas)\n".replace(",", ".")
            
            if stats['top_clientes']:
                mensaje += "\n═══ TOP 5 CLIENTES ═══\n"
                for i, cliente in enumerate(stats['top_clientes'][:5], 1):
                    mensaje += f"{i}. {cliente['cliente']}: {cliente['caravanas']:,} caravanas\n".replace(",", ".")
            
            mostrar_info("Estadísticas", mensaje)
            
        except Exception as e:
            mostrar_error(f"Error al obtener estadísticas:\n{e}")
    
    def _deshacer(self):
        if confirmar("Deshacer", "¿Restaurar al estado anterior?"):
            exito, msg = restaurar_ultimo_backup()
            mostrar_info("Resultado", msg) if exito else mostrar_error(msg)
    
    def _acerca_de(self):
        mostrar_info("Acerca de", "Asignador de Caravanas v2.0\n\nFuncionalidades:\n• Registro de pedidos\n• Pedidos Vetes\n• Búsqueda\n• Reportes\n• Gestor CUIG\n• Backup automático\n• Validación en tiempo real\n• Autocompletado\n• Control de stock")
    
    def _actualizar_stock(self):
        """Actualiza los indicadores de stock de ambas sucursales"""
        UMBRAL_ALERTA = 3000  # Stock mínimo antes de alerta
        
        # Stock GV
        stock_gv, _, _ = obtener_stock_sucursal("GV")
        if stock_gv is not None:
            self.label_stock_gv.config(text=f"{stock_gv:,} caravanas".replace(",", "."))
            if stock_gv < UMBRAL_ALERTA:
                self.label_stock_gv.config(fg="#cc0000", bg="#ffcccc")  # Rojo
            else:
                self.label_stock_gv.config(fg="#006600", bg="#f0f0f0")  # Verde
        else:
            self.label_stock_gv.config(text="Error", fg="#cc0000")
        
        # Stock BA
        stock_ba, _, _ = obtener_stock_sucursal("BA")
        if stock_ba is not None:
            self.label_stock_ba.config(text=f"{stock_ba:,} caravanas".replace(",", "."))
            if stock_ba < UMBRAL_ALERTA:
                self.label_stock_ba.config(fg="#cc0000", bg="#ffcccc")  # Rojo
            else:
                self.label_stock_ba.config(fg="#006600", bg="#f0f0f0")  # Verde
        else:
            self.label_stock_ba.config(text="Error", fg="#cc0000")

        # Actualizar también el monitor de pedidos web (con delay para no interferir con Excel)
        if hasattr(self, 'widget_pedidos'):
            self.root.after(1500, self._actualizar_monitor_seguro)

        # Actualizar indicador de pendientes cada vez que se refresca el stock
        self._actualizar_pendientes_label()

    def _actualizar_pendientes_label(self):
        pass  # Cola de pendientes desactivada

    def _actualizar_monitor_seguro(self):
        """Actualiza el monitor de pedidos web de forma segura, sin bloquear la UI."""
        try:
            if hasattr(self, 'widget_pedidos') and self.widget_pedidos:
                self.widget_pedidos.forzar_actualizacion()
        except Exception:
            pass

    def _aplicar_pendientes(self):
        """Intenta escribir al Excel los pedidos que quedaron pendientes."""
        try:
            import database as db
            pendientes = db.obtener_excel_pendientes()
            if not pendientes:
                mostrar_info("Sin pendientes", "No hay pedidos pendientes de aplicar al Excel.", self.root)
                return

            n = len(pendientes)
            if not confirmar(
                "Aplicar pendientes",
                f"Hay {n} pedido{'s' if n > 1 else ''} guardado{'s' if n > 1 else ''} en la base de datos\n"
                f"que no pudieron escribirse al Excel.\n\n"
                f"Intentar escribirlos ahora?\n"
                f"(El archivo Excel debe estar cerrado)",
                self.root
            ):
                return

            escritos, errores, detalle = self.pedido_manager.aplicar_pendientes()

            msg = f"Resultado:\n  Aplicados correctamente: {escritos}\n  Con errores: {errores}"
            if errores > 0:
                errores_detalle = [d['error'] for d in detalle if d['resultado'] == 'ERROR']
                msg += f"\n\nError: {errores_detalle[0]}"

            if errores == 0:
                mostrar_info("Pendientes aplicados", msg, self.root)
            else:
                mostrar_error(msg, self.root)

            self._actualizar_pendientes_label()

        except Exception as e:
            mostrar_error(f"Error al aplicar pendientes: {e}", self.root)

    def _iniciar_monitor(self):
        """Inicia el monitor de pedidos web en segundo plano."""
        self.monitor = MonitorPedidos(
            callback_hay_pedidos=self._on_pedidos_nuevos,
            callback_sin_pedidos=self._on_sin_pedidos,
            callback_error=self._on_error_monitor
        )
        self.monitor.iniciar(self.root)
        # Marcar el thread interno del monitor como daemon: si el proceso
        # principal muere de forma abrupta (crash), el thread se termina
        # automáticamente en lugar de seguir corriendo en background.
        if hasattr(self.monitor, '_thread') and self.monitor._thread is not None:
            self.monitor._thread.daemon = True
        # Detener el monitor al cerrar la aplicación
        self.root.protocol("WM_DELETE_WINDOW", self._cerrar_app)

    def _on_pedidos_nuevos(self, n, pedidos):
        """Callback: hay pedidos nuevos en el Sheet."""
        self.widget_pedidos.mostrar_alerta(n, pedidos)

    def _on_sin_pedidos(self):
        """Callback: no hay pedidos pendientes."""
        self.widget_pedidos.mostrar_ok()

    def _on_error_monitor(self, msg):
        """Callback: error de conexión con el Sheet."""
        self.widget_pedidos.mostrar_error()
        logger.warning(f"Monitor - error de conexión: {msg}")

    def _ver_pedidos_web(self):
        """Abre una ventana con los pedidos pendientes del Sheet."""
        import webbrowser
        # Abre el Google Sheet directamente en el navegador
        url = f"https://docs.google.com/spreadsheets/d/1kGXVuDW9Jv5rY0ZhxrgNv1SsVo3CBwp0Id_G5Iq8OzA/edit"
        webbrowser.open(url)

    def _cerrar_app(self):
        """Cierra la aplicación deteniendo el monitor primero."""
        if hasattr(self, 'monitor'):
            self.monitor.detener()
        self.root.destroy()
    
    def ejecutar(self):
        self.root.mainloop()


def main():
    logger.info("Iniciando aplicación v2.0...")

    # ── Capturar excepciones no manejadas en hilos secundarios ────────────────
    import threading
    _threading_excepthook_original = getattr(threading, 'excepthook', None)
    def _hilo_excepthook(args):
        logger.critical(
            f"CRASH en hilo secundario '{args.thread.name if args.thread else '?'}':\n"
            f"  Tipo:  {args.exc_type.__name__}\n"
            f"  Error: {args.exc_value}\n"
            f"  Traceback:\n" +
            "".join(__import__('traceback').format_tb(args.exc_traceback))
        )
        if _threading_excepthook_original:
            _threading_excepthook_original(args)
    threading.excepthook = _hilo_excepthook

    # ── Capturar excepciones no manejadas en el hilo principal ────────────────
    import sys, traceback
    def _excepthook_global(tipo, valor, tb):
        logger.critical(
            f"CRASH en hilo principal:\n"
            f"  Tipo:  {tipo.__name__}\n"
            f"  Error: {valor}\n"
            f"  Traceback:\n" +
            "".join(traceback.format_tb(tb))
        )
        sys.__excepthook__(tipo, valor, tb)
    sys.excepthook = _excepthook_global

    try:
        app = AplicacionCaravanas()
        # Nota: report_callback_exception ya se registra dentro de
        # AplicacionCaravanas.__init__, inmediatamente al crear self.root.

        app.ejecutar()
    except Exception as e:
        logger.critical(f"Error fatal al iniciar: {e}\n" + traceback.format_exc())
        raise
    finally:
        logger.info("Aplicación cerrada")


if __name__ == "__main__":
    main()
