
"""

Dipomado en Ciencia de Datos para las Finanzas
Proyecto final

Análisis de registros contables
----------------------------------------------------------------

JEntry es un programa diseñado para que los equipos de auditoría externa 
puedan analizar automáticamente los asientos contables diarios mediante 
filtros predefinidos. Su objetivo es identificar transacciones inusuales o 
fraudulentas, procesar grandes volúmenes de datos y reducir el tiempo dedicado 
a estas pruebas por parte del equipo auditor.

En este contexto, es importante detallar que para nuestro rol no es posible
obtener la data más que mediante la solicitud a clientes.

El programa permite ejecutar los siguentes filtros:
    
- Filtro por días

Permite revisar transacciones registradas en fechas específicas o en días poco 
habituales (como fines de semana o feriados).

- Filtro por usuario

Identifica registros ingresados por usuarios específicos, útil para detectar 
patrones o comportamientos inusuales.

- Filtro por fuente (source)

Segmenta los registros según el origen del asiento contable (por ejemplo, 
sistemas o módulos contables).

- Filtro por montos mayores a un valor definido

Permite enfocar el análisis en transacciones de alto valor que podrían 
representar mayor riesgo.

Cumple con:
0) Formato numérico chileno para MONTO (miles "."; decimales ",").
1) Feriados/festivos dinámicos por año según `holidays` + fines de semana.
2) Resumen por USUARIO ("Preparadores"): N° REGISTRO únicos y totales Debe/Haber.
3) Resumen por FUENTE : NOMBRE FUENTE ("Tipo documentos").
4) Outliers por IQR usando MONTO_ABS por CUENTA.
5) Resumen por día de la semana desde FECHA REGISTRO ("Día semana").
6) Interfaz Tkinter: ventana Home (cargar Excel) → ventana de filtros con 4 
    botones. Cada botón muestra resultados en un cuadro (Treeview).

   
"""

#%% ---------------------------- Imports

# =============================================================================
# # Importar Librerias
# =============================================================================

from pathlib import Path              # Manejo de rutas multiplataforma
from typing import Iterable           # Tipado estático ligero (Iterable)
import numpy as np                    # Cálculo numérico y NaN
import pandas as pd                   # DataFrames
import tkinter as tk                  # GUI base
from tkinter import ttk, filedialog, messagebox  # ttk: widgets modernos; diálogos de archivo y mensajes
import holidays                       # Calendario de feriados por país/año
import os                             # Utilidades del sistema (existencia de archivos, icono)

# Carga opcional de Pillow para mostrar el .ico como imagen en la UI (no obligatorio)
try:
    from PIL import Image, ImageTk    # Mostrar logo redimensionado en la pantalla Home
    PIL_OK = True
except Exception:
    PIL_OK = False

#%%

# =============================================================================
# Funciones para dar formato (números formato latino y conversión)
# =============================================================================


def formato_chileno(x: float | int | None) -> str | float:
    
    #Formatea sin decimales; miles con punto y números negativos entre paréntesis
    
    if pd.isna(x):
        return np.nan
    try:
        n = float(x)
    except Exception:
        return np.nan
    is_neg = n < 0
    n_abs = abs(n)
    s = f"{int(round(n_abs)):,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"({s})" if is_neg else s


def to_numeric_ch(s: pd.Series) -> pd.Series:
    
    #Limpia y convierte el dato a número (soporta miles '.', decimal ',' y (negativos))
    
    if pd.api.types.is_numeric_dtype(s):  #Revisa si s es número y evita convertir si ya lo es
        return pd.to_numeric(s, errors="coerce")
    s = (
        s.astype(str)
         .str.strip()
         .str.replace(r"\s+", "", regex=True)            # quita espacios
         .str.replace(r"[^\d,\.\-()]", "", regex=True)   # quita símbolos
         .str.replace(r"^\((.*)\)$", r"-\1", regex=True) # (123) -> -123
         .str.replace(r"\.", "", regex=True)             # elimina miles '.'
         .str.replace(",", ".", regex=False)             # decimal ',' a '.'
    )
    return pd.to_numeric(s, errors="coerce")


#%%

# =============================================================================
# Feriados Chile 
# =============================================================================

def feriados_chile(years: Iterable[int]):
    """Entrega los feriados para los años presentes en la data."""
    years = sorted(set(int(y) for y in years))
    return holidays.CountryHoliday('CL', years=years)

#%%


# =============================================================================
# Carga y preparación del Diario (JE)
# =============================================================================

def cargar_y_preparar(path_xlsx: str | Path) -> pd.DataFrame:
   
    #Lee Excel, toma fechas y prepara MONTO/MONTO_ABS/MONTO_FMT
    try:
        JE = pd.read_excel(path_xlsx, engine="openpyxl")
    except Exception as e:
        raise RuntimeError("No se pudo leer el Excel. Verifica que el archivo exista") from e

    # Fechas clave a datetime
    for col in ("FECHA REGISTRO", "FECHA CONTAB", "FECHA DOC"):
        if col in JE.columns:
            JE[col] = pd.to_datetime(JE[col], errors="coerce")

    # Monto a float robusto + columnas auxiliares
    JE["MONTO"] = to_numeric_ch(JE.get("MONTO"))
    JE["MONTO_ABS"] = JE["MONTO"].abs()
    JE["MONTO_FMT"] = JE["MONTO"].apply(formato_chileno)
    return JE


def marcar_festivos(JE: pd.DataFrame) -> pd.DataFrame:
    
    #Marcar fin de semana (FDS) y feriado (FERIADO) según calendario
    JE["FDS"] = JE["FECHA REGISTRO"].dt.dayofweek >= 5
    years = JE["FECHA REGISTRO"].dropna().dt.year.unique().tolist()
    cal = feriados_chile(years)
    JE["FERIADO"] = JE["FECHA REGISTRO"].dt.date.isin(set(cal.keys()))
    return JE


def preparar_debe_haber(JE: pd.DataFrame) -> pd.DataFrame:
    
    # Crea columnas MONTO_DEBE/MONTO_HABER
    JE["DEBE/HABER"] = JE["DEBE/HABER"].astype(str).str.upper().str.strip()
    JE["MONTO_DEBE"] = JE["MONTO"].where(JE["DEBE/HABER"].eq("S"), 0.0)
    JE["MONTO_HABER"] = JE["MONTO"].where(JE["DEBE/HABER"].eq("H"), 0.0)
    return JE


def resumen_por_usuario(JE: pd.DataFrame) -> pd.DataFrame:
    
    #Agrupa por USUARIO: #registros (N° REGISTRO únicos) y totales Debe/Haber
    res = (
        JE.groupby("USUARIO", dropna=False)
          .agg(registros_unicos=("N° REGISTRO", "nunique"),
               total_debe=("MONTO_DEBE", "sum"),
               total_haber=("MONTO_HABER", "sum"))
          .sort_values(by="registros_unicos", ascending=False)
          .reset_index()
    )
    res["total_debe_fmt"] = res["total_debe"].apply(formato_chileno)
    res["total_haber_fmt"] = res["total_haber"].apply(formato_chileno)
    return res


def agregar_fuente_completa(JE: pd.DataFrame) -> pd.DataFrame:
    
    #Crea FUENTE_COMPLETA = 'FUENTE : NOMBRE FUENTE'
    JE["FUENTE_COMPLETA"] = (
        JE["FUENTE"].astype(str).str.strip() + " : " + JE["NOMBRE FUENTE"].astype(str).str.strip()
    )
    return JE


def resumen_por_fuente(JE: pd.DataFrame) -> pd.DataFrame:
    
    #Agrupa por FUENTE_COMPLETA (sin usuario): #registros y totales Debe/Haber
    res = (
        JE.groupby("FUENTE_COMPLETA", dropna=False)
          .agg(registros_unicos=("N° REGISTRO", "nunique"),
               total_debe=("MONTO_DEBE", "sum"),
               total_haber=("MONTO_HABER", "sum"))
          .sort_values(by="registros_unicos", ascending=False)
          .reset_index()
    )
    res["total_debe_fmt"] = res["total_debe"].apply(formato_chileno)
    res["total_haber_fmt"] = res["total_haber"].apply(formato_chileno)
    return res


def resumen_por_dia_semana(JE: pd.DataFrame) -> pd.DataFrame:
    
    #Agrupa por día de semana desde FECHA REGISTRO (Lunes..Domingo)
    JE2 = JE.dropna(subset=["FECHA REGISTRO"]).assign(
        DIA_NUM=lambda d: d["FECHA REGISTRO"].dt.dayofweek
    )
    mapping = {0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
               4: "Viernes", 5: "Sábado", 6: "Domingo"}
    JE2["DIA_SEMANA"] = JE2["DIA_NUM"].map(mapping)
    res = (
        JE2.groupby(["DIA_NUM", "DIA_SEMANA"], dropna=False)
           .agg(registros_unicos=("N° REGISTRO", "nunique"),
                total_debe=("MONTO_DEBE", "sum"),
                total_haber=("MONTO_HABER", "sum"))
           .reset_index()
           .sort_values(by="DIA_NUM")
    )
    res["total_debe_fmt"] = res["total_debe"].apply(formato_chileno)
    res["total_haber_fmt"] = res["total_haber"].apply(formato_chileno)
    return res


def detectar_montos_inusuales(JE: pd.DataFrame, por: str = "CUENTA") -> pd.DataFrame:
    
    #Calcula IQR por grupo (por CUENTA) he identifica el motivo de monto (monto_inusual)
    JE = JE.copy()
    q = JE.groupby(por)["MONTO_ABS"].quantile([0.25, 0.75]).unstack()
    q.columns = ["IQR_Q1", "IQR_Q3"]
    JE = JE.merge(q, left_on=por, right_index=True, how="left")
    JE["IQR_RANGO"] = JE["IQR_Q3"] - JE["IQR_Q1"]
    JE["monto_inusual"] = JE["MONTO_ABS"] > (JE["IQR_Q3"] + 1.5 * JE["IQR_RANGO"])
    return JE


def pipeline(path_xlsx: str | Path) -> dict[str, pd.DataFrame]:
    
    # Carga festivos - Debe/Haber - fuente - IQR - resúmenes
    JE = cargar_y_preparar(path_xlsx)
    JE = marcar_festivos(JE)
    JE = preparar_debe_haber(JE)
    JE = agregar_fuente_completa(JE)
    JE = detectar_montos_inusuales(JE, por="CUENTA")

    # Etiqueta y motivo de inusualidad (texto)
    JE["etiqueta"] = ((JE["FDS"]) | (JE["FERIADO"]) | (JE["monto_inusual"])).astype(int)

    def _motivo(row):
        motivos = []
        if bool(row.get("FERIADO", False)): motivos.append("Feriado")
        if bool(row.get("FDS", False)): motivos.append("Fin de semana")
        if bool(row.get("monto_inusual", False)): motivos.append("Monto inusual")
        return "; ".join(motivos) if motivos else np.nan

    JE["MOTIVO_INUSUAL"] = JE.apply(_motivo, axis=1)

    # Resúmenes (la GUI recalcula con filtro de sociedad)
    res_usuario = resumen_por_usuario(JE)
    res_fuente  = resumen_por_fuente(JE)
    res_dia     = resumen_por_dia_semana(JE)

    return {
        "JE_enriquecido": JE,
        "resumen_usuario": res_usuario,
        "resumen_por_fuente": res_fuente,
        "resumen_dia_semana": res_dia,
    }

#%%


# =============================================================================
# GUI (Home + Filtros) estilo personalizado
# =============================================================================


class AnalisisGUI:
    """Interfaz: Home (subir Excel) → filtros (sidebar) + tabla + exportaciones."""
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("JEntry – Análisis de Journal Entry")

        # Icono de la app (si existe)
        try:
            if os.path.exists("JEntry.ico"):
                self.root.iconbitmap("JEntry.ico")
        except Exception:
            pass

        # Estado GUI
        self.resultados: dict[str, pd.DataFrame] | None = None
        self.vista_actual: str | None = None   # "preparadores" | "tipo" | "inusuales" | "dia"
        self.sociedad_sel: str = "Todas"
        self.logo_img = None                   # referencia para evitar GC del logo

        # Estilos (tema clam)
        style = ttk.Style()
        try: style.theme_use("clam")
        except Exception: pass
        style.configure("Sidebar.TFrame", background="#F5F6FA")
        style.configure("Sidebar.TButton", background="#FFFFFF", foreground="#2B2B2B",
                        padding=10, relief="flat")
        style.map("Sidebar.TButton", background=[("active", "#EDEFF2")])
        style.configure("Header.TLabel", font=("Segoe UI", 12, "bold"))
        style.configure("Hint.TLabel", font=("Segoe UI", 9), foreground="#6B7280")
        style.configure("Author.TLabel", font=("Segoe UI", 8), foreground="#6B7280")

        # Ventana inicial
        frame = ttk.Frame(root, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)

        # Logo en Home (si librería Pillow esta disponible + archivo presente)
        if PIL_OK and os.path.exists("JEntry.ico"):
            try:
                img = Image.open("JEntry.ico").resize((128, 128), Image.LANCZOS)
                self.logo_img = ImageTk.PhotoImage(img)
                ttk.Label(frame, image=self.logo_img).pack(pady=(0, 10))
            except Exception:
                pass

        ttk.Label(frame, text="Carga el archivo Excel del Diario contable",
                  style="Header.TLabel").pack(pady=(0, 12))
        ttk.Button(frame, text="Seleccionar Excel…",
                   command=self.cargar_excel).pack()

        # Autor en Home (pie)
        ttk.Label(frame, text="Autor: Felipe Morales",
                  style="Author.TLabel").pack(side=tk.BOTTOM, pady=(16, 0))

    # Acciones de ventana

    def cargar_excel(self) -> None:
        """Abre cuadro de archivo, corre pipeline, abre ventana de filtros."""
        path = filedialog.askopenfilename(
            title="Selecciona el Excel del Diario",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not path:
            return
        try:
            self.resultados = pipeline(path)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo procesar el archivo.\n\n{e}")
            return
        self.abrir_ventana_resultados()

#%%
    # Ventana de resultados de filtros

    def abrir_ventana_resultados(self) -> None:
        """Crea ventana con sidebar de filtros, tabla y acciones."""
        if not self.resultados:
            return
        win = tk.Toplevel(self.root)
        win.title("Análisis – Filtros")
        try:
            if os.path.exists("JEntry.ico"):
                win.iconbitmap("JEntry.ico")
        except Exception:
            pass
        win.geometry("1200x720")

        # Layout
        main = ttk.Frame(win); main.pack(fill=tk.BOTH, expand=True)
        sidebar = ttk.Frame(main, style="Sidebar.TFrame", width=240); sidebar.pack(side=tk.LEFT, fill=tk.Y)
        content = ttk.Frame(main, padding=12); content.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Botones de filtro (vertical, blancos)
        ttk.Button(sidebar, text="Preparadores", style="Sidebar.TButton",
                   command=lambda: (setattr(self, "vista_actual", "preparadores"),
                                    self.mostrar_df(self._df_preparadores()))).pack(fill=tk.X, padx=14, pady=8)
        ttk.Button(sidebar, text="Tipo documentos", style="Sidebar.TButton",
                   command=lambda: (setattr(self, "vista_actual", "tipo"),
                                    self.mostrar_df(self._df_tipo_documentos()))).pack(fill=tk.X, padx=14, pady=8)
        ttk.Button(sidebar, text="Días inusuales", style="Sidebar.TButton",
                   command=lambda: (setattr(self, "vista_actual", "inusuales"),
                                    self.mostrar_df(self._df_dias_inusuales()))).pack(fill=tk.X, padx=14, pady=8)
        ttk.Button(sidebar, text="Día semana", style="Sidebar.TButton",
                   command=lambda: (setattr(self, "vista_actual", "dia"),
                                    self.mostrar_df(self._df_dia_semana()))).pack(fill=tk.X, padx=14, pady=8)

        # Barra superior derecha: sociedad + hint + exportar visible
        topbar = ttk.Frame(content); topbar.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(topbar, text="Sociedad:", padding=(0, 0, 6, 0)).pack(side=tk.LEFT)
        self.cmb_sociedad = ttk.Combobox(topbar, state="readonly", width=36); 
        self.cmb_sociedad.pack(side=tk.LEFT, padx=(0, 12))
        self.btn_export = ttk.Button(topbar, text="Exportar visible", command=self.exportar_visible); 
        self.btn_export.pack(side=tk.RIGHT, padx=(0, 12))
        ttk.Label(topbar, text="Hacer click en monto para generar reporte", style="Hint.TLabel").pack(side=tk.RIGHT)

        # Valores del combo Sociedad
        JE = self.resultados["JE_enriquecido"]
        sociedades = (JE["SOCIEDAD"].dropna().astype(str).unique().tolist() if "SOCIEDAD" in JE.columns else [])
        self.cmb_sociedad["values"] = ["Todas"] + sorted(sociedades)
        self.cmb_sociedad.set("Todas")
        self.cmb_sociedad.bind("<<ComboboxSelected>>", self._on_sociedad_changed)

        # Tabla + scrollbars
        table_frame = ttk.Frame(content); table_frame.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(table_frame, show="headings")
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew"); vsb.grid(row=0, column=1, sticky="ns"); hsb.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1); table_frame.columnconfigure(0, weight=1)

        # Click en totales para exportar detalle
        self.tree.bind("<ButtonRelease-1>", self.on_tree_click)

        # Vista por defecto y autor al pie de la ventana
        self.vista_actual = "preparadores"; self.df_actual: pd.DataFrame | None = None
        self.mostrar_df(self._df_preparadores())
        ttk.Label(win, text="Autor: Felipe Morales", style="Author.TLabel").pack(side=tk.BOTTOM, pady=(0, 6))

#%%
   
# =============================================================================
#  Filtros y helpers de GUI
# =============================================================================

    def _on_sociedad_changed(self, _evt=None):
        """Refresca la tabla al cambiar la sociedad."""
        self.sociedad_sel = self.cmb_sociedad.get()
        if self.vista_actual == "preparadores":
            self.mostrar_df(self._df_preparadores())
        elif self.vista_actual == "tipo":
            self.mostrar_df(self._df_tipo_documentos())
        elif self.vista_actual == "dia":
            self.mostrar_df(self._df_dia_semana())
        elif self.vista_actual == "inusuales":
            self.mostrar_df(self._df_dias_inusuales())

    def _filtrar_por_sociedad(self, JE: pd.DataFrame) -> pd.DataFrame:
        """Aplica filtro de sociedad si corresponde."""
        if self.sociedad_sel and self.sociedad_sel != "Todas" and "SOCIEDAD" in JE.columns:
            return JE[JE["SOCIEDAD"].astype(str) == str(self.sociedad_sel)]
        return JE

    # Dataframes por vista (siempre con filtro de sociedad aplicado)

    def _df_preparadores(self) -> pd.DataFrame:
        JE = self._filtrar_por_sociedad(self.resultados["JE_enriquecido"])
        df = resumen_por_usuario(JE)[["USUARIO", "registros_unicos", "total_debe_fmt", "total_haber_fmt"]].copy()
        df.rename(columns={"USUARIO": "Usuario", "registros_unicos": "# Registros",
                           "total_debe_fmt": "Total Debe", "total_haber_fmt": "Total Haber"}, inplace=True)
        return df

    def _df_tipo_documentos(self) -> pd.DataFrame:
        JE = self._filtrar_por_sociedad(self.resultados["JE_enriquecido"])
        if "FUENTE_COMPLETA" not in JE.columns:
            JE = agregar_fuente_completa(JE)
        df = resumen_por_fuente(JE)[["FUENTE_COMPLETA", "registros_unicos", "total_debe_fmt", "total_haber_fmt"]].copy()
        df.rename(columns={"FUENTE_COMPLETA": "Tipo documento", "registros_unicos": "# Registros",
                           "total_debe_fmt": "Total Debe", "total_haber_fmt": "Total Haber"}, inplace=True)
        return df

    def _df_dias_inusuales(self) -> pd.DataFrame:
        JE = self._filtrar_por_sociedad(self.resultados["JE_enriquecido"])
        sel = JE[(JE["FDS"]) | (JE["FERIADO"]) | (JE["monto_inusual"])]
        cols = ["N° REGISTRO", "FECHA REGISTRO", "USUARIO", "CUENTA", "DEBE/HABER",
                "MONTO_FMT", "FDS", "FERIADO", "monto_inusual", "MOTIVO_INUSUAL"]
        cols = [c for c in cols if c in sel.columns]
        return sel[cols].sort_values("FECHA REGISTRO")

    def _df_dia_semana(self) -> pd.DataFrame:
        JE = self._filtrar_por_sociedad(self.resultados["JE_enriquecido"])
        df = resumen_por_dia_semana(JE)[["DIA_SEMANA", "registros_unicos", "total_debe_fmt", "total_haber_fmt"]].copy()
        df.rename(columns={"DIA_SEMANA": "Día", "registros_unicos": "# Registros",
                           "total_debe_fmt": "Total Debe", "total_haber_fmt": "Total Haber"}, inplace=True)
        orden = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
        df["_orden"] = pd.Categorical(df["Día"], categories=orden, ordered=True)
        return df.sort_values("_orden").drop(columns=["_orden"]).reset_index(drop=True)

    # Dataframe en Treevie

    def mostrar_df(self, df: pd.DataFrame) -> None:
        
        #Pinta un DataFrame en el Treeview y guarda df_actual para exportar visible
        self.df_actual = df.copy()
        for rowid in self.tree.get_children():
            self.tree.delete(rowid)
        self.tree["columns"] = list(df.columns)
        for col in df.columns:
            self.tree.heading(col, text=str(col))
            max_len = df[col].astype(str).str.len().max()
            if pd.isna(max_len): max_len = 0
            self.tree.column(col, width=max(130, int(8 * max(max_len, len(str(col)) + 2))))
        for _, row in df.fillna("").iterrows():
            self.tree.insert("", tk.END, values=[str(v) for v in row.tolist()])

    # Función para hacer click en detalle y generar reporte

    def on_tree_click(self, event) -> None:
        """Si clic en 'Total Debe/Haber', exporta detalle de ese total a Excel."""
        if not self.resultados: return
        if self.tree.identify("region", event.x, event.y) != "cell": return

        # Columna clickeada
        col_id = self.tree.identify_column(event.x)       # "#1", "#2", ...
        try:
            col_idx = int(col_id.replace("#", "")) - 1
        except Exception:
            return
        columns = list(self.tree["columns"])
        if not (0 <= col_idx < len(columns)): return
        col_name = columns[col_idx]
        if col_name not in ("Total Debe", "Total Haber"): return

        # Fila clickeada
        row_id = self.tree.identify_row(event.y)
        if not row_id: return
        values = self.tree.item(row_id, "values")
        if not values: return

        # Genera detalle y exporta
        try:
            detalle = self._detalle_desde_click(col_name, columns, values)
        except ValueError as e:
            messagebox.showwarning("Sin datos", str(e)); return
        except Exception as e:
            messagebox.showerror("Error", f"No fue posible generar el detalle.\n\n{e}"); return
        if detalle.empty:
            messagebox.showinfo("Detalle vacío", "No hay registros asociados a ese total."); return

        sugerido = self._nombre_sugerido(col_name, columns, values)
        ruta = filedialog.asksaveasfilename(
            title="Guardar detalle en Excel",
            defaultextension=".xlsx",
            initialfile=sugerido,
            filetypes=[("Excel", "*.xlsx")]
        )
        if not ruta: return
        try:
            detalle.to_excel(ruta, index=False, engine="openpyxl")
            messagebox.showinfo("Exportado", f"Archivo guardado:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al guardar", f"No se pudo guardar el archivo.\n\n{e}")

    def _detalle_desde_click(self, col_name: str, columns: list[str], values: list[str]) -> pd.DataFrame:
        
        #Construye el detalle filtrado según la celda clickeada (vista y lado debe/haber)
        JE = self._filtrar_por_sociedad(self.resultados["JE_enriquecido"])
        side = "S" if col_name == "Total Debe" else "H"

        if self.vista_actual == "preparadores":
            usuario = values[columns.index("Usuario")]
            base = JE[JE["USUARIO"].astype(str) == str(usuario)]

        elif self.vista_actual == "tipo":
            tipo = values[columns.index("Tipo documento")]
            base = JE[JE["FUENTE_COMPLETA"].astype(str) == str(tipo)]

        elif self.vista_actual == "dia":
            dia = values[columns.index("Día")]
            map_dia = {"Lunes": 0, "Martes": 1, "Miércoles": 2, "Jueves": 3, "Viernes": 4, "Sábado": 5, "Domingo": 6}
            if dia not in map_dia:
                raise ValueError("Día inválido.")
            base = JE[JE["FECHA REGISTRO"].dt.dayofweek == map_dia[dia]]

        else:
            raise ValueError("Esta vista no soporta exportación por click en totales.")

        base = base[base["DEBE/HABER"] == side].copy()
        cols = [c for c in ["N° REGISTRO", "FECHA REGISTRO", "USUARIO", "SOCIEDAD", "FUENTE_COMPLETA",
                            "CUENTA", "DEBE/HABER", "MONTO", "MONTO_FMT",
                            "FDS", "FERIADO", "monto_inusual", "MOTIVO_INUSUAL"]
                if c in base.columns]
        if not cols: return base
        return base.sort_values(["FECHA REGISTRO", "N° REGISTRO"], na_position="last")[cols]

    def _nombre_sugerido(self, col_name: str, columns: list[str], values: list[str]) -> str:
        """Sugiere nombre de archivo para el detalle exportado."""
        lado = "Debe" if col_name == "Total Debe" else "Haber"
        base = "Detalle"
        suf_soc = f"_Soc_{self.sociedad_sel}" if self.sociedad_sel and self.sociedad_sel != "Todas" else ""
        if self.vista_actual == "preparadores":
            usuario = values[columns.index("Usuario")]
            return f"{base}_Usuario_{usuario}{suf_soc}_{lado}.xlsx".replace(" ", "_")
        if self.vista_actual == "tipo":
            tipo = values[columns.index("Tipo documento")]
            return f"{base}_Tipo_{tipo}{suf_soc}_{lado}.xlsx".replace(" ", "_")
        if self.vista_actual == "dia":
            dia = values[columns.index("Día")]
            return f"{base}_Dia_{dia}{suf_soc}_{lado}.xlsx".replace(" ", "_")
        return f"{base}{suf_soc}_{lado}.xlsx".replace(" ", "_")

    # Exportar tabla de filtros visibles

    def exportar_visible(self) -> None:
        """Guarda a Excel lo que se ve actualmente en la tabla (df_actual)."""
        if self.df_actual is None or self.df_actual.empty:
            messagebox.showinfo("Sin datos", "No hay datos visibles para exportar."); return
        ruta = filedialog.asksaveasfilename(
            title="Exportar tabla visible a Excel",
            defaultextension=".xlsx",
            initialfile="Tabla_visible.xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not ruta: return
        try:
            self.df_actual.to_excel(ruta, index=False, engine="openpyxl")
            messagebox.showinfo("Exportado", f"Archivo guardado:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar el archivo.\n\n{e}")

#%%


# =============================================================================
# Punto de entrada GUI
# =============================================================================


if __name__ == "__main__":
    root = tk.Tk()
    app = AnalisisGUI(root)
    root.mainloop()


#%%

# Insertar siguiente código en terminal para generar el archivo ejecutable   
#!pyinstaller --onefile --windowed --icon=JEntry.ico JEntry.py
