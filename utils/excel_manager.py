# ====================================================================
# GESTOR DE ARCHIVOS EXCEL
# Módulo para crear, leer y manipular archivos Excel
# ====================================================================

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from datetime import datetime
from pathlib import Path

# ====================================================================
# CONSTANTES
# ====================================================================

PARTIDAS_PRESUPUESTARIAS = [
    "Albañilería",
    "Fontanería",
    "Electricidad",
    "Carpintería",
    "Pintura",
    "Revestimientos",
    "Estructuras Metálicas",
    "Impermeabilización",
    "Instalación de Equipos",
    "Acabados Especiales",
    "Mantenimiento",
    "Otros"
]

COLUMNAS_EXCEL = [
    "Número Albarán",
    "Fecha",
    "Trabajador",
    "Partida",
    "Gastos",
    "Comentarios",
    "Imágenes",
    "Fecha Registro"
]

# ====================================================================
# FUNCIONES PRINCIPALES
# ====================================================================

def crear_excel_inicial(archivo_excel: str) -> bool:
    """
    Crea un archivo Excel inicial con estructura y estilos.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel a crear
    
    Returns:
        bool: True si se creó exitosamente, False en caso contrario
    """
    try:
        # Crear directorio si no existe
        Path(archivo_excel).parent.mkdir(parents=True, exist_ok=True)
        
        # Crear workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Seguimiento"
        
        # Escribir encabezados
        for col_num, encabezado in enumerate(COLUMNAS_EXCEL, 1):
            cell = ws.cell(row=1, column=col_num, value=encabezado)
            # Aplicar estilos al encabezado
            cell.font = Font(bold=True, color="FFFFFF", size=12)
            cell.fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            
            # Ajustar ancho de columnas
            ws.column_dimensions[cell.column_letter].width = 15
        
        # Hacer la fila de encabezado más alta
        ws.row_dimensions[1].height = 25
        
        # Guardar archivo
        wb.save(archivo_excel)
        return True
    
    except Exception as e:
        print(f"Error al crear Excel inicial: {str(e)}")
        return False

def agregar_registro(
    archivo_excel: str,
    numero_albaran: str,
    fecha: datetime,
    trabajador: str,
    partida: str,
    gasto: float,
    comentarios: str,
    imagenes: str = ""
) -> bool:
    """
    Agrega un nuevo registro al archivo Excel.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
        numero_albaran (str): Número único del albarán
        fecha (datetime): Fecha del albarán
        trabajador (str): Nombre del trabajador
        partida (str): Partida presupuestaria
        gasto (float): Cantidad del gasto en euros
        comentarios (str): Comentarios adicionales
        imagenes (str): Nombres de imágenes adjuntas (opcional)
    
    Returns:
        bool: True si se agregó exitosamente, False en caso contrario
    """
    try:
        # Crear Excel inicial si no existe
        if not Path(archivo_excel).exists():
            crear_excel_inicial(archivo_excel)
        
        # Leer datos existentes
        df = pd.read_excel(archivo_excel, sheet_name="Seguimiento")
        
        # Crear nuevo registro
        nuevo_registro = pd.DataFrame({
            "Número Albarán": [numero_albaran],
            "Fecha": [fecha],
            "Trabajador": [trabajador],
            "Partida": [partida],
            "Gastos": [gasto],
            "Comentarios": [comentarios],
            "Imágenes": [imagenes],
            "Fecha Registro": [datetime.now()]
        })
        
        # Concatenar con datos existentes
        df = pd.concat([df, nuevo_registro], ignore_index=True)
        
        # Escribir de vuelta a Excel
        with pd.ExcelWriter(archivo_excel, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Seguimiento", index=False)
        
        # Aplicar estilos
        _aplicar_estilos_excel(archivo_excel)
        
        return True
    
    except Exception as e:
        print(f"Error al agregar registro: {str(e)}")
        return False

def leer_datos_excel(archivo_excel: str) -> pd.DataFrame:
    """
    Lee todos los datos del archivo Excel.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
    
    Returns:
        pd.DataFrame: DataFrame con los datos del Excel
    """
    try:
        if not Path(archivo_excel).exists():
            return pd.DataFrame()
        
        df = pd.read_excel(archivo_excel, sheet_name="Seguimiento")
        # Convertir columna Fecha a datetime
        if "Fecha" in df.columns:
            df["Fecha"] = pd.to_datetime(df["Fecha"])
        return df
    
    except Exception as e:
        print(f"Error al leer Excel: {str(e)}")
        return pd.DataFrame()

def obtener_trabajadores(archivo_excel: str) -> list:
    """
    Obtiene lista única de trabajadores del archivo Excel.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
    
    Returns:
        list: Lista de nombres de trabajadores únicos
    """
    try:
        df = leer_datos_excel(archivo_excel)
        if df.empty or "Trabajador" not in df.columns:
            return []
        return sorted(df["Trabajador"].unique().tolist())
    
    except Exception as e:
        print(f"Error al obtener trabajadores: {str(e)}")
        return []

def obtener_partidas() -> list:
    """
    Obtiene lista de partidas presupuestarias disponibles.
    
    Returns:
        list: Lista de partidas presupuestarias
    """
    return PARTIDAS_PRESUPUESTARIAS

def obtener_suma_gastos(
    archivo_excel: str,
    filtro_trabajador: str = None,
    filtro_partida: str = None
) -> float:
    """
    Calcula la suma total de gastos con filtros opcionales.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
        filtro_trabajador (str): Filtrar por trabajador (opcional)
        filtro_partida (str): Filtrar por partida (opcional)
    
    Returns:
        float: Suma total de gastos
    """
    try:
        df = leer_datos_excel(archivo_excel)
        
        if df.empty:
            return 0.0
        
        # Aplicar filtros si se especifican
        if filtro_trabajador:
            df = df[df["Trabajador"] == filtro_trabajador]
        
        if filtro_partida:
            df = df[df["Partida"] == filtro_partida]
        
        # Asegurar que la columna Gastos es numérica
        df["Gastos"] = pd.to_numeric(df["Gastos"], errors="coerce")
        
        return float(df["Gastos"].sum())
    
    except Exception as e:
        print(f"Error al calcular suma: {str(e)}")
        return 0.0

def exportar_csv(archivo_excel: str, archivo_csv: str = None) -> str:
    """
    Exporta los datos a formato CSV.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
        archivo_csv (str): Ruta de salida CSV (opcional)
    
    Returns:
        str: Contenido CSV como string
    """
    try:
        df = leer_datos_excel(archivo_excel)
        
        if df.empty:
            return ""
        
        # Convertir a CSV
        csv_string = df.to_csv(index=False, encoding="utf-8-sig")
        
        # Guardar archivo si se especifica ruta
        if archivo_csv:
            df.to_csv(archivo_csv, index=False, encoding="utf-8-sig")
        
        return csv_string
    
    except Exception as e:
        print(f"Error al exportar CSV: {str(e)}")
        return ""

def _aplicar_estilos_excel(archivo_excel: str) -> bool:
    """
    Aplica estilos y formato al archivo Excel.
    
    Args:
        archivo_excel (str): Ruta del archivo Excel
    
    Returns:
        bool: True si se aplicó correctamente, False en caso contrario
    """
    try:
        from openpyxl import load_workbook
        
        # Cargar workbook
        wb = load_workbook(archivo_excel)
        ws = wb.active
        
        # Estilos
        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )
        
        # Aplicar estilos a cada fila
        for row_num, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                
                # Formatear celdas de gasto como moneda
                if cell.column == 5:  # Columna Gastos
                    cell.number_format = '€ #,##0.00'
                
                # Formatear fechas
                if cell.column in [2, 8]:  # Columnas Fecha
                    cell.number_format = 'dd/mm/yyyy'
        
        # Aplicar estilos al encabezado
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF", size=11)
            cell.fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        
        # Congelar la primera fila
        ws.freeze_panes = "A2"
        
        # Ajustar ancho de columnas automáticamente
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Guardar cambios
        wb.save(archivo_excel)
        return True
    
    except Exception as e:
        print(f"Error al aplicar estilos: {str(e)}")
        return False

# ====================================================================
# FIN DEL MÓDULO
# ====================================================================
