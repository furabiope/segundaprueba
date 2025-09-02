# base.py
import os
import json
import re
import pandas as pd
from abc import ABC, abstractmethod
from datetime import datetime, timedelta
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

class ProcesadorBase(ABC):
    """Clase base abstracta para todos los procesadores de archivos."""

    # Debe ser definido en las clases hijas
    COLUMNAS_NECESARIAS = []
    NOMBRE_PROCESADOR = "base"  # Identificador para el tipo de procesamiento

    def __init__(self):
        """Inicializa recursos comunes a todos los procesadores."""
        self.distritos_provincias, self.lista_provincias = self.cargar_provincias_distritos()

    @abstractmethod
    def procesar_archivo(self, archivo_entrada: str, archivo_salida: str) -> tuple:
        """Método principal que debe implementar cada procesador concreto."""
        pass

    @abstractmethod
    def crear_hoja_para_copiar(self, df: pd.DataFrame) -> pd.DataFrame:
        """Crea la hoja de salida específica para cada tipo de procesamiento."""
        pass

    # ============= MÉTODOS COMPARTIDOS =============
    def cargar_provincias_distritos(self) -> tuple:
        """Carga el mapeo de distritos a provincias desde JSON."""
        try:
            script_dir = os.path.dirname(os.path.abspath(__file__))
            json_path = os.path.join(script_dir, "data", "infoprovin.json")
            
            if not os.path.exists(json_path):
                raise FileNotFoundError(f"Archivo JSON no encontrado: {json_path}")
            
            with open(json_path, 'r', encoding='utf-8') as file:
                distritos_prov = json.load(file)
            
            provincias = list(set(distritos_prov.values()))
            return distritos_prov, provincias
        
        except Exception as e:
            raise Exception(f"Error al cargar provincias/distritos: {str(e)}")

    def procesar_department(self, valor: str) -> str:
        """Normaliza nombres de departamentos/provincias (compartido para todos)."""
        valor = str(valor).upper().strip()
        
        # 1. Verificar si es un distrito conocido
        if valor in self.distritos_provincias:
            return self.distritos_provincias[valor]
        
        # 2. Verificar patrones como "MUNICIPALIDAD DE [PROVINCIA]"
        for provincia in self.lista_provincias:
            provincia = str(provincia).upper().strip()
            if re.search(rf"MUNICIPALIDAD\s*(?:DE\s*)?{provincia}", valor, re.IGNORECASE):
                return provincia
            if re.search(rf"PROVINCIA\s*(?:DE\s*)?{provincia}", valor, re.IGNORECASE):
                return provincia
            if re.search(rf"REGION\s*(?:DE\s*)?{provincia}", valor, re.IGNORECASE):
                return provincia
        
        # 3. Valor por defecto
        return "LIMA"

    def determinar_tipo_documento(self, ruc: str) -> str:
        """Determina si es RUC (4) o DNI (3) basado en la longitud."""
        ruc_str = str(ruc)
        if len(ruc_str) == 11:
            return "4"
        elif len(ruc_str) == 8:
            return "3"
        return ""

    def aplicar_formato_excel(self, writer: pd.ExcelWriter, df: pd.DataFrame, nombre_hoja: str):
        """Aplica formato común a las hojas de Excel generadas."""
        workbook = writer.book
        worksheet = writer.sheets[nombre_hoja]
        
        # Estilo para encabezados
        header_fill = PatternFill(start_color="CBD2D8", end_color="CBD2D8", fill_type="solid")
        header_font = Font(bold=True)
        
        # Aplicar a todas las columnas
        for col in range(1, len(df.columns) + 1):
            cell = worksheet.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            column_letter = get_column_letter(col)
            worksheet.column_dimensions[column_letter].width = 13
        
        # Ocultar columna "Weight (kgs)" como en temuprimero.py
        if "Weight (kgs)" in df.columns:
            idx_col = df.columns.get_loc("Weight (kgs)") + 1
            letra_columna = get_column_letter(idx_col)
            worksheet.column_dimensions[letra_columna].hidden = True

    def crear_resumen(self, df: pd.DataFrame, peso_total_inicial: float, 
                     num_guias_inicial: int, num_guias_final: int) -> pd.DataFrame:
        """Crea DataFrame con métricas de resumen del procesamiento."""
        conteo_ruc = df["Ruc Sunat"].apply(lambda x: len(str(x)) == 11).sum()
        conteo_dni = df["Ruc Sunat"].apply(lambda x: len(str(x)) == 8).sum()
        
        return pd.DataFrame({
            "Procesador": [self.NOMBRE_PROCESADOR],
            "Peso Total Inicial": [peso_total_inicial],
            "Diferencia": [df["nuevopeso"].sum() - peso_total_inicial],
            "Guías Iniciales": [num_guias_inicial],
            "Guías Finales": [num_guias_final],
            "Peso Total Final": [df["nuevopeso"].sum()],
            "RUCs (11 dígitos)": [conteo_ruc],
            "DNIs (8 dígitos)": [conteo_dni]
        })
    
    def ajustar_pesos(self, df: pd.DataFrame, peso_total_inicial: float) -> pd.DataFrame:
        """Lógica común para ajuste de pesos (similar a la existente)."""
        columna = "Weight (kgs)"
        nueva_col = "nuevopeso"
        df[nueva_col] = df[columna]

        peso_actual = df[columna].sum()
        peso_faltante = peso_total_inicial - peso_actual

        umbrales = [1.0, 0.9, 0.8, 0.7, 0.6, 0.5, 0.4]
        max_incremento = 1.89

        for umbral in umbrales:
            seleccion = df[df[columna] > umbral]
            n = len(seleccion)
            if n == 0:
                continue

            incremento = round(peso_faltante / n, 3)
            if incremento > max_incremento:
                continue

            df.loc[seleccion.index, nueva_col] += incremento
            peso_actualizado = df[nueva_col].sum()
            peso_faltante = peso_total_inicial - peso_actualizado
            peso_faltante = round(peso_faltante, 6)

            if abs(peso_faltante) < 0.0005:
                break

        # Ajuste fino final
        diferencia_final = round(peso_total_inicial - df[nueva_col].sum(), 6)
        if abs(diferencia_final) <= 0.7 and diferencia_final != 0:
            idx_max = df[nueva_col].idxmax()
            df.loc[idx_max, nueva_col] = round(df.loc[idx_max, nueva_col] + diferencia_final, 3)
        

        return df