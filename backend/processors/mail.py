# mail.py
import pandas as pd
from datetime import datetime, timedelta
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
from .base import ProcesadorBase

class ProcesadorMAIL(ProcesadorBase):
    """Procesador específico para archivos de MAIL."""
    
    COLUMNAS_NECESARIAS = [
        "HAWB (EER Guide)",
        "DNI",
        "RUC",
        "Address1",
        "Department",
        "Description",
        "Weight (kgs)",
        "Names and Surnames",
        "FOB (US$.)",
        "Quantity of products",
        "Invoice No.",
        "Ruc Sunat",
        "Nombres Sunat",
        "Condición Sunat",
        "Estado Sunat"
    ]
    
    NOMBRE_PROCESADOR = "mail"
    
    def procesar_archivo(self, archivo_entrada: str, archivo_salida: str) -> tuple:
        """
        Procesa el archivo de MAIL según los requerimientos específicos.
        
        Args:
            archivo_entrada: Ruta del archivo Excel de entrada
            archivo_salida: Ruta donde se guardará el resultado
            
        Returns:
            tuple: (success: bool, message: str)
        """
        try:
            # Cargar archivo con las columnas necesarias
            df = pd.read_excel(archivo_entrada, usecols=self.COLUMNAS_NECESARIAS)
            
            # Validaciones básicas
            if df.empty:
                raise ValueError("El archivo de entrada está vacío")
                
            num_guias_inicial = len(df)
            peso_total_inicial = df["Weight (kgs)"].sum()
            
            # Preprocesamiento
            df = self._preprocesar_datos(df)
            
            # Filtrar registros válidos
            df = self._filtrar_registros(df)
            num_guias_final = len(df)
            
            # Ajustar FOB según las nuevas reglas
            df = self.ajustar_fob(df)
            
            # Ajustar pesos
            df = self.ajustar_pesos(df, peso_total_inicial)
            
            # Determinar tipos de documento
            df.insert(df.columns.get_loc("Ruc Sunat"), "Tipo_De_Documento", 
                     df["Ruc Sunat"].apply(self.determinar_tipo_documento))
            
            # Procesar departamentos
            df["Department"] = df["Department"].astype(str).str.upper().str.strip()
            df["Department"] = df["Department"].apply(self.procesar_department)
            
            # Limitar longitud de campos
            df["Address1"] = df["Address1"].astype(str).str[:59].str.upper()
            df["Description"] = df["Description"].astype(str).str[:149]
            df["HAWB (EER Guide)"] = df["HAWB (EER Guide)"].astype(str).str.replace(r'\.0$', '', regex=True)
            
            # Crear hojas de salida
            df_para_copiar = self.crear_hoja_para_copiar(df)
            resumen = self.crear_resumen(df, peso_total_inicial, num_guias_inicial, num_guias_final)
            
            # Guardar resultados
            with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name="Datos Procesados", index=False)
                df_para_copiar.to_excel(writer, sheet_name="Para Copiar", index=False)
                resumen.to_excel(writer, sheet_name="Resumen", index=False)
                
                # Aplicar formato
                self.aplicar_formato_excel(writer, df, "Datos Procesados")
                self.aplicar_formato_excel(writer, df_para_copiar, "Para Copiar")
                
                # Formato especial para resumen
                workbook = writer.book
                sheet_resumen = writer.sheets["Resumen"]
                for col in range(1, len(resumen.columns) + 1):
                    cell = sheet_resumen.cell(row=1, column=col)
                    cell.fill = PatternFill(start_color="CBD2D8", end_color="CBD2D8", fill_type="solid")
                    cell.font = Font(bold=True)
                    sheet_resumen.column_dimensions[get_column_letter(col)].width = 20
            
            return True, f"✔️ Archivo MAIL procesado correctamente. Guardado en: {archivo_salida}"
            
        except Exception as e:
            return False, f"❌ Error al procesar archivo MAIL: {str(e)}"
    
    def crear_hoja_para_copiar(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Crea la hoja 'Para Copiar' con el formato específico requerido para MAIL.
        
        Args:
            df: DataFrame con los datos procesados
            
        Returns:
            pd.DataFrame: DataFrame con el formato para copiar
        """
        columnas = [
            "GUIA HIJA", "FECHA EMISION", "CATEGORIA", "RUC TRANSPORTISTA", "RUC DTEER", 
            "TIPO_FACTURA", "FACTURA", "FECHA FACTURA", "RIESGO IMPORTADOR", 
            "INDICADOR DIVER. GUIAS", "INDICADOR ENV FRONTERA", "INDICADOR RECONOCIMIENTO FISICO",
            "VIGENCIA DE MERCADERIA", "TIPO_DOCUMENTO CONSIGNATARIO", "NRO DOCUMENTO CONSIGNATARIO",
            "NOMBRE COMPLETO CONSIGNATARIO", "DIRECCION", "CIUDAD", "PAIS", "TELEFONO", "CORREO",
            "TIPO DOCUMENTO EMBARCADOR", "NRO DOCUMENTO EMBARCADOR", "NOMBRE COMPLETO EMBARCADOR",
            "TIPO_DOCUMENTO REMITENTE", "NRO DOCUMENTO REMITENTE", "NOMBRE COMPLETO REMITENTE",
            "DIRECCION1", "CIUDAD1", "PAIS1", "ITEM", "PARTIDA ARANCELARIA", "TNAN", "PAIS ORIGEN",
            "VALOR FOB", "AJUSTE", "MONEDA FLETE", "FLETE", "SEGURO", "PESO BRUTO", "CANT BULTOS",
            "UNIDAD FISICA", "TIPO UNIDAD COMERCIAL", "UNIDAD COMERCIAL", "DESCRIPCION MERCANCIA",
            "DESCRIPCION COMERCIAL", "MARCA", "MODELO", "ESTADO", "MERCANCIA RESTRINGIDA",
            "CATEGORIA RIESGO", "CONTENIDO", "TIPO DE SEGURO", "REFERENCIA"
        ]
        
        df_copiar = pd.DataFrame(columns=columnas)
        
        # Fechas
        fecha_emision = datetime.now().strftime("%d/%m/%Y")
        fecha_factura = (datetime.now() - timedelta(days=15)).strftime("%d/%m/%Y")
        
        # Mapeo de datos
        mapeo = {
            "NRO DOCUMENTO CONSIGNATARIO": df["Ruc Sunat"],
            "TIPO_DOCUMENTO CONSIGNATARIO": df["Tipo_De_Documento"],
            "NOMBRE COMPLETO CONSIGNATARIO": df["Nombres Sunat"],
            "DIRECCION": df["Address1"],
            "CIUDAD": df["Department"],
            "PAIS": "PE",
            "PESO BRUTO": df["nuevopeso"],
            "GUIA HIJA": df["Invoice No."],
            "FACTURA": df["HAWB (EER Guide)"],
            "UNIDAD FISICA": df["Quantity of products"],
            "UNIDAD COMERCIAL": df["Quantity of products"],
            "VALOR FOB": df["FOB (US$.)"],
            "FECHA EMISION": fecha_emision,
            "FECHA FACTURA": fecha_factura,
            "DESCRIPCION MERCANCIA": df["Description"],
            "DESCRIPCION COMERCIAL": df["Description"],
            "CONTENIDO": df["Description"],
            "PARTIDA ARANCELARIA": "9809000020",
            "CATEGORIA": "02",
            "REFERENCIA": "MAIL",
            "RUC DTEER": "20492060977",
            "TIPO_FACTURA": "03",
            "RIESGO IMPORTADOR": "1",
            "INDICADOR RECONOCIMIENTO FISICO": "N",
            "VIGENCIA DE MERCADERIA": "N",
            "NOMBRE COMPLETO EMBARCADOR": "ETRADE SHENZHEN CO LTD",
            "NOMBRE COMPLETO REMITENTE": "ALIEXPRESS",
            "ITEM": "0001",
            "PAIS ORIGEN": "CN",
            "MONEDA FLETE": "USD",
            "CANT BULTOS": float("1.000"),
            "TIPO UNIDAD COMERCIAL": "U",
            "MARCA": "S/MARCA",
            "MODELO": "S/MODELO",
            "ESTADO": "10",
            "TIPO DE SEGURO": "1",
            "FLETE": float("0.950")
        }
        
        for col, val in mapeo.items():
            df_copiar[col] = val
            
        return df_copiar
    
    def _preprocesar_datos(self, df: pd.DataFrame) -> pd.DataFrame:
        """Realiza el preprocesamiento específico de los datos de MAIL."""
        # Insertar ID
        df.insert(0, "id", range(1, len(df) + 1))

        # Verificar si existen las columnas necesarias para el reemplazo
        tiene_dni = "DNI" in df.columns

        # Aplicar reemplazo solo si DNI y Names and Surnames existen y no están vacíos
        if tiene_dni:
            # Condición 1: Estado Sunat no es ACTIVO o Condición Sunat no es HABIDO
            condicion_estado = (
                (df["Estado Sunat"].astype(str).str.upper().str.strip() != "ACTIVO") |
                (df["Condición Sunat"].astype(str).str.upper().str.strip() != "HABIDO")
            )
            
            # Condición 2: DNI no está vacío (evita reemplazar con NaN o strings vacíos)
            condicion_dni_valido = (
                df["DNI"].notna() & 
                (df["DNI"].astype(str).str.strip() != "")
            )
            
            # Combinar condiciones: solo reemplazar si ambas se cumplen
            condicion_reemplazo = condicion_estado & condicion_dni_valido
            
            # Aplicar reemplazo
            df.loc[condicion_reemplazo, "Ruc Sunat"] = df.loc[condicion_reemplazo, "DNI"]
            df.loc[condicion_reemplazo, "Nombres Sunat"] = df.loc[condicion_reemplazo, "Names and Surnames"]
            df.loc[condicion_reemplazo, "Estado Sunat"] = "ACTIVO"
            df.loc[condicion_reemplazo, "Condición Sunat"] = "HABIDO"

        columnas_a_eliminar = ["DNI", "RUC"]
        
        if "Names and Surnames" in df.columns:
            columnas_a_eliminar.append("Names and Surnames")

        df = df.drop(columns=[col for col in columnas_a_eliminar if col in df.columns], errors="ignore")
        
        # Normalizar texto
        text_columns = ["Estado Sunat", "Condición Sunat", "Nombres Sunat"]
        for col in text_columns:
            if col in df.columns:
                df[col] = df[col].astype(str).str.upper().str.strip()
        
        # Formatear RUC Sunat
        if "Ruc Sunat" in df.columns:
            df["Ruc Sunat"] = df["Ruc Sunat"].astype(str).str.replace(r'\.0$', '', regex=True).str.strip()
        
        # Reorganizar columnas como en mailprimero.py
        if all(col in df.columns for col in ["Ruc Sunat", "Nombres Sunat", "Address1"]):
            cols = list(df.columns)
            cols.remove("Ruc Sunat")
            cols.remove("Nombres Sunat")
            index_address = cols.index("Address1")
            df = df[cols[:index_address] + ["Ruc Sunat", "Nombres Sunat"] + cols[index_address:]]

        return df
    
    def _filtrar_registros(self, df: pd.DataFrame) -> pd.DataFrame:
        """Filtra registros según condiciones específicas de MAIL."""
        condicion = (
            (df["Estado Sunat"] != "ACTIVO") |
            (df["Ruc Sunat"] == "12345678") |
            (df["Ruc Sunat"] == "87654321") |
            (df["Condición Sunat"] != "HABIDO") |
            df["Ruc Sunat"].isna() |
            (df["Ruc Sunat"].str.len() < 8) |
            (df["Ruc Sunat"].str.startswith("20") & (df["Ruc Sunat"].str.len() == 11))
        )
        
        # Borrar valores no válidos
        df.loc[condicion, ["Ruc Sunat", "Nombres Sunat"]] = ""
        
        # Eliminar filas con Ruc Sunat vacío
        df = df[df["Ruc Sunat"].str.strip() != ""]
        
        return df
    
    def ajustar_fob(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Ajusta los valores FOB manteniendo igualdad entre valores similares
        """
        # Agrupar por Ruc Sunat (persona) y sumar sus FOBs
        fob_por_persona = df.groupby("Ruc Sunat")["FOB (US$.)"].sum()
        
        # Identificar personas que superan los 50 USD
        personas_con_exceso = fob_por_persona[fob_por_persona >= 50].index
        
        for persona in personas_con_exceso:
            # Obtener todas las compras de esta persona
            compras_idx = df[df["Ruc Sunat"] == persona].index
            compras_valores = df.loc[compras_idx, "FOB (US$.)"].tolist()
            
            # Calcular el exceso inicial
            exceso = sum(compras_valores) - 49.8
            
            while exceso > 0 and any(v > 0.1 for v in compras_valores):
                # Ordenar valores y obtener índices ordenados
                valores_ordenados = sorted(enumerate(compras_valores), key=lambda x: x[1], reverse=True)
                indices_ordenados = [i for i, v in valores_ordenados]
                valores_ordenados = [v for i, v in valores_ordenados]
                
                # Encontrar cuántos valores se pueden reducir juntos
                n_valores_reducir = 1
                for i in range(1, len(valores_ordenados)):
                    if abs(valores_ordenados[i] - valores_ordenados[0]) < 0.01:  # Tolerancia para igualdad
                        n_valores_reducir += 1
                    else:
                        break
                
                # Determinar el valor objetivo (siguiente valor diferente o 0.1)
                if n_valores_reducir < len(valores_ordenados):
                    valor_objetivo = max(valores_ordenados[n_valores_reducir], 0.1)
                else:
                    valor_objetivo = 0.1
                
                # Calcular reducción máxima posible para el grupo
                reduccion_maxima_grupo = sum(v - valor_objetivo for v in valores_ordenados[:n_valores_reducir])
                
                # Calcular reducción real a aplicar
                reduccion_aplicar = min(exceso, reduccion_maxima_grupo)
                
                # Distribuir la reducción equitativamente
                reduccion_por_valor = reduccion_aplicar / n_valores_reducir
                
                # Aplicar la reducción
                for i in range(n_valores_reducir):
                    idx = indices_ordenados[i]
                    nuevo_valor = round(compras_valores[idx] - reduccion_por_valor, 2)
                    compras_valores[idx] = max(nuevo_valor, 0.1)
                
                exceso = round(exceso - reduccion_aplicar, 2)
            
            # Actualizar los valores en el DataFrame
            for idx, valor in zip(compras_idx, compras_valores):
                df.loc[idx, "FOB (US$.)"] = valor
            
            # Ajuste proporcional final si es necesario
            total_final = sum(df.loc[compras_idx, "FOB (US$.)"])
            if total_final > 50:
                factor = 50 / total_final
                for idx in compras_idx:
                    df.loc[idx, "FOB (US$.)"] = round(df.loc[idx, "FOB (US$.)"] * factor, 2)
        
        return df