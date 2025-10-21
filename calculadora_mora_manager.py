# calculadora_mora_manager.py - Calculadora de Mora integrada para Streamlit
import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
import locale
import logging
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
from io import BytesIO

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class NumeroAPalabras:
    """Convierte números a palabras en español"""
    
    def __init__(self):
        self.unidades = ['', 'uno', 'dos', 'tres', 'cuatro', 'cinco', 'seis', 'siete', 'ocho', 'nueve']
        self.diez_a_diecinueve = ['diez', 'once', 'doce', 'trece', 'catorce', 'quince', 'dieciséis', 'diecisiete', 'dieciocho', 'diecinueve']
        self.decenas = ['', '', 'veinte', 'treinta', 'cuarenta', 'cincuenta', 'sesenta', 'setenta', 'ochenta', 'noventa']
        self.centenas = ['', 'ciento', 'doscientos', 'trescientos', 'cuatrocientos', 'quinientos', 'seiscientos', 'setecientos', 'ochocientos', 'novecientos']
    
    def convertir_centenas(self, n):
        """Convierte números del 0 al 999"""
        if n == 0:
            return ''
        elif n == 100:
            return 'cien'
        elif n < 10:
            return self.unidades[n]
        elif n < 20:
            return self.diez_a_diecinueve[n - 10]
        elif n < 100:
            decena = n // 10
            unidad = n % 10
            if unidad == 0:
                return self.decenas[decena]
            elif decena == 2:
                return 'veinti' + self.unidades[unidad]
            else:
                return self.decenas[decena] + ' y ' + self.unidades[unidad]
        else:  # n < 1000
            centena = n // 100
            resto = n % 100
            resultado = self.centenas[centena]
            if resto > 0:
                resultado += ' ' + self.convertir_centenas(resto)
            return resultado
    
    def convertir_miles(self, n):
        """Convierte números del 1000 al 999999"""
        if n < 1000:
            return self.convertir_centenas(n)
        
        miles = n // 1000
        resto = n % 1000
        
        if miles == 1:
            resultado = 'mil'
        else:
            resultado = self.convertir_centenas(miles) + ' mil'
        
        if resto > 0:
            resultado += ' ' + self.convertir_centenas(resto)
        
        return resultado
    
    def convertir_millones(self, n):
        """Convierte números con millones"""
        if n < 1000000:
            return self.convertir_miles(n)
        
        millones = n // 1000000
        resto = n % 1000000
        
        if millones == 1:
            resultado = 'un millón'
        else:
            resultado = self.convertir_miles(millones) + ' millones'
        
        if resto > 0:
            resultado += ' ' + self.convertir_miles(resto)
        
        return resultado
    
    def numero_a_palabras_entero(self, n):
        """Convierte un número entero a palabras"""
        if n == 0:
            return 'cero'
        
        if n < 0:
            return 'menos ' + self.numero_a_palabras_entero(-n)
        
        return self.convertir_millones(n)
    
    def numero_a_palabras_decimal(self, numero, decimales=2):
        """Convierte un número decimal a palabras (para pesos)"""
        partes = f"{numero:.{decimales}f}".split('.')
        parte_entera = int(partes[0])
        parte_decimal = int(partes[1]) if len(partes) > 1 and partes[1] else 0
        
        if parte_entera == 0:
            texto_entero = 'cero pesos'
        elif parte_entera == 1:
            texto_entero = 'un peso'
        else:
            texto_entero = self.numero_a_palabras_entero(parte_entera) + ' pesos'
        
        if parte_decimal == 0:
            return texto_entero + ' 00/100'
        else:
            return texto_entero + f' {parte_decimal:02d}/100'
    
    def udis_a_palabras(self, numero, decimales=6):
        """Convierte UDIs a palabras"""
        partes = f"{numero:.{decimales}f}".split('.')
        parte_entera = int(partes[0])
        
        if parte_entera == 0:
            return 'cero unidades de inversión'
        elif parte_entera == 1:
            return 'una unidad de inversión'
        else:
            return self.numero_a_palabras_entero(parte_entera) + ' unidades de inversión'

class CalculadoraMoraStreamlit:
    """Calculadora de Mora integrada para Streamlit"""
    
    def __init__(self):
        self.factor_276 = 1.25
        self.conversor_palabras = NumeroAPalabras()
        
        self.posibles_rutas_udis = [
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "Mi_Calculadora_Mora", "UDIS.xlsx"),
            os.path.join(os.getcwd(), "Mi_Calculadora_Mora", "UDIS.xlsx"),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "UDIS.xlsx"),
            os.path.join(os.getcwd(), "UDIS.xlsx")
        ]
        self.posibles_rutas_ccp = [
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "Mi_Calculadora_Mora", "CCP.xlsx"),
            os.path.join(os.getcwd(), "Mi_Calculadora_Mora", "CCP.xlsx"),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "CCP.xlsx"),
            os.path.join(os.getcwd(), "CCP.xlsx")
        ]
        
        # Encontrar archivos
        self.archivo_udis = None
        self.archivo_ccp = None
        
        for ruta in self.posibles_rutas_udis:
            if os.path.exists(ruta):
                self.archivo_udis = ruta
                logger.info(f"Archivo UDIS encontrado en: {ruta}")
                break
    
        for ruta in self.posibles_rutas_ccp:
            if os.path.exists(ruta):
                self.archivo_ccp = ruta
                logger.info(f"Archivo CCP encontrado en: {ruta}")
                break
    
        if self.archivo_udis is None:
            logger.warning("Archivo UDIS.xlsx no encontrado")
        if self.archivo_ccp is None:
            logger.warning("Archivo CCP.xlsx no encontrado")
            
        # Configurar locale para fechas en español
        try:
            locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
        except:
            try:
                locale.setlocale(locale.LC_TIME, 'Spanish_Spain.1252')
            except:
                pass

        # AGREGAR ESTAS LÍNEAS:
        # Cargar datos al inicio
        self.udis_data = None
        self.ccp_data = None
        self.cargar_datos_excel()
    
    def cargar_datos_excel(self):
        """Carga datos desde archivos Excel con búsqueda portable"""
        try:
            datos_cargados = True
        
            # Cargar UDIs
            if self.archivo_udis and os.path.exists(self.archivo_udis):
                self.udis_data = self.procesar_udis_excel(self.archivo_udis)
                if self.udis_data is not None and not self.udis_data.empty:
                    logger.info(f"UDIs cargadas: {len(self.udis_data)} registros")
                else:
                    logger.error("Error procesando archivo UDIS")
                    datos_cargados = False
            else:
                logger.error("Archivo UDIS no encontrado")
                datos_cargados = False
        
            # Cargar CCP
            if self.archivo_ccp and os.path.exists(self.archivo_ccp):
                self.ccp_data = self.procesar_ccp_excel(self.archivo_ccp)
                if self.ccp_data is not None and not self.ccp_data.empty:
                    logger.info(f"CCP cargadas: {len(self.ccp_data)} registros")
                else:
                    logger.error("Error procesando archivo CCP")
                    datos_cargados = False
            else:
                logger.error("Archivo CCP no encontrado")
                datos_cargados = False
        
            return datos_cargados
        
        except Exception as e:
            logger.error(f"Error cargando archivos Excel: {e}")
            return False
    
    def procesar_udis_excel(self, archivo):
        """Procesa archivo Excel de UDIs"""
        try:
            # Leer Excel - puede tener múltiples hojas
            excel_file = pd.ExcelFile(archivo)
            
            # Buscar la hoja con datos UDI
            df_udis = None
            for sheet_name in excel_file.sheet_names:
                df_temp = pd.read_excel(archivo, sheet_name=sheet_name)
                
                # Buscar columnas que contengan fecha y UDI
                fecha_col = None
                udi_col = None
                
                for col in df_temp.columns:
                    col_str = str(col).lower().strip()
                    if 'fecha' in col_str or 'date' in col_str:
                        fecha_col = col
                        logger.info(f"Columna fecha UDI encontrada: '{col}'")
                    elif 'udi' in col_str or 'sp68257' in col_str or col_str == 'sp68257':
                        udi_col = col
                        logger.info(f"Columna UDI encontrada: '{col}'")
                
                if fecha_col is not None and udi_col is not None:
                    df_udis = df_temp[[fecha_col, udi_col]].copy()
                    df_udis.columns = ['Fecha', 'Valor_UDI']
                    break
            
            if df_udis is None:
                raise ValueError("No se encontraron columnas de Fecha y UDI en el archivo")
            
            # Limpiar y convertir datos
            fechas_convertidas = []
            valores_convertidos = []
            
            for idx, row in df_udis.iterrows():
                try:
                    fecha = row['Fecha']
                    valor = row['Valor_UDI']
                    
                    # Convertir fecha si es necesario
                    if isinstance(fecha, str):
                        fecha = pd.to_datetime(fecha, errors='coerce')
                    elif not isinstance(fecha, (pd.Timestamp, datetime)):
                        fecha = pd.to_datetime(fecha, errors='coerce')
                    
                    # Convertir valor
                    if isinstance(valor, str):
                        valor = float(valor.replace(',', ''))
                    
                    if pd.notna(fecha) and pd.notna(valor) and valor > 0:
                        fechas_convertidas.append(fecha)
                        valores_convertidos.append(valor)
                        
                except (ValueError, TypeError):
                    continue
            
            if not fechas_convertidas:
                raise ValueError("No se pudieron procesar fechas/valores de UDIs")
            
            # Crear DataFrame final
            df_final = pd.DataFrame({
                'Fecha': fechas_convertidas,
                'Valor_UDI': valores_convertidos
            }).sort_values('Fecha').reset_index(drop=True)
            
            logger.info(f"UDIs procesadas: {len(df_final)} registros")
            return df_final
            
        except Exception as e:
            logger.error(f"Error procesando UDIs Excel: {e}")
            return None
    
    def procesar_ccp_excel(self, archivo):
        """Procesa archivo Excel de CCP"""
        try:
            # Leer Excel
            excel_file = pd.ExcelFile(archivo)
            
            # Buscar la hoja con datos CCP
            df_ccp = None
            for sheet_name in excel_file.sheet_names:
                try:
                    logger.info(f"Procesando hoja CCP: {sheet_name}")
        
                    # Intentar con header=1 primero, luego header=0
                    for header_row in [1, 0]:
                        try:
                            df_temp = pd.read_excel(archivo, sheet_name=sheet_name, header=header_row)
                            logger.info(f"Columnas CCP (header={header_row}): {list(df_temp.columns)}")
                
                            fecha_col = None
                            ccp_col = None
                
                            for col in df_temp.columns:
                                col_str = str(col).strip()
                                if 'fecha' in str(col).lower() or 'date' in str(col).lower():
                                    fecha_col = col
                                    logger.info(f"Columna fecha CCP encontrada: '{col}'")
                                elif col_str == 'SF285' or 'sf285' in str(col).lower() or 'sf3368' in str(col).lower():
                                    ccp_col = col
                                    logger.info(f"Columna CCP encontrada: '{col}'")
                
                            if fecha_col is not None and ccp_col is not None:
                                df_ccp = df_temp[[fecha_col, ccp_col]].copy()
                                df_ccp.columns = ['Fecha', 'CCP_UDIS']
                                logger.info(f"Datos CCP encontrados en hoja: {sheet_name} con header={header_row}")
                                break
                    
                        except Exception as e:
                            logger.debug(f"Error con header={header_row}: {e}")
                            continue
        
                    if df_ccp is not None:
                        break
            
                except Exception as e:
                    logger.warning(f"Error procesando hoja CCP {sheet_name}: {e}")
                    continue
            
            if df_ccp is None:
                raise ValueError("No se encontraron columnas de Fecha y CCP en el archivo")
            
            # Limpiar y convertir datos
            fechas_convertidas = []
            valores_convertidos = []
            
            for idx, row in df_ccp.iterrows():
                try:
                    fecha = row['Fecha']
                    valor = row['CCP_UDIS']
                    
                    # Convertir fecha
                    if isinstance(fecha, str):
                        fecha = pd.to_datetime(fecha, errors='coerce')
                    elif not isinstance(fecha, (pd.Timestamp, datetime)):
                        fecha = pd.to_datetime(fecha, errors='coerce')
                    
                    # Convertir valor
                    if isinstance(valor, str):
                        if valor.strip().upper() in ['N/E', '', 'NAN']:
                            continue
                        valor = float(valor.replace(',', ''))
                    
                    if pd.notna(fecha) and pd.notna(valor) and valor > 0:
                        fechas_convertidas.append(fecha)
                        valores_convertidos.append(valor)
                        
                except (ValueError, TypeError):
                    continue
            
            if not fechas_convertidas:
                raise ValueError("No se pudieron procesar fechas/valores CCP")
            
            # Crear DataFrame final
            df_final = pd.DataFrame({
                'Fecha': fechas_convertidas,
                'CCP_UDIS': valores_convertidos
            }).sort_values('Fecha').reset_index(drop=True)
            
            logger.info(f"CCP procesadas: {len(df_final)} registros")
            return df_final
            
        except Exception as e:
            logger.error(f"Error procesando CCP Excel: {e}")
            return None
    
    def obtener_udi_detallado(self, fecha):
        """Obtiene valor UDI con información detallada"""
        if self.udis_data is None:
            return None, "❌ Datos UDI no cargados"
        
        fecha_dt = pd.to_datetime(fecha)
        info = f"Buscando UDI para: {fecha_dt.strftime('%d/%m/%Y')}\n"
        
        # Buscar fecha exacta
        fechas_exactas = self.udis_data[self.udis_data['Fecha'].dt.date == fecha_dt.date()]
        
        if not fechas_exactas.empty:
            valor = fechas_exactas.iloc[0]['Valor_UDI']
            info += f"✅ FECHA EXACTA ENCONTRADA: ${valor:.6f}\n"
            return valor, info
        
        # Buscar la más cercana
        diferencias = abs(self.udis_data['Fecha'] - fecha_dt)
        idx_closest = diferencias.idxmin()
        fecha_cercana = self.udis_data.loc[idx_closest, 'Fecha']
        valor_cercano = self.udis_data.loc[idx_closest, 'Valor_UDI']
        dias_diferencia = (fecha_cercana - fecha_dt).days
        
        info += f"⚠️ Fecha exacta no encontrada\n"
        info += f"Fecha más cercana: {fecha_cercana.strftime('%d/%m/%Y')}\n"
        info += f"Diferencia: {dias_diferencia:+d} días\n"
        info += f"Valor UDI: ${valor_cercano:.6f}\n"
        
        return valor_cercano, info
    
    def obtener_ccp_detallado(self, fecha):
        """Obtiene valor CCP con información detallada"""
        if self.ccp_data is None:
            return None, "❌ Datos CCP no cargados"
        
        fecha_dt = pd.to_datetime(fecha)
        info = f"Buscando CCP para: {fecha_dt.strftime('%B %Y')}\n"
        
        # Buscar por mes y año
        mes_objetivo = fecha_dt.month
        año_objetivo = fecha_dt.year
        
        ccp_mes = self.ccp_data[
            (self.ccp_data['Fecha'].dt.month == mes_objetivo) & 
            (self.ccp_data['Fecha'].dt.year == año_objetivo)
        ]
        
        if not ccp_mes.empty:
            valor = ccp_mes.iloc[0]['CCP_UDIS']
            info += f"✅ MES/AÑO EXACTO ENCONTRADO: {valor:.4f}%\n"
            return valor, info
        
        # Buscar el más cercano
        diferencias = abs(self.ccp_data['Fecha'] - fecha_dt)
        idx_closest = diferencias.idxmin()
        fecha_cercana = self.ccp_data.loc[idx_closest, 'Fecha']
        valor_cercano = self.ccp_data.loc[idx_closest, 'CCP_UDIS']
        
        info += f"⚠️ Mes exacto no encontrado\n"
        info += f"Mes más cercano: {fecha_cercana.strftime('%B %Y')}\n"
        info += f"Valor CCP: {valor_cercano:.4f}%\n"
        
        return valor_cercano, info
    
    def convertir_pesos_a_udis(self, pesos, fecha):
        """Convierte pesos a UDIs"""
        valor_udi, _ = self.obtener_udi_detallado(fecha)
        if valor_udi and valor_udi > 0:
            udis = pesos / valor_udi
            return udis, valor_udi
        return None, None
    
    def obtener_udi(self, fecha):
        """Obtiene valor UDI simple"""
        valor_udi, _ = self.obtener_udi_detallado(fecha)
        return valor_udi
    
    def obtener_ccp(self, fecha):
        """Obtiene valor CCP simple"""
        valor_ccp, _ = self.obtener_ccp_detallado(fecha)
        return valor_ccp
    
    def calcular_mora_detallado(self, suerte_principal, fecha_inicio, fecha_calculo):
        """Cálculo detallado mes por mes"""
        fecha_inicio_dt = pd.to_datetime(fecha_inicio)
        fecha_calculo_dt = pd.to_datetime(fecha_calculo)
        
        meses_mora = []
        fecha_actual = fecha_inicio_dt.replace(day=1)
        
        while fecha_actual <= fecha_calculo_dt:
            # Obtener CCP
            ccp_udis = self.obtener_ccp(fecha_actual)
            if ccp_udis is None:
                fecha_actual += pd.DateOffset(months=1)
                continue
            
            # Cálculos
            tasa_anual = ccp_udis * self.factor_276
            factor_diario = tasa_anual / 365 / 100
            
            # Días de mora
            inicio_mes = fecha_actual
            fin_mes = (fecha_actual + pd.DateOffset(months=1)) - pd.Timedelta(days=1)
            
            if fecha_actual == fecha_inicio_dt.replace(day=1):
                inicio_calculo = max(fecha_inicio_dt, inicio_mes)
            else:
                inicio_calculo = inicio_mes
            
            fin_calculo = min(fecha_calculo_dt, fin_mes)
            
            if inicio_calculo <= fin_calculo:
                dias_mora = (fin_calculo - inicio_calculo).days + 1
                factor_interes = factor_diario * dias_mora
                udis_mora = suerte_principal * factor_interes
                
                mes_data = {
                    'Mes': fecha_actual.strftime('%B'),
                    'Año': fecha_actual.year,
                    'Suerte_Principal': suerte_principal,
                    'CCP_UDIS': ccp_udis,
                    'Factor_276': self.factor_276,
                    'Tasa_Anual': tasa_anual,
                    'Factor_Diario': factor_diario,
                    'Dias_Mora': dias_mora,
                    'Factor_Interes': factor_interes,
                    'UDIs_Mora': udis_mora
                }
                
                meses_mora.append(mes_data)
            
            fecha_actual += pd.DateOffset(months=1)
        
        return pd.DataFrame(meses_mora)
    
    def generar_reporte_word(self, df_mora, params):
        """Genera reporte en Word"""
        doc = Document()
        
        # Título
        title = doc.add_heading('CÁLCULO DE INDEMNIZACIÓN POR MORA', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        subtitle = doc.add_heading('Artículo 276 - Ley de Instituciones de Seguros y de Fianzas', level=1)
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Información del caso
        doc.add_paragraph()
        
        p0 = doc.add_paragraph()
        p0.add_run("Suerte principal original: ").bold = True
        p0.add_run(f"${params['suerte_principal_pesos']:,.2f} pesos")
        
        p0b = doc.add_paragraph()
        p0b.add_run("Conversión a UDIs: ").bold = True
        p0b.add_run(f"${params['suerte_principal_pesos']:,.2f} ÷ ${params['valor_udi_vencimiento']:.6f} = {params['suerte_principal_udis']:,.6f} UDIs")
        
        # Continuar con el resto del reporte...
        # (Aquí iría el resto de la lógica del reporte, similar a la calculadora original)
        
        return doc
    
    def generar_reporte_word_mora(self, df_mora, params):
        """Genera reporte completo en Word para calculadora de mora con valores UDI y conversión a pesos"""
        doc = Document()

        # Título principal
        title = doc.add_heading('CÁLCULO DE INDEMNIZACIÓN POR MORA', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        subtitle = doc.add_heading('Artículo 276 - Ley de Instituciones de Seguros y de Fianzas', level=1)
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Información del caso
        doc.add_paragraph()

        # Parámetros
        p_params = doc.add_paragraph()
        p_params.add_run("PARÁMETROS DEL CÁLCULO").bold = True

        doc.add_paragraph(f"• Suerte principal: ${params['suerte_principal_pesos']:,.2f} pesos")
        doc.add_paragraph(f"• Conversión a UDIs: {params['suerte_principal_udis']:,.6f} UDIs")
        doc.add_paragraph(f"• Valor UDI vencimiento: ${params['valor_udi_vencimiento']:.6f}")
        doc.add_paragraph(f"• Fecha vencimiento: {params['fecha_vencimiento'].strftime('%d/%m/%Y')}")
        doc.add_paragraph(f"• Fecha inicio mora: {params['fecha_inicio_mora'].strftime('%d/%m/%Y')}")
        doc.add_paragraph(f"• Fecha cálculo: {params['fecha_calculo'].strftime('%d/%m/%Y')}")

        # Tabla mensual MEJORADA con valores UDI
        doc.add_paragraph()
        p_tabla = doc.add_paragraph()
        p_tabla.add_run("CÁLCULO MENSUAL DETALLADO").bold = True

        # Crear tabla con columna adicional para valor UDI
        table = doc.add_table(rows=1, cols=7)  # Aumentamos a 7 columnas
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Headers actualizados
        headers = ['Mes/Año', 'CCP %', 'Tasa Anual %', 'Días', 'Valor UDI', 'Factor', 'UDIs Mora']
        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = header
            header_cells[i].paragraphs[0].runs[0].bold = True

        # Datos con valores UDI por mes
        for _, row in df_mora.iterrows():
            row_cells = table.add_row().cells
            row_cells[0].text = f"{row['Mes'][:3]} {row['Año']}"
            row_cells[1].text = f"{row['CCP_UDIS']:.4f}%"
            row_cells[2].text = f"{row['Tasa_Anual']:.4f}%"
            row_cells[3].text = str(row['Dias_Mora'])
    
            # NUEVO: Obtener valor UDI para el mes
            fecha_mes = pd.to_datetime(f"{row['Año']}-{self._obtener_numero_mes(row['Mes'])}-01")
            valor_udi_mes = self.obtener_udi(fecha_mes)
            if valor_udi_mes:
                row_cells[4].text = f"${valor_udi_mes:.6f}"
            else:
                row_cells[4].text = "N/D"
        
            row_cells[5].text = f"{row['Factor_Interes']:.8f}"
            row_cells[6].text = f"{row['UDIs_Mora']:,.6f}"

        # Totales
        total_mora = df_mora['UDIs_Mora'].sum()
        total_pagar_udis = params['suerte_principal_udis'] + total_mora

        doc.add_paragraph()
        p_totales = doc.add_paragraph()
        p_totales.add_run("TOTALES").bold = True

        doc.add_paragraph(f"• Total UDIs por mora: {total_mora:,.6f} UDIs")
        doc.add_paragraph(f"• Total a pagar: {total_pagar_udis:,.6f} UDIs")

        # NUEVO: Conversión a pesos al final del período
        valor_udi_final = self.obtener_udi(params['fecha_calculo'])
        if valor_udi_final:
            total_pagar_pesos = total_pagar_udis * valor_udi_final
            suerte_principal_pesos_final = params['suerte_principal_udis'] * valor_udi_final
            mora_pesos = total_mora * valor_udi_final
    
            doc.add_paragraph()
            p_conversion = doc.add_paragraph()
            p_conversion.add_run("CONVERSIÓN A PESOS").bold = True
    
            doc.add_paragraph(f"• Valor UDI al {params['fecha_calculo'].strftime('%d/%m/%Y')}: ${valor_udi_final:.6f}")
            doc.add_paragraph(f"• Suerte principal en pesos: ${suerte_principal_pesos_final:,.2f}")
            doc.add_paragraph(f"• Mora en pesos: ${mora_pesos:,.2f}")
            doc.add_paragraph(f"• TOTAL A PAGAR EN PESOS: ${total_pagar_pesos:,.2f}")

        # Conversión a palabras
        doc.add_paragraph()
        p_palabras = doc.add_paragraph()
        p_palabras.add_run("CONVERSIÓN A PALABRAS").bold = True

        doc.add_paragraph(f"Total UDIs: {self.conversor_palabras.udis_a_palabras(total_pagar_udis)}")

        # NUEVO: Conversión a palabras en pesos
        if valor_udi_final:
            doc.add_paragraph(f"Total en pesos: {self.conversor_palabras.numero_a_palabras_decimal(total_pagar_pesos)}")

        # NUEVO: Tabla de valores UDI utilizados por mes
        doc.add_paragraph()
        p_udis_tabla = doc.add_paragraph()
        p_udis_tabla.add_run("VALORES UDI UTILIZADOS POR MES").bold = True

        table_udis = doc.add_table(rows=1, cols=3)
        table_udis.style = 'Table Grid'
        table_udis.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Headers para tabla UDIs
        headers_udis = ['Mes/Año', 'Valor UDI', 'Fuente/Observación']
        header_cells_udis = table_udis.rows[0].cells
        for i, header in enumerate(headers_udis):
            header_cells_udis[i].text = header
            header_cells_udis[i].paragraphs[0].runs[0].bold = True

        # Datos UDI por mes
        for _, row in df_mora.iterrows():
            row_cells_udis = table_udis.add_row().cells
            row_cells_udis[0].text = f"{row['Mes'][:3]} {row['Año']}"
    
            fecha_mes = pd.to_datetime(f"{row['Año']}-{self._obtener_numero_mes(row['Mes'])}-01")
            valor_udi_mes, info_udi = self.obtener_udi_detallado(fecha_mes)
    
            if valor_udi_mes:
                row_cells_udis[1].text = f"${valor_udi_mes:.6f}"
                # Determinar si es fecha exacta o aproximada
                if "FECHA EXACTA ENCONTRADA" in info_udi:
                    row_cells_udis[2].text = "Fecha exacta"
                else:
                    row_cells_udis[2].text = "Fecha aproximada"
            else:
                row_cells_udis[1].text = "No disponible"
                row_cells_udis[2].text = "Sin datos"

    # =========================================================================
    # NUEVA SECCIÓN: EXPLICACIÓN MATEMÁTICA DETALLADA
    # =========================================================================
    
        doc.add_page_break()  # Nueva página para la explicación
    
        # Título de la sección explicativa
        titulo_explicacion = doc.add_heading('EXPLICACIÓN MATEMÁTICA DETALLADA', 0)
        titulo_explicacion.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
        subtitulo_explicacion = doc.add_heading('Fundamento Legal y Metodología de Cálculo', level=1)
        subtitulo_explicacion.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
        # 1. FUNDAMENTO LEGAL
        doc.add_paragraph()
        p_fundamento = doc.add_paragraph()
        p_fundamento.add_run("1. FUNDAMENTO LEGAL").bold = True
    
        doc.add_paragraph("El presente cálculo se fundamenta en el Artículo 276 de la Ley de Instituciones de Seguros y de Fianzas, el cual establece:")
    
        p_art276 = doc.add_paragraph()
        p_art276.add_run("\"Los intereses se computarán conforme al costo de captación a plazo de pasivos denominados en unidades de inversión que publique el Banco de México en el Diario Oficial de la Federación, incrementado en veinticinco por ciento.\"")
        p_art276.italic = True
    
        # 2. METODOLOGÍA GENERAL
        doc.add_paragraph()
        p_metodologia = doc.add_paragraph()
        p_metodologia.add_run("2. METODOLOGÍA GENERAL").bold = True
    
        doc.add_paragraph("El cálculo de intereses moratorios conforme al Artículo 276 sigue estos pasos principales:")
        doc.add_paragraph("a) Conversión del monto principal de pesos a UDIs")
        doc.add_paragraph("b) Aplicación de la tasa CCP-UDIs incrementada en 25%")
        doc.add_paragraph("c) Cálculo mensual de intereses sobre la suerte principal")
        doc.add_paragraph("d) Conversión final de UDIs a pesos (opcional)")
    
        # 3. FÓRMULAS MATEMÁTICAS
        doc.add_paragraph()
        p_formulas = doc.add_paragraph()
        p_formulas.add_run("3. FÓRMULAS MATEMÁTICAS APLICADAS").bold = True
    
        # Fórmula 1: Conversión a UDIs
        doc.add_paragraph()
        p_formula1 = doc.add_paragraph()
        p_formula1.add_run("Fórmula 1: Conversión de Pesos a UDIs").bold = True
    
        doc.add_paragraph("UDIs = Monto_en_Pesos ÷ Valor_UDI_Vencimiento")
    
        doc.add_paragraph("Aplicación práctica:")
        conversion_text = f"UDIs = ${params['suerte_principal_pesos']:,.2f} ÷ ${params['valor_udi_vencimiento']:.6f} = {params['suerte_principal_udis']:,.6f} UDIs"
        doc.add_paragraph(conversion_text)
    
        # Fórmula 2: Tasa anual aplicable
        doc.add_paragraph()
        p_formula2 = doc.add_paragraph()
        p_formula2.add_run("Fórmula 2: Tasa Anual Aplicable").bold = True
    
        doc.add_paragraph("Tasa_Anual = CCP_UDIs × Factor_Artículo_276")
        doc.add_paragraph("Donde Factor_Artículo_276 = 1.25 (incremento del 25%)")
    
        # Fórmula 3: Factor diario
        doc.add_paragraph()
        p_formula3 = doc.add_paragraph()
        p_formula3.add_run("Fórmula 3: Factor Diario de Interés").bold = True
    
        doc.add_paragraph("Factor_Diario = Tasa_Anual ÷ 365 ÷ 100")
        doc.add_paragraph("Nota: Se divide entre 100 para convertir porcentaje a decimal")
    
    # Fórmula 4: UDIs de mora
        doc.add_paragraph()
        p_formula4 = doc.add_paragraph()
        p_formula4.add_run("Fórmula 4: UDIs de Mora por Período").bold = True
    
        doc.add_paragraph("UDIs_Mora = Suerte_Principal_UDIs × Factor_Diario × Días_del_Período")
    
        # 4. EJEMPLO DE CÁLCULO PASO A PASO
        doc.add_paragraph()
        p_ejemplo = doc.add_paragraph()
        p_ejemplo.add_run("4. EJEMPLO DE CÁLCULO PASO A PASO").bold = True
    
    # Tomar el primer mes como ejemplo
        if not df_mora.empty:
            primer_mes = df_mora.iloc[0]
        
            doc.add_paragraph(f"Tomando como ejemplo el mes de {primer_mes['Mes']} {primer_mes['Año']}:")
        
            doc.add_paragraph()
            p_paso1 = doc.add_paragraph()
            p_paso1.add_run("Paso 1: Datos del período").bold = True
            doc.add_paragraph(f"• Suerte principal: {params['suerte_principal_udis']:,.6f} UDIs")
            doc.add_paragraph(f"• CCP-UDIs del mes: {primer_mes['CCP_UDIS']:.4f}%")
            doc.add_paragraph(f"• Días de mora: {primer_mes['Dias_Mora']} días")
        
            doc.add_paragraph()
            p_paso2 = doc.add_paragraph()
            p_paso2.add_run("Paso 2: Cálculo de tasa anual").bold = True
            tasa_ejemplo = primer_mes['CCP_UDIS'] * self.factor_276
            doc.add_paragraph(f"Tasa_Anual = {primer_mes['CCP_UDIS']:.4f}% × 1.25 = {tasa_ejemplo:.4f}%")
        
            doc.add_paragraph()
            p_paso3 = doc.add_paragraph()
            p_paso3.add_run("Paso 3: Cálculo de factor diario").bold = True
            factor_diario_ejemplo = tasa_ejemplo / 365 / 100
            doc.add_paragraph(f"Factor_Diario = {tasa_ejemplo:.4f}% ÷ 365 ÷ 100 = {factor_diario_ejemplo:.8f}")
        
            doc.add_paragraph()
            p_paso4 = doc.add_paragraph()
            p_paso4.add_run("Paso 4: Cálculo de UDIs de mora").bold = True
            udis_mora_ejemplo = params['suerte_principal_udis'] * factor_diario_ejemplo * primer_mes['Dias_Mora']
            doc.add_paragraph(f"UDIs_Mora = {params['suerte_principal_udis']:,.6f} × {factor_diario_ejemplo:.8f} × {primer_mes['Dias_Mora']} = {udis_mora_ejemplo:,.6f} UDIs")
    
        # 5. RESUMEN DE RESULTADOS
        doc.add_paragraph()
        p_resumen = doc.add_paragraph()
        p_resumen.add_run("5. RESUMEN DE RESULTADOS FINALES").bold = True
    
        doc.add_paragraph("Los resultados obtenidos son:")
    
        # Tabla resumen
        table_resumen = doc.add_table(rows=1, cols=2)
        table_resumen.style = 'Table Grid'
        table_resumen.alignment = WD_TABLE_ALIGNMENT.CENTER
    
        headers_resumen = ['Concepto', 'Valor']
        header_cells_resumen = table_resumen.rows[0].cells
        for i, header in enumerate(headers_resumen):
            header_cells_resumen[i].text = header
            header_cells_resumen[i].paragraphs[0].runs[0].bold = True
    
        # Datos del resumen
        conceptos_resumen = [
            ('Suerte principal original (pesos)', f"${params['suerte_principal_pesos']:,.2f}"),
            ('Suerte principal (UDIs)', f"{params['suerte_principal_udis']:,.6f} UDIs"),
            ('Total UDIs por mora', f"{total_mora:,.6f} UDIs"),
            ('Total a pagar (UDIs)', f"{total_pagar_udis:,.6f} UDIs")
        ]
    
        if valor_udi_final:
            conceptos_resumen.extend([
                ('Valor UDI final', f"${valor_udi_final:.6f}"),
                ('Total a pagar (pesos)', f"${total_pagar_pesos:,.2f}")
            ])
    
        for concepto, valor in conceptos_resumen:
            row_cells_resumen = table_resumen.add_row().cells
            row_cells_resumen[0].text = concepto
            row_cells_resumen[1].text = valor
    
        # 6. OBSERVACIONES TÉCNICAS
        doc.add_paragraph()
        p_observaciones = doc.add_paragraph()
        p_observaciones.add_run("6. OBSERVACIONES TÉCNICAS").bold = True
    
        doc.add_paragraph("• El cálculo se realiza mes por mes para mayor precisión.")
        doc.add_paragraph("• Se utilizan los valores CCP-UDIs oficiales publicados por el Banco de México.")
        doc.add_paragraph("• El factor de incremento del 25% se aplica conforme al Artículo 276.")
        doc.add_paragraph("• Los valores UDI se obtienen de las publicaciones oficiales del Banco de México.")
        doc.add_paragraph("• El cálculo considera únicamente días naturales de mora.")
    
            
        # 8. TABLA DE DEUDA ACUMULADA (SOLO INTERESES MORATORIOS)
        doc.add_paragraph()
        p_deuda_acumulada = doc.add_paragraph()
        p_deuda_acumulada.add_run("8. TABLA DE DEUDA ACUMULADA DE INTERESES MORATORIOS").bold = True
    
        doc.add_paragraph("La siguiente tabla muestra la acumulación progresiva de los intereses moratorios, sin incluir la suerte principal:")
        # Crear tabla de deuda acumulada
        table_deuda = doc.add_table(rows=1, cols=4)
        table_deuda.style = 'Table Grid'
        table_deuda.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Headers
        headers_deuda = ['Mes/Año', 'UDIs Mora del Mes', 'UDIs Mora Acumuladas', 'Equivalente en Pesos']
        header_cells_deuda = table_deuda.rows[0].cells
        for i, header in enumerate(headers_deuda):
            header_cells_deuda[i].text = header
            header_cells_deuda[i].paragraphs[0].runs[0].bold = True
    
        # Calcular deuda acumulada progresiva (solo intereses)
        deuda_acumulada = 0
        for _, row in df_mora.iterrows():
            deuda_acumulada += row['UDIs_Mora']
        
            row_cells_deuda = table_deuda.add_row().cells
            row_cells_deuda[0].text = f"{row['Mes'][:3]} {row['Año']}"
            row_cells_deuda[1].text = f"{row['UDIs_Mora']:,.6f}"
            row_cells_deuda[2].text = f"{deuda_acumulada:,.6f}"
        
            # Equivalente en pesos usando valor UDI del mes
            fecha_mes = pd.to_datetime(f"{row['Año']}-{self._obtener_numero_mes(row['Mes'])}-01")
            valor_udi_mes = self.obtener_udi(fecha_mes)
            if valor_udi_mes:
                pesos_acumulados = deuda_acumulada * valor_udi_mes
                row_cells_deuda[3].text = f"${pesos_acumulados:,.2f}"
            else:
                row_cells_deuda[3].text = "N/D"
    
        # Fila de total
        row_total_deuda = table_deuda.add_row().cells
        row_total_deuda[0].text = "TOTAL"
        row_total_deuda[1].text = ""
        row_total_deuda[2].text = f"{total_mora:,.6f}"
        if valor_udi_final:
            total_mora_pesos = total_mora * valor_udi_final
            row_total_deuda[3].text = f"${total_mora_pesos:,.2f}"
        else:
            row_total_deuda[3].text = "N/D"
    
        # Hacer la fila de total en negritas
        for cell in row_total_deuda:
            cell.paragraphs[0].runs[0].bold = True
    
        doc.add_paragraph()
        doc.add_paragraph("Nota: Esta tabla muestra únicamente los intereses moratorios acumulados, excluyendo la suerte principal original.")

        # Calcular totales para validación
        dias_totales = (params['fecha_calculo'] - params['fecha_inicio_mora']).days
        tasa_promedio = df_mora['Tasa_Anual'].mean() if not df_mora.empty else 0
    
        doc.add_paragraph("Verificación por método alternativo (aproximado):")
        doc.add_paragraph(f"• Días totales de mora: {dias_totales}")
        doc.add_paragraph(f"• Tasa anual promedio aplicada: {tasa_promedio:.4f}%")
    
        if tasa_promedio > 0:
            factor_total_aproximado = (tasa_promedio / 100 / 365) * dias_totales
            mora_aproximada = params['suerte_principal_udis'] * factor_total_aproximado
            doc.add_paragraph(f"• Mora aproximada: {mora_aproximada:,.6f} UDIs")
            doc.add_paragraph(f"• Mora calculada: {total_mora:,.6f} UDIs")
            diferencia_porcentual = abs(mora_aproximada - total_mora) / total_mora * 100 if total_mora > 0 else 0
            doc.add_paragraph(f"• Diferencia: {diferencia_porcentual:.2f}% (debido a variaciones mensuales en CCP)")

        return doc

    def _obtener_numero_mes(self, nombre_mes):
        """Convierte nombre de mes a número"""
        meses = {
            'enero': '01', 'febrero': '02', 'marzo': '03', 'abril': '04',
            'mayo': '05', 'junio': '06', 'julio': '07', 'agosto': '08',
            'septiembre': '09', 'octubre': '10', 'noviembre': '11', 'diciembre': '12'
        }
        return meses.get(nombre_mes.lower(), '01')

def run_calculadora_mora_ui():
    """Función principal para la UI de la calculadora de mora"""
    
    # CSS personalizado
    st.markdown("""
    <style>
    .mora-header {
        background: linear-gradient(135deg, #1e3c72 0%, #2a5298 100%);
        color: white;
        padding: 2rem;
        border-radius: 15px;
        margin-bottom: 2rem;
        text-align: center;
    }
    .calculation-card {
        background: #f8f9fa;
        padding: 1.5rem;
        border-radius: 10px;
        border-left: 5px solid #007bff;
        margin: 1rem 0;
    }
    .result-highlight {
        background: #e7f3ff;
        padding: 1rem;
        border-radius: 8px;
        border: 2px solid #007bff;
        margin: 0.5rem 0;
    }
    </style>
    """, unsafe_allow_html=True)
    
    # Header
    st.markdown("""
    <div class="mora-header">
        <h1>🧮 CALCULADORA DE MORA</h1>
        <p style="margin: 0; opacity: 0.9;">Artículo 276 - Ley de Instituciones de Seguros y de Fianzas</p>
        <p style="margin: 0.5rem 0 0 0; font-size: 0.9rem; opacity: 0.8;">Archivos Excel - Suerte Principal en PESOS</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Inicializar calculadora
    if 'calculadora_mora' not in st.session_state:
        st.session_state.calculadora_mora = CalculadoraMoraStreamlit()
    
    calc = st.session_state.calculadora_mora
    
    # Verificar que los datos estén cargados o cargar
    datos_cargados = calc.udis_data is not None and calc.ccp_data is not None
    
    if not datos_cargados:
        with st.spinner("Intentando cargar datos de UDIs y CCP..."):
            datos_cargados = calc.cargar_datos_excel()
    
    # Si aún no están cargados, mostrar la interfaz de selección manual
    if not datos_cargados:
        st.warning("⚠️ No se pudieron cargar los archivos Excel automáticamente")
        st.info("💡 **Opciones para continuar:**")
        st.markdown("1. **Subir archivos:** Use la interfaz de arriba para subir los archivos")
        st.markdown("2. **Crear carpeta:** Cree la carpeta `Mi_Calculadora_Mora` en el directorio de la aplicación")
        st.markdown("3. **Copiar archivos:** Copie UDIS.xlsx y CCP.xlsx a esa carpeta")
        
        if st.button("🔄 Reintentar búsqueda automática"):
            calc.buscar_archivos_automaticamente()
            if calc.cargar_datos_excel():
                st.success("✅ Archivos encontrados y cargados")
                st.rerun()
        
        # La función de selección manual ya se ejecuta en cargar_datos_excel()
        return
    
    # Mostrar estado de carga
    col_status1, col_status2, col_status3 = st.columns(3)
    
    with col_status1:
        st.success(f"✅ **UDIs cargadas:** {len(calc.udis_data)} registros")
    with col_status2:
        st.success(f"✅ **CCP cargadas:** {len(calc.ccp_data)} registros")
    with col_status3:
        st.info(f"📊 **Factor 276:** {calc.factor_276}")
    
    st.markdown("---")
    
    # Tabs principales
    tab1, tab2, tab3, tab4 = st.tabs(["📊 Cálculo", "🔍 Verificación", "📋 Resultados", "📄 Reporte"])
    
    with tab1:
        st.markdown("### 💰 Parámetros de Cálculo")
        
        # Parámetros principales
        col1, col2 = st.columns(2)
        
        with col1:
            suerte_principal_pesos = st.number_input(
                "💵 Suerte Principal (PESOS $):",
                min_value=0.01,
                value=100000.00,
                step=1000.00,
                format="%.2f",
                help="Monto original de la obligación en pesos mexicanos"
            )
        
        with col2:
            # Mostrar conversión estimada
            if suerte_principal_pesos > 0:
                # Usar una fecha reciente para estimación
                fecha_estimacion = datetime.now().date()
                valor_udi_est = calc.obtener_udi(fecha_estimacion)
                if valor_udi_est:
                    udis_estimadas = suerte_principal_pesos / valor_udi_est
                    st.info(f"🔄 **Conversión estimada:**\n${suerte_principal_pesos:,.2f} ≈ {udis_estimadas:,.4f} UDIs")
        
        # PASO 1: Checkbox de sentencia primero
        incluir_sentencia = st.checkbox(
            "⚖️ Incluir fecha de sentencia",
            value=False,
            help="Si se marca, el vencimiento será 30 días después de la sentencia"
        )

        # PASO 2: Luego las columnas
        col_fecha1, col_fecha2, col_fecha3 = st.columns(3)

        with col_fecha1:
            if not incluir_sentencia:
                fecha_vencimiento = st.date_input(
                    "📅 Fecha de Vencimiento:",
                    value=datetime(2024, 1, 1).date(),
                    help="Fecha original de vencimiento de la obligación"
                )
            else:
                st.info("📅 El vencimiento se calculará automáticamente")

        with col_fecha2:
            if incluir_sentencia:
                fecha_sentencia = st.date_input(
                    "📋 Fecha de Sentencia:",
                    value=datetime(2024, 6, 1).date()
                )
                # Calcular vencimiento automáticamente
                fecha_vencimiento = fecha_sentencia + timedelta(days=30)
                st.success(f"📅 **Vencimiento:** {fecha_vencimiento.strftime('%d/%m/%Y')}")
            else:
                fecha_sentencia = None

        with col_fecha3:
            fecha_calculo = st.date_input(
                "🎯 Fecha de Cálculo (hasta):",
                value=datetime.now().date(),
                help="Fecha hasta la cual se calculará la mora"
            )
            
            
        
        # Determinar fecha de inicio de mora
        if incluir_sentencia and fecha_sentencia:
            fecha_inicio_mora = fecha_sentencia + timedelta(days=30)
            st.info(f"📌 **Inicio de mora:** {fecha_inicio_mora.strftime('%d/%m/%Y')} (30 días después de sentencia)")
        else:
            fecha_inicio_mora = fecha_vencimiento
            st.info(f"📌 **Inicio de mora:** {fecha_inicio_mora.strftime('%d/%m/%Y')} (fecha de vencimiento)")

        # Validaciones
        if incluir_sentencia and fecha_sentencia:
            if fecha_sentencia < fecha_vencimiento:
                st.warning("⚠️ La fecha de sentencia es anterior al vencimiento")
            if fecha_calculo < fecha_inicio_mora:
                st.error("❌ La fecha de cálculo debe ser posterior al inicio de mora")
                return

        # Calcular días de mora
        dias_mora = (fecha_calculo - fecha_inicio_mora).days
        if dias_mora > 0:
            st.info(f"📊 Días totales de mora: **{dias_mora:,} días** ({dias_mora/365:.2f} años)")
        else:
            st.error("❌ La fecha de cálculo debe ser posterior al inicio de mora")
            return
    
        
        # Botón de cálculo
        st.markdown("---")
        
        if st.button("🧮 **CALCULAR MORA**", type="primary", use_container_width=True):
            with st.spinner("Calculando intereses moratorios..."):
                try:
                    # Convertir pesos a UDIs
                    suerte_udis, valor_udi_venc = calc.convertir_pesos_a_udis(suerte_principal_pesos, fecha_vencimiento)
                    
                    if suerte_udis is None:
                        st.error("❌ No se pudo obtener el valor UDI para la fecha de vencimiento")
                        return
                    
                    # Calcular mora
                    df_mora = calc.calcular_mora_detallado(suerte_udis, fecha_inicio_mora, fecha_calculo)
                    
                    if df_mora.empty:
                        st.warning("⚠️ No se generaron datos de mora")
                        return
                    
                    # Guardar en session_state
                    st.session_state.mora_resultado = {
                        'df_mora': df_mora,
                        'params': {
                            'suerte_principal_pesos': suerte_principal_pesos,
                            'suerte_principal_udis': suerte_udis,
                            'valor_udi_vencimiento': valor_udi_venc,
                            'fecha_vencimiento': fecha_vencimiento,
                            'fecha_sentencia': fecha_sentencia,
                            'fecha_inicio_mora': fecha_inicio_mora,
                            'fecha_calculo': fecha_calculo,
                            'incluir_sentencia': incluir_sentencia
                        }
                    }
                    
                    st.success("✅ Cálculo completado correctamente")
                    st.balloons()
                    
                except Exception as e:
                    st.error(f"❌ Error en el cálculo: {str(e)}")
    
    with tab2:
        st.markdown("### 🔍 Verificación de Valores")
        
        st.info("Verifica los valores UDI y CCP para fechas específicas")
        
        # Fecha de prueba
        col_test1, col_test2 = st.columns(2)
        
        with col_test1:
            fecha_prueba = st.date_input(
                "📅 Fecha a verificar:",
                value=datetime(2025, 8, 5).date()
            )
        
        with col_test2:
            if st.button("🔍 Verificar Valores", type="secondary"):
                # Verificar UDI
                valor_udi, info_udi = calc.obtener_udi_detallado(fecha_prueba)
                
                st.markdown("#### 💰 Valor UDI")
                if valor_udi:
                    st.success(f"✅ **Valor UDI:** ${valor_udi:.6f}")
                    with st.expander("📋 Detalles de búsqueda UDI"):
                        st.text(info_udi)
                else:
                    st.error("❌ No se encontró valor UDI")
                
                # Verificar CCP
                valor_ccp, info_ccp = calc.obtener_ccp_detallado(fecha_prueba)
                
                st.markdown("#### 📊 Valor CCP")
                if valor_ccp:
                    st.success(f"✅ **Valor CCP:** {valor_ccp:.4f}%")
                    with st.expander("📋 Detalles de búsqueda CCP"):
                        st.text(info_ccp)
                    
                    # Mostrar cálculo de tasa
                    tasa_anual = valor_ccp * calc.factor_276
                    st.info(f"🧮 **Tasa anual aplicable:** {tasa_anual:.4f}% (CCP × {calc.factor_276})")
                else:
                    st.error("❌ No se encontró valor CCP")
        
        # Mostrar rangos disponibles
        st.markdown("---")
        st.markdown("#### 📈 Rangos de Datos Disponibles")
        
        col_range1, col_range2 = st.columns(2)
        
        with col_range1:
            if calc.udis_data is not None:
                fecha_min_udi = calc.udis_data['Fecha'].min().strftime('%d/%m/%Y')
                fecha_max_udi = calc.udis_data['Fecha'].max().strftime('%d/%m/%Y')
                st.info(f"💰 **UDIs disponibles:**\n{fecha_min_udi} a {fecha_max_udi}")
        
        with col_range2:
            if calc.ccp_data is not None:
                fecha_min_ccp = calc.ccp_data['Fecha'].min().strftime('%B %Y')
                fecha_max_ccp = calc.ccp_data['Fecha'].max().strftime('%B %Y')
                st.info(f"📊 **CCP disponibles:**\n{fecha_min_ccp} a {fecha_max_ccp}")
    
    with tab3:
        st.markdown("### 📋 Resultados del Cálculo")
        
        
        
        if 'mora_resultado' not in st.session_state:
            st.warning("⚠️ Primero realiza un cálculo en la pestaña 'Cálculo'")
            return
        
        resultado = st.session_state.mora_resultado
        df_mora = resultado['df_mora']
        params = resultado['params']
        
        # Mostrar parámetros utilizados
        st.markdown("#### 📋 Parámetros del Cálculo")
        
        col_param1, col_param2, col_param3 = st.columns(3)
        
        with col_param1:
            st.metric("💵 Suerte Principal", f"${params['suerte_principal_pesos']:,.2f}")
            st.metric("🔄 En UDIs", f"{params['suerte_principal_udis']:,.6f}")
        
        with col_param2:
            st.metric("📅 Inicio Mora", params['fecha_inicio_mora'].strftime('%d/%m/%Y'))
            st.metric("🎯 Fecha Cálculo", params['fecha_calculo'].strftime('%d/%m/%Y'))
        
        with col_param3:
            total_mora = df_mora['UDIs_Mora'].sum()
            total_pagar = params['suerte_principal_udis'] + total_mora
            st.metric("📊 Total Mora", f"{total_mora:,.6f} UDIs")
            st.metric("💰 Total a Pagar", f"{total_pagar:,.6f} UDIs")
        
        # Conversión a pesos
        valor_udi_final = calc.obtener_udi(params['fecha_calculo'])
        if valor_udi_final:
            total_pesos = total_pagar * valor_udi_final
            st.markdown("---")
            st.markdown(f"### 💵 Equivalente en Pesos: ${total_pesos:,.2f}")
            st.caption(f"Valor UDI al {params['fecha_calculo'].strftime('%d/%m/%Y')}: ${valor_udi_final:.6f}")
        
        # Tabla detallada
        st.markdown("---")
        st.markdown("#### 📊 Detalle por Mes")
        
        # Crear tabla con formato mejorado
        tabla_display = df_mora.copy()
        tabla_display['Mes/Año'] = tabla_display['Mes'] + ' ' + tabla_display['Año'].astype(str)
        tabla_display['CCP %'] = tabla_display['CCP_UDIS'].apply(lambda x: f"{x:.4f}%")
        tabla_display['Tasa Anual %'] = tabla_display['Tasa_Anual'].apply(lambda x: f"{x:.4f}%")
        tabla_display['UDIs Mora'] = tabla_display['UDIs_Mora'].apply(lambda x: f"{x:,.6f}")
        
        st.dataframe(
            tabla_display[['Mes/Año', 'CCP %', 'Tasa Anual %', 'Dias_Mora', 'UDIs Mora']],
            use_container_width=True,
            hide_index=True
        )
        
        # Desglose visual de suma
        st.markdown("---")
        st.markdown("#### 🔢 Desglose de la Suma")
        
        with st.expander("Ver desglose detallado"):
            desglose_text = "DESGLOSE PASO A PASO:\n\n"
            desglose_text += f"💰 SUERTE PRINCIPAL INICIAL:\n"
            desglose_text += f"    {params['suerte_principal_udis']:>20,.6f} UDIs\n\n"
            
            desglose_text += f"📅 INTERESES MORATORIOS POR MES:\n"
            desglose_text += f"{'Mes/Año':<15} {'UDIs Mora':<20} {'Suma Acumulada':<20}\n"
            desglose_text += f"{'-'*15} {'-'*20} {'-'*20}\n"
            
            suma_acumulada = params['suerte_principal_udis']
            for _, row in df_mora.iterrows():
                mes_año = f"{row['Mes'][:3]} {row['Año']}"
                udis_mes = row['UDIs_Mora']
                suma_acumulada += udis_mes
                desglose_text += f"{mes_año:<15} {udis_mes:>20,.6f} {suma_acumulada:>20,.6f}\n"
            
            desglose_text += f"\n{'='*60}\n"
            desglose_text += f"TOTAL A PAGAR:        {total_pagar:>20,.6f} UDIs\n"
            desglose_text += f"{'='*60}\n"
            
            st.text(desglose_text)
    
    with tab4:
        st.markdown("### 📄 Generar Reporte")
        
        # Después del botón de descarga Excel, agrega:
        if st.button("📄 Generar Reporte Word Completo", type="secondary", use_container_width=True):
            with st.spinner("Generando reporte Word..."):
                try:
                    doc = calc.generar_reporte_word_mora(df_mora, params)
            
                    doc_buffer = BytesIO()
                    doc.save(doc_buffer)
                    doc_buffer.seek(0)
            
                    st.download_button(
                        label="📥 Descargar Reporte Word",
                        data=doc_buffer.getvalue(),
                        file_name=f"reporte_mora_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
            
                    st.success("✅ Reporte Word generado correctamente")
            
                except Exception as e:
                    st.error(f"Error generando reporte Word: {str(e)}")
        
        if 'mora_resultado' not in st.session_state:
            st.warning("⚠️ Primero realiza un cálculo en la pestaña 'Cálculo'")
            return
        
        resultado = st.session_state.mora_resultado
        params = resultado['params']
        df_mora = resultado['df_mora']
        
        st.info("🔄 Funcionalidad de generación de reporte en desarrollo")
        st.markdown("**El reporte incluirá:**")
        st.markdown("- Información detallada del cálculo")
        st.markdown("- Tabla de intereses por mes")
        st.markdown("- Desglose paso a paso")
        st.markdown("- Conversión de números a palabras")
        st.markdown("- Formato legal profesional")
        
        # Mostrar preview del contenido que iría en el reporte
        st.markdown("#### 📋 Vista Previa del Contenido")
        
        total_mora = df_mora['UDIs_Mora'].sum()
        total_pagar = params['suerte_principal_udis'] + total_mora
        
        preview_text = f"""
        CÁLCULO DE INDEMNIZACIÓN POR MORA
        Artículo 276 - Ley de Instituciones de Seguros y de Fianzas
        
        Suerte principal original: ${params['suerte_principal_pesos']:,.2f} pesos
        Conversión a UDIs: {params['suerte_principal_udis']:,.6f} UDIs
        Fecha de vencimiento: {params['fecha_vencimiento'].strftime('%d de %B de %Y')}
        """
        
        if params['incluir_sentencia']:
            preview_text += f"""
        Fecha de sentencia: {params['fecha_sentencia'].strftime('%d de %B de %Y')}
        Fecha de inicio de mora: {params['fecha_inicio_mora'].strftime('%d de %B de %Y')} (30 días después de la sentencia)
        """
        
        preview_text += f"""
        Fecha de cálculo: {params['fecha_calculo'].strftime('%d de %B de %Y')}
        
        Total UDIs por mora: {total_mora:,.6f} UDIs
        Total a pagar: {total_pagar:,.6f} UDIs
        """
        
        valor_udi_final = calc.obtener_udi(params['fecha_calculo'])
        if valor_udi_final:
            total_pesos = total_pagar * valor_udi_final
            preview_text += f"""
        Equivalente en pesos: ${total_pesos:,.2f}
        (Valor UDI al {params['fecha_calculo'].strftime('%d de %B de %Y')}: ${valor_udi_final:.6f})
        """
        
        st.text_area("Vista previa:", preview_text, height=300)
        
        # Botón de descarga (placeholder)
        if st.button("📄 Generar Reporte Word (Próximamente)", disabled=True):
            st.info("Esta funcionalidad estará disponible en la próxima actualización")

if __name__ == "__main__":
    st.warning("⚠️ Este módulo debe ser ejecutado desde la aplicación principal (app.py)")
    st.info("💡 Para usar el sistema, ejecute: `streamlit run app.py`")