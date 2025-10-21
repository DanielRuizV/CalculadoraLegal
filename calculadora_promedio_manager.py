# calculadora_promedio_manager.py - Calculadora de Promedio CCP con incremento 25%
import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import os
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
        else:
            centena = n // 100
            resto = n % 100
            resultado = self.centenas[centena]
            if resto > 0:
                resultado += ' ' + self.convertir_centenas(resto)
            return resultado
    
    def convertir_miles(self, n):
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
        if n == 0:
            return 'cero'
        if n < 0:
            return 'menos ' + self.numero_a_palabras_entero(-n)
        return self.convertir_millones(n)
    
    def numero_a_palabras_decimal(self, numero, decimales=2):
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

class CalculadoraPromedioStreamlit:
    """Calculadora de Promedio CCP con incremento del 25% según sentencia judicial"""
    
    def __init__(self):
        self.conversor_palabras = NumeroAPalabras()
        
        # Rutas portables para el archivo CCP.xlsx
        self.posibles_rutas = [
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "Mi_Calculadora_Mora", "CCP.xlsx"),
            os.path.join(os.getcwd(), "Mi_Calculadora_Mora", "CCP.xlsx"),
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "CCP.xlsx"),
            os.path.join(os.getcwd(), "CCP.xlsx")
        ]
        
        # Encontrar el archivo
        self.archivo_ccp = None
        for ruta in self.posibles_rutas:
            if os.path.exists(ruta):
                self.archivo_ccp = ruta
                logger.info(f"Archivo CCP encontrado en: {ruta}")
                break
        
        if self.archivo_ccp is None:
            logger.warning("Archivo CCP.xlsx no encontrado en ninguna ubicación esperada")
        
        # Configurar locale para fechas en español
        try:
            locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
        except:
            try:
                locale.setlocale(locale.LC_TIME, 'Spanish_Spain.1252')
            except:
                pass
        
        # Cargar datos al inicio
        self.ccp_data = None
        if self.archivo_ccp:
            self.cargar_datos_excel()
    
    def cargar_datos_excel(self):
        """Carga datos desde archivo Excel simplificado (solo Fecha y SF285)"""
        if not self.archivo_ccp:
            logger.error("No se ha establecido ruta del archivo CCP")
            return False
            
        try:
            logger.info(f"Intentando cargar desde: {self.archivo_ccp}")
            
            if os.path.exists(self.archivo_ccp):
                logger.info("Archivo encontrado, procesando...")
                self.ccp_data = self.procesar_ccp_excel_simplificado(self.archivo_ccp)
                
                if self.ccp_data is not None and not self.ccp_data.empty:
                    logger.info(f"CCP cargadas exitosamente: {len(self.ccp_data)} registros")
                    return True
                else:
                    logger.error("procesar_ccp_excel_simplificado retornó None o DataFrame vacío")
                    return False
            else:
                logger.error(f"Archivo no encontrado: {self.archivo_ccp}")
                return False
                
        except Exception as e:
            logger.error(f"Error cargando archivo Excel: {e}")
            return False
    
    def procesar_ccp_excel_simplificado(self, archivo):
        """Procesa archivo Excel simplificado con solo columnas Fecha y SF285"""
        try:
            logger.info(f"Procesando archivo simplificado: {archivo}")
            
            # Verificar acceso al archivo
            if not os.path.exists(archivo):
                logger.error(f"Archivo no existe: {archivo}")
                return None
                
            if not os.access(archivo, os.R_OK):
                logger.error(f"No se puede leer el archivo: {archivo}")
                return None
            
            # Leer Excel con header en fila 1 (saltando títulos)
            try:
                excel_file = pd.ExcelFile(archivo)
                logger.info(f"Hojas encontradas: {excel_file.sheet_names}")
                
                # Tomar la primera hoja
                sheet_name = excel_file.sheet_names[0]
                logger.info(f"Procesando hoja: {sheet_name}")
                
                # Leer con header=1 para saltar títulos
                df = pd.read_excel(archivo, sheet_name=sheet_name, header=1)
                logger.info(f"Columnas disponibles: {list(df.columns)}")
                
            except Exception as e:
                logger.error(f"Error al abrir archivo Excel: {e}")
                return None
            
            # Buscar las columnas específicas
            fecha_col = None
            ccp_col = None
            
            # Buscar columna Fecha
            for col in df.columns:
                col_str = str(col).lower().strip()
                if col_str == 'fecha' or 'fecha' in col_str:
                    fecha_col = col
                    logger.info(f"Columna fecha encontrada: '{col}'")
                    break
            
            # Buscar columna SF285 (CCP)
            for col in df.columns:
                col_str = str(col).strip()
                if col_str == 'SF285' or 'sf285' in col_str.lower():
                    ccp_col = col
                    logger.info(f"Columna CCP encontrada: '{col}'")
                    break
            
            if fecha_col is None or ccp_col is None:
                logger.error(f"No se encontraron las columnas necesarias. Fecha: {fecha_col}, CCP: {ccp_col}")
                logger.error(f"Columnas disponibles: {list(df.columns)}")
                return None
            
            # Seleccionar solo las columnas necesarias
            df_ccp = df[[fecha_col, ccp_col]].copy()
            df_ccp.columns = ['Fecha', 'CCP_UDIS']
            
            logger.info(f"DataFrame inicial: {len(df_ccp)} filas")
            
            # Limpiar y convertir datos
            fechas_convertidas = []
            valores_convertidos = []
            
            for idx, row in df_ccp.iterrows():
                try:
                    fecha_raw = row['Fecha']
                    valor_raw = row['CCP_UDIS']
                    
                    # Saltear filas vacías o con fecha inválida
                    if pd.isna(fecha_raw) or str(fecha_raw).strip() == '':
                        continue
                    
                    # Convertir fecha - manejar formatos como "Ago 1975"
                    fecha = None
                    if isinstance(fecha_raw, str):
                        fecha_str = fecha_raw.strip()
                        try:
                            # Intentar conversión directa
                            fecha = pd.to_datetime(fecha_str, errors='coerce')
                            
                            # Si falla, intentar con meses en español
                            if pd.isna(fecha):
                                meses_es = {
                                    'ene': '01', 'feb': '02', 'mar': '03', 'abr': '04',
                                    'may': '05', 'jun': '06', 'jul': '07', 'ago': '08',
                                    'sep': '09', 'oct': '10', 'nov': '11', 'dic': '12'
                                }
                                for mes_es, mes_num in meses_es.items():
                                    if mes_es in fecha_str.lower():
                                        año = fecha_str.split()[-1]
                                        fecha = pd.to_datetime(f"{año}-{mes_num}-01")
                                        break
                        except:
                            continue
                    elif isinstance(fecha_raw, (datetime, pd.Timestamp)):
                        fecha = pd.to_datetime(fecha_raw)
                    
                    # Convertir valor CCP
                    valor = None
                    if pd.notna(valor_raw):
                        valor_str = str(valor_raw).strip().upper()
                        if valor_str not in ['N/E', 'NE', '', 'NAN', 'NONE']:
                            try:
                                valor = float(str(valor_raw).replace(',', ''))
                            except (ValueError, TypeError):
                                continue
                    
                    # Validar y agregar datos
                    if fecha is not None and pd.notna(fecha) and valor is not None and valor > 0:
                        fechas_convertidas.append(fecha)
                        valores_convertidos.append(valor)
                        logger.debug(f"Fila {idx}: {fecha.strftime('%Y-%m')} -> {valor}%")
                        
                except Exception as e:
                    logger.debug(f"Fila {idx} omitida: {e}")
                    continue
            
            if not fechas_convertidas:
                logger.error("No se pudieron procesar fechas/valores CCP válidos")
                return None
            
            # Crear DataFrame final
            df_final = pd.DataFrame({
                'Fecha': fechas_convertidas,
                'CCP_UDIS': valores_convertidos
            }).sort_values('Fecha').reset_index(drop=True)
            
            logger.info(f"CCP procesadas exitosamente: {len(df_final)} registros válidos")
            logger.info(f"Período: {df_final['Fecha'].min().strftime('%Y-%m')} a {df_final['Fecha'].max().strftime('%Y-%m')}")
            logger.info(f"Rango CCP: {df_final['CCP_UDIS'].min():.4f}% - {df_final['CCP_UDIS'].max():.4f}%")
            
            return df_final
            
        except Exception as e:
            logger.error(f"Error crítico procesando CCP Excel: {e}")
            import traceback
            logger.error(traceback.format_exc())
            return None
    
    def calcular_promedio_periodo_con_incremento(self, fecha_inicio, fecha_fin):
        """Calcula el promedio CCP para un período e incrementa 25% según sentencia judicial"""
        if self.ccp_data is None or self.ccp_data.empty:
            return None, None, None
        
        fecha_inicio_dt = pd.to_datetime(fecha_inicio)
        fecha_fin_dt = pd.to_datetime(fecha_fin)
        
        # Filtrar datos por período
        ccp_filtered = self.ccp_data[
            (self.ccp_data['Fecha'] >= fecha_inicio_dt.replace(day=1)) &
            (self.ccp_data['Fecha'] <= fecha_fin_dt.replace(day=1))
        ].copy()
        
        if ccp_filtered.empty:
            return None, None, None
        
        # NUEVO: Calcular promedio base y aplicar incremento del 25%
        promedio_base = ccp_filtered['CCP_UDIS'].mean()
        incremento_25 = promedio_base * 0.25  # 25% del promedio base
        promedio_final = promedio_base + incremento_25  # Promedio + 25%
        
        logger.info(f"Promedio base CCP: {promedio_base:.4f}%")
        logger.info(f"Incremento 25%: {incremento_25:.4f}%")
        logger.info(f"Promedio final (con incremento): {promedio_final:.4f}%")
        
        return promedio_base, promedio_final, ccp_filtered
    
    def calcular_desglose_mensual(self, monto_principal, fecha_inicio, fecha_fin, tasa_anual_final):
        """Calcula desglose mensual acumulado con la tasa final"""
        fecha_inicio_dt = pd.to_datetime(fecha_inicio)
        fecha_fin_dt = pd.to_datetime(fecha_fin)
        
        meses_desglose = []
        fecha_actual = fecha_inicio_dt
        capital_acumulado = monto_principal
        tasa_diaria = tasa_anual_final / 365 / 100
        
        while fecha_actual <= fecha_fin_dt:
            # Calcular último día del mes actual
            if fecha_actual.month == 12:
                fin_mes = fecha_actual.replace(year=fecha_actual.year + 1, month=1, day=1) - pd.Timedelta(days=1)
            else:
                fin_mes = fecha_actual.replace(month=fecha_actual.month + 1, day=1) - pd.Timedelta(days=1)
            
            # Ajustar fecha fin si es el último mes
            fecha_fin_mes = min(fecha_fin_dt, fin_mes)
            
            # Calcular días en este mes
            dias_mes = (fecha_fin_mes - fecha_actual).days + 1
            
            # Calcular intereses del mes
            intereses_mes = capital_acumulado * tasa_diaria * dias_mes
            
            # Nuevo capital acumulado
            nuevo_capital = capital_acumulado + intereses_mes
            
            mes_data = {
                'Mes': fecha_actual.strftime('%B'),
                'Año': fecha_actual.year,
                'Dias_Mes': dias_mes,
                'Capital_Inicial': capital_acumulado,
                'Intereses_Mes': intereses_mes,
                'Capital_Acumulado': nuevo_capital
            }
            
            meses_desglose.append(mes_data)
            
            # Actualizar para siguiente mes
            capital_acumulado = nuevo_capital
            
            # Avanzar al siguiente mes
            if fecha_actual.month == 12:
                fecha_actual = fecha_actual.replace(year=fecha_actual.year + 1, month=1, day=1)
            else:
                fecha_actual = fecha_actual.replace(month=fecha_actual.month + 1, day=1)
        
        return pd.DataFrame(meses_desglose)
    
    def generar_reporte_word_promedio(self, resultado, desglose=None):
        """Genera reporte completo en Word para calculadora de promedio"""
        doc = Document()

        # Título principal
        title = doc.add_heading('CÁLCULO DE INTERESES MORATORIOS', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        subtitle = doc.add_heading('Promedio CCP con Incremento del 25%', level=1)
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Información del caso
        doc.add_paragraph()

        # Parámetros
        p_params = doc.add_paragraph()
        p_params.add_run("PARÁMETROS DEL CÁLCULO").bold = True

        doc.add_paragraph(f"• Monto principal: ${resultado['monto_principal']:,.2f}")
        doc.add_paragraph(f"• Período de mora: {resultado['fecha_inicio'].strftime('%d/%m/%Y')} al {resultado['fecha_calculo'].strftime('%d/%m/%Y')}")
        doc.add_paragraph(f"• Días totales: {resultado['dias_mora']:,} días")
        doc.add_paragraph(f"• Promedio CCP base: {resultado['promedio_base']:.4f}%")
        doc.add_paragraph(f"• Incremento 25%: {resultado['incremento_25']:.4f}%")
        doc.add_paragraph(f"• Tasa final aplicada: {resultado['promedio_final']:.4f}% anual")

        # Resultados principales
        doc.add_paragraph()
        p_results = doc.add_paragraph()
        p_results.add_run("RESULTADOS PRINCIPALES").bold = True

        doc.add_paragraph(f"• Intereses moratorios: ${resultado['intereses_totales']:,.2f}")
        doc.add_paragraph(f"• Total a pagar: ${resultado['total_a_pagar']:,.2f}")

        # NUEVA SECCIÓN: Progresión de intereses sin deuda principal
        if desglose is not None and not desglose.empty:
            doc.add_paragraph()
            p_progresion = doc.add_paragraph()
            p_progresion.add_run("PROGRESIÓN DE INTERESES ACUMULADOS").bold = True
        
            # Párrafo explicativo
            doc.add_paragraph("La siguiente tabla muestra únicamente el crecimiento de los intereses moratorios, "
                             "sin incluir el monto principal inicial:")

            # Crear tabla para progresión de intereses solamente
            table_intereses = doc.add_table(rows=1, cols=4)
            table_intereses.style = 'Table Grid'
            table_intereses.alignment = WD_TABLE_ALIGNMENT.CENTER

            # Headers para tabla de intereses
            headers_intereses = ['Mes/Año', 'Días', 'Intereses del Mes', 'Intereses Acumulados']
            header_cells_intereses = table_intereses.rows[0].cells
            for i, header in enumerate(headers_intereses):
                header_cells_intereses[i].text = header
                header_cells_intereses[i].paragraphs[0].runs[0].bold = True

            # Calcular progresión de intereses solamente
            intereses_acumulados = 0
            for _, row in desglose.iterrows():
                intereses_mes = row['Intereses_Mes']
                intereses_acumulados += intereses_mes
            
                row_cells = table_intereses.add_row().cells
                row_cells[0].text = f"{row['Mes'][:3]} {row['Año']}"
                row_cells[1].text = str(row['Dias_Mes'])
                row_cells[2].text = f"${intereses_mes:,.2f}"
                row_cells[3].text = f"${intereses_acumulados:,.2f}"

            # Agregar fila de totales
            total_row = table_intereses.add_row().cells
            total_row[0].text = "TOTAL"
            total_row[1].text = str(resultado['dias_mora'])
            total_row[2].text = f"${resultado['intereses_totales']:,.2f}"
            total_row[3].text = f"${resultado['intereses_totales']:,.2f}"
        
            # Hacer la fila de totales en negrita
            for cell in total_row:
                cell.paragraphs[0].runs[0].bold = True

            # Resumen de la progresión de intereses
            doc.add_paragraph()
            doc.add_paragraph(f"Al finalizar el período, los intereses moratorios ascienden a "
                             f"${resultado['intereses_totales']:,.2f}, lo que representa un "
                             f"{(resultado['intereses_totales']/resultado['monto_principal']*100):.2f}% "
                             f"del monto principal inicial.")

        # Tabla de desglose mensual COMPLETO (como estaba antes)
        if desglose is not None and not desglose.empty:
            doc.add_paragraph()
            p_desglose = doc.add_paragraph()
            p_desglose.add_run("DESGLOSE MENSUAL COMPLETO").bold = True

            doc.add_paragraph("Desglose completo mostrando la evolución del capital con intereses:")

            # Crear tabla completa
            table = doc.add_table(rows=1, cols=5)
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER

            # Headers
            headers = ['Mes/Año', 'Días', 'Capital Inicial', 'Intereses Mes', 'Capital Acumulado']
            header_cells = table.rows[0].cells
            for i, header in enumerate(headers):
                header_cells[i].text = header
                header_cells[i].paragraphs[0].runs[0].bold = True

            # Datos
            for _, row in desglose.iterrows():
                row_cells = table.add_row().cells
                row_cells[0].text = f"{row['Mes'][:3]} {row['Año']}"
                row_cells[1].text = str(row['Dias_Mes'])
                row_cells[2].text = f"${row['Capital_Inicial']:,.2f}"
                row_cells[3].text = f"${row['Intereses_Mes']:,.2f}"
                row_cells[4].text = f"${row['Capital_Acumulado']:,.2f}"

            # Conversión a palabras
            doc.add_paragraph()
            p_palabras = doc.add_paragraph()
            p_palabras.add_run("CONVERSIÓN A PALABRAS").bold = True

            doc.add_paragraph(f"Monto principal: {self.conversor_palabras.numero_a_palabras_decimal(resultado['monto_principal'])}")
            doc.add_paragraph(f"Intereses moratorios: {self.conversor_palabras.numero_a_palabras_decimal(resultado['intereses_totales'])}")
            doc.add_paragraph(f"Total a pagar: {self.conversor_palabras.numero_a_palabras_decimal(resultado['total_a_pagar'])}")
    
            return doc

def run_calculadora_promedio_ccp_ui():
    """Función principal para la UI de la calculadora de promedio CCP con incremento 25%"""
    
    # CSS personalizado
    st.markdown("""
    <style>
    .promedio-header {
        background: linear-gradient(135deg, #2c5530 0%, #3a7c41 100%);
        color: white;
        padding: 2rem;
        border-radius: 15px;
        margin-bottom: 2rem;
        text-align: center;
    }
    .increment-info {
        background: linear-gradient(135deg, #d4691a 0%, #ff8c00 100%);
        color: white;
        padding: 1rem;
        border-radius: 10px;
        margin: 1rem 0;
        text-align: center;
        font-weight: bold;
    }
    .calculation-card {
        background: #f8f9fa;
        padding: 1.5rem;
        border-radius: 10px;
        border-left: 5px solid #28a745;
        margin: 1rem 0;
    }
    </style>
    """, unsafe_allow_html=True)
    
    # Header
    st.markdown("""
    <div class="promedio-header">
        <h1>📊 CALCULADORA DE PROMEDIO CCP + 25%</h1>
        <p style="margin: 0; opacity: 0.9;">Intereses Moratorios con Incremento del 25% según Sentencia Judicial</p>
        <p style="margin: 0.5rem 0 0 0; font-size: 0.9rem; opacity: 0.8;">Banco de México - Diario Oficial de la Federación</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Aviso legal importante
    st.markdown("""
    <div class="increment-info">
        ⚖️ INCREMENTO JUDICIAL: Esta calculadora aplica automáticamente el incremento del 25% 
        sobre el promedio CCP según ordenado por sentencia judicial
    </div>
    """, unsafe_allow_html=True)
    
    # Inicializar calculadora
    if 'calculadora_promedio' not in st.session_state:
        st.session_state.calculadora_promedio = CalculadoraPromedioStreamlit()
    
    calc = st.session_state.calculadora_promedio
    
    # Verificar carga de datos
    datos_cargados = calc.ccp_data is not None and not calc.ccp_data.empty
    
    if not datos_cargados:
        with st.spinner("Intentando cargar datos de CCP..."):
            if calc.archivo_ccp:
                datos_cargados = calc.cargar_datos_excel()
    
    if not datos_cargados:
        st.error("No se pudieron cargar los datos CCP")
        
        st.markdown("### 🔍 Información de Debugging:")
        st.write("**Ubicaciones buscadas para CCP.xlsx:**")
        for i, ruta in enumerate(calc.posibles_rutas, 1):
            existe = os.path.exists(ruta)
            st.write(f"{i}. `{ruta}` {'✅' if existe else '❌'}")
        
        st.markdown("**💡 Formato esperado del Excel:**")
        st.write("- Columna A: **Fecha** (Ago 1975, Sep 1975, etc.)")
        st.write("- Columna B: **SF285** (valores numéricos del CCP)")
        st.write("- Header en fila 2 (fila 1 puede tener títulos)")
        
        return
    
    # Mostrar información de carga
    if calc.ccp_data is not None and not calc.ccp_data.empty:
        num_registros = len(calc.ccp_data)
        fecha_min = calc.ccp_data['Fecha'].min().strftime('%B %Y')
        fecha_max = calc.ccp_data['Fecha'].max().strftime('%B %Y')
        
        st.success(f"✅ CCP cargadas: {num_registros} registros | Período: {fecha_min} a {fecha_max}")
        st.info(f"🔗 Archivo: `{os.path.basename(calc.archivo_ccp)}`")
    else:
        st.error("Los datos CCP están vacíos")
        return
    
    st.markdown("---")
    
    # Tabs principales
    tab1, tab2, tab3, tab4 = st.tabs(["🧮 Cálculo", "📊 Análisis", "📅 Desglose Mensual", "📋 Resultados"])
    
    with tab1:
        st.markdown("### 💰 Parámetros del Cálculo")
        
        col1, col2 = st.columns(2)
        
        with col1:
            monto_principal = st.number_input(
                "💵 Monto Principal ($):",
                min_value=0.01,
                value=6776036.15,  # Valor del ejemplo
                step=1000.00,
                format="%.2f",
                help="Monto principal adeudado en pesos mexicanos"
            )
        
        with col2:
            incluir_sentencia = st.checkbox(
                "⚖️ Incluir fecha de sentencia",
                value=False,
                help="Si se marca, permite especificar una fecha de sentencia"
            )
        
        st.markdown("### 📅 Fechas del Cálculo")
        
        col_fecha1, col_fecha2, col_fecha3 = st.columns(3)
        
        with col_fecha1:
            fecha_inicio_mora = st.date_input(
                "📅 Fecha Inicio de Mora:",
                value=datetime(2023, 8, 18).date(),  # Valor del ejemplo
                help="Fecha en que inicia el período de mora"
            )
        
        with col_fecha2:
            if incluir_sentencia:
                fecha_sentencia = st.date_input(
                    "📋 Fecha de Sentencia:",
                    value=datetime(2024, 6, 1).date()
                )
            else:
                fecha_sentencia = None
        
        with col_fecha3:
            fecha_calculo = st.date_input(
                "🎯 Fecha de Cálculo (hasta):",
                value=datetime(2025, 9, 4).date(),  # Valor del ejemplo
                help="Fecha hasta la cual se calculará la mora"
            )
        
        # Calcular días de mora
        dias_mora = (fecha_calculo - fecha_inicio_mora).days
        if dias_mora > 0:
            st.info(f"📊 Días totales de mora: **{dias_mora:,} días** ({dias_mora/365:.2f} años)")
        
        st.markdown("---")
        
        # En la función run_calculadora_promedio_ccp_ui(), en el botón de calcular:

        if st.button("🚀 **CALCULAR INTERESES CON INCREMENTO 25%**", type="primary", use_container_width=True):
            if dias_mora <= 0:
                st.error("La fecha de cálculo debe ser posterior al inicio de mora")
                return
    
            with st.spinner("Calculando intereses con incremento del 25%..."):
                try:
                    # MEJORADO: Calcular con incremento del 25%
                    promedio_base, promedio_final, datos_periodo = calc.calcular_promedio_periodo_con_incremento(
                        fecha_inicio_mora, fecha_calculo
                    )
            
                    if promedio_base is None:
                        st.error("No se encontraron datos CCP para el período especificado")
                        return
            
                    # Cálculos con la tasa incrementada
                    tasa_anual = promedio_final / 100  # Usar promedio con incremento
                    tasa_diaria = tasa_anual / 365
                    intereses_totales = monto_principal * tasa_diaria * dias_mora
                    total_a_pagar = monto_principal + intereses_totales
            
                    # Calcular desglose mensual
                    df_desglose = calc.calcular_desglose_mensual(monto_principal, fecha_inicio_mora, fecha_calculo, promedio_final)
            
                    # Guardar resultados MEJORADOS con datos_periodo
                    st.session_state.resultado_promedio = {
                        'monto_principal': monto_principal,
                        'fecha_inicio': fecha_inicio_mora,
                        'fecha_sentencia': fecha_sentencia,
                        'fecha_calculo': fecha_calculo,
                        'incluir_sentencia': incluir_sentencia,
                        'dias_mora': dias_mora,
                        'promedio_base': promedio_base,
                        'incremento_25': promedio_base * 0.25,
                        'promedio_final': promedio_final,
                        'tasa_anual': tasa_anual,
                        'tasa_diaria': tasa_diaria,
                        'intereses_totales': intereses_totales,
                        'total_a_pagar': total_a_pagar,
                        'datos_periodo': datos_periodo,  # IMPORTANTE: Incluir datos CCP del período
                        'desglose_mensual': df_desglose
                    }
            
                    st.success("✅ Cálculo completado con incremento del 25%")
                    st.balloons()
            
                except Exception as e:
                    st.error(f"Error en el cálculo: {str(e)}")
                    logger.error(f"Error en cálculo: {e}")
    
    with tab2:
        st.markdown("### 📊 Análisis del Período CCP")
        
        if 'resultado_promedio' in st.session_state:
            resultado = st.session_state.resultado_promedio
            datos_periodo = resultado['datos_periodo']
            
            # Estadísticas del período
            col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)
            
            with col_stat1:
                st.metric("CCP Base", f"{resultado['promedio_base']:.4f}%", help="Promedio sin incremento")
            with col_stat2:
                st.metric("Incremento 25%", f"{resultado['incremento_25']:.4f}%", help="25% del promedio base")
            with col_stat3:
                st.metric("CCP Final", f"{resultado['promedio_final']:.4f}%", help="Promedio + 25%")
            with col_stat4:
                st.metric("Registros", len(datos_periodo))
            
            # Gráfico
            st.markdown("#### 📈 Evolución del CCP en el Período")
            
            chart_data = datos_periodo.copy()
            chart_data['Mes'] = chart_data['Fecha'].dt.strftime('%b %Y')
            
            try:
                st.bar_chart(chart_data.set_index('Mes')['CCP_UDIS'], height=400)
            except Exception as e:
                st.error(f"Error creando gráfico: {str(e)}")
                st.dataframe(chart_data[['Mes', 'CCP_UDIS']], use_container_width=True)
            
            # Tabla con incremento
            st.markdown("#### 📋 Valores CCP Detallados con Incremento")
            
            tabla_display = pd.DataFrame({
                'Mes/Año': datos_periodo['Fecha'].dt.strftime('%B %Y'),
                'CCP Base (%)': datos_periodo['CCP_UDIS'].round(4),
                'Con Incremento 25% (%)': (datos_periodo['CCP_UDIS'] * 1.25).round(4),
                'Diferencia vs Promedio': (datos_periodo['CCP_UDIS'] - resultado['promedio_base']).round(4)
            })
            
            st.dataframe(tabla_display, hide_index=True, use_container_width=True)
            
        else:
            st.info("Realiza un cálculo primero para ver el análisis")
    
    with tab3:
        st.markdown("### 📅 Desglose Mensual Acumulado")
        
        if 'resultado_promedio' in st.session_state:
            resultado = st.session_state.resultado_promedio
            
            if 'desglose_mensual' in resultado and not resultado['desglose_mensual'].empty:
                desglose = resultado['desglose_mensual']
                
                # Resumen del cálculo mensual
                st.markdown("#### 📊 Resumen del Cálculo Mensual")
                
                col_summary1, col_summary2, col_summary3 = st.columns(3)
                
                with col_summary1:
                    st.metric("Capital Inicial", f"${resultado['monto_principal']:,.2f}")
                
                with col_summary2:
                    total_intereses_desglose = desglose['Intereses_Mes'].sum()
                    st.metric("Total Intereses (Desglose)", f"${total_intereses_desglose:,.2f}")
                
                with col_summary3:
                    capital_final = desglose['Capital_Acumulado'].iloc[-1]
                    st.metric("Capital Final", f"${capital_final:,.2f}")
                
                # Tabla de desglose mensual
                st.markdown("#### 📋 Tabla de Progresión Mensual")
                
                # Preparar tabla para mostrar
                tabla_desglose = desglose.copy()
                tabla_desglose['Mes/Año'] = tabla_desglose['Mes'] + ' ' + tabla_desglose['Año'].astype(str)
                tabla_desglose['Capital Inicial'] = tabla_desglose['Capital_Inicial'].apply(lambda x: f"${x:,.2f}")
                tabla_desglose['Intereses del Mes'] = tabla_desglose['Intereses_Mes'].apply(lambda x: f"${x:,.2f}")
                tabla_desglose['Capital Acumulado'] = tabla_desglose['Capital_Acumulado'].apply(lambda x: f"${x:,.2f}")
                
                st.dataframe(
                    tabla_desglose[['Mes/Año', 'Dias_Mes', 'Capital Inicial', 'Intereses del Mes', 'Capital Acumulado']],
                    use_container_width=True,
                    hide_index=True
                )
                
                # Gráfico de progresión
                st.markdown("#### 📈 Gráfico de Progresión del Capital")
                
                try:
                    # Preparar datos para gráfico
                    chart_data = desglose.copy()
                    chart_data['Mes/Año'] = chart_data['Mes'] + ' ' + chart_data['Año'].astype(str)
                    
                    st.line_chart(
                        chart_data.set_index('Mes/Año')['Capital_Acumulado'], 
                        height=400
                    )
                except Exception as e:
                    st.error(f"Error creando gráfico: {str(e)}")
                
                # Desglose detallado expandible
                with st.expander("Ver desglose detallado paso a paso"):
                    desglose_text = "PROGRESIÓN MENSUAL DETALLADA:\n\n"
                    desglose_text += f"Capital inicial: ${resultado['monto_principal']:,.2f}\n"
                    desglose_text += f"Tasa aplicada: {resultado['promedio_final']:.4f}% anual\n"
                    desglose_text += f"Tasa diaria: {resultado['tasa_diaria']:.10f}\n\n"
                    
                    desglose_text += f"{'Mes/Año':<12} {'Días':<5} {'Capital Inicial':<18} {'Intereses':<15} {'Capital Final':<18}\n"
                    desglose_text += f"{'-'*12} {'-'*5} {'-'*18} {'-'*15} {'-'*18}\n"
                    
                    for _, row in desglose.iterrows():
                        mes_año = f"{row['Mes'][:3]} {row['Año']}"
                        desglose_text += f"{mes_año:<12} {row['Dias_Mes']:<5} ${row['Capital_Inicial']:>15,.2f} ${row['Intereses_Mes']:>13,.2f} ${row['Capital_Acumulado']:>15,.2f}\n"
                    
                    desglose_text += f"\n{'='*75}\n"
                    desglose_text += f"TOTAL FINAL: ${capital_final:,.2f}\n"
                    desglose_text += f"INTERESES TOTALES: ${total_intereses_desglose:,.2f}\n"
                    
                    st.text(desglose_text)
                
                # Verificación de cálculos
                st.markdown("#### ✅ Verificación de Cálculos")
                
                col_verif1, col_verif2 = st.columns(2)
                
                with col_verif1:
                    st.info(f"**Método Directo:** ${resultado['intereses_totales']:,.2f}")
                    st.caption("Capital × Tasa diaria × Días totales")
                
                with col_verif2:
                    diferencia = abs(total_intereses_desglose - resultado['intereses_totales'])
                    st.info(f"**Método Mensual:** ${total_intereses_desglose:,.2f}")
                    st.caption("Suma de intereses mensuales")
                
                if diferencia < 1:
                    st.success(f"✅ Cálculos coinciden (diferencia: ${diferencia:.2f})")
                else:
                    st.warning(f"⚠️ Diferencia encontrada: ${diferencia:.2f}")
                    st.caption("La diferencia puede deberse al redondeo en el cálculo mensual")
                
            else:
                st.warning("No hay datos de desglose mensual disponibles")
        
        else:
            st.info("Realiza un cálculo primero para ver el desglose mensual")
    
    with tab4:
        st.markdown("### 📋 Resultados del Cálculo")
        
        if 'resultado_promedio' not in st.session_state:
            st.warning("Primero realiza un cálculo en la pestaña 'Cálculo'")
            return
        
        resultado = st.session_state.resultado_promedio
        conversor = calc.conversor_palabras
        
        # Métricas principales
        col_result1, col_result2, col_result3 = st.columns(3)
        
        with col_result1:
            st.metric(
                "Intereses Moratorios",
                f"${resultado['intereses_totales']:,.2f}",
                delta=f"{(resultado['intereses_totales']/resultado['monto_principal']*100):.1f}% del principal"
            )
        
        with col_result2:
            st.metric(
                "Total a Pagar",
                f"${resultado['total_a_pagar']:,.2f}",
                delta=f"${resultado['intereses_totales']:,.2f} en intereses"
            )
        
        with col_result3:
            st.metric(
                "Tasa Efectiva Total",
                f"{(resultado['intereses_totales']/resultado['monto_principal']*100):.2f}%",
                help="Porcentaje total de intereses sobre el principal"
            )
        
        # Resumen ejecutivo detallado
        st.markdown("---")
        st.markdown("#### 📝 Resumen Ejecutivo")
        
        st.markdown(f"""
        **Fundamento Legal:** Sentencia judicial que condena al pago de intereses legales moratorios con incremento del 25%
        
        **Período de Mora:** Del {resultado['fecha_inicio'].strftime('%d de %B de %Y')} al {resultado['fecha_calculo'].strftime('%d de %B de %Y')} ({resultado['dias_mora']:,} días)
        
        **Tasa Aplicada:**
        - Promedio CCP base: {resultado['promedio_base']:.4f}%
        - Incremento (25%): {resultado['incremento_25']:.4f}%
        - **Tasa final aplicada: {resultado['promedio_final']:.4f}% anual**
        
        **Cálculo:**
        - Monto principal: ${resultado['monto_principal']:,.2f} ({conversor.numero_a_palabras_decimal(resultado['monto_principal'])})
        - Intereses moratorios: ${resultado['intereses_totales']:,.2f} ({conversor.numero_a_palabras_decimal(resultado['intereses_totales'])})
        - **Total a pagar: ${resultado['total_a_pagar']:,.2f} ({conversor.numero_a_palabras_decimal(resultado['total_a_pagar'])})**
        """)
        
        # Comparación con cálculo sin incremento
        st.markdown("#### ⚖️ Comparación Legal")
        
        intereses_sin_incremento = resultado['monto_principal'] * (resultado['promedio_base']/100) / 365 * resultado['dias_mora']
        diferencia_incremento = resultado['intereses_totales'] - intereses_sin_incremento
        
        col_comp1, col_comp2 = st.columns(2)
        
        with col_comp1:
            st.metric(
                "Sin Incremento (Solo CCP)",
                f"${intereses_sin_incremento:,.2f}",
                help=f"Cálculo con {resultado['promedio_base']:.4f}% anual"
            )
        
        with col_comp2:
            st.metric(
                "Con Incremento 25%",
                f"${resultado['intereses_totales']:,.2f}",
                delta=f"+${diferencia_incremento:,.2f}",
                help=f"Cálculo con {resultado['promedio_final']:.4f}% anual"
            )
        
        # Fórmula técnica detallada
        with st.expander("🔬 Detalle Técnico Completo"):
            st.code(f"""
PARÁMETROS TÉCNICOS:
• Monto principal (P): ${resultado['monto_principal']:,.2f}
• Período: {resultado['dias_mora']:,} días ({resultado['dias_mora']/365:.4f} años)

CÁLCULO DEL INCREMENTO SEGÚN SENTENCIA:
• Promedio CCP base: {resultado['promedio_base']:.6f}%
• Incremento 25%: {resultado['promedio_base']:.6f}% × 0.25 = {resultado['incremento_25']:.6f}%
• CCP final: {resultado['promedio_base']:.6f}% + {resultado['incremento_25']:.6f}% = {resultado['promedio_final']:.6f}%

TASAS APLICADAS:
• Tasa anual decimal: {resultado['tasa_anual']:.8f}
• Tasa diaria: {resultado['tasa_diaria']:.10f}

FÓRMULA APLICADA:
Intereses = P × tasa_diaria × días
Intereses = ${resultado['monto_principal']:,.2f} × {resultado['tasa_diaria']:.10f} × {resultado['dias_mora']:,}
Resultado = ${resultado['intereses_totales']:,.2f}

COMPARACIÓN:
Sin incremento: ${intereses_sin_incremento:,.2f}
Con incremento 25%: ${resultado['intereses_totales']:,.2f}
Diferencia: +${diferencia_incremento:,.2f} ({(diferencia_incremento/intereses_sin_incremento*100):.2f}% más)

VERIFICACIÓN ALTERNATIVA:
Método directo: P × (tasa_final × días ÷ 365)
Verificación: ${resultado['monto_principal'] * (resultado['tasa_anual'] * resultado['dias_mora'] / 365):,.2f}
            """, language="text")
        
        # Exportación
        st.markdown("---")
        st.markdown("#### 💾 Exportar Resultados")
        
        datos_excel = {
            'Concepto': [
                'Monto Principal',
                'Fecha Inicio Mora',
                'Fecha Fin Cálculo',
                'Días de Mora',
                'Promedio CCP Base (%)',
                'Incremento 25% (%)',
                'CCP Final Aplicado (%)',
                'Tasa Anual Decimal',
                'Tasa Diaria',
                'Intereses sin Incremento',
                'Intereses con Incremento 25%',
                'Diferencia por Incremento',
                'TOTAL A PAGAR'
            ],
            'Valor': [
                f"${resultado['monto_principal']:,.2f}",
                resultado['fecha_inicio'].strftime('%d/%m/%Y'),
                resultado['fecha_calculo'].strftime('%d/%m/%Y'),
                f"{resultado['dias_mora']:,}",
                f"{resultado['promedio_base']:.4f}%",
                f"{resultado['incremento_25']:.4f}%",
                f"{resultado['promedio_final']:.4f}%",
                f"{resultado['tasa_anual']:.6f}",
                f"{resultado['tasa_diaria']:.10f}",
                f"${intereses_sin_incremento:,.2f}",
                f"${resultado['intereses_totales']:,.2f}",
                f"${diferencia_incremento:,.2f}",
                f"${resultado['total_a_pagar']:,.2f}"
            ]
        }
        
        df_excel = pd.DataFrame(datos_excel)
        
        # Import BytesIO at the top and use a different variable name for the output buffer
        excel_output = BytesIO()
        df_excel.to_excel(excel_output, index=False, sheet_name='Calculo_CCP_Incremento_25')
        excel_data = excel_output.getvalue()
        
        st.download_button(
            label="📊 Descargar Reporte Completo Excel",
            data=excel_data,
            file_name=f"intereses_ccp_incremento25_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        
        # Después del botón de descarga Excel existente, agrega:
        if st.button("📄 Generar Reporte Word Completo", type="secondary", use_container_width=True):
            with st.spinner("Generando reporte Word..."):
                try:
                    # Obtener desglose si existe
                    desglose_data = resultado.get('desglose_mensual', None)
            
                    # Generar documento
                    doc = calc.generar_reporte_word_promedio(resultado, desglose_data)
            
                    # Guardar en memoria usando un nombre diferente para el buffer
                    word_buffer = BytesIO()
                    doc.save(word_buffer)
                    word_buffer.seek(0)
            
                    st.download_button(
                        label="📥 Descargar Reporte Word",
                        data=word_buffer.getvalue(),
                        file_name=f"reporte_promedio_ccp_{datetime.now().strftime('%Y%m%d_%H%M')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
            
                    st.success("✅ Reporte Word generado correctamente")
            
                except Exception as e:
                    st.error(f"Error generando reporte Word: {str(e)}")

if __name__ == "__main__":
    st.warning("Este módulo debe ser ejecutado desde la aplicación principal (app.py)")
    st.info("Para usar el sistema, ejecute: `streamlit run app.py`")