# ⚖️ Calculadora Legal (Mora y CCP)

Este proyecto es una aplicación web construida con Streamlit que proporciona dos calculadoras especializadas para el ámbito legal y financiero en México, basadas en la normativa del Banco de México (Banxico).

## Calculadoras Incluidas

### 1. Calculadora de Mora (Artículo 276 LISF)
Calcula la indemnización por mora conforme al Artículo 276 de la Ley de Instituciones de Seguros y de Fianzas.
* Convierte la suerte principal de **Pesos (MXN) a UDIs** en la fecha de vencimiento.
* Calcula los intereses moratorios mes a mes aplicando el **CCP-UDIs + 25%** (Factor 1.25).
* Maneja fechas de vencimiento y fechas de sentencia (con plazo de 30 días).
* Genera un reporte detallado en **Word (.docx)** con el desglose matemático.

### 2. Calculadora Promedio CCP + 25%
Calcula intereses moratorios basados en el **promedio del CCP** (Costo de Captación a Plazo) durante un período específico, más un **incremento judicial del 25%**.
* Ideal para sentencias que ordenan el pago sobre el promedio CCP y no mes a mes.
* Calcula el promedio base del CCP en el rango de fechas.
* Aplica el incremento del 25% a ese promedio.
* Calcula los intereses totales y el desglose mensual.
* Genera reportes en **Word (.docx)** y **Excel (.xlsx)**.

## 📦 Archivos de Datos Requeridos

Para que la aplicación funcione, necesita los archivos de datos oficiales de Banxico:
* `UDIS.xlsx`: Histórico del valor de las Unidades de Inversión.
* `CCP.xlsx`: Histórico del Costo de Captación a Plazo (SF285).

*Nota: La aplicación busca estos archivos en la misma carpeta donde se ejecuta.*

## 🚀 Instalación y Ejecución

**1. Clona el repositorio:**
```bash
git clone [https://github.com/tu-usuario/tu-repositorio.git](https://github.com/tu-usuario/tu-repositorio.git)
cd tu-repositorio
```

**2. Crea un entorno virtual (Recomendado):**
```bash
python -m venv venv
source venv/bin/activate  # En Windows: venv\Scripts\activate
```

**3. Instala las dependencias:**
```bash
pip install -r requirements.txt
```

**4. Ejecuta la aplicación Streamlit:**
```bash
streamlit run app.py
```

**5. Abre tu navegador** y ve a `http://localhost:8501`.