# app.py
import streamlit as st
from calculadora_mora_manager import run_calculadora_mora_ui
from calculadora_promedio_manager import run_calculadora_promedio_ccp_ui

# Configuración de la página
st.set_page_config(
    page_title="Calculadora Legal",
    page_icon="⚖️",
    layout="wide"
)

# Definir las "páginas" o calculadoras
PAGES = {
    "Calculadora de Mora (Art. 276)": run_calculadora_mora_ui,
    "Calculadora Promedio CCP + 25%": run_calculadora_promedio_ccp_ui
}

# Crear la barra lateral de navegación
st.sidebar.title('Navegación de Calculadoras')
selection = st.sidebar.radio("Seleccione una calculadora:", list(PAGES.keys()))

# Cargar la página seleccionada
page = PAGES[selection]
page()