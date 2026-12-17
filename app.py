"""Entrada Streamlit para o dashboard histórico da Mega-Sena."""

from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

from mega_dashboard import build_analysis, load_draws, render_page


PROJECT_ROOT = Path(__file__).resolve().parent
SOURCE = PROJECT_ROOT / "data" / "Mega-Sena.xlsx"


st.set_page_config(
    page_title="Mega-Sena · Dashboard histórico",
    page_icon="🎲",
    layout="wide",
    initial_sidebar_state="collapsed",
)


@st.cache_data(show_spinner="Carregando histórico da Mega-Sena...")
def load_analysis(source_path: str) -> dict:
    source = Path(source_path)
    draws = load_draws(source)
    analysis = build_analysis(draws, source)
    analysis["source"] = "data/Mega-Sena.xlsx"
    return analysis


if not SOURCE.exists():
    st.error("Arquivo de dados não encontrado: data/Mega-Sena.xlsx")
    st.stop()


analysis = load_analysis(str(SOURCE))
page = render_page(analysis)
components.html(page, height=2600, scrolling=True)
