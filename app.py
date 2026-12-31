import io, re, unicodedata, html
from difflib import SequenceMatcher
from datetime import datetime, date
from collections import defaultdict

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Farm Stock Agent Pro", page_icon=":material/agriculture:", layout="wide")

CATALOGUE_FILE = "catalogue_produits.csv"
MODES = ["Journalier", "FIFO", "À définir"]
FIFO_DEFAULTS = {"SULFATE POTASSIQUE", "SULFATE DE POTASSE", "SEQUESTRENE", "SULFATE DE CUIVRE", "MAHAMIX", "OLIGO MIX EDTA", "OLIGO MIX", "ACIDE NITRIQUE", "ACIDE PHOSPHORIQUE", "NITRATO AMONICO", "NITRATO DE CALCIO", "NITRATO POTASICO"}
DAILY_DEFAULTS = {"UREA 46%", "UREE 46%", "VIVOSOL"}


def norm(value):
    if value is None or pd.isna(value): return ""
    s = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
    s = s.upper().replace("%", " % ")
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9]+", " ", s)).strip()


def number(value):
    if value is None or (isinstance(value, float) and pd.isna(value)) or str(value).strip() == "": return 0.0
    if isinstance(value, (int, float)): return float(value)
    try: return float(str(value).strip().replace(" ", "").replace(",", "."))
    except Exception: return 0.0


def parse_date(value):
    if isinstance(value, (datetime, date, pd.Timestamp)): return pd.Timestamp(value).normalize()
