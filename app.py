import io
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Farm Stock & Consumption Agent",
    page_icon="🌱",
    layout="wide",
)

st.title("🌱 Farm Stock & Consumption Agent")
st.caption("Contrôle Stock vs Campogest • Une ferme à la fois")

CATALOGUE_FILE = Path("catalogue_produits.csv")
MODES = ["Journalier", "FIFO", "À définir"]

def load_catalogue():
    if CATALOGUE_FILE.exists():
        try:
            data = pd.read_csv(CATALOGUE_FILE, dtype=str, encoding="utf-8-sig").fillna("")
            required = ["Code produit", "Nom produit", "Unité", "Catégorie", "Mode de contrôle", "Actif"]
            for col in required:
                if col not in data.columns:
                    data[col] = ""
            data["Mode de contrôle"] = data["Mode de contrôle"].where(
                data["Mode de contrôle"].isin(MODES), "À définir"
            )
            return data[required]
        except Exception:
            st.error("Le fichier catalogue_produits.csv existe mais ne peut pas être lu.")
            return pd.DataFrame(columns=["Code produit", "Nom produit", "Unité", "Catégorie", "Mode de contrôle", "Actif"])
    return pd.DataFrame(columns=["Code produit", "Nom produit", "Unité", "Catégorie", "Mode de contrôle", "Actif"])
