import io, re, unicodedata
from datetime import datetime, date
from collections import defaultdict

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Farm Stock Agent", page_icon="🌱", layout="wide")

night_mode = st.toggle("🌙 Mode nuit", value=False, key="farm_night_mode")
if night_mode:
    st.markdown("""
    <style>
    .stApp { background: #101b17; color: #edf5ef; }
    [data-testid="stHeader"] { background: rgba(16,27,23,.85); }
    [data-testid="stSidebar"] { background: #172820; }
    [data-testid="stMetric"] { background: #1d3529; padding: 14px; border-radius: 12px; }
    div[data-testid="stDataFrame"], div[data-testid="stTable"] { border: 1px solid #355444; border-radius: 10px; }
    </style>
    """, unsafe_allow_html=True)
else:
    st.markdown("""
    <style>
    .stApp { background: #f6f8f2; }
    [data-testid="stMetric"] { background: #edf3e9; padding: 14px; border-radius: 12px; }
    </style>
    """, unsafe_allow_html=True)

st.markdown("""
<style>
.farm-life { position: fixed; inset: 0; overflow: hidden; pointer-events: none; z-index: 999; }
.farm-bee { position: absolute; top: 16%; left: -55px; font-size: 25px; animation: bee-fly 34s linear infinite; }
.farm-butterfly { position: absolute; top: 62%; left: -55px; font-size: 27px; animation: butterfly-fly 43s linear infinite; animation-delay: 11s; }
.farm-drop { position: absolute; top: -25px; right: 8%; opacity: 0; font-size: 17px; animation: water-fall 9s ease-in infinite; }
.farm-drop.two { right: 15%; animation-delay: 4.5s; }
@keyframes bee-fly {
  0% { transform: translate(0,0); } 25% { transform: translate(28vw,24px); }
  50% { transform: translate(58vw,-15px); } 75% { transform: translate(88vw,20px); }
  100% { transform: translate(115vw,0); }
}
@keyframes butterfly-fly {
  0% { transform: translate(0,0) rotate(0); } 35% { transform: translate(38vw,-42px) rotate(10deg); }
  70% { transform: translate(78vw,18px) rotate(-10deg); } 100% { transform: translate(115vw,-20px); }
}
@keyframes water-fall {
  0% { transform: translateY(0); opacity: 0; } 20% { opacity: .55; }
  85% { opacity: .55; } 100% { transform: translateY(85vh); opacity: 0; }
}
@media (prefers-reduced-motion: reduce) { .farm-life { display: none; } }
</style>
<div class="farm-life">
  <span class="farm-bee">🐝</span><span class="farm-butterfly">🦋</span>
  <span class="farm-drop">💧</span><span class="farm-drop two">💧</span>
</div>
""", unsafe_allow_html=True)

st.title("🌱 Farm Stock Agent")
st.caption("Gestion agricole des stocks • Contrôle Stock vs Campogest • Journalier / FIFO")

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
    if value is None: return None
    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", str(value))
    if m:
        a, b, y = map(int, m.groups())
        if y < 100: y += 2000
        try: return pd.Timestamp(date(y, b, a))  # dates in stock templates are DD/MM/YYYY
        except ValueError: return None
    return None


def stock_date(ws, rows):
    for row in rows[:7]:
        for v in row:
            d = parse_date(v)
            if d is not None: return d
    # F09 tabs sometimes have only DD-MM in the tab name; the actual date is usually in row 1-4.
    m = re.search(r"^(\d{1,2})-(\d{1,2})$", ws.title.strip())
    if m:
        day, month = map(int, m.groups())
        for row in rows[:7]:
            for v in row:
                if isinstance(v, datetime): return pd.Timestamp(date(v.year, month, day))
        # infer year from a dated sheet in the same workbook is handled by the caller
    return None


def load_stock(upload):
    wb = load_workbook(io.BytesIO(upload.getvalue()), read_only=True, data_only=True)
    records, notes, unresolved = [], [], []
    sheet_days = {}
    # First pass: establish year for F09 tab names that do not carry one.
    for ws in wb.worksheets:
        top = list(ws.iter_rows(min_row=1, max_row=min(7, ws.max_row), values_only=True))
        d = stock_date(ws, top)
        if d is not None: sheet_days[ws.title] = d
    years = [d.year for d in sheet_days.values()]
    inferred_year = max(set(years), key=years.count) if years else datetime.now().year
    for ws in wb.worksheets:
        top = list(ws.iter_rows(min_row=1, max_row=min(8, ws.max_row), values_only=True))
        day = sheet_days.get(ws.title)
        if day is None:
            m = re.search(r"^(\d{1,2})-(\d{1,2})", ws.title.strip())
            if m:
                dd, mm = map(int, m.groups())
                try: day = pd.Timestamp(date(inferred_year, mm, dd))
                except ValueError: pass
        header_idx = None
        for i, row in enumerate(top):
            joined = " ".join(norm(v) for v in row if v is not None)
            if "DESIGNATIONS" in joined and ("STOCK" in joined or "SORTIE" in joined):
                header_idx = i
                break
        if header_idx is None:
            notes.append(f"{ws.title}: en-tête DESIGNATIONS introuvable")
            continue
        if day is None:
            notes.append(f"{ws.title}: date introuvable")
            continue
        header = [norm(v) for v in top[header_idx]]
        def col_contains(*terms, default=None):
            for j, h in enumerate(header):
                if all(t in h for t in terms): return j
            return default
        product_col = col_contains("DESIGNATIONS", default=0)
        unit_col = col_contains("U M", default=1)
        opening_col = col_contains("STOCK", "INICIAL", default=2)
        entry_col = col_contains("ENTREE", default=3)
        sortie_col = col_contains("SORTIE", default=5)
        closing_col = col_contains("STOCK", "FINAL", default=7)
        max_col = max(product_col, unit_col, opening_col, entry_col, sortie_col, closing_col) + 1
        for row in ws.iter_rows(min_row=header_idx + 2, max_col=max_col, values_only=True):
            product = row[product_col] if product_col < len(row) else None
            if product is None or not str(product).strip(): continue
            key = norm(product)
            if key in {"TOTAL", "TOTAUX", "OBSERVATION", "OBSERVATIONS"}: continue
            get = lambda idx: row[idx] if idx is not None and idx < len(row) else None
            opening, entry, sortie, closing = map(number, [get(opening_col), get(entry_col), get(sortie_col), get(closing_col)])
            if any(abs(x) > 1e-12 for x in (opening, entry, sortie, closing)):
                records.append({"Date": day, "Produit Stock": str(product).strip(), "Produit clé": key,
                                "Unité Stock": str(get(unit_col) or "").strip(), "Stock initial": opening,
                                "Entrée Stock": entry, "Sortie Stock": sortie, "Stock final": closing,
                                "Feuille": ws.title})
    wb.close()
    df = pd.DataFrame(records)
    if not df.empty:
        duplicates = df.groupby(["Date", "Produit clé"]).size()
        for (d, p), n in duplicates[duplicates > 1].items():
            notes.append(f"{d:%d/%m/%Y} — {p}: {n} lignes Stock pour le même produit (quantités additionnées).")
    return df, notes


def load_conso(upload):
    raw = upload.getvalue()
    engine = "xlrd" if upload.name.lower().endswith(".xls") else None
    # Campogest files may contain a pivot/summary sheet before the real data sheet.
    # Read every sheet and keep only sheets containing the required detail columns.
    sheets = pd.read_excel(io.BytesIO(raw), sheet_name=None, engine=engine)
    required = ["FechaActuacion", "CodigoFinca", "Nombre", "Consumo"]
    valid = []
    inspected = []
    for sheet_name, frame in sheets.items():
        frame.columns = [str(c).strip() for c in frame.columns]
        inspected.append(f"{sheet_name}: {', '.join(frame.columns.astype(str))}")
        if all(c in frame.columns for c in required):
            valid.append(frame)
    if not valid:
        raise ValueError(
            "Aucune feuille Campogest ne contient les colonnes requises "
            f"({', '.join(required)}). Feuilles détectées : " + " | ".join(inspected)
        )
    data = pd.concat(valid, ignore_index=True)
    data.columns = [str(c).strip() for c in data.columns]
    data["Date"] = pd.to_datetime(data["FechaActuacion"], errors="coerce", dayfirst=True).dt.normalize()
    data["Ferme"] = data["CodigoFinca"].fillna("").astype(str).str.strip().str.upper()
    data["Produit Campogest"] = data["Nombre"].fillna("").astype(str).str.strip()
    data["Produit clé"] = data["Produit Campogest"].map(norm)
    data["Consommation"] = pd.to_numeric(data["Consumo"], errors="coerce").fillna(0.0)
    data["Unité Campogest"] = data["CodigoUnidadMedida"].fillna("").astype(str).str.strip() if "CodigoUnidadMedida" in data else ""
    data["Type Campogest"] = data["TipoActuacion"].fillna("").astype(str).str.strip() if "TipoActuacion" in data else ""
    return data[data["Date"].notna() & data["Produit clé"].ne("")].copy()


def make_catalogue(stock, conso, base=None):
    names = set(stock["Produit clé"].dropna()) | set(conso["Produit clé"].dropna())
    display = {}
    for _, r in stock.iterrows(): display.setdefault(r["Produit clé"], r["Produit Stock"])
    for _, r in conso.iterrows(): display.setdefault(r["Produit clé"], r["Produit Campogest"])
    saved = {}
    if base is not None and not base.empty:
        for _, r in base.iterrows():
            key = norm(r.get("Nom produit", r.get("Produit", "")))
            if key: saved[key] = r
    rows = []
    for key in sorted(names):
        old = saved.get(key)
        label = str(old.get("Nom produit", old.get("Produit", display[key]))) if old is not None else display[key]
        if old is not None:
            mode = str(old.get("Mode de contrôle", "À définir"))
            category = str(old.get("Catégorie", ""))
            code = str(old.get("Code produit", ""))
            unit = str(old.get("Unité", ""))
            active = str(old.get("Actif", "Oui"))
        elif key in {norm(x) for x in FIFO_DEFAULTS}:
            mode, category, code, unit, active = "FIFO", "ABONOS", "", "", "Oui"
        elif key in {norm(x) for x in DAILY_DEFAULTS}:
            mode, category, code, unit, active = "Journalier", "ABONOS", "", "", "Oui"
        else:
            types = conso.loc[conso["Produit clé"].eq(key), "Type Campogest"].astype(str).str.upper().tolist()
            mode = "Journalier" if any(t.startswith("#C016") for t in types) else "À définir"
            category, code, unit, active = ("FITOSANITARIOS" if mode == "Journalier" else ""), "", "", "Oui"
        rows.append({"Code produit": code, "Produit": label, "Unité": unit, "Catégorie": category,
                     "Mode de contrôle": mode if mode in MODES else "À définir", "Nom Campogest alternatif": "", "Actif": active})
    return pd.DataFrame(rows)


def apply_aliases(stock, conso, catalogue):
    alias_to_key, code_to_key = {}, {}
    for _, r in catalogue.iterrows():
        key = norm(r["Produit"])
        alt = norm(r.get("Nom Campogest alternatif", ""))
        code = str(r.get("Code produit", "")).strip().upper()
        if key: alias_to_key[key] = key
        if alt: alias_to_key[alt] = key
        if code: code_to_key[code] = key
    s, c = stock.copy(), conso.copy()
    s["Clé contrôle"] = s["Produit clé"].map(lambda x: alias_to_key.get(x, x))
    c["Clé contrôle"] = c["Produit clé"].map(lambda x: alias_to_key.get(x, x))
    if "Codigo1" in c.columns:
        code_key = c["Codigo1"].fillna("").astype(str).str.strip().str.upper().map(code_to_key)
        c["Clé contrôle"] = code_key.where(code_key.notna(), c["Clé contrôle"])
    return s, c


def compare_month(stock_all, conso_all, catalogue, farm, start, end, tolerance,
                  fifo_review_pct=5.0, fifo_critical_pct=10.0):
    """Compare daily products by date; compare FIFO cumulatively once at period end."""
    s_all, c_all = apply_aliases(stock_all, conso_all[conso_all["Ferme"].eq(farm)], catalogue)
    active_catalogue = catalogue.copy()
    if "Actif" in active_catalogue.columns:
        active_catalogue = active_catalogue[active_catalogue["Actif"].fillna("Oui").astype(str).str.strip().str.lower().ne("non")]
    modes = dict(zip(active_catalogue["Produit"].map(norm), active_catalogue["Mode de contrôle"]))
    aliases = {
        norm(r.get("Nom Campogest alternatif", "")): norm(r["Produit"])
        for _, r in active_catalogue.iterrows()
        if norm(r.get("Nom Campogest alternatif", ""))
    }
    modes2 = {aliases.get(k, k): v for k, v in modes.items()}
    labels = {norm(r["Produit"]): r["Produit"] for _, r in active_catalogue.iterrows()}

    s_period = s_all[s_all["Date"].between(pd.Timestamp(start), pd.Timestamp(end))].copy()
    c_period = c_all[c_all["Date"].between(pd.Timestamp(start), pd.Timestamp(end))].copy()
    s_period = s_period[s_period["Clé contrôle"].map(modes2).notna()]
    c_period = c_period[c_period["Clé contrôle"].map(modes2).notna()]

    anomalies, fifo_tracking, fifo_summary = [], [], []
    keys = sorted(set(s_period["Clé contrôle"]) | set(c_period["Clé contrôle"]))

    for key in keys:
        mode = modes2.get(key, "À définir")
        if mode == "À définir":
            continue

        ss = s_period[s_period["Clé contrôle"].eq(key)].groupby("Date")["Sortie Stock"].sum().sort_index()
        cc = c_period[c_period["Clé contrôle"].eq(key)].groupby("Date")["Consommation"].sum().sort_index()

        if mode == "Journalier":
            for day in sorted(set(ss.index) | set(cc.index)):
                sq, cq = float(ss.get(day, 0)), float(cc.get(day, 0))
                diff = sq - cq
                if abs(diff) > tolerance:
                    status = (
                        "Sortie Stock sans Campogest" if sq and not cq
                        else ("Campogest sans sortie Stock" if cq and not sq else "Écart quantité")
                    )
                    anomalies.append({
                        "Ferme": farm, "Date": day, "Produit": labels.get(key, key),
                        "Mode": mode, "Sortie Stock": sq, "Consommation Campogest": cq,
                        "Écart Stock - Campogest": diff, "Statut": status
                    })

        elif mode == "FIFO":
            cum_s = cum_c = 0.0
            for day in sorted(set(ss.index) | set(cc.index)):
                sortie = float(ss.get(day, 0))
                conso = float(cc.get(day, 0))
                cum_s += sortie
                cum_c += conso
                balance = cum_s - cum_c
                fifo_tracking.append({
                    "Ferme": farm, "Date": day, "Produit": labels.get(key, key),
                    "Sortie Stock du jour": sortie, "Consommation du jour": conso,
                    "Sortie Stock cumulée": cum_s, "Consommation cumulée": cum_c,
                    "Solde FIFO disponible": balance
                })

            # One final status per FIFO product, not one repeated alert for every day.
            gap = max(0.0, cum_c - cum_s)
            denominator = max(cum_s, cum_c, 1e-12)
            gap_pct = (gap / denominator) * 100 if gap else 0.0
            if gap == 0 or gap_pct <= fifo_review_pct:
                status = "Conforme"
            elif gap_pct <= fifo_critical_pct:
                status = "À vérifier"
            else:
                status = "Écart important"

            fifo_summary.append({
                "Ferme": farm, "Produit": labels.get(key, key), "Mode": "FIFO",
                "Sortie Stock cumulée": cum_s, "Consommation cumulée": cum_c,
                "Manque Stock cumulé": gap, "Écart (%)": round(gap_pct, 2),
                "Statut": status
            })
            if status != "Conforme":
                anomalies.append({
                    "Ferme": farm, "Date contrôle": pd.Timestamp(end),
                    "Produit": labels.get(key, key), "Mode": "FIFO",
                    "Sortie Stock cumulée": cum_s, "Consommation cumulée": cum_c,
                    "Manque Stock cumulé": gap, "Écart (%)": round(gap_pct, 2),
                    "Statut": status
                })

    return (
        pd.DataFrame(anomalies), s_period, c_period,
        pd.DataFrame(fifo_tracking), pd.DataFrame(fifo_summary)
    )


def read_catalogue_file():
    try:
        df = pd.read_csv(CATALOGUE_FILE, dtype=str).fillna("")
        if "Nom produit" in df.columns or "Produit" in df.columns: return df
    except Exception: pass
    return None


st.markdown("### 1. Importer les fichiers")
left, right = st.columns(2)
with left: stock_file = st.file_uploader("Stock de la ferme (.xlsx / .xlsm)", type=["xlsx", "xlsm"])
with right: conso_file = st.file_uploader("Campogest (.xls / .xlsx)", type=["xls", "xlsx"])

if stock_file and conso_file:
    try:
        with st.spinner("Lecture des fichiers Stock et Campogest…"):
            stock_data, stock_notes = load_stock(stock_file)
            conso_data = load_conso(conso_file)
        if stock_data.empty: st.error("Aucune ligne Stock exploitable détectée. Vérifiez les feuilles et les en-têtes."); st.stop()
        if conso_data.empty: st.error("Aucune ligne Campogest exploitable détectée."); st.stop()
        farms = sorted(conso_data["Ferme"].dropna().unique().tolist())
        farm = st.selectbox("2. Choisir une seule ferme", farms, index=0)
        conso_farm = conso_data[conso_data["Ferme"].eq(farm)].copy()
        periods = sorted(conso_farm["Date"].dt.to_period("M").unique())
        latest_idx = len(periods) - 1
        period = st.selectbox("3. Mois à contrôler", periods, index=latest_idx, format_func=lambda p: p.strftime("%m/%Y"))
        month_start = period.to_timestamp().date()
        month_end = (period + 1).to_timestamp().date() - pd.Timedelta(days=1)
        base = read_catalogue_file()
        detected = make_catalogue(stock_data, conso_farm, base)
        st.markdown("### 4. Catalogue et modes de contrôle")
        st.caption("Les produits nouvellement détectés restent « À définir ». Modifiez les modes avant l'analyse.")
        edited = st.data_editor(detected, use_container_width=True, hide_index=True, num_rows="dynamic",
            column_config={"Code produit": st.column_config.TextColumn(disabled=True),
                           "Mode de contrôle": st.column_config.SelectboxColumn(options=MODES, required=True),
                           "Produit": st.column_config.TextColumn(required=True),
                           "Nom Campogest alternatif": st.column_config.TextColumn(help="Nom alternatif exact dans Campogest, si différent."),
                           "Actif": st.column_config.SelectboxColumn(options=["Oui", "Non"])}, key="catalogue_editor_v2")
        csv_bytes = edited.to_csv(index=False).encode("utf-8-sig")
        st.download_button("Télécharger le catalogue mis à jour (CSV)", csv_bytes, "catalogue_produits.csv", "text/csv")
        st.info("Pour conserver vos changements après une nouvelle session : téléchargez ce CSV puis remplacez catalogue_produits.csv dans le dépôt GitHub FarmStockAgentV2.")
        st.markdown("### 5. Période et règles de contrôle")
        available_dates = conso_farm["Date"].dropna()
        latest_date = min(available_dates.max().date(), month_end)
        first_date = max(month_start, available_dates.min().date())
        control_date = st.date_input(
            "Date d'arrêté du contrôle",
            value=latest_date,
            min_value=first_date,
            max_value=month_end
        )
        tolerance = st.number_input(
            "Tolérance absolue Journalier (unité du produit)",
            min_value=0.0, value=0.001, step=0.001, format="%.3f"
        )
        x1, x2 = st.columns(2)
        with x1:
            fifo_review_pct = st.number_input("FIFO : seuil À vérifier (%)", min_value=0.0, max_value=50.0, value=5.0, step=1.0)
        with x2:
            fifo_critical_pct = st.number_input("FIFO : seuil Écart important (%)", min_value=0.1, max_value=100.0, value=10.0, step=1.0)
        if fifo_critical_pct <= fifo_review_pct:
            st.warning("Le seuil Écart important doit être supérieur au seuil À vérifier.")
        st.info(
            "Pour un contrôle FIFO hebdomadaire ou tous les 15 jours, les deux fichiers importés "
            "doivent contenir les mouvements cumulés depuis le début du mois jusqu'à la date d'arrêté. "
            "Le contrôle FIFO affiche un seul statut final par produit, sans répéter la même alerte chaque jour."
        )
        if st.button("Lancer l'analyse", type="primary", disabled=(fifo_critical_pct <= fifo_review_pct)):
            result = compare_month(
                stock_data, conso_farm, edited, farm, month_start, control_date,
                tolerance, fifo_review_pct, fifo_critical_pct
            )
            st.session_state["result_v2"] = (result, farm, month_start, control_date, edited.copy())
        if "result_v2" in st.session_state:
            (anomalies, stock_month, conso_month, fifo_tracking, fifo_summary), rfarm, rstart, rend, used_catalogue = st.session_state["result_v2"]
            if rfarm == farm and rstart == month_start and rend == control_date:
                a, b, c, d = st.columns(4)
                a.metric("Lignes Stock", len(stock_month))
                b.metric("Lignes Campogest", len(conso_month))
                c.metric("Produits classés", int(used_catalogue["Mode de contrôle"].isin(["Journalier", "FIFO"]).sum()))
                d.metric("Alertes", len(anomalies))
                st.markdown("### Résumé FIFO")
                if fifo_summary.empty:
                    st.caption("Aucun produit FIFO classé sur cette période.")
                else:
                    st.dataframe(fifo_summary, use_container_width=True, hide_index=True)
                st.markdown("### Anomalies à examiner")
                if anomalies.empty:
                    st.success("Aucune anomalie au-dessus des seuils choisis.")
                else:
                    st.dataframe(anomalies, use_container_width=True, hide_index=True)
                with st.expander(f"Suivi FIFO détaillé — {len(fifo_tracking)} lignes"):
                    st.dataframe(fifo_tracking, use_container_width=True, hide_index=True)
                undefined = used_catalogue[used_catalogue["Mode de contrôle"].eq("À définir")]
                with st.expander(f"Produits à définir ({len(undefined)})"):
                    st.dataframe(undefined[["Produit", "Catégorie", "Mode de contrôle"]], use_container_width=True, hide_index=True)
                out = io.BytesIO()
                with pd.ExcelWriter(out, engine="openpyxl") as writer:
                    anomalies.to_excel(writer, sheet_name="Anomalies", index=False)
                    fifo_summary.to_excel(writer, sheet_name="Resume FIFO", index=False)
                    stock_month.to_excel(writer, sheet_name="Stock période", index=False)
                    conso_month.to_excel(writer, sheet_name="Campogest période", index=False)
                    fifo_tracking.to_excel(writer, sheet_name="Suivi FIFO", index=False)
                    undefined.to_excel(writer, sheet_name="A definir", index=False)
                    used_catalogue.to_excel(writer, sheet_name="Catalogue", index=False)
                st.download_button(
                    "Télécharger le rapport Excel", out.getvalue(),
                    f"Controle_{farm}_{month_start:%Y_%m}_au_{control_date:%Y%m%d}.xlsx",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        if stock_notes:
            with st.expander(f"Avertissements de lecture Stock ({len(stock_notes)})"):
                st.write(stock_notes[:150])
        with st.expander("Règles appliquées"):
            st.markdown("""
- **Journalier** : compare les sorties Stock et consommations Campogest à la même date.
- **FIFO** : cumule les sorties et consommations depuis le début du mois jusqu'à la date d'arrêté. Le solde positif reste disponible. Une seule ligne de statut FIFO est produite par produit à la fin de la période.
- **FIFO — Conforme** : écart inférieur ou égal au seuil de vérification.
- **FIFO — À vérifier** : écart supérieur au seuil de vérification et inférieur ou égal au seuil important.
- **FIFO — Écart important** : écart supérieur au seuil important.
- **À définir** : aucun contrôle automatique tant que le mode n'est pas choisi.
- Les fichiers importés doivent couvrir la période cumulée depuis le début du mois pour que le FIFO soit fiable.
            """)
    except Exception as exc:
        st.error(f"Erreur : {type(exc).__name__}: {exc}")
else:
    st.info("Ajoutez les deux fichiers pour commencer : Stock de la ferme + Campogest.")
