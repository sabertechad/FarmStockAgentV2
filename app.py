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
FIFO_DEFAULTS = {"SULFATE POTASSIQUE", "SULFATE DE POTASSE", "SEQUESTRENE", "SULFATE DE CUIVRE", "MAHAMIX", "OLIGO MIX EDTA"}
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
    """Read every recognizable stock table in every worksheet, not just the first table."""
    raw = upload.getvalue()
    wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    records, notes = [], []
    sheet_days = {}
    for ws in wb.worksheets:
        top = list(ws.iter_rows(min_row=1, max_row=min(12, ws.max_row), values_only=True))
        d = stock_date(ws, top)
        if d is not None:
            sheet_days[ws.title] = d
    years = [d.year for d in sheet_days.values()]
    inferred_year = max(set(years), key=years.count) if years else datetime.now().year

    for ws in wb.worksheets:
        max_col = ws.max_column or 1
        rows = ws.iter_rows(min_row=1, values_only=True)
        current_header = None
        current_day = sheet_days.get(ws.title)
        if current_day is None:
            m = re.search(r"^(\d{1,2})-(\d{1,2})", ws.title.strip())
            if m:
                dd, mm = map(int, m.groups())
                try: current_day = pd.Timestamp(date(inferred_year, mm, dd))
                except ValueError: pass
        table_rows = []

        def flush_table(header, data_rows, day, table_no):
            if header is None: return
            headers = [norm(v) for v in header]
            def find_col(pred, default=None):
                return next((j for j, h in enumerate(headers) if pred(h)), default)
            product_col = find_col(lambda h: "DESIGNATION" in h or "NOMBRE" in h, 0)
            unit_col = find_col(lambda h: h in ("U M", "UM", "UNITE", "UNIDAD"), 1)
            opening_col = find_col(lambda h: "INITIAL" in h or "INICIAL" in h, 2)
            entry_col = find_col(lambda h: "ENTREE" in h or "ENTRADA" in h, 3)
            sortie_col = find_col(lambda h: "SORTIE" in h or "SALIDA" in h, 5)
            closing_col = find_col(lambda h: "FINAL" in h, 6)
            if sortie_col is None or product_col is None:
                notes.append(f"{ws.title} / tableau {table_no}: colonne produit ou sortie introuvable")
                return
            if day is None:
                notes.append(f"{ws.title} / tableau {table_no}: date introuvable")
                return
            for row_no, row in data_rows:
                get = lambda idx: row[idx] if idx is not None and idx < len(row) else None
                product = get(product_col)
                if product is None or not str(product).strip():
                    continue
                key = norm(product)
                if key in {"TOTAL", "TOTAUX", "OBSERVATION", "OBSERVATIONS", "DESIGNATIONS"}:
                    continue
                opening, entry, sortie, closing = map(number, [get(opening_col), get(entry_col), get(sortie_col), get(closing_col)])
                if any(abs(x) > 1e-12 for x in (opening, entry, sortie, closing)):
                    records.append({"Date": day, "Produit Stock": str(product).strip(), "Produit clé": key,
                                    "Unité Stock": str(get(unit_col) or "").strip(), "Stock initial": opening,
                                    "Entrée Stock": entry, "Sortie Stock": sortie, "Stock final": closing,
                                    "Feuille": ws.title, "Ligne Excel": row_no})

        table_no = 0
        for row_no, row in enumerate(rows, start=1):
            vals = tuple(row) if row else tuple()
            joined = " ".join(norm(v) for v in vals if v is not None)
            is_header = "DESIGNATION" in joined and ("SORTIE" in joined or "SALIDA" in joined)
            if is_header:
                if current_header is not None:
                    flush_table(current_header, table_rows, current_day, table_no)
                current_header = vals
                table_rows = []
                table_no += 1
            elif current_header is not None:
                # stop at a clearly separate report/footer section only when another header is found;
                # blank lines are retained harmlessly and ignored by the product check.
                table_rows.append((row_no, vals))
        if current_header is not None:
            flush_table(current_header, table_rows, current_day, table_no)
        elif ws.max_row:
            notes.append(f"{ws.title}: aucun tableau Stock reconnu (en-tête DESIGNATIONS / SORTIE)")

    wb.close()
    df = pd.DataFrame(records)
    if not df.empty:
        duplicates = df.groupby(["Date", "Produit clé"]).size()
        for (d, product), n in duplicates[duplicates > 1].items():
            notes.append(f"{d:%d/%m/%Y} — {product}: {n} lignes Stock trouvées (elles seront additionnées).")
    return df, notes

def load_conso(upload):
    """Read Campogest detail sheets, accept common header variants, and aggregate early."""
    raw = upload.getvalue()
    engine = "xlrd" if upload.name.lower().endswith(".xls") else "openpyxl"
    book = pd.ExcelFile(io.BytesIO(raw), engine=engine)
    required_aliases = {
        "FechaActuacion": {"FECHAACTUACION", "FECHA ACTUACION", "FECHA", "DATE", "FECHA ACTUACION"},
        "CodigoFinca": {"CODIGOFINCA", "CODIGO FINCA", "FINCA", "CODIGO EXPLOTACION", "FARM"},
        "Nombre": {"NOMBRE", "NOMBRE PRODUCTO", "PRODUCTO", "ARTICULO", "ARTICULO NOMBRE"},
        "Consumo": {"CONSUMO", "CANTIDAD", "CANTIDAD CONSUMIDA", "QUANTITY"},
    }
    optional_aliases = {
        "CodigoUnidadMedida": {"CODIGOUNIDADMEDIDA", "CODIGO UNIDAD MEDIDA", "UNIDAD", "UM"},
        "TipoActuacion": {"TIPOACTUACION", "TIPO ACTUACION", "TIPO"},
        "Codigo1": {"CODIGO1", "CODIGO", "COD PRODUCTO", "CODIGOPRODUCTO"},
    }
    frames, notes = [], []
    for sheet_name in book.sheet_names:
        try:
            header = pd.read_excel(book, sheet_name=sheet_name, nrows=0)
            original = list(header.columns)
            normalized = {norm(c).replace(" ", ""): c for c in original}
            mapping = {}
            for target, aliases in required_aliases.items():
                found = next((normalized.get(norm(a).replace(" ", "")) for a in aliases
                              if normalized.get(norm(a).replace(" ", "")) is not None), None)
                if found is None: break
                mapping[target] = found
            if len(mapping) != 4:
                notes.append(f"{sheet_name}: feuille ignorée, colonnes obligatoires non reconnues")
                continue
            for target, aliases in optional_aliases.items():
                found = next((normalized.get(norm(a).replace(" ", "")) for a in aliases
                              if normalized.get(norm(a).replace(" ", "")) is not None), None)
                if found is not None: mapping[target] = found
            selected = list(dict.fromkeys(mapping.values()))
            frame = pd.read_excel(book, sheet_name=sheet_name, usecols=selected)
            frame = frame.rename(columns={source: target for target, source in mapping.items()})
            frame["Date"] = pd.to_datetime(frame["FechaActuacion"], errors="coerce", dayfirst=True).dt.normalize()
            frame["Ferme"] = frame["CodigoFinca"].fillna("").astype(str).str.strip().str.upper()
            frame["Produit Campogest"] = frame["Nombre"].fillna("").astype(str).str.strip()
            frame["Produit clé"] = frame["Produit Campogest"].map(norm)
            frame["Consommation"] = pd.to_numeric(frame["Consumo"].astype(str).str.replace(",", ".", regex=False), errors="coerce").fillna(0.0)
            frame["Unité Campogest"] = frame["CodigoUnidadMedida"].fillna("").astype(str).str.strip() if "CodigoUnidadMedida" in frame else ""
            frame["Type Campogest"] = frame["TipoActuacion"].fillna("").astype(str).str.strip() if "TipoActuacion" in frame else ""
            frame["Codigo1"] = frame["Codigo1"].fillna("").astype(str).str.strip() if "Codigo1" in frame else ""
            frame = frame[frame["Date"].notna() & frame["Produit clé"].ne("") & frame["Ferme"].ne("")]
            if not frame.empty: frames.append(frame[["Date", "Ferme", "Produit Campogest", "Produit clé", "Consommation", "Unité Campogest", "Type Campogest", "Codigo1"]])
            notes.append(f"{sheet_name}: {len(frame):,} lignes détaillées retenues".replace(",", " "))
        except Exception as exc:
            notes.append(f"{sheet_name}: erreur de lecture — {exc}")
    book.close()
    if not frames:
        raise ValueError("Aucune feuille Campogest exploitable. " + " | ".join(notes))
    data = pd.concat(frames, ignore_index=True)
    data.attrs["notes"] = notes
    return data

def split_aliases(value):
    """Read several Campogest names stored in one CSV cell, separated by ; or newlines."""
    if value is None or pd.isna(value): return []
    return [x.strip() for x in re.split(r"[;\n|]+", str(value)) if x.strip()]


def catalogue_maps(base):
    alias_to_key = {}
    canonical = []
    if base is None or base.empty: return alias_to_key, canonical
    for _, r in base.iterrows():
        name = str(r.get("Produit", r.get("Nom produit", ""))).strip()
        key = norm(name)
        if not key: continue
        canonical.append(key)
        alias_to_key[key] = key
        for alias in split_aliases(r.get("Noms alternatifs Campogest", r.get("Nom Campogest alternatif", ""))):
            alias_to_key[norm(alias)] = key
    return alias_to_key, canonical


def resolve_key(raw_key, alias_to_key, canonical):
    if raw_key in alias_to_key: return alias_to_key[raw_key]
    # Conservative typo matching: only long names and very close spellings are auto-merged.
    if len(raw_key) >= 7 and canonical:
        candidates = [(SequenceMatcher(None, raw_key, candidate).ratio(), candidate) for candidate in canonical]
        score, best = max(candidates, default=(0, ""))
        if score >= 0.94:
            return alias_to_key.get(best, best)
    return raw_key


def make_catalogue(stock, conso, base=None):
    saved = {}
    if base is not None and not base.empty:
        for _, r in base.iterrows():
            key = norm(r.get("Produit", r.get("Nom produit", "")))
            if key: saved[key] = r
    alias_to_key, canonical = catalogue_maps(base)
    observed = {}
    for _, r in stock.iterrows():
        raw = r["Produit clé"]
        key = resolve_key(raw, alias_to_key, canonical)
        observed.setdefault(key, {"display": r["Produit Stock"], "aliases": set()})
        if raw != key: observed[key]["aliases"].add(r["Produit Stock"])
    for _, r in conso.iterrows():
        raw = r["Produit clé"]
        key = resolve_key(raw, alias_to_key, canonical)
        observed.setdefault(key, {"display": r["Produit Campogest"], "aliases": set()})
        if raw != key: observed[key]["aliases"].add(r["Produit Campogest"])

    rows = []
    for key in sorted(observed):
        old = saved.get(key)
        display = observed[key]["display"]
        if old is not None:
            label = str(old.get("Produit", old.get("Nom produit", display)))
            mode = str(old.get("Mode de contrôle", "À définir"))
            category = str(old.get("Catégorie", ""))
            code = str(old.get("Code produit", ""))
            unit = str(old.get("Unité", ""))
            active = str(old.get("Actif", "Oui"))
            aliases = split_aliases(old.get("Noms alternatifs Campogest", old.get("Nom Campogest alternatif", "")))
        else:
            label = display
            if key in {norm(x) for x in FIFO_DEFAULTS}:
                mode, category, code, unit, active = "FIFO", "ABONOS", "", "", "Oui"
            elif key in {norm(x) for x in DAILY_DEFAULTS}:
                mode, category, code, unit, active = "Journalier", "ABONOS", "", "", "Oui"
            else:
                types = conso.loc[conso["Produit clé"].map(lambda x: resolve_key(x, alias_to_key, canonical)).eq(key), "Type Campogest"].astype(str).str.upper().tolist()
                mode = "Journalier" if any(t.startswith("#C016") for t in types) else "À définir"
                category, code, unit, active = ("FITOSANITARIOS" if mode == "Journalier" else ""), "", "", "Oui"
            aliases = []
        aliases = sorted(set(aliases) | observed[key]["aliases"])
        rows.append({"Code produit": code, "Produit": label, "Unité": unit, "Catégorie": category,
                     "Mode de contrôle": mode if mode in MODES else "À définir",
                     "Noms alternatifs Campogest": "; ".join(aliases), "Actif": active})
    return pd.DataFrame(rows)


def apply_aliases(stock, conso, catalogue):
    alias_to_key, canonical = catalogue_maps(catalogue)
    code_to_key = {}
    for _, r in catalogue.iterrows():
        key = norm(r["Produit"])
        code = str(r.get("Code produit", "")).strip().upper()
        if code: code_to_key[code] = key
    s, c = stock.copy(), conso.copy()
    s["Clé contrôle"] = s["Produit clé"].map(lambda x: resolve_key(x, alias_to_key, canonical))
    c["Clé contrôle"] = c["Produit clé"].map(lambda x: resolve_key(x, alias_to_key, canonical))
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
    aliases = {}
    for _, r in active_catalogue.iterrows():
        canonical = norm(r["Produit"])
        for alias in split_aliases(r.get("Noms alternatifs Campogest", r.get("Nom Campogest alternatif", ""))):
            aliases[norm(alias)] = canonical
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


# ───────────── Interface (aucune règle de calcul ci-dessous) ─────────────
ss = st.session_state
for k, v in {"theme_dark": False, "tolerance": 0.001, "review": 5.0, "critical": 10.0, "anim": False,
             "stock": None, "conso": None, "names": {}, "cats": {}, "result": None, "farm": None, "period": None, "start_date": None, "control": None}.items():
    ss.setdefault(k, v)
for k in ("theme_dark", "tolerance", "review", "critical", "anim"):
    ss[k] = ss[k]  # conserve les réglages quand on change de page


def clear_stock_upload():
    ss.stock = None
    ss.names.pop("stock", None)
    ss.names.pop("stock_name", None)
    ss.cats, ss.result = {}, None
    ss.pop("stock_upload", None)


def clear_conso_upload():
    ss.conso = None
    ss.names.pop("conso", None)
    ss.names.pop("conso_name", None)
    ss.cats, ss.result = {}, None
    ss.pop("conso_upload", None)


PAGES = {"Dashboard": "dashboard", "Import des fichiers": "upload_file", "Analyse Stock vs Campogest": "compare_arrows",
         "Suivi Journalier": "today", "Suivi FIFO": "stacked_line_chart", "Catalogue produits": "inventory_2",
         "Anomalies et alertes": "warning", "Rapports et export Excel": "download", "Paramètres": "settings"}

with st.sidebar:
    st.markdown("## Farm Stock Agent Pro")
    dark = st.toggle("Mode sombre", key="theme_dark")
    page = st.radio("Navigation", list(PAGES), format_func=lambda p: f":material/{PAGES[p]}: {p}", label_visibility="collapsed")

T = dict(bg="#111c18", side="#16251f", card="#1b2d25", text="#e8f1ea", muted="#9db5a6", line="#30493c", accent="#6fc28b", on="#0f1d16") if dark else \
    dict(bg="#f4f6f1", side="#e9eee4", card="#ffffff", text="#17271e", muted="#5a6e61", line="#d5ded2", accent="#2f6f47", on="#ffffff")
CSS = "".join(f"--{k}:{v};" for k, v in T.items())
st.markdown("<style>:root{" + CSS + f"color-scheme:{'dark' if dark else 'light'};" + "}" + """
.stApp,[data-testid="stHeader"]{background:var(--bg);color:var(--text)}
[data-testid="stSidebar"]{background:var(--side);border-right:1px solid var(--line)}
.stApp h1,.stApp h2,.stApp h3,.stApp p,.stApp label,.stApp li,.stApp summary,[data-testid="stHeader"] *{color:var(--text)}
[data-testid="stCaptionContainer"] p{color:var(--muted)}
[data-baseweb="select"]>div,[data-baseweb="input"],[data-baseweb="base-input"],input,[data-testid="stFileUploaderDropzone"],
[data-testid="stExpander"] details,[data-testid="stNumberInput"] button,[data-testid="stAlert"]>div{background:var(--card)!important;color:var(--text)!important;border-color:var(--line)!important}
[data-baseweb="popover"] *,[data-baseweb="calendar"],ul[role="listbox"]{background-color:var(--card)!important;color:var(--text)!important}
[data-testid="stFileUploader"] *{color:var(--text)}
[data-testid="stFileUploaderDropzone"]{border:1px dashed var(--accent)!important;border-radius:12px!important;min-height:118px;background:var(--card)!important}
[data-testid="stFileUploaderDropzone"] button{border:1px solid var(--line)!important;border-radius:8px!important}
[data-testid="stDataFrame"],[data-testid="stDataEditor"]{border:1px solid var(--line);border-radius:10px}
.stButton button,.stDownloadButton button,[data-testid="stFileUploaderDropzone"] button{background:var(--card);color:var(--text);border:1px solid var(--line);border-radius:8px}
.stButton button[kind="primary"],.stButton button[kind="primary"] p{background:var(--accent);color:var(--on);border-color:var(--accent)}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin:12px 0}
.kpi{background:var(--card);border:1px solid var(--line);border-left:4px solid var(--c);border-radius:10px;padding:14px}
.kpi span{color:var(--muted);font-size:.85rem}.kpi b{display:block;font-size:1.8rem;font-variant-numeric:tabular-nums}
.tw{overflow:auto;max-height:520px;border:1px solid var(--line);border-radius:10px;background:var(--card);margin-bottom:12px}
.tw table{width:100%;border-collapse:collapse;font-size:.86rem;color:var(--text)}
.tw th{position:sticky;top:0;background:var(--side);text-align:left}.tw th,.tw td{padding:8px 10px;border:0;border-bottom:1px solid var(--line);white-space:nowrap}
.b{padding:2px 9px;border-radius:20px;border:1px solid currentColor}.ok{color:var(--accent)}.wa{color:#c98a12}.ko{color:#d9534f}
""" + "</style>", unsafe_allow_html=True)
if ss.anim:
    st.markdown("<style>.bee{position:fixed;top:14%;left:-40px;z-index:999;pointer-events:none;animation:f 34s linear infinite}@keyframes f{to{transform:translate(110vw,20px)}}@media(prefers-reduced-motion:reduce){.bee{display:none}}</style><div class='bee'>🐝</div>", unsafe_allow_html=True)


def cards(items):
    colors = {"n": "var(--line)", "ok": "var(--accent)", "wa": "#c98a12", "ko": "#d9534f"}
    st.markdown("<div class='kpis'>" + "".join(f"<div class='kpi' style='--c:{colors[c]}'><span>{l}</span><b>{v}</b></div>" for l, v, c in items) + "</div>", unsafe_allow_html=True)


def table(df):
    if df is None or df.empty:
        st.info("Aucune donnée à afficher."); return
    def cell(col, v):
        if v is None or pd.isna(v): return "—"
        if isinstance(v, (datetime, date)): return f"{v:%d/%m/%Y}"
        if isinstance(v, float): return f"{v:,.3f}".replace(",", " ")
        s = html.escape(str(v))
        if col == "Statut": return f"<span class='b {'ok' if v == 'Conforme' else 'wa' if v == 'À vérifier' else 'ko'}'>{s}</span>"
        return s
    head = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)
    body = "".join("<tr>" + "".join(f"<td>{cell(c, v)}</td>" for c, v in zip(df.columns, r)) + "</tr>" for r in df.head(500).itertuples(index=False, name=None))
    st.markdown(f"<div class='tw'><table><tr>{head}</tr>{body}</table></div>", unsafe_allow_html=True)
    if len(df) > 500: st.caption(f"500 premières lignes sur {len(df)} ; l'export Excel les contient toutes.")


def chart(fig, title):
    fig.update_layout(title=title, paper_bgcolor=T["card"], plot_bgcolor=T["card"], font_color=T["text"], title_font_color=T["text"],
                      legend_title_text="", margin=dict(l=10, r=10, t=50, b=10))
    fig.update_xaxes(gridcolor=T["line"]); fig.update_yaxes(gridcolor=T["line"])
    st.plotly_chart(fig, width="stretch", theme=None)


st.title(page if page != "Dashboard" else "Farm Stock Agent Pro")

# Les zones d'import sont affichées uniquement sur leur page.
# Les données déjà lues restent dans session_state pendant la navigation.
stock_file = conso_file = None
if page == "Import des fichiers":
    st.caption("Deux zones d'import séparées : déposez chaque fichier Excel dans sa zone, ou utilisez le bouton Parcourir.")
    left, right = st.columns(2)
    stock_file = left.file_uploader(
        "Stock de la ferme (.xlsx / .xlsm)", type=["xlsx", "xlsm"],
        key="stock_upload", help="Glissez-déposez votre fichier Excel dans cette zone ou cliquez sur Parcourir."
    )
    conso_file = right.file_uploader(
        "Campogest (.xls / .xlsx)", type=["xls", "xlsx"],
        key="conso_upload", help="Glissez-déposez votre fichier Excel dans cette zone ou cliquez sur Parcourir."
    )
    left.button("Retirer le Stock chargé", key="remove_stock_file", on_click=clear_stock_upload, disabled=ss.stock is None, use_container_width=True)
    right.button("Retirer le Campogest chargé", key="remove_conso_file", on_click=clear_conso_upload, disabled=ss.conso is None, use_container_width=True)

# Lecture uniquement quand un nouveau fichier est déposé. Les données analysées restent dans session_state.
for kind, f, loader in (("stock", stock_file, load_stock), ("conso", conso_file, load_conso)):
    if f is None or ss.names.get(kind) == f.file_id:
        continue
    try:
        with st.spinner(f"Lecture de {f.name}…"):
            data = loader(f)
        if (data[0] if kind == "stock" else data).empty:
            raise ValueError("aucune ligne exploitable. Vérifiez les feuilles et les en-têtes.")
        ss[kind] = data
        ss.names[kind] = f.file_id
        ss.names[kind + "_name"] = f.name
        ss.cats, ss.result = {}, None
    except Exception as exc:
        ss[kind] = None
        ss.result = None
        ss.names.pop(kind, None)
        st.error(f"Impossible de lire {f.name} : {exc}")

if page == "Import des fichiers":
    for kind, col in (("stock", left), ("conso", right)):
        if ss[kind] is not None:
            d = ss[kind][0] if kind == "stock" else ss[kind]
            col.success(f"{ss.names[kind + '_name']} : {len(d)} lignes, du {d['Date'].min():%d/%m/%Y} au {d['Date'].max():%d/%m/%Y}")
        else:
            col.info("Aucun fichier chargé")
    if ss.conso is not None:
        st.write("Fermes détectées : " + ", ".join(sorted(ss.conso["Ferme"].unique())))
    if ss.stock is not None and ss.stock[1]:
        with st.expander(f"Diagnostic Stock ({len(ss.stock[1])})"):
            st.write(ss.stock[1][:250])
    if ss.conso is not None and ss.conso.attrs.get("notes"):
        with st.expander(f"Diagnostic Campogest ({len(ss.conso.attrs['notes'])})"):
            st.write(ss.conso.attrs["notes"][:250])

ready = ss.stock is not None and ss.conso is not None
if ready:
    stock_data, conso_data = ss.stock[0], ss.conso
    farms = sorted(conso_data["Ferme"].dropna().unique().tolist())
    with st.sidebar:
        if ss.farm not in farms: ss.farm = farms[0]
        farm = st.selectbox("Ferme", farms, key="farm")
        conso_farm = conso_data[conso_data["Ferme"].eq(farm)].copy()
        st.sidebar.caption("Le fichier Stock chargé doit correspondre à la ferme sélectionnée.")
        # Select a free date range across the full available Campogest period.
        data_min = min(conso_farm["Date"].min().date(), stock_data["Date"].min().date())
        data_max = max(conso_farm["Date"].max().date(), stock_data["Date"].max().date())
        if not ss.start_date or not data_min <= ss.start_date <= data_max:
            ss.start_date = data_min
        if not ss.control or not data_min <= ss.control <= data_max:
            ss.control = data_max
        if ss.control < ss.start_date: ss.control = ss.start_date
        date_cols = st.columns(2)
        start_date = date_cols[0].date_input("Date début", key="start_date", min_value=data_min, max_value=data_max)
        if ss.control < start_date: ss.control = start_date
        control = date_cols[1].date_input("Date fin", key="control", min_value=start_date, max_value=data_max)
    # One shared catalogue for every farm: product mode and aliases are not farm-specific.
    catalogue_signature = (ss.names.get("stock"), ss.names.get("conso"))
    if ss.get("catalogue_signature") != catalogue_signature or "catalogue" not in ss:
        c = make_catalogue(stock_data, conso_data, read_catalogue_file())
        ss.catalogue = {"base": c.copy(), "now": c.copy()}
        ss.catalogue_signature = catalogue_signature
    cat = ss.catalogue
    if page != "Catalogue produits": cat["base"] = cat["now"]
    signature = (farm, start_date, control, ss.tolerance, ss.review, ss.critical, cat["now"].to_csv(index=False))
elif page not in ("Import des fichiers", "Paramètres"):
    st.info("Ouvrez « Import des fichiers » et ajoutez le Stock et le Campogest pour commencer.")

res = ss.result if ready and ss.result and ss.result["sig"] == signature else None
stale_result = bool(ready and ss.result and ss.result["sig"][:3] == signature[:3] and ss.result["sig"] != signature)
if ready and page in ("Dashboard", "Analyse Stock vs Campogest", "Import des fichiers"):
    if stale_result:
        st.warning("Le catalogue ou les seuils ont changé depuis la dernière analyse. Relancez l'analyse pour actualiser les résultats.")
    st.caption(f"Ferme {farm} · du {start_date:%d/%m/%Y} au {control:%d/%m/%Y} · " + (f"analysé le {res['when']}" if res else "pas encore analysé"))
    if st.button("Lancer l'analyse", type="primary", disabled=ss.critical <= ss.review):
        out = compare_month(stock_data, conso_farm, cat["now"], farm, start_date, control, ss.tolerance, ss.review, ss.critical)
        ss.result = {"data": out, "sig": signature, "cat": cat["now"].copy(), "when": f"{datetime.now():%d/%m/%Y à %H:%M}"}
        st.rerun()
    if page == "Import des fichiers" and res:
        st.success("Analyse terminée. Vous pouvez consulter les résultats dans Dashboard ou Anomalies et alertes.")
if res:
    anomalies, stock_month, conso_month, fifo_tracking, fifo_summary = res["data"]
    used = res["cat"]
    modes = dict(zip(used["Produit"].map(norm), used["Mode de contrôle"]))
    evaluated = {k for k in set(stock_month["Clé contrôle"]) | set(conso_month["Clé contrôle"]) if modes.get(k) in ("Journalier", "FIFO")}
    flagged = {norm(p) for p in anomalies["Produit"]} if not anomalies.empty else set()
    daily = anomalies[anomalies["Mode"].eq("Journalier")] if not anomalies.empty else anomalies
    undefined = used[used["Mode de contrôle"].eq("À définir")]
    status = {"Conforme": len(evaluated - flagged), "À définir": len(undefined)}
    for name in ("À vérifier", "Écart important"):
        status[name] = int(fifo_summary["Statut"].eq(name).sum()) if not fifo_summary.empty else 0
    status["Anomalies Journalier"] = int(daily["Produit"].nunique()) if not daily.empty else 0
    colors = {"Conforme": "#3f9b63", "À vérifier": "#d99a1e", "Écart important": "#d9534f", "Anomalies Journalier": "#8a6bbf", "À définir": "#8b968f"}

if page == "Dashboard" and ready:
    st.write("Contrôle des stocks de la ferme face aux consommations Campogest.")
    if not res:
        st.info("Lancez l'analyse pour afficher les indicateurs.")
    else:
        active = used[used["Actif"].astype(str).str.lower().ne("non")]
        cards([("Lignes Stock", len(stock_month), "n"), ("Lignes Campogest", len(conso_month), "n"), ("Produits actifs", len(active), "n"),
               ("Produits Journalier", int(active["Mode de contrôle"].eq("Journalier").sum()), "n"), ("Produits FIFO", int(active["Mode de contrôle"].eq("FIFO").sum()), "n"),
               ("Alertes", len(anomalies), "ko" if len(anomalies) else "ok"), ("Produits conformes", len(evaluated - flagged), "ok"),
               ("Produits à vérifier", len(flagged), "wa" if flagged else "ok")])
        a, b = st.columns(2)
        with a:
            d = pd.DataFrame({"Statut": list(status), "Produits": list(status.values())})
            chart(px.pie(d[d["Produits"] > 0], names="Statut", values="Produits", hole=.6, color="Statut", color_discrete_map=colors), "Statut des produits")
            if evaluated: st.caption(f"{100 * len(evaluated - flagged) / len(evaluated):.0f} % de conformes sur {len(evaluated)} produits contrôlés.")
        with b:
            units = sorted(conso_month["Unité Campogest"].unique())
            if units:
                unit = st.selectbox("Unité", units, key="dashboard_unit")
                top = conso_month[conso_month["Unité Campogest"].eq(unit)].groupby("Produit Campogest", as_index=False)["Consommation"].sum().nlargest(10, "Consommation")
                chart(px.bar(top.iloc[::-1], x="Consommation", y="Produit Campogest", orientation="h", color_discrete_sequence=[T["accent"]]), f"10 premières consommations ({unit or 'sans unité'})")

if page == "Analyse Stock vs Campogest" and res:
    names = dict(zip(used["Produit"].map(norm), used["Produit"]))
    if evaluated:
        k = st.selectbox("Produit", sorted(evaluated), format_func=lambda x: names.get(x, x), key="analysis_product")
        d = pd.concat([stock_month[stock_month["Clé contrôle"].eq(k)].groupby("Date")["Sortie Stock"].sum(),
                       conso_month[conso_month["Clé contrôle"].eq(k)].groupby("Date")["Consommation"].sum()], axis=1).fillna(0).sort_index().reset_index()
        chart(px.bar(d, x="Date", y=["Sortie Stock", "Consommation"], barmode="group", color_discrete_sequence=[T["accent"], "#d99a1e"]), "Sorties Stock et consommation Campogest par jour")
        table(d)

if page == "Suivi Journalier" and res:
    st.write("Seuls les écarts au-dessus de la tolérance sont listés.")
    table(daily)

if page == "Suivi FIFO" and res:
    st.info("Le contrôle FIFO est cumulatif depuis la date de début choisie jusqu'à la date de fin choisie. Vérifiez que le fichier Stock importé couvre toute cette période.")
    table(fifo_summary)
    if not fifo_tracking.empty:
        p = st.selectbox("Produit", sorted(fifo_tracking["Produit"].unique()), key="fifo_product")
        d = fifo_tracking[fifo_tracking["Produit"].eq(p)]
        chart(px.line(d, x="Date", y=["Sortie Stock cumulée", "Consommation cumulée", "Solde FIFO disponible"], markers=True), "Évolution FIFO")
        with st.expander("Suivi détaillé"): table(d)

if page == "Catalogue produits" and ready:
    st.caption("Catalogue commun à toutes les fermes. Les réglages enregistrés restent fixes pour les prochaines analyses. Les nouveaux produits apparaissent une seule fois avec le mode « À définir ».")
    edited = st.data_editor(cat["base"], width="stretch", hide_index=True, num_rows="dynamic",
        column_config={"Code produit": st.column_config.TextColumn(disabled=True),
                       "Mode de contrôle": st.column_config.SelectboxColumn(options=MODES, required=True),
                       "Produit": st.column_config.TextColumn(required=True),
                       "Noms alternatifs Campogest": st.column_config.TextColumn(help="Plusieurs noms possibles, séparés par ; (ex. AKAR PLUS; AKAR PLU; Akar+). Les variantes seront regroupées avec le produit principal."),
                       "Actif": st.column_config.SelectboxColumn(options=["Oui", "Non"])}, key=f"catalogue_{farm}_{ss.names['stock']}_{ss.names['conso']}")
    cat["now"] = edited
    cat["now"] = edited.copy()
    st.download_button("Télécharger le catalogue permanent (CSV)", edited.to_csv(index=False).encode("utf-8-sig"), "catalogue_produits.csv", "text/csv")
    st.info("Important : téléchargez ce CSV et remplacez catalogue_produits.csv à la racine du dépôt GitHub une seule fois après vos réglages. Ensuite les modes et les noms alternatifs seront rechargés automatiquement à chaque nouvelle session et appliqués à toutes les fermes.")

if page == "Anomalies et alertes" and res:
    d = pd.DataFrame({"Statut": list(status)[2:], "Produits": list(status.values())[2:]})
    d.loc[len(d)] = ["Conforme", status["Conforme"]]
    chart(px.bar(d, x="Statut", y="Produits", color="Statut", color_discrete_map=colors), "Répartition des alertes")
    if anomalies.empty: st.success("Aucune anomalie au-dessus des seuils choisis.")
    else: table(anomalies)
    with st.expander(f"Produits à définir ({len(undefined)})"): table(undefined[["Produit", "Catégorie", "Mode de contrôle"]])

if page == "Rapports et export Excel" and res:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for sheet, d in (("Anomalies", anomalies), ("Resume FIFO", fifo_summary), ("Stock période", stock_month), ("Campogest période", conso_month),
                         ("Suivi FIFO", fifo_tracking), ("A definir", undefined), ("Catalogue", used)):
            d.to_excel(writer, sheet_name=sheet, index=False)
    st.download_button("Télécharger le rapport Excel", out.getvalue(), f"Controle_{farm}_{start_date:%Y%m%d}_au_{control:%Y%m%d}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
elif ready and not res and page not in ("Dashboard", "Analyse Stock vs Campogest", "Import des fichiers", "Catalogue produits", "Paramètres"):
    st.info("Aucun résultat : lancez l'analyse depuis le Dashboard.")

if page == "Paramètres":
    st.number_input("Tolérance absolue Journalier (unité du produit)", min_value=0.0, step=0.001, format="%.3f", key="tolerance")
    st.number_input("FIFO : seuil À vérifier (%)", min_value=0.0, max_value=50.0, step=1.0, key="review")
    st.number_input("FIFO : seuil Écart important (%)", min_value=0.1, max_value=100.0, step=1.0, key="critical")
    if ss.critical <= ss.review: st.warning("Le seuil Écart important doit être supérieur au seuil À vérifier.")
    st.checkbox("Afficher l'animation de l'abeille", key="anim")
    st.markdown("""
**Règles appliquées**
- **Journalier** : sorties Stock et consommations Campogest comparées à la même date.
- **FIFO** : cumul depuis la date de début choisie jusqu'à la date de fin choisie, un seul statut par produit. Les fichiers importés doivent couvrir toute cette période.
- **Conforme** : écart inférieur ou égal au seuil de vérification. **À vérifier** : jusqu'au seuil important. **Écart important** : au-delà.
- **À définir** : aucun contrôle tant que le mode n'est pas choisi.
""")
