import io
import re
import unicodedata
from datetime import datetime, date
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Farm Stock & Consumption Agent", page_icon="🌱", layout="wide")
st.title("🌱 Farm Stock & Consumption Agent")
st.caption("Analyse indépendante par ferme • Stock vs Campogest • Rapport Excel")

# ---------------- Helpers ----------------
def norm(x):
    if pd.isna(x):
        return ""
    s = str(x).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^a-z0-9%]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def num(x):
    if pd.isna(x) or str(x).strip() == "":
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip().replace(" ", "").replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try:
        return float(s)
    except Exception:
        return None

def date_value(x):
    """Parse Excel dates and text dates; ambiguous text dates use day/month/year."""
    if pd.isna(x):
        return None
    if isinstance(x, (pd.Timestamp, datetime, date)):
        return pd.Timestamp(x).date()
    # Excel serial date, if a numeric cell was not automatically converted.
    if isinstance(x, (int, float)) and 20000 <= float(x) <= 80000:
        try:
            return (pd.Timestamp("1899-12-30") + pd.to_timedelta(float(x), unit="D")).date()
        except Exception:
            return None
    s = str(x).strip()
    if not s:
        return None
    # ISO yyyy-mm-dd
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s.*)?", s)
    if m:
        y, mo, d = map(int, m.groups())
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    # Numeric date: determine unambiguous order; otherwise Moroccan convention DD/MM/YYYY.
    m = re.search(r"\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\b", s)
    if m:
        a, b, y = map(int, m.groups())
        if y < 100:
            y += 2000
        if a > 12 and b <= 12:       # 29/12/2026 => day/month
            d, mo = a, b
        elif b > 12 and a <= 12:     # 12/29/2026 => month/day
            mo, d = a, b
        else:                        # ambiguous: use DD/MM/YYYY
            d, mo = a, b
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    parsed = pd.to_datetime(s, dayfirst=True, errors="coerce")
    return parsed.date() if pd.notna(parsed) else None

def find_col(headers, terms):
    scored = []
    for i, h in enumerate(headers):
        nh = norm(h)
        if not nh:
            continue
        score = max((len(t) for t in terms if t in nh), default=0)
        if score:
            scored.append((score, i))
    return max(scored)[1] if scored else None

DATE_TERMS = ["fecha", "date", "jour", "data"]
PRODUCT_TERMS = ["designation", "designacion", "produit", "product", "nombre", "article", "libelle", "item"]
OUT_TERMS = ["sortie", "salida", "issue", "out", "quantite sortie", "qte sortie", "consommation", "consumo", "quantity used", "total"]
FARM_TERMS = ["finca", "ferme", "farm", "exploitation"]

def workbook_sheets(upload):
    raw = upload.getvalue()
    ext = upload.name.lower().rsplit(".", 1)[-1]
    if ext == "xls":
        try:
            return pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, engine="xlrd")
        except Exception as e:
            raise ValueError("Impossible de lire ce fichier .xls. Enregistre-le en .xlsx puis réessaie. Détail: " + str(e))
    return pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, engine="openpyxl")

def guess_header(df):
    best = (0, 0, None, None, None)
    for r in range(min(len(df), 25)):
        vals = [df.iat[r, c] for c in range(df.shape[1])]
        p = find_col(vals, PRODUCT_TERMS)
        q = find_col(vals, OUT_TERMS)
        d = find_col(vals, DATE_TERMS)
        score = (p is not None) * 2 + (q is not None) * 2 + (d is not None)
        if score > best[0]:
            best = (score, r, p, q, d)
    return best

def sheet_date(df, sheetname):
    for r in range(min(len(df), 8)):
        for c in range(min(df.shape[1], 8)):
            d = date_value(df.iat[r, c])
            if d:
                return d
    return date_value(sheetname)

def parse_stock(upload):
    rows, review = [], []
    for sn, df in workbook_sheets(upload).items():
        if df is None or df.empty:
            continue
        _, hr, pc, qc, dc = guess_header(df)
        if pc is None or qc is None:
            continue
        fixed_date = sheet_date(df, sn)
        for r in range(hr + 1, len(df)):
            prod = df.iat[r, pc]
            qty = num(df.iat[r, qc])
            if not norm(prod) or qty is None or qty == 0:
                continue
            dt = date_value(df.iat[r, dc]) if dc is not None else fixed_date
            if dt is None:
                dt = fixed_date
            if dt is None:
                review.append({"Fichier": "Stock", "Feuille": str(sn), "Ligne": r + 1, "Produit": str(prod), "Motif": "Date introuvable"})
                continue
            rows.append({"Date": dt, "Produit_stock": str(prod).strip(), "Produit_norm": norm(prod),
                         "Sortie_stock": abs(qty), "Feuille_stock": str(sn), "Ligne_stock": r + 1})
    return pd.DataFrame(rows), review

def parse_consumption(upload):
    rows, review = [], []
    for sn, df in workbook_sheets(upload).items():
        if df is None or df.empty:
            continue
        _, hr, pc, qc, dc = guess_header(df)
        if pc is None or qc is None:
            continue
        headers = [df.iat[hr, c] for c in range(df.shape[1])]
        fc = find_col(headers, FARM_TERMS)
        fixed_date = sheet_date(df, sn)
        for r in range(hr + 1, len(df)):
            prod = df.iat[r, pc]
            qty = num(df.iat[r, qc])
            if not norm(prod) or qty is None or qty == 0:
                continue
            dt = date_value(df.iat[r, dc]) if dc is not None else fixed_date
            if dt is None:
                dt = fixed_date
            farm = str(df.iat[r, fc]).strip() if fc is not None and pd.notna(df.iat[r, fc]) else ""
            if dt is None:
                review.append({"Fichier": "Campogest", "Feuille": str(sn), "Ligne": r + 1, "Produit": str(prod), "Motif": "Date introuvable"})
                continue
            rows.append({"Date": dt, "Produit_campogest": str(prod).strip(), "Produit_norm": norm(prod),
                         "Consommation": abs(qty), "Ferme_campogest": farm,
                         "Feuille_campogest": str(sn), "Ligne_campogest": r + 1})
    return pd.DataFrame(rows), review

def canonical(s):
    n = norm(s)
    aliases = {
        "ammonirate 33": "ammonitrate 33",
        "nitrato amonico 34 5": "ammonitrate 33",
        "nitrato amonico 34 5 %": "ammonitrate 33",
    }
    return aliases.get(n, n)

def product_kind(name):
    """Initial suggestion only; user can correct product type in the table."""
    n = norm(name)
    fertilizer_words = [
        "ammonitrate", "nitrato", "calcium", "potasse", "potassium",
        "phosphorique", "nitrique", "magnesium", "sulfate", "engrais",
        "fertiliz", "sequestrin", "sequest", "humic", "abono", "npk",
        "urea", "uree", "oligo", "ammonium"
    ]
    return "Engrais" if any(w in n for w in fertilizer_words) else "Phyto"

def reconcile_period(stock_all, cons_all, start_date, end_date, type_map):
    """Phyto: same-day matching. Engrais: FIFO lots carried from before month start."""
    s_all = stock_all.copy()
    c_all = cons_all.copy()
    for df in (s_all, c_all):
        if not df.empty:
            df["Cle_produit"] = df["Produit_norm"].map(canonical)

    keys = sorted(set(s_all.get("Cle_produit", [])) | set(c_all.get("Cle_produit", [])))
    detail = []
    summary = []

    for key in keys:
        s = s_all[s_all["Cle_produit"] == key].copy() if not s_all.empty else pd.DataFrame()
        c = c_all[c_all["Cle_produit"] == key].copy() if not c_all.empty else pd.DataFrame()
        display_names = []
        if not s.empty:
            display_names += s["Produit_stock"].astype(str).tolist()
        if not c.empty:
            display_names += c["Produit_campogest"].astype(str).tolist()
        display_name = sorted(set(display_names))[0] if display_names else key
        kind = type_map.get(key, product_kind(display_name))

        # Keep all history for fertilizer FIFO, but report only selected month.
        s_period = s[(s["Date"] >= start_date) & (s["Date"] <= end_date)] if not s.empty else s
        c_period = c[(c["Date"] >= start_date) & (c["Date"] <= end_date)] if not c.empty else c
        all_dates = sorted(set(s_period["Date"].tolist() if not s_period.empty else []) |
                           set(c_period["Date"].tolist() if not c_period.empty else []))

        if kind == "Phyto":
            for day in all_dates:
                sd = float(s_period.loc[s_period["Date"] == day, "Sortie_stock"].sum()) if not s_period.empty else 0.0
                cd = float(c_period.loc[c_period["Date"] == day, "Consommation"].sum()) if not c_period.empty else 0.0
                diff = sd - cd
                if sd == 0 and cd > 0:
                    status = "Anomalie"
                    explanation = "Consommation sans sortie Stock le même jour."
                elif cd == 0 and sd > 0:
                    status = "À vérifier"
                    explanation = "Sortie Stock sans consommation Campogest le même jour."
                elif abs(diff) <= 0.001:
                    status = "OK"
                    explanation = "Sortie et consommation correspondent le même jour."
                elif diff < 0:
                    status = "Anomalie"
                    explanation = "Consommation supérieure à la sortie Stock du même jour."
                else:
                    status = "À vérifier"
                    explanation = "Sortie supérieure à la consommation du même jour."
                detail.append({"Type": kind, "Produit": display_name, "Date": day,
                               "Sortie Stock": round(sd, 3), "Consommation": round(cd, 3),
                               "Solde jour": round(diff, 3), "Statut": status, "Explication": explanation})
        else:
            # Build FIFO lots from all available stock history, allocate all consumption chronologically.
            lots = []
            events = []
            if not s.empty:
                for _, row in s.iterrows():
                    events.append((row["Date"], 0, "stock", float(row["Sortie_stock"]), row))
            if not c.empty:
                for _, row in c.iterrows():
                    events.append((row["Date"], 1, "cons", float(row["Consommation"]), row))
            events.sort(key=lambda z: (z[0], z[1]))  # same-day issue is available before consumption
            daily = {}
            opening_balance = 0.0
            for day, _, typ, qty, row in events:
                if typ == "stock":
                    lots.append({"date": day, "remaining": qty})
                    if day < start_date:
                        opening_balance += qty
                    if start_date <= day <= end_date:
                        daily.setdefault(day, {"stock": 0.0, "cons": 0.0, "unmatched": 0.0})
                        daily[day]["stock"] += qty
                else:
                    original = qty
                    if day < start_date:
                        opening_balance -= original
                    if start_date <= day <= end_date:
                        daily.setdefault(day, {"stock": 0.0, "cons": 0.0, "unmatched": 0.0})
                        daily[day]["cons"] += original
                    for lot in lots:
                        if lot["date"] <= day and lot["remaining"] > 0 and qty > 0:
                            used = min(qty, lot["remaining"])
                            lot["remaining"] -= used
                            qty -= used
                        if qty <= 1e-9:
                            break
                    if qty > 0 and start_date <= day <= end_date:
                        daily[day]["unmatched"] += qty
            for day in sorted(daily):
                d = daily[day]
                status = "Anomalie" if d["unmatched"] > 0.001 else "OK"
                explanation = ("Consommation supérieure au stock disponible cumulé (après report du stock antérieur)."
                               if status == "Anomalie" else
                               "Consommation imputée FIFO sur les sorties disponibles, avec report du solde antérieur.")
                detail.append({"Type": kind, "Produit": display_name, "Date": day,
                               "Sortie Stock": round(d["stock"], 3), "Consommation": round(d["cons"], 3),
                               "Solde jour": round(d["stock"] - d["cons"], 3),
                               "Stock restant FIFO": round(sum(x["remaining"] for x in lots if x["date"] <= day), 3),
                               "Consommation non couverte": round(d["unmatched"], 3),
                               "Statut": status, "Explication": explanation})

        total_s = float(s_period["Sortie_stock"].sum()) if not s_period.empty else 0.0
        total_c = float(c_period["Consommation"].sum()) if not c_period.empty else 0.0
        summary.append({"Type": kind, "Produit": display_name, "Sortie Stock période": round(total_s, 3),
                        "Consommation période": round(total_c, 3),
                        "Écart simple": round(total_s - total_c, 3),
                        "Note": "Phyto : contrôle par jour" if kind == "Phyto" else "Engrais : contrôle FIFO avec historique antérieur"})

    return pd.DataFrame(detail), pd.DataFrame(summary)

# ---------------- Interface ----------------
with st.sidebar:
    st.header("Paramètres")
    farm = st.text_input("Nom / code de la ferme", value="F2")
    today = date.today()
    month_options = pd.date_range(end=pd.Timestamp(today).replace(day=1), periods=24, freq="MS")
    labels = [d.strftime("%m/%Y") for d in month_options]
    default_label = today.strftime("%m/%Y")
    selected_label = st.selectbox("Mois à contrôler", labels, index=labels.index(default_label))
    selected_month = datetime.strptime(selected_label, "%m/%Y").date()
    start_date = selected_month.replace(day=1)
    end_date = min((selected_month.replace(day=28) + pd.Timedelta(days=4)).replace(day=1) - pd.Timedelta(days=1), pd.Timestamp(today)).date()
    st.caption(f"Période contrôlée : {start_date:%d/%m/%Y} → {end_date:%d/%m/%Y}")
    st.caption("Les fichiers de cette analyse restent séparés des autres fermes.")

c1, c2 = st.columns(2)
with c1:
    stock_file = st.file_uploader("1. Fichier Stock", type=["xlsx", "xlsm", "xls"], key="stock")
with c2:
    camp_file = st.file_uploader("2. Fichier Campogest Consommation", type=["xlsx", "xlsm", "xls"], key="camp")

st.info("Chaque ferme est analysée séparément. Les données ne sont pas mélangées entre deux analyses.")

if st.button("🔎 Analyser les deux fichiers", type="primary", disabled=not (stock_file and camp_file)):
    try:
        with st.spinner("Lecture et rapprochement en cours..."):
            stock, rev_s = parse_stock(stock_file)
            cons, rev_c = parse_consumption(camp_file)
            if stock.empty:
                st.error("Aucune ligne Stock reconnue. Vérifie les en-têtes ou envoie le fichier pour adapter le lecteur.")
            elif cons.empty:
                st.error("Aucune ligne Campogest reconnue. Vérifie les en-têtes ou envoie le fichier pour adapter le lecteur.")
            else:
                # Product type suggestion, editable by the user for this analysis.
                all_products = {}
                for _, row in stock.iterrows():
                    all_products.setdefault(canonical(row["Produit_norm"]), row["Produit_stock"])
                for _, row in cons.iterrows():
                    all_products.setdefault(canonical(row["Produit_norm"]), row["Produit_campogest"])
                type_map = {k: product_kind(v) for k, v in all_products.items()}
                st.session_state["parsed"] = (farm, stock, cons, rev_s + rev_c, type_map, start_date, end_date)
    except Exception as e:
        st.error(f"Erreur de lecture : {e}")

if "parsed" in st.session_state:
    farm0, stock, cons, review, type_map, saved_start, saved_end = st.session_state["parsed"]
    st.subheader("Type de produit — vérifie/corrige si nécessaire")
    type_rows = [{"Clé produit": k, "Nom détecté": v, "Type": type_map[k]} for k, v in
                 {**{canonical(r["Produit_norm"]): r["Produit_stock"] for _, r in stock.iterrows()},
                  **{canonical(r["Produit_norm"]): r["Produit_campogest"] for _, r in cons.iterrows()}}.items()]
    type_df = pd.DataFrame(type_rows)
    edited = st.data_editor(type_df, use_container_width=True, hide_index=True,
                            column_config={"Clé produit": st.column_config.TextColumn(disabled=True),
                                           "Nom détecté": st.column_config.TextColumn(disabled=True),
                                           "Type": st.column_config.SelectboxColumn(options=["Phyto", "Engrais"], required=True)},
                            key="product_types")
    type_map = dict(zip(edited["Clé produit"], edited["Type"]))
    detail, summary = reconcile_period(stock, cons, saved_start, saved_end, type_map)
    st.subheader(f"Résultat — {farm0}")
    st.caption(f"Période : {saved_start:%d/%m/%Y} au {saved_end:%d/%m/%Y}. Les dates sont affichées au format JJ/MM/AAAA.")
    a, b, c = st.columns(3)
    stock_period = stock[(stock["Date"] >= saved_start) & (stock["Date"] <= saved_end)]
    cons_period = cons[(cons["Date"] >= saved_start) & (cons["Date"] <= saved_end)]
    a.metric("Sorties Stock période", round(float(stock_period["Sortie_stock"].sum()), 3))
    b.metric("Consommation période", round(float(cons_period["Consommation"].sum()), 3))
    c.metric("Lignes détaillées", len(detail))
    st.subheader("Contrôle détaillé par produit et par date")
    if detail.empty:
        st.warning("Aucune opération trouvée dans la période sélectionnée.")
    else:
        st.dataframe(detail, use_container_width=True, hide_index=True)
    st.subheader("Résumé par produit (à lire avec le détail journalier)")
    st.dataframe(summary, use_container_width=True, hide_index=True)
    if review:
        st.warning(f"{len(review)} ligne(s) à vérifier : date manquante ou non reconnue.")
        st.dataframe(pd.DataFrame(review), use_container_width=True, hide_index=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        detail.to_excel(writer, index=False, sheet_name="Detail journalier")
        summary.to_excel(writer, index=False, sheet_name="Resume produits")
        stock_period.to_excel(writer, index=False, sheet_name="Stock periode")
        cons_period.to_excel(writer, index=False, sheet_name="Campogest periode")
        if review:
            pd.DataFrame(review).to_excel(writer, index=False, sheet_name="A verifier")
    st.download_button("⬇️ Télécharger le rapport Excel", data=output.getvalue(),
                       file_name=f"Rapport_{farm0}_{saved_start:%Y%m}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Attention : la classification Phyto/Engrais est proposée automatiquement et reste modifiable. Vérifie les dates ambiguës dans les fichiers sources.")
