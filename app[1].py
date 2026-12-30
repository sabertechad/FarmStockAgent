import io, re, json, unicodedata
from datetime import datetime, date
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Farm Stock & Consumption Agent", page_icon="🌱", layout="wide")

st.title("🌱 Farm Stock & Consumption Agent")
st.caption("Analyse indépendante par ferme • Stock vs Campogest • Rapport Excel")

# ---------- helpers ----------
def norm(x):
    if pd.isna(x): return ""
    s = str(x).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^a-z0-9%]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def num(x):
    if pd.isna(x) or str(x).strip() == "": return None
    if isinstance(x, (int, float)): return float(x)
    s = str(x).strip().replace(" ", "").replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try: return float(s)
    except: return None

def date_value(x):
    if pd.isna(x): return None
    try:
        d = pd.to_datetime(x, dayfirst=True, errors="coerce")
        if pd.notna(d): return d.date()
    except: pass
    m = re.search(r"\b(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})\b", str(x))
    if m:
        a,b,c = map(int,m.groups())
        if c < 100: c += 2000
        try: return date(c,b,a)
        except: return None
    return None

def find_col(headers, terms):
    scored=[]
    for i,h in enumerate(headers):
        nh=norm(h)
        if not nh: continue
        score=max((len(t) for t in terms if t in nh), default=0)
        if score: scored.append((score,i))
    return max(scored)[1] if scored else None

DATE_TERMS=["fecha","date","jour","data"]
PRODUCT_TERMS=["designation","designacion","produit","product","nombre","article","libelle","item"]
OUT_TERMS=["sortie","salida","issue","out","quantite sortie","qte sortie","consommation","consumo","quantity used","total"]
FARM_TERMS=["finca","ferme","farm","exploitation"]

def workbook_sheets(upload):
    raw=upload.getvalue()
    ext=upload.name.lower().rsplit(".",1)[-1]
    if ext == "xls":
        try:
            return pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, engine="xlrd")
        except Exception as e:
            raise ValueError("Impossible de lire ce fichier .xls. Ouvre-le dans Excel puis Enregistrer sous → .xlsx, et réessaie. Détail: "+str(e))
    return pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, engine="openpyxl")

def guess_header(df):
    best=(0,0,None,None,None)
    for r in range(min(len(df),20)):
        vals=[df.iat[r,c] for c in range(df.shape[1])]
        p=find_col(vals, PRODUCT_TERMS)
        q=find_col(vals, OUT_TERMS)
        d=find_col(vals, DATE_TERMS)
        score=(p is not None)*2+(q is not None)*2+(d is not None)
        if score>best[0]: best=(score,r,p,q,d)
    return best

def sheet_date(df, sheetname):
    # Prefer an explicit date anywhere near the top of the sheet.
    for r in range(min(len(df),8)):
        for c in range(min(df.shape[1],8)):
            v=df.iat[r,c]
            d=date_value(v)
            if d: return d
    return date_value(sheetname)

def parse_stock(upload):
    sheets=workbook_sheets(upload)
    rows=[]; review=[]
    for sn,df in sheets.items():
        if df is None or df.empty: continue
        score,hr,pc,qc,dc=guess_header(df)
        if pc is None or qc is None:
            continue
        dcol=dc
        fixed_date=sheet_date(df,sn)
        for r in range(hr+1,len(df)):
            prod=df.iat[r,pc] if pc < df.shape[1] else None
            qty=num(df.iat[r,qc]) if qc < df.shape[1] else None
            if not norm(prod) or qty is None or qty == 0: continue
            dt=date_value(df.iat[r,dcol]) if dcol is not None and dcol < df.shape[1] else fixed_date
            if dt is None: dt=fixed_date
            if dt is None:
                review.append({"Feuille":sn,"Ligne":r+1,"Produit":str(prod),"Motif":"Date introuvable"})
                continue
            rows.append({"Date":dt,"Produit_stock":str(prod).strip(),"Produit_norm":norm(prod),
                         "Sortie_stock":abs(qty),"Feuille_stock":str(sn),"Ligne_stock":r+1})
    return pd.DataFrame(rows), review

def parse_consumption(upload):
    sheets=workbook_sheets(upload)
    rows=[]; review=[]
    for sn,df in sheets.items():
        if df is None or df.empty: continue
        score,hr,pc,qc,dc=guess_header(df)
        if pc is None or qc is None: continue
        # Farm may be a column; date may be a column or a date printed above table.
        fc=find_col([df.iat[hr,c] for c in range(df.shape[1])], FARM_TERMS)
        fixed_date=sheet_date(df,sn)
        for r in range(hr+1,len(df)):
            prod=df.iat[r,pc] if pc < df.shape[1] else None
            qty=num(df.iat[r,qc]) if qc < df.shape[1] else None
            if not norm(prod) or qty is None or qty == 0: continue
            dt=date_value(df.iat[r,dc]) if dc is not None and dc < df.shape[1] else fixed_date
            farm=str(df.iat[r,fc]).strip() if fc is not None and pd.notna(df.iat[r,fc]) else ""
            if dt is None:
                review.append({"Feuille":sn,"Ligne":r+1,"Produit":str(prod),"Motif":"Date introuvable"})
                continue
            rows.append({"Date":dt,"Produit_campogest":str(prod).strip(),"Produit_norm":norm(prod),
                         "Consommation":abs(qty),"Ferme_campogest":farm,"Feuille_campogest":str(sn),"Ligne_campogest":r+1})
    return pd.DataFrame(rows), review

def canonical(s):
    n=norm(s)
    aliases={
      "ammonirate 33":"ammonitrate 33",
      "nitrato amonico 34 5":"ammonitrate 33",
      "nitrato amonico 34 5 %":"ammonitrate 33",
    }
    return aliases.get(n,n)

def reconcile(stock, cons):
    if stock.empty and cons.empty:
        return pd.DataFrame()
    for df in (stock,cons):
        if not df.empty: df["Cle_produit"]=df["Produit_norm"].map(canonical)
    products=sorted(set(stock.get("Cle_produit",[])) | set(cons.get("Cle_produit",[])))
    output=[]
    for p in products:
        s=stock[stock["Cle_produit"]==p].copy() if not stock.empty else pd.DataFrame()
        c=cons[cons["Cle_produit"]==p].copy() if not cons.empty else pd.DataFrame()
        # Consumption is allocated FIFO against dated issues, with carry-forward balance.
        lots=[]
        for _,x in s.sort_values("Date").iterrows():
            lots.append({"date":x["Date"],"qty":float(x["Sortie_stock"]),"remaining":float(x["Sortie_stock"]),
                         "name":x["Produit_stock"],"sheet":x["Feuille_stock"]})
        c_by_day=c.groupby("Date",as_index=False)["Consommation"].sum().sort_values("Date") if not c.empty else pd.DataFrame(columns=["Date","Consommation"])
        total_s=float(s["Sortie_stock"].sum()) if not s.empty else 0
        total_c=float(c["Consommation"].sum()) if not c.empty else 0
        remaining=total_s
        for _,cx in c_by_day.iterrows():
            q=float(cx["Consommation"])
            # FIFO issue allocation up to the consumption date; if none available, leave as unmatched consumption.
            eligible=[lot for lot in lots if lot["date"] <= cx["Date"] and lot["remaining"]>0]
            for lot in eligible:
                used=min(q,lot["remaining"]); lot["remaining"]-=used; q-=used
                if q<=1e-9: break
            remaining-=float(cx["Consommation"])
        stock_names=", ".join(sorted(set(s["Produit_stock"].astype(str)))) if not s.empty else ""
        cons_names=", ".join(sorted(set(c["Produit_campogest"].astype(str)))) if not c.empty else ""
        delta=total_s-total_c
        if total_s==0 and total_c>0: status="À vérifier"
        elif total_c==0 and total_s>0: status="À vérifier"
        elif delta < -0.001: status="Anomalie"
        elif delta > 0.001: status="À vérifier"
        else: status="OK"
        # If fertilizer-like product is spread over days, show remaining balance without treating each day as a new issue.
        output.append({"Produit normalisé":p,"Produit Stock":stock_names,"Produit Campogest":cons_names,
                       "Première date Stock":min(s["Date"]) if not s.empty else None,
                       "Dernière date consommation":max(c["Date"]) if not c.empty else None,
                       "Sortie Stock totale":round(total_s,3),"Consommation totale":round(total_c,3),
                       "Solde théorique":round(delta,3),"Statut":status,
                       "Explication":"Consommation totale comparée aux sorties disponibles (FIFO par date). Vérifier les retards de saisie et unités."})
    return pd.DataFrame(output)

# ---------- UI ----------
with st.sidebar:
    st.header("Paramètres")
    farm=st.text_input("Nom / code de la ferme", value="F2")
    st.caption("Les fichiers de cette analyse restent séparés des autres fermes.")

c1,c2=st.columns(2)
with c1:
    stock_file=st.file_uploader("1. Fichier Stock", type=["xlsx","xlsm","xls"], key="stock")
with c2:
    camp_file=st.file_uploader("2. Fichier Campogest Consommation", type=["xlsx","xlsm","xls"], key="camp")

st.info("Chaque ferme est analysée séparément. Les données ne sont pas mélangées entre deux analyses.")
if st.button("🔎 Analyser les deux fichiers", type="primary", disabled=not (stock_file and camp_file)):
    try:
        with st.spinner("Lecture et rapprochement en cours..."):
            stock, rev_s=parse_stock(stock_file)
            cons, rev_c=parse_consumption(camp_file)
            if stock.empty:
                st.error("Aucune ligne Stock reconnue. Vérifie les en-têtes ou envoie le fichier pour adapter le lecteur.")
            elif cons.empty:
                st.error("Aucune ligne Campogest reconnue. Vérifie les en-têtes ou envoie le fichier pour adapter le lecteur.")
            else:
                report=reconcile(stock,cons)
                st.session_state["result"]=(farm,stock,cons,report,rev_s+rev_c)
    except Exception as e:
        st.error(f"Erreur de lecture : {e}")

if "result" in st.session_state:
    farm0,stock,cons,report,review=st.session_state["result"]
    st.subheader(f"Résultat — {farm0}")
    a,b,c=st.columns(3)
    a.metric("Lignes Stock",len(stock)); b.metric("Lignes Campogest",len(cons)); c.metric("Produits rapprochés",len(report))
    st.dataframe(report,use_container_width=True,hide_index=True)
    if review:
        st.warning(f"{len(review)} ligne(s) à vérifier : date manquante ou non reconnue.")
        st.dataframe(pd.DataFrame(review),use_container_width=True,hide_index=True)
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        report.to_excel(writer,index=False,sheet_name="Rapprochement")
        stock.to_excel(writer,index=False,sheet_name="Stock extrait")
        cons.to_excel(writer,index=False,sheet_name="Campogest extrait")
        if review: pd.DataFrame(review).to_excel(writer,index=False,sheet_name="A verifier")
    st.download_button("⬇️ Télécharger le rapport Excel",data=output.getvalue(),
                       file_name=f"Rapport_{farm0}_{datetime.now():%Y%m%d_%H%M}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("Version initiale : les résultats ambigus doivent être contrôlés avant validation. Les unités et concentrations ne sont pas converties.")
