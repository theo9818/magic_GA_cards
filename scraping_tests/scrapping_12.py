import streamlit as st
import pandas as pd
import numpy as np
import os
import requests
import time
import json
from datetime import datetime
import altair as alt

# --------------------------
# CONFIGURATION
# --------------------------
FOLDER_DATA = r"C:\_JdR\Magic_Gathering_Arena\Data_Files"
if not os.path.exists(FOLDER_DATA):
    os.makedirs(FOLDER_DATA)

DEFAULT_EXCEL = r"C:\_JdR\Magic_Gathering_Arena\Data\fichier_stock_2.xlsx"
DEFAULT_CSV = r"C:\_JdR\Magic_Gathering_Arena\Data\fichier_stock_ajour.csv"
PATH_JSON_ANNEES = r"C:\_JdR\Magic_Gathering_Arena\Data\editions_annees.json"

st.set_page_config(page_title="Suivi prix - Magic (Excel + Scryfall)", layout="wide")

# Chargement du dictionnaire des années depuis le fichier JSON
@st.cache_data
def load_editions_years(json_path):
    if os.path.exists(json_path):
        with open(json_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}

dict_annees = load_editions_years(PATH_JSON_ANNEES)

# --------------------------
# MOTEUR DE PRIX (SCRYFALL)
# --------------------------
def get_scryfall_data(set_code, collector_number, foil_status):
    """Cible la carte exacte via Set/Numéro et gère le prix Foil/Non-Foil."""
    url = f"https://api.scryfall.com/cards/{set_code.lower()}/{collector_number}"
    try:
        resp = requests.get(url, timeout=5)
        time.sleep(0.12) # Respect de la limite de Scryfall (50-100ms)
        if resp.status_code == 200:
            data = resp.json()
            prices = data.get("prices", {})
            if str(foil_status).upper() == 'O':
                price = prices.get("eur_foil") or prices.get("usd_foil")
            else:
                price = prices.get("eur") or prices.get("usd")
            return price, "Succès"
    except Exception:
        pass
    return None, "Échec"

def update_data_prices(excel_path):
    """Met à jour les prix et sauvegarde sans corrompre la session Streamlit."""
    df = pd.read_excel(excel_path, dtype={'NUMERO': str, 'EDITION_SET': str})
    df.columns = [str(c).strip().upper() for c in df.columns]
    
    new_date = datetime.now().strftime("%d/%m/%Y")
    if new_date not in df.columns:
        df[new_date] = np.nan
    
    log_col = f"LOG_{new_date.replace('/', '_')}"
    df[log_col] = ""
    
    progress_text = "Mise à jour via Scryfall en cours..."
    my_bar = st.progress(0, text=progress_text)
    total = len(df)
    
    for idx, row in df.iterrows():
        set_code = str(row.get("EDITION_SET", "")).strip()
        num = str(row.get("NUMERO", "")).strip()
        foil = str(row.get("FOIL", "N")).strip().upper()
        
        if set_code and num and set_code != "NAN" and num != "NAN":
            price, status = get_scryfall_data(set_code, num, foil)
            df.at[idx, log_col] = status
            if price:
                df.at[idx, new_date] = float(str(price).replace(',', '.'))
        else:
            df.at[idx, log_col] = "Données manquantes"
        
        if idx % 5 == 0 or idx == total - 1:
            my_bar.progress((idx + 1) / total, text=f"Traitement : {idx+1}/{total} cartes")
    
    df.to_excel(excel_path, index=False)
    df.to_csv(DEFAULT_CSV, index=False, sep=";", encoding="utf-8-sig")
    my_bar.empty() 
    return True

# --------------------------
# TRAITEMENT & NORMALISATION
# --------------------------
def normalise_colnames(df):
    df.columns = [str(c).strip().upper() for c in df.columns]
    if "NUMERO" in df.columns:
        df["NUMERO"] = df["NUMERO"].astype(str).replace("nan", "")
    return df

def detect_date_columns(df):
    date_cols = []
    for c in df.columns:
        if "LOG_" in str(c): continue
        parsed = pd.to_datetime(str(c), dayfirst=True, errors='coerce', format='mixed')
        if not pd.isna(parsed) and not str(c).isalpha():
            date_cols.append(c)
    return date_cols

def excel_to_long(df):
    df = normalise_colnames(df.copy())
    date_cols = detect_date_columns(df)
    if not date_cols: return pd.DataFrame()
    
    latest_log = [c for c in df.columns if "LOG_" in str(c)]
    log_to_keep = latest_log[-1] if latest_log else None
    id_vars = [c for c in df.columns if c not in date_cols and "LOG_" not in str(c)]
    if log_to_keep: id_vars.append(log_to_keep)
    
    df_long = df.melt(id_vars=id_vars, value_vars=date_cols, var_name="Date", value_name="Prix")
    df_long["Date"] = pd.to_datetime(df_long["Date"], dayfirst=True, errors="coerce", format='mixed')
    df_long["Prix"] = pd.to_numeric(df_long["Prix"], errors="coerce")
    
    if log_to_keep: df_long = df_long.rename(columns={log_to_keep: "STATUS_DEBUG"})
    else: df_long["STATUS_DEBUG"] = "N/A"
    
    return df_long.dropna(subset=["Date"])

# --------------------------
# INTERFACE STREAMLIT
# --------------------------
st.title("📈 Suivi des prix - Magic (Excel + Scraping)")

st.sidebar.header("Fichiers")
uploaded = st.sidebar.file_uploader("Uploader Excel", type=["xlsx", "xls"])

if st.sidebar.button("🔄 Actualiser prix (Scryfall)"):
    if os.path.exists(DEFAULT_EXCEL):
        success = update_data_prices(DEFAULT_EXCEL)
        if success:
            st.sidebar.success("Fichier mis à jour !")
            st.cache_data.clear()
            st.rerun() 
    else:
        st.sidebar.error("Fichier Excel introuvable sur le disque.")

df_raw = None
dtype_custom = {'NUMERO': str, 'EDITION_SET': str}

if uploaded:
    df_raw = pd.read_excel(uploaded, dtype=dtype_custom)
elif os.path.exists(DEFAULT_EXCEL):
    df_raw = pd.read_excel(DEFAULT_EXCEL, dtype=dtype_custom)

if df_raw is not None:
    df_long = excel_to_long(df_raw)
    
    if not df_long.empty:
        all_dates = sorted(df_long["Date"].unique())
        latest_date = all_dates[-1]

        st.sidebar.header("Affichage")
        mode = st.sidebar.radio("Mode", ["Dernière date uniquement", "Historique / Évolution", "Logs & Débogage"])

        st.sidebar.header("Filtres généraux")
        editions_complet = sorted(df_long["EDITION"].unique().astype(str)) if "EDITION" in df_long.columns else []
        raretes = sorted(df_long["RARETE"].unique().astype(str))
        terrains = sorted(df_long["TERRAIN"].dropna().unique().astype(str)) if "TERRAIN" in df_long.columns else []
        types = sorted(df_long["TYPE"].dropna().unique().astype(str)) if "TYPE" in df_long.columns else []
        foils = sorted(df_long["FOIL"].dropna().unique().astype(str)) if "FOIL" in df_long.columns else []

        sel_ed = st.sidebar.multiselect("Édition", editions_complet)
        sel_ra = st.sidebar.multiselect("Rareté", raretes)
        sel_te = st.sidebar.multiselect("Terrain", terrains)
        sel_ty = st.sidebar.multiselect("Type", types)
        sel_fo = st.sidebar.multiselect("Foil (O/N)", foils)
        search = st.sidebar.text_input("Recherche par nom")

        df_filt = df_long.copy()
        if sel_ed: df_filt = df_filt[df_filt["EDITION"].isin(sel_ed)]
        if sel_ra: df_filt = df_filt[df_filt["RARETE"].isin(sel_ra)]
        if sel_te: df_filt = df_filt[df_filt["TERRAIN"].isin(sel_te)]
        if sel_ty: df_filt = df_filt[df_filt["TYPE"].isin(sel_ty)]
        if sel_fo: df_filt = df_filt[df_filt["FOIL"].isin(sel_fo)]
        if search: df_filt = df_filt[df_filt["NOM"].str.contains(search, case=False, na=False)]

        if mode == "Dernière date uniquement":
            st.subheader(f"🔎 Prix au {latest_date.strftime('%d/%m/%Y')}")
            df_latest = df_filt[df_filt["Date"] == latest_date].copy()
            
            # Zone de tri
            col_sort1, col_sort2, col_sort3 = st.columns(3)
            
            with col_sort1:
                sort_option = st.selectbox("Trier par défaut", ["Prix (décroissant)", "Prix (croissant)", "Nom"])
            with col_sort2:
                btn_sort_ed = st.button("📑 Trier par Édition + Numéro", use_container_width=True)
            with col_sort3:
                btn_sort_chrono = st.button("⏳ Trier par Année + Édition + Numéro", use_container_width=True)
            
            # Application des logiques de tri
            if btn_sort_chrono:
                # On ajoute temporairement une colonne ANNEE basée sur le dictionnaire JSON
                # Si l'édition n'est pas trouvée, on lui attribue l'année 9999 pour la mettre à la fin
                df_latest["ANNEE_TRI"] = df_latest["EDITION"].map(dict_annees).fillna(9999).astype(int)
                
                # Conversion propre du numéro en numérique pour un tri séquentiel logique (ex: 2 avant 10)
                df_latest["NUMERO_NUM"] = pd.to_numeric(df_latest["NUMERO"], errors='coerce').fillna(0).astype(int)
                
                df_latest = df_latest.sort_values(["ANNEE_TRI", "EDITION", "NUMERO_NUM"], ascending=[True, True, True])
            elif btn_sort_ed:
                df_latest = df_latest.sort_values(["EDITION_SET", "NUMERO"])
            else:
                if sort_option == "Prix (décroissant)":
                    df_latest = df_latest.sort_values("Prix", ascending=False)
                elif sort_option == "Prix (croissant)":
                    df_latest = df_latest.sort_values("Prix", ascending=True)
                elif sort_option == "Nom":
                    df_latest = df_latest.sort_values("NOM", ascending=True)

            cols_view = ["NOM", "EDITION", "RARETE", "TERRAIN", "TYPE", "NUMERO", "FOIL", "Prix"]
            st.dataframe(df_latest[[c for c in cols_view if c in df_latest.columns]], use_container_width=True)

            top_n = st.slider("Montrer top N cartes", 5, 50, 10)
            chart_df = df_latest.dropna(subset=["Prix"]).sort_values("Prix", ascending=False).head(top_n)
            if not chart_df.empty:
                chart = alt.Chart(chart_df).mark_bar().encode(
                    x=alt.X('Prix:Q', title="Prix (€)"),
                    y=alt.Y('NOM:N', sort='-x', title="Carte"), 
                    tooltip=['NOM', 'Prix', 'EDITION']
                ).properties(height=400)
                st.altair_chart(chart, use_container_width=True)

        elif mode == "Historique / Évolution":
            st.subheader("📊 Évolution de la Collection")
            evol_df = df_filt.groupby("Date")["Prix"].agg(TOTAL='sum', MOYENNE='mean', NB_CARTES='count').reset_index().sort_values("Date")
            
            st.markdown("### 💰 Évolution de la Valeur Totale")
            chart_total = alt.Chart(evol_df).mark_line(point=True, color="#1f77b4").encode(
                x=alt.X('Date:T', title="Date"),
                y=alt.Y('TOTAL:Q', title="Valeur Totale (€)"),
                tooltip=[alt.Tooltip('Date:T', format='%d/%m/%Y'), 'TOTAL', 'NB_CARTES']
            ).properties(height=350)
            st.altair_chart(chart_total, use_container_width=True)
            
            st.markdown("### 📈 Évolution de la Valeur Moyenne")
            chart_mean = alt.Chart(evol_df).mark_line(point=True, color="#ff7f0e").encode(
                x=alt.X('Date:T', title="Date"),
                y=alt.Y('MOYENNE:Q', title="Prix Moyen (€)"),
                tooltip=[alt.Tooltip('Date:T', format='%d/%m/%Y'), 'MOYENNE', 'NB_CARTES']
            ).properties(height=350)
            st.altair_chart(chart_mean, use_container_width=True)

            st.markdown("---")
            st.subheader("🏆 Top des Editions en plus forte progression")
            if len(all_dates) >= 2:
                d_latest, d_prev = all_dates[-1], all_dates[-2]
                df_prog = df_filt[df_filt["Date"].isin([d_prev, d_latest])]
                prog_agg = df_prog.groupby(["EDITION", "Date"])["Prix"].sum().unstack("Date").reset_index()
                prog_agg.columns = ["EDITION", "PRIX_PRECEDENT", "PRIX_ACTUEL"]
                prog_agg["AUGMENTATION (€)"] = prog_agg["PRIX_ACTUEL"] - prog_agg["PRIX_PRECEDENT"]
                prog_agg["AUGMENTATION (%)"] = (prog_agg["AUGMENTATION (€)"] / prog_agg["PRIX_PRECEDENT"]) * 100
                prog_agg = prog_agg.sort_values("AUGMENTATION (€)", ascending=False).dropna()
                n_prog = st.slider("Nombre d'éditions à afficher", 1, 50, 10, key="slider_prog")
                st.dataframe(prog_agg.head(n_prog).style.format({
                    'PRIX_PRECEDENT': '{:.2f} €', 'PRIX_ACTUEL': '{:.2f} €',
                    'AUGMENTATION (€)': '+{:.2f} €', 'AUGMENTATION (%)': '{:.2f} %'
                }), use_container_width=True)
            else:
                st.info("Historique insuffisant pour calculer une progression.")

        elif mode == "Logs & Débogage":
            st.subheader("⚠️ Logs de scrapping")
            df_db = df_filt[df_filt["Date"] == latest_date]
            df_fail = df_db[df_db["Prix"].isna() | (df_db["STATUS_DEBUG"] == "Échec")]
            st.dataframe(df_fail[["NOM", "EDITION_SET", "NUMERO", "STATUS_DEBUG"]], use_container_width=True)

        st.markdown(f"### 📋 Statistiques des prix par date")
        def q1(x): return x.quantile(0.25)
        def q3(x): return x.quantile(0.75)

        stats = df_filt.groupby("Date")["Prix"].agg(
            COUNT='count', 
            SOMME_TOTALE='sum', 
            MOYENNE='mean',
            Q1=q1,
            MEDIANE='median',
            Q3=q3
        ).reset_index().sort_values("Date", ascending=False)
        
        stats_display = stats.copy()
        stats_display["Date"] = stats_display["Date"].dt.strftime('%d/%m/%Y')
        
        st.dataframe(stats_display.style.format({
            'SOMME_TOTALE': '{:.2f} €', 
            'MOYENNE': '{:.2f} €',
            'Q1': '{:.2f} €',
            'MEDIANE': '{:.2f} €',
            'Q3': '{:.2f} €'
        }), use_container_width=True)

    else:
        st.warning("Aucune donnée de date détectée.")
else:
    st.info("Aucune donnée chargée.")