import streamlit as st
import pandas as pd
from io import BytesIO
import matplotlib.pyplot as plt
import plotly.express as px

st.set_page_config(
    page_title="Alfacoating - Contrôle Approvisionnement",
    page_icon="🏭",
    layout="wide"
)

st.markdown("""
<style>
.main {
    background-color: #0e1117;
    color: white;
}
.title-box {
    background: linear-gradient(90deg, #0f3d2e, #167a57);
    padding: 25px;
    border-radius: 20px;
    margin-bottom: 25px;
    color: white;
}
.kpi-card {
    background-color: #161b22;
    padding: 20px;
    border-radius: 18px;
    text-align: center;
    border: 1px solid #2d333b;
}
.big-font {
    font-size: 38px;
    font-weight: bold;
}
.small-font {
    font-size: 18px;
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="title-box">
    <h1>🏭 Alfacoating - Contrôle Approvisionnement</h1>
    <p>Vérification intelligente des stocks, fournisseurs et besoins clients.</p>
</div>
""", unsafe_allow_html=True)

def nettoyer_nombre(val):
    if pd.isna(val):
        return 0

    val = str(val)
    val = val.replace(" ", "")
    val = val.replace(",", ".")

    try:
        return float(val)
    except:
        return 0


def analyser_ligne(row):
    stock = row["En stock"]
    previsions = row["Prévisions"]
    qmin = row["Quantité minimum"]
    qmax = row["Quantité maximale"]

    # Nouvelle logique correcte :
    # + = Fournisseur
    # - = Client

    reception_fournisseur = previsions if previsions > 0 else 0
    besoin_client = abs(previsions) if previsions < 0 else 0

    stock_prevu = stock + reception_fournisseur - besoin_client

    if stock_prevu > qmax:
        statut = "Surapprovisionnement"
        ecart = stock_prevu - qmax

        if stock > qmax and reception_fournisseur > 0:
            diagnostic = "Problème dans les deux : stock déjà élevé + réception fournisseur"

        elif stock > qmax:
            diagnostic = "Problème stock : stock déjà supérieur à la quantité maximale"

        elif reception_fournisseur > 0:
            diagnostic = "Problème fournisseur : réception/commande fournisseur fait dépasser le maximum"

        else:
            diagnostic = "Stock prévu dépasse la quantité maximale"

    elif stock_prevu < qmin:
        statut = "Sous-approvisionnement"
        ecart = qmin - stock_prevu

        if besoin_client > 0:
            diagnostic = "Problème client : besoin client fait descendre sous le minimum"
        else:
            diagnostic = "Stock prévu inférieur à la quantité minimum"

    else:
        statut = "OK"
        ecart = 0
        diagnostic = "Aucun problème"

    return pd.Series([
        reception_fournisseur,
        besoin_client,
        stock_prevu,
        statut,
        ecart,
        diagnostic
    ])


def exporter_excel(df_export):
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(
            writer,
            index=False,
            sheet_name="Résultat"
        )

    output.seek(0)
    return output


fichier = st.file_uploader(
    "📥 Importer le fichier Excel des règles de stock minimum",
    type=["xlsx", "xls"]
)

if fichier is not None:

    try:
        df = pd.read_excel(fichier)

        st.success("✅ Fichier importé avec succès")

        colonnes_obligatoires = [
            "En stock",
            "Prévisions",
            "Quantité minimum",
            "Quantité maximale"
        ]

        colonnes_manquantes = [
            c for c in colonnes_obligatoires
            if c not in df.columns
        ]

        if len(colonnes_manquantes) > 0:
            st.error(f"❌ Colonnes manquantes : {colonnes_manquantes}")
            st.stop()

        for col in colonnes_obligatoires:
            df[col] = df[col].apply(nettoyer_nombre)

        df[[
            "Réception fournisseur",
            "Besoin client",
            "Stock prévu",
            "Statut",
            "Écart",
            "Diagnostic"
        ]] = df.apply(analyser_ligne, axis=1)

        total = len(df)
        total_ok = len(df[df["Statut"] == "OK"])
        total_sur = len(df[df["Statut"] == "Surapprovisionnement"])
        total_sous = len(df[df["Statut"] == "Sous-approvisionnement"])

        c1, c2, c3, c4 = st.columns(4)

        with c1:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="small-font">📦 Total lignes</div>
                <div class="big-font">{total}</div>
            </div>
            """, unsafe_allow_html=True)

        with c2:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="small-font">✅ OK</div>
                <div class="big-font">{total_ok}</div>
            </div>
            """, unsafe_allow_html=True)

        with c3:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="small-font">🔴 Surapprovisionnement</div>
                <div class="big-font">{total_sur}</div>
            </div>
            """, unsafe_allow_html=True)

        with c4:
            st.markdown(f"""
            <div class="kpi-card">
                <div class="small-font">🟠 Sous-approvisionnement</div>
                <div class="big-font">{total_sous}</div>
            </div>
            """, unsafe_allow_html=True)

        st.divider()
        
        st.markdown("### 📈 Stock prévu par rapport aux limites")

        df_graph = df.copy()

        # =========================
        # Détection colonne article
        # =========================

        colonnes_possibles = [
            "Article",
            "Référence",
            "Nom",
            "Produit"
        ]

        colonne_nom = None

        for col in colonnes_possibles:
            if col in df_graph.columns:
                colonne_nom = col
                break

        if colonne_nom is None:
            df_graph["Article"] = df_graph.index.astype(str)
            colonne_nom = "Article"

        # =========================
        # OPTIONS UTILISATEUR
        # =========================

        colA, colB = st.columns(2)

        with colA:

            nb_articles = st.slider(
                "Nombre d'articles à afficher",
                min_value=5,
                max_value=min(100, len(df_graph)),
                value=20
            )

        with colB:

            filtre_statut = st.selectbox(
                "Filtrer par statut",
                ["Tous", "OK", "Surapprovisionnement", "Sous-approvisionnement"]
            )

        # =========================
        # FILTRE STATUT
        # =========================

        if filtre_statut != "Tous":
            df_graph = df_graph[df_graph["Statut"] == filtre_statut]

        # =========================
        # RECHERCHE ARTICLES
        # =========================

        liste_articles = df_graph[colonne_nom].astype(str).unique()

        articles_selectionnes = st.multiselect(
            "🔎 Choisir les articles à visualiser",
            options=sorted(liste_articles)
        )

        if len(articles_selectionnes) > 0:
            df_graph = df_graph[
                df_graph[colonne_nom].isin(articles_selectionnes)
            ]

        # =========================
        # TRI + LIMITATION
        # =========================

        df_graph = df_graph.sort_values(
            "Écart",
            ascending=False
        ).head(nb_articles)

        # =========================
        # GRAPHE
        # =========================

        chart_data = df_graph.set_index(colonne_nom)[[
            "Stock prévu",
            "Quantité minimum",
            "Quantité maximale"
        ]]

        st.line_chart(
            chart_data,
            use_container_width=True
        )

        # ==================================================
        # AJOUT DES GRAPHES DE VISUALISATION
        # ==================================================

        st.divider()
        st.subheader("📊 Visualisations supplémentaires")

        # =========================
        # Tableau KPI dynamique
        # =========================

        st.markdown("### 📈 Tableau KPI dynamique")

        k1, k2, k3, k4 = st.columns(4)

        with k1:
            st.metric("Stock total", f"{int(df['En stock'].sum()):,}")

        with k2:
            st.metric("Stock prévu total", f"{int(df['Stock prévu'].sum()):,}")

        with k3:
            st.metric("Besoin client total", f"{int(df['Besoin client'].sum()):,}")

        with k4:
            st.metric("Réception fournisseur totale", f"{int(df['Réception fournisseur'].sum()):,}")

                # ==================================================
        # MATRICE DE CORRÉLATION RÉELLE
        # ==================================================

        st.divider()
        st.markdown("### 🧠 Matrice de corrélation réelle")

        colonnes_correlation = [
            "En stock",
            "Prévisions",
            "Réception fournisseur",
            "Besoin client",
            "Stock prévu",
            "Quantité minimum",
            "Quantité maximale",
            "Écart"
        ]

        df_corr = df[colonnes_correlation].copy()
        matrice_corr = df_corr.corr()

        fig_corr = px.imshow(
            matrice_corr,
            text_auto=".2f",
            color_continuous_scale="RdBu_r",
            zmin=-1,
            zmax=1,
            aspect="auto"
        )

        fig_corr.update_layout(
            height=700,
            paper_bgcolor="#0e1117",
            plot_bgcolor="#0e1117",
            font_color="white",
            title="Matrice de corrélation entre les variables"
        )

        st.plotly_chart(
            fig_corr,
            use_container_width=True
        )

        st.info("""
        📌 Interprétation :
        - Rouge fort : corrélation positive forte.
        - Bleu fort : corrélation négative forte.
        - Couleur claire : relation faible ou presque nulle.
        """)

        st.divider()

        # =========================
        # Camembert des statuts
        # =========================

        st.markdown("### 🥧 Camembert des statuts")

        import matplotlib.pyplot as plt

        statut_counts = df["Statut"].value_counts()

        fig, ax = plt.subplots()
        ax.pie(
            statut_counts.values,
            labels=statut_counts.index,
            autopct="%1.1f%%",
            startangle=90
        )
        ax.axis("equal")

        st.pyplot(fig)

         # ==================================================
        # HISTOGRAMME DES ÉCARTS AVEC FILTRES
        # ==================================================

        st.markdown("### 📊 Histogramme des écarts")

        hist_data = df.copy()

        # =========================
        # OPTIONS UTILISATEUR
        # =========================

        colH1, colH2 = st.columns(2)

        with colH1:

            nb_articles_hist = st.slider(
                "Nombre d'articles histogramme",
                min_value=5,
                max_value=min(100, len(hist_data)),
                value=20,
                key="slider_hist"
            )

        with colH2:

            filtre_hist = st.selectbox(
                "Filtrer histogramme par statut",
                [
                    "Tous",
                    "OK",
                    "Surapprovisionnement",
                    "Sous-approvisionnement"
                ],
                key="filtre_hist"
            )

        # =========================
        # FILTRE STATUT
        # =========================

        if filtre_hist != "Tous":

            hist_data = hist_data[
                hist_data["Statut"] == filtre_hist
            ]

        # =========================
        # CHOIX ARTICLES
        # =========================

        liste_articles_hist = hist_data[
            colonne_nom
        ].astype(str).unique()

        articles_hist = st.multiselect(
            "🔎 Choisir les articles histogramme",
            options=sorted(liste_articles_hist),
            key="articles_hist"
        )

        if len(articles_hist) > 0:

            hist_data = hist_data[
                hist_data[colonne_nom].isin(articles_hist)
            ]

        # =========================
        # TRI + LIMITATION
        # =========================

        hist_data = hist_data.sort_values(
            "Écart",
            ascending=False
        ).head(nb_articles_hist)

        # =========================
        # GRAPHE
        # =========================

        st.bar_chart(
            hist_data.set_index(colonne_nom)["Écart"],
            use_container_width=True
        )

                # ==================================================
        # COMPARAISON STOCK ACTUEL VS STOCK PRÉVU AVEC FILTRES
        # ==================================================

        st.markdown("### 📦 Comparaison Stock actuel vs Stock prévu")

        compare_data = df.copy()

        colC1, colC2 = st.columns(2)

        with colC1:

            nb_articles_compare = st.slider(
                "Nombre d'articles comparaison",
                min_value=5,
                max_value=min(100, len(compare_data)),
                value=20,
                key="slider_compare"
            )

        with colC2:

            filtre_compare = st.selectbox(
                "Filtrer comparaison par statut",
                [
                    "Tous",
                    "OK",
                    "Surapprovisionnement",
                    "Sous-approvisionnement"
                ],
                key="filtre_compare"
            )

        if filtre_compare != "Tous":

            compare_data = compare_data[
                compare_data["Statut"] == filtre_compare
            ]

        liste_articles_compare = compare_data[
            colonne_nom
        ].astype(str).unique()

        articles_compare = st.multiselect(
            "🔎 Choisir les articles comparaison",
            options=sorted(liste_articles_compare),
            key="articles_compare"
        )

        if len(articles_compare) > 0:

            compare_data = compare_data[
                compare_data[colonne_nom].isin(articles_compare)
            ]

        compare_data = compare_data.sort_values(
            "Stock prévu",
            ascending=False
        ).head(nb_articles_compare)

        st.line_chart(
            compare_data.set_index(colonne_nom)[[
                "En stock",
                "Stock prévu"
            ]],
            use_container_width=True
        )

                # ==================================================
        # BESOINS CLIENTS AVEC FILTRES
        # ==================================================

        st.markdown("### 🛒 Graphique des besoins clients")

        client_data = df.copy()

        colB1, colB2 = st.columns(2)

        with colB1:

            nb_articles_client = st.slider(
                "Nombre d'articles besoins clients",
                min_value=5,
                max_value=min(100, len(client_data)),
                value=20,
                key="slider_client"
            )

        with colB2:

            filtre_client = st.selectbox(
                "Filtrer besoins clients par statut",
                [
                    "Tous",
                    "OK",
                    "Surapprovisionnement",
                    "Sous-approvisionnement"
                ],
                key="filtre_client"
            )

        if filtre_client != "Tous":

            client_data = client_data[
                client_data["Statut"] == filtre_client
            ]

        liste_articles_client = client_data[
            colonne_nom
        ].astype(str).unique()

        articles_client = st.multiselect(
            "🔎 Choisir les articles besoins clients",
            options=sorted(liste_articles_client),
            key="articles_client"
        )

        if len(articles_client) > 0:

            client_data = client_data[
                client_data[colonne_nom].isin(articles_client)
            ]

        client_data = client_data.sort_values(
            "Besoin client",
            ascending=False
        ).head(nb_articles_client)

        st.bar_chart(
            client_data.set_index(colonne_nom)["Besoin client"],
            use_container_width=True
        )

                # ==================================================
        # RÉCEPTIONS FOURNISSEURS AVEC FILTRES
        # ==================================================

        st.markdown("### 🚚 Graphique des réceptions fournisseurs")

        fournisseur_data = df.copy()

        colF1, colF2 = st.columns(2)

        with colF1:

            nb_articles_fournisseur = st.slider(
                "Nombre d'articles réceptions fournisseurs",
                min_value=5,
                max_value=min(100, len(fournisseur_data)),
                value=20,
                key="slider_fournisseur"
            )

        with colF2:

            filtre_fournisseur = st.selectbox(
                "Filtrer réceptions fournisseurs par statut",
                [
                    "Tous",
                    "OK",
                    "Surapprovisionnement",
                    "Sous-approvisionnement"
                ],
                key="filtre_fournisseur"
            )

        # =========================
        # FILTRE STATUT
        # =========================

        if filtre_fournisseur != "Tous":

            fournisseur_data = fournisseur_data[
                fournisseur_data["Statut"] == filtre_fournisseur
            ]

        # =========================
        # CHOIX ARTICLES
        # =========================

        liste_articles_fournisseur = fournisseur_data[
            colonne_nom
        ].astype(str).unique()

        articles_fournisseur = st.multiselect(
            "🔎 Choisir les articles réceptions fournisseurs",
            options=sorted(liste_articles_fournisseur),
            key="articles_fournisseur"
        )

        if len(articles_fournisseur) > 0:

            fournisseur_data = fournisseur_data[
                fournisseur_data[colonne_nom].isin(articles_fournisseur)
            ]

        # =========================
        # TRI + LIMITATION
        # =========================

        fournisseur_data = fournisseur_data.sort_values(
            "Réception fournisseur",
            ascending=False
        ).head(nb_articles_fournisseur)

        # =========================
        # GRAPHE
        # =========================

        st.bar_chart(
            fournisseur_data.set_index(colonne_nom)["Réception fournisseur"],
            use_container_width=True
        )

        # =========================
        # Heatmap des problèmes
        # =========================

        st.markdown("### 🔥 Heatmap des problèmes")

        heatmap_data = df[[
            colonne_nom,
            "En stock",
            "Prévisions",
            "Réception fournisseur",
            "Besoin client",
            "Stock prévu",
            "Quantité minimum",
            "Quantité maximale",
            "Écart",
            "Statut"
        ]].copy()

        styled_heatmap = heatmap_data.style.background_gradient(
            cmap="Reds",
            subset=["Écart"]
        )

        st.dataframe(
            styled_heatmap,
            use_container_width=True,
            height=500
        )

                # ==================================================
        # COURBE ÉVOLUTION THÉORIQUE AVEC FILTRES
        # ==================================================

        st.markdown("### 📉 Courbe évolution théorique")

        evolution_data = df.copy()

        colE1, colE2 = st.columns(2)

        with colE1:

            nb_articles_evolution = st.slider(
                "Nombre d'articles évolution",
                min_value=5,
                max_value=min(100, len(evolution_data)),
                value=20,
                key="slider_evolution"
            )

        with colE2:

            filtre_evolution = st.selectbox(
                "Filtrer évolution par statut",
                [
                    "Tous",
                    "OK",
                    "Surapprovisionnement",
                    "Sous-approvisionnement"
                ],
                key="filtre_evolution"
            )

        if filtre_evolution != "Tous":

            evolution_data = evolution_data[
                evolution_data["Statut"] == filtre_evolution
            ]

        liste_articles_evolution = evolution_data[
            colonne_nom
        ].astype(str).unique()

        articles_evolution = st.multiselect(
            "🔎 Choisir les articles évolution",
            options=sorted(liste_articles_evolution),
            key="articles_evolution"
        )

        if len(articles_evolution) > 0:

            evolution_data = evolution_data[
                evolution_data[colonne_nom].isin(articles_evolution)
            ]

        evolution_data = evolution_data.sort_values(
            "Besoin client",
            ascending=False
        ).head(nb_articles_evolution)

        st.area_chart(
            evolution_data.set_index(colonne_nom)[[
                "En stock",
                "Stock prévu"
            ]],
            use_container_width=True
        )

        filtre = st.selectbox(
            "🔎 Filtrer les résultats",
            [
                "Tous",
                "OK",
                "Surapprovisionnement",
                "Sous-approvisionnement"
            ]
        )

        if filtre == "Tous":
            df_affiche = df.copy()
        else:
            df_affiche = df[df["Statut"] == filtre]

        def colorer_statut(val):
            if val == "Surapprovisionnement":
                return "background-color:#ff4b4b;color:white;font-weight:bold"
            elif val == "Sous-approvisionnement":
                return "background-color:#ffa500;color:black;font-weight:bold"
            elif val == "OK":
                return "background-color:#28a745;color:white;font-weight:bold"
            return ""

        st.subheader("📊 Résultat de l’analyse")

        styled_df = df_affiche.style.map(
            colorer_statut,
            subset=["Statut"]
        )

        st.dataframe(
            styled_df,
            use_container_width=True,
            height=650
        )

        st.divider()

        st.subheader("🔴 Diagnostic détaillé")

        df_sur = df[df["Statut"] == "Surapprovisionnement"]

        if len(df_sur) == 0:
            st.success("✅ Aucun surapprovisionnement détecté")
        else:
            st.dataframe(
                df_sur,
                use_container_width=True,
                height=400
            )

        st.divider()

        st.subheader("📥 Télécharger les fichiers Excel")

        df_ok = df[df["Statut"] == "OK"]
        df_sous = df[df["Statut"] == "Sous-approvisionnement"]

        col1, col2, col3, col4 = st.columns(4)

        with col1:
            st.download_button(
                label="📊 Télécharger tout",
                data=exporter_excel(df),
                file_name="analyse_complete_alfacoating.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        with col2:
            st.download_button(
                label="✅ Télécharger OK",
                data=exporter_excel(df_ok),
                file_name="articles_ok.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        with col3:
            st.download_button(
                label="🔴 Télécharger Surapprovisionnement",
                data=exporter_excel(df_sur),
                file_name="surapprovisionnement.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        with col4:
            st.download_button(
                label="🟠 Télécharger Sous-approvisionnement",
                data=exporter_excel(df_sous),
                file_name="sous_approvisionnement.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"❌ Erreur : {e}")

else:
    st.info("📌 Importez un fichier Excel pour commencer l’analyse.")