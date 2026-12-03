import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side
from io import BytesIO
import matplotlib.pyplot as plt
from reportlab.platypus import SimpleDocTemplate, Image as RLImage
import tempfile
import time

# ==============================
# CONFIG
# ==============================
st.set_page_config(
    page_title="BOM Comparator - Express Luck",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Positions des colonnes du BOM Express Luck (0 = colonne A)
# A: Search Number | B: Main/Substitution | C: Part Number
# D: Material Name | E: Specification     | F: QTY
COL_MAIN_SUB = 1   # B
COL_PN = 2         # C
COL_DESC = 4       # E
COL_QTY = 5        # F

SAV_RATE = 0.02

st.markdown("""
    <style>
    .main-header {
        text-align: center;
        padding: 1rem;
        background: linear-gradient(90deg, #1e3c72, #2a5298);
        border-radius: 10px;
        margin-bottom: 2rem;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown(
    '<div class="main-header"><h1 style="color:white;">📊 BOM vs Packing Comparison Tool ⚖️<br>'
    '<span style="font-size:0.5em;">Express Luck (Main / Substitution)</span></h1></div>',
    unsafe_allow_html=True
)

# ==============================
# INPUTS
# ==============================
bom_file = st.file_uploader("📄  Upload BOM file (Express Luck)", type=["xlsx", "xls"])
packing_file = st.file_uploader("📦 Upload Packing file", type=["xlsx", "xls"])

model_input = st.text_input("📺 Enter Model")
lot_input = st.text_input(" 🔢 Enter Lot Quantity")

run = st.button("🚀 Compare")


# ==============================
# OUTILS
# ==============================
def clean_pn(value):
    if pd.isna(value):
        return ""
    return str(value).strip().upper()


def build_groups(bom):
    """
    Construit les groupes d'articles à partir de la séquence des lignes.
    - Une ligne Main ouvre un nouvel article.
    - Les lignes Substitution qui suivent appartiennent à cet article.
    - La qty du groupe = qty de la ligne Main (la qty des Sub est ignorée).
    """
    groups = []
    current = None
    warnings = []

    for _, row in bom.iterrows():
        kind = str(row.iloc[COL_MAIN_SUB]).strip().lower()
        pn = clean_pn(row.iloc[COL_PN])
        if pn == "":
            continue

        desc = "" if pd.isna(row.iloc[COL_DESC]) else str(row.iloc[COL_DESC]).strip()
        qty = pd.to_numeric(row.iloc[COL_QTY], errors="coerce")
        qty = 0 if pd.isna(qty) else float(qty)

        if kind.startswith("main"):
            current = {
                "main_pn": pn,
                "description": desc,
                "qty": qty,
                "subs": []
            }
            groups.append(current)

        elif kind.startswith("sub"):
            if current is None:
                # Sub sans Main avant lui : on le traite comme un article seul
                warnings.append(f"Substitution {pn} sans Main avant elle")
                current = {"main_pn": pn, "description": desc, "qty": qty, "subs": []}
                groups.append(current)
            else:
                current["subs"].append(pn)

    return groups, warnings


# ==============================
# KPI
# ==============================
def show_kpis(df):
    total = len(df)
    ref_change_pairs = len(st.session_state.get("ref_changes", {}))

    conform = (df["Remark"] == "✅ Conform").sum()
    missing = (df["Remark"] == "❌ Missing item").sum()
    packing_only = (df["Remark"] == "📦 Packing only").sum()
    qty_missing = (df["Remark"] == "⚠ Qty missing").sum()

    st.markdown(f"### 📊 Total Articles: {total}")

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("✅ Conform", conform)
    c2.metric("❌ Missing", missing)
    c3.metric("📦 Packing only", packing_only)
    c4.metric("⚠ Qty missing", qty_missing)
    c5.metric("🔄 Ref Change", ref_change_pairs)


def generate_pie_chart(df):
    conform = (df["Remark"] == "✅ Conform").sum()
    missing = (df["Remark"] == "❌ Missing item").sum()
    packing_only = (df["Remark"] == "📦 Packing only").sum()
    qty_missing = (df["Remark"] == "⚠ Qty missing").sum()
    ref_change_pairs = len(st.session_state.get("ref_changes", {}))

    labels = ["Conform", "Missing", "Packing Only", "Qty Missing", "Ref Change"]
    values = [conform, missing, packing_only, qty_missing, ref_change_pairs]
    colors = ['#4CAF50', '#F44336', '#9C27B0', '#FF9800', '#2196F3']

    fig, ax = plt.subplots(figsize=(4, 4))
    ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90, colors=colors)
    ax.set_title("KPI Distribution (Articles)")
    return fig


# ==============================
# TABLE STYLE
# ==============================
def highlight_remark_column(df):
    base = "color: white; font-weight: bold; border: 2px solid #000000; border-radius: 5px;"
    colors = {
        "✅ Conform": "#4CAF50",
        "⚠ Qty missing": "#FF9800",
        "❌ Missing item": "#F44336",
        "📦 Packing only": "#9C27B0",
        "🔄 Reference Change": "#2196F3",
    }
    styles = [f"background-color: {colors[v]}; {base}" if v in colors else "" for v in df["Remark"]]
    style_df = pd.DataFrame("", index=df.index, columns=df.columns)
    style_df["Remark"] = styles
    return style_df


# ==============================
# EXCEL EXPORT
# ==============================
def export_excel(df, common_equipment_df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Résultats détaillés")
        if not common_equipment_df.empty:
            common_equipment_df.to_excel(writer, index=False, sheet_name="Équipements communs")
    output.seek(0)
    wb = load_workbook(output)

    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    color_map = {
        "✅ Conform": "C6EFCE",
        "⚠ Qty missing": "FFEB9C",
        "❌ Missing item": "FFC7CE",
        "📦 Packing only": "E6D0FF",
        "🔄 Reference Change": "B3D9FF"
    }

    def autosize(ws):
        for column in ws.columns:
            max_length = max((len(str(c.value)) for c in column if c.value is not None), default=0)
            ws.column_dimensions[column[0].column_letter].width = min(max_length + 2, 40)

    ws1 = wb["Résultats détaillés"]
    for row in ws1.iter_rows():
        for cell in row:
            cell.border = thin_border

    # Trouver la colonne Remark par son nom
    headers = [c.value for c in ws1[1]]
    remark_idx = headers.index("Remark") if "Remark" in headers else None

    if remark_idx is not None:
        for row in ws1.iter_rows(min_row=2, max_row=ws1.max_row):
            val = row[remark_idx].value
            if val in color_map:
                fill = PatternFill(start_color=color_map[val], end_color=color_map[val], fill_type="solid")
                for cell in row:
                    cell.fill = fill
    autosize(ws1)

    if not common_equipment_df.empty and "Équipements communs" in wb.sheetnames:
        ws2 = wb["Équipements communs"]
        for row in ws2.iter_rows():
            for cell in row:
                cell.border = thin_border
        autosize(ws2)

    final = BytesIO()
    wb.save(final)
    final.seek(0)
    return final


# ==============================
# MAIN CALCULATION
# ==============================
if run:
    if not bom_file or not packing_file:
        st.error("Upload both files")
        st.stop()
    if not model_input:
        st.error("Enter model")
        st.stop()
    if not lot_input.isdigit():
        st.error("Lot must be numeric")
        st.stop()
    lot = int(lot_input)

    bom = pd.read_excel(bom_file)
    packing = pd.read_excel(packing_file)
    bom.columns = bom.columns.astype(str).str.strip()
    packing.columns = packing.columns.str.strip()

    if bom.shape[1] <= COL_QTY:
        st.error("Le BOM doit contenir au moins 6 colonnes (A à F)")
        st.stop()

    # ---- Nettoyage packing ----
    packing["Model"] = packing["Model"].astype(str).str.strip()
    packing["Model"] = packing["Model"].replace("", None).replace("-", None).replace("nan", None)
    packing["PN"] = packing["PN"].apply(clean_pn)

    common_equipment = packing[packing["Model"].isna()].copy()
    packing_with_model = packing[packing["Model"].notna()].copy()
    packing_with_model["Model"] = packing_with_model["Model"].ffill()
    packing_model = packing_with_model[packing_with_model["Model"] == model_input]

    if packing_model.empty and common_equipment.empty:
        st.error("Model not found and no common equipment")
        st.stop()

    common_equipment_summary = pd.DataFrame()
    if not common_equipment.empty:
        common_equipment_summary = (
            common_equipment.groupby(["PN", "Description"])["packing_qty"].sum().reset_index()
            .rename(columns={"packing_qty": "Qty expédiée"})
        )

    # ---- BOM (groupes Main + Subs) vs Packing ----
    if not packing_model.empty:
        groups, group_warnings = build_groups(bom)
        for w in group_warnings:
            st.warning(f"⚠️ {w}")

        packing_model = packing_model.copy()
        packing_model["packing_qty"] = pd.to_numeric(packing_model["packing_qty"], errors="coerce").fillna(0)
        pack_qty = packing_model.groupby("PN")["packing_qty"].sum().to_dict()
        pack_desc = packing_model.groupby("PN")["Description"].first().to_dict()

        rows = []
        all_bom_pns = set()

        for g in groups:
            pns = [g["main_pn"]] + g["subs"]
            all_bom_pns.update(pns)

            found = {}
            for p in pns:
                if p in pack_qty and p not in found:
                    found[p] = pack_qty[p]

            total_found = sum(found.values())
            mp = g["qty"] * lot
            sav = mp * SAV_RATE
            required = mp + sav

            if not found:
                remark = "❌ Missing item"
                info = ""
            else:
                remark = "✅ Conform" if total_found >= required else "⚠ Qty missing"
                subs_found = [p for p in found if p != g["main_pn"]]
                if subs_found:
                    info = "Substitution utilisée : " + ", ".join(f"{p} ({found[p]:g})" for p in subs_found)
                    if g["main_pn"] in found:
                        info = f"Main {g['main_pn']} ({found[g['main_pn']]:g}) + " + info
                else:
                    info = ""

            rows.append({
                "PN": g["main_pn"],
                "Description": g["description"],
                "Substitutions": ", ".join(g["subs"]),
                "Qty BOM": g["qty"],
                "Packing list qty": total_found,
                "MP": mp,
                "SAV": sav,
                "Qty (MP+SAV)": required,
                "Balance": total_found - required,
                "Remark": remark,
                "Info": info,
            })

        # Articles présents dans le packing mais dans aucun groupe du BOM
        for p, q in pack_qty.items():
            if p not in all_bom_pns:
                rows.append({
                    "PN": p,
                    "Description": pack_desc.get(p, ""),
                    "Substitutions": "",
                    "Qty BOM": 0,
                    "Packing list qty": q,
                    "MP": 0,
                    "SAV": 0,
                    "Qty (MP+SAV)": 0,
                    "Balance": q,
                    "Remark": "📦 Packing only",
                    "Info": "",
                })

        result = pd.DataFrame(rows)
    else:
        result = pd.DataFrame()

    st.session_state["result"] = result
    st.session_state["common_equipment"] = common_equipment_summary
    st.session_state["data_ready"] = True
    if "ref_changes" not in st.session_state:
        st.session_state["ref_changes"] = {}

# ==============================
# AFFICHAGE DES RÉSULTATS
# ==============================
if st.session_state.get("data_ready"):
    result = st.session_state["result"].copy() if not st.session_state["result"].empty else pd.DataFrame()
    common_equipment = st.session_state["common_equipment"]

    if not result.empty:
        for old_ref, new_ref in st.session_state["ref_changes"].items():
            result.loc[result["PN"] == old_ref, "Remark"] = "🔄 Reference Change"
            result.loc[result["PN"] == new_ref, "Remark"] = "🔄 Reference Change"

    st.success("Comparison completed ✅")

    if not result.empty:
        show_kpis(result)
        st.markdown("---")

    if not common_equipment.empty:
        st.markdown("### 🛠️ Équipements communs expédiés avec la marchandise")
        st.markdown("*Ces équipements sont livrés avec tous les modèles (pas de modèle spécifique)*")
        styled_common = common_equipment.style.set_properties(**{
            'background-color': '#E3F2FD',
            'color': '#0D47A1',
            'font-weight': 'bold',
            'border': '2px solid #000000',
            'border-radius': '5px'
        })
        st.dataframe(styled_common, use_container_width=True)
        st.markdown("---")

    if not result.empty:
        styled = result.style.apply(highlight_remark_column, axis=None)
        st.dataframe(styled, use_container_width=True)
        st.markdown("---")
    else:
        st.info("ℹ️ Aucune donnée trouvée pour le modèle sélectionné")
        st.markdown("---")

    # ---- Gestion changement de référence ----
    if not result.empty:
        st.markdown("### 🔄 Gestion des changements de référence")
        tab1, tab2, tab3 = st.tabs(["➕ Nouveau changement", "📋 Changements actifs", "ℹ️ Aide"])

        with tab1:
            missing_items = result[result["Remark"] == "❌ Missing item"]
            packing_items = result[result["Remark"] == "📦 Packing only"]

            if missing_items.empty or packing_items.empty:
                st.warning("⚠️ Aucun article 'Missing' ou 'Packing only' détecté pour créer un changement de référence")
            else:
                s1, s2 = st.columns(2)
                s1.info(f"❌ **{len(missing_items)}** article(s) 'Missing' disponibles")
                s2.info(f"📦 **{len(packing_items)}** article(s) 'Packing only' disponibles")
                st.markdown("---")

                col1, col2 = st.columns(2)
                selected_missing = None
                selected_packing = None

                with col1:
                    st.markdown("**❌ Ancienne référence (Missing)**")
                    search_missing = st.text_input("🔍 Rechercher", placeholder="PN ou Description...", key="search_missing")
                    missing_filtered = missing_items
                    if search_missing:
                        missing_filtered = missing_items[
                            missing_items["PN"].str.contains(search_missing, case=False, na=False) |
                            missing_items["Description"].str.contains(search_missing, case=False, na=False)
                        ]
                    if not missing_filtered.empty:
                        selected_missing = st.selectbox(
                            "Sélectionner l'article manquant",
                            options=missing_filtered["PN"].tolist(),
                            format_func=lambda x: f"🔴 {x} - {missing_filtered[missing_filtered['PN']==x]['Description'].values[0][:60]}",
                            key="missing_select"
                        )
                        d = missing_filtered[missing_filtered["PN"] == selected_missing].iloc[0]
                        st.caption(f"📝 {d['Description'][:100]}")
                        st.caption(f"📊 Quantité BOM: {d['Qty BOM']:.0f}")
                    else:
                        st.warning("Aucun résultat trouvé")

                with col2:
                    st.markdown("**📦 Nouvelle référence (Packing only)**")
                    search_packing = st.text_input("🔍 Rechercher", placeholder="PN ou Description...", key="search_packing")
                    packing_filtered = packing_items
                    if search_packing:
                        packing_filtered = packing_items[
                            packing_items["PN"].str.contains(search_packing, case=False, na=False) |
                            packing_items["Description"].str.contains(search_packing, case=False, na=False)
                        ]
                    if not packing_filtered.empty:
                        selected_packing = st.selectbox(
                            "Sélectionner le nouvel article",
                            options=packing_filtered["PN"].tolist(),
                            format_func=lambda x: f"🔵 {x} - {packing_filtered[packing_filtered['PN']==x]['Description'].values[0][:60]}",
                            key="packing_select"
                        )
                        d = packing_filtered[packing_filtered["PN"] == selected_packing].iloc[0]
                        st.caption(f"📝 {d['Description'][:100]}")
                        st.caption(f"📊 Quantité Packing: {d['Packing list qty']:.0f}")
                    else:
                        st.warning("Aucun résultat trouvé")

                if selected_missing and selected_packing:
                    st.markdown("---")
                    existing_pair = None
                    for old, new in st.session_state["ref_changes"].items():
                        if old == selected_missing or new == selected_packing:
                            existing_pair = (old, new)
                            break

                    if existing_pair:
                        st.warning(f"⚠️ Cet article est déjà impliqué dans un changement : {existing_pair[0]} → {existing_pair[1]}")
                    else:
                        st.info(f"**Aperçu :** {selected_missing} → {selected_packing}")
                        _, cb, _ = st.columns([1, 2, 1])
                        with cb:
                            if st.button("✅ Appliquer ce changement", use_container_width=True, type="primary"):
                                st.session_state["ref_changes"][selected_missing] = selected_packing
                                st.success(f"✅ Changement appliqué ! {selected_missing} → {selected_packing}")
                                time.sleep(0.5)
                                st.rerun()

        with tab2:
            if st.session_state["ref_changes"]:
                changes_list = []
                for idx, (old, new) in enumerate(st.session_state["ref_changes"].items(), 1):
                    old_desc = result[result["PN"] == old]["Description"].values[0] if old in result["PN"].values else "N/A"
                    new_desc = result[result["PN"] == new]["Description"].values[0] if new in result["PN"].values else "N/A"
                    changes_list.append({
                        "#": idx,
                        "Ancienne référence": old,
                        "Ancienne description": old_desc[:50],
                        "Nouvelle référence": new,
                        "Nouvelle description": new_desc[:50]
                    })
                st.markdown("### 📝 Changements de référence effectués")
                st.dataframe(pd.DataFrame(changes_list), use_container_width=True, hide_index=True)

                st.markdown("---")
                cs1, cs2, cs3 = st.columns(3)
                with cs1:
                    st.metric("Total changements", len(st.session_state["ref_changes"]))
                with cs2:
                    st.metric("Articles impactés", len(st.session_state["ref_changes"]) * 2)
                with cs3:
                    total_problems = len(result[result['Remark'].isin(['❌ Missing item', '📦 Packing only'])])
                    if total_problems > 0:
                        correction_rate = (len(st.session_state["ref_changes"]) / total_problems) * 100
                        st.metric("Taux de correction", f"{correction_rate:.1f}%")
                    else:
                        st.metric("Taux de correction", "0%")

                st.markdown("---")
                _, cr, _ = st.columns([1, 2, 1])
                with cr:
                    if st.button("🗑️ Réinitialiser tous les changements", use_container_width=True):
                        st.session_state["ref_changes"] = {}
                        st.success("✅ Tous les changements ont été réinitialisés")
                        time.sleep(0.5)
                        st.rerun()
            else:
                st.info("💡 Aucun changement de référence n'a encore été appliqué")
                st.markdown("""
                **Comment créer un changement ?**

                1. Allez dans l'onglet '➕ Nouveau changement'
                2. Sélectionnez un article 'Missing' (ancienne référence)
                3. Sélectionnez un article 'Packing only' (nouvelle référence)
                4. Cliquez sur 'Appliquer ce changement'
                """)

        with tab3:
            st.markdown("### ℹ️ Guide d'utilisation")
            h1, h2 = st.columns(2)
            with h1:
                st.markdown("**🎯 Quand utiliser cette fonction ?**")
                st.markdown("- Lorsqu'une référence a été changée/remplacée dans la nouvelle version")
                st.markdown("- Quand un article 'Missing' et un article 'Packing only' correspondent au même composant")
                st.markdown("- Pour fusionner deux lignes qui représentent le même article")
                st.markdown("")
                st.markdown("**📊 Impact sur les KPIs**")
                st.markdown("- Chaque changement de référence compte comme +1 dans 'Ref Change'")
                st.markdown("- Les articles deviennent '🔄 Reference Change' dans le tableau")
                st.markdown("- Le graphique circulaire est automatiquement mis à jour")
            with h2:
                st.markdown("**💡 Conseils**")
                st.markdown("- Utilisez la barre de recherche pour trouver rapidement un article")
                st.markdown("- Vérifiez les descriptions pour confirmer la correspondance")
                st.markdown("- Un article ne peut pas être utilisé dans deux changements différents")
                st.markdown("- Vous pouvez annuler tous les changements à tout moment")
            st.markdown("---")
            st.info("💬 Astuce : Les changements de référence ne modifient pas les quantités, ils permettent juste de suivre l'évolution des références.")

        st.markdown("---")

    # ---- Pie chart + PDF ----
    if not result.empty:
        st.markdown("### 📊 KPI Distribution")
        _, c2, _ = st.columns([1, 2, 1])
        with c2:
            fig = generate_pie_chart(result)
            st.pyplot(fig)

            img_buffer = BytesIO()
            fig.savefig(img_buffer, format="png")
            img_buffer.seek(0)
            pdf_buffer = BytesIO()
            doc = SimpleDocTemplate(pdf_buffer)
            with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
                tmp.write(img_buffer.getvalue())
                tmp_path = tmp.name
            doc.build([RLImage(tmp_path, width=300, height=300)])
            pdf_buffer.seek(0)
            st.download_button(
                "📄 Download KPI Chart (PDF)",
                data=pdf_buffer,
                file_name="KPI_Chart.pdf",
                mime="application/pdf"
            )

    # ---- Excel ----
    excel_file = export_excel(result if not result.empty else pd.DataFrame(), common_equipment)
    st.download_button(
        "📥 Download Excel Result",
        data=excel_file,
        file_name="BOM_vs_Packing_ExpressLuck.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )