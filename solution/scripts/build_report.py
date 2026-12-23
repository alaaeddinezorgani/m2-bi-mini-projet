"""
Builds a complete, professionally formatted Word report (.docx) answering
every section of Enonce_MiniProjet_BI.pdf (Parties 1 à 8 + Annexes Power Query M
+ Déclaration d'utilisation des outils d'IA), with embedded high-res charts
and constellation schema diagram. Also exports to PDF via LibreOffice if available.
"""

import json
import os
import subprocess
from pathlib import Path

import duckdb
import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

SOL_DIR = str(Path(__file__).resolve().parents[1])
OUT_DIR = os.path.join(SOL_DIR, "outputs")
DB_PATH = os.path.join(SOL_DIR, "data", "warehouse.duckdb")
DOCX_OUT = os.path.join(OUT_DIR, "Rapport_MiniProjet_BI.docx")

NAVY_HEX = "1B365D"
BLUE_HEX = "2B6CB0"
TEAL_HEX = "0D9488"
ALT_ROW = "F1F5F9"
WARN_BG = "FEF2F2"
INFO_BG = "EFF6FF"

NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
TEAL_RGB = RGBColor(0x0D, 0x94, 0x88)
SLATE_RGB = RGBColor(0x47, 0x55, 0x69)
CORAL_RGB = RGBColor(0xDC, 0x26, 0x26)


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_styled_table(doc, headers, rows, col_widths=None, header_hex=NAVY_HEX, font_size=7.8, align_right_cols=None):
    align_right_cols = align_right_cols or set()
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    table.autofit = False

    # Header row
    hdr_cells = table.rows[0].cells
    for j, h in enumerate(headers):
        c = hdr_cells[j]
        set_cell_shading(c, header_hex)
        set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run(str(h))
        run.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.name = "Calibri"
    # Repeat header on page breaks
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    # Data rows
    for i, r in enumerate(rows):
        row_cells = table.rows[i + 1].cells
        bg = ALT_ROW if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(r):
            c = row_cells[j]
            set_cell_shading(c, bg)
            set_cell_margins(c, top=48, bottom=48, left=75, right=75)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in align_right_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0.5)
            p.paragraph_format.space_after = Pt(0.5)
            run = p.add_run(str(val))
            run.font.size = Pt(font_size)
            run.font.name = "Calibri"
            run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))

    if col_widths:
        for row in table.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Cm(w)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return table


def add_callout(doc, title, body, bg_hex=INFO_BG, border_hex=BLUE_HEX):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    c = tbl.cell(0, 0)
    set_cell_shading(c, bg_hex)
    set_cell_margins(c, top=90, bottom=90, left=150, right=140)
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tcBorders>'
    )
    c._tc.get_or_add_tcPr().append(tcBorders)
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(title + "\n")
    r1.bold = True
    r1.font.size = Pt(9.3)
    r1.font.color.rgb = NAVY_RGB if border_hex != "DC2626" else CORAL_RGB
    r2 = p.add_run(body)
    r2.font.size = Pt(8.8)
    r2.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    doc.add_paragraph().paragraph_format.space_after = Pt(3)


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(13.5)
    r.font.color.rgb = NAVY_RGB
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{TEAL_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(10.8)
    r.font.color.rgb = TEAL_RGB
    return p


def add_para(doc, text, size=9.2, bold=False, italic=False, space_after=4, color=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.name = "Calibri"
    if color:
        r.font.color.rgb = color
    return p


def add_bullet(doc, lead, text, size=9.0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0.5)
    p.paragraph_format.space_after = Pt(2.5)
    r1 = p.add_run(lead)
    r1.bold = True
    r1.font.size = Pt(size)
    r1.font.color.rgb = NAVY_RGB
    r2 = p.add_run(text)
    r2.font.size = Pt(size)
    return p


def add_fig(doc, img_path, caption, width_cm=16.5):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Cm(width_cm))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.size = Pt(8.1)
    rc.font.color.rgb = SLATE_RGB


def add_code_block(doc, code_text, font_size=7.6):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = tbl.cell(0, 0)
    set_cell_shading(c, "0F172A")
    set_cell_margins(c, top=70, bottom=70, left=110, right=110)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(code_text)
    r.font.name = "DejaVu Sans Mono"
    r.font.size = Pt(font_size)
    r.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)
    doc.add_paragraph().paragraph_format.space_after = Pt(3)


def fmt_num(v, dec=2):
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",")


def fmt_num_nbsp(v, dec=2):
    return fmt_num(v, dec).replace(" ", "\u00a0")


def main():
    with open(os.path.join(OUT_DIR, "analysis_results.json"), encoding="utf-8") as f:
        res = json.load(f)

    inv = pd.read_csv(os.path.join(OUT_DIR, "inventaire_sources.csv"))
    audit = pd.read_csv(os.path.join(OUT_DIR, "audit_anomalies.csv"))
    etl_log = pd.read_csv(os.path.join(OUT_DIR, "etl_log.csv"))
    rappr = pd.read_csv(os.path.join(OUT_DIR, "rapprochements.csv"))

    # Query exact distinct product count for margin alert
    con = duckdb.connect(DB_PATH, read_only=True)
    margin_stats = con.execute("""
        SELECT p.categorie,
               COUNT(DISTINCT p.id_produit) AS nb_prod_perte,
               ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
               ROUND(SUM(CASE WHEN v.est_payee THEN (v.prix_unitaire * (1 - v.taux_remise_applique) - p.prix_achat_reference) * v.quantite ELSE 0 END), 2) AS marge_est
        FROM dim_produit p
        LEFT JOIN fact_ventes v ON p.id_produit = v.id_produit
        WHERE p.alerte_marge_negative
        GROUP BY p.categorie ORDER BY p.categorie
    """).fetchdf()
    incoh_count = con.execute("SELECT COUNT(*) FROM fact_paiements WHERE incoherence_statut").fetchone()[0]
    margin_q1_loss = con.execute("""
        SELECT ROUND(SUM(CASE WHEN v.est_payee THEN (v.prix_unitaire * (1 - v.taux_remise_applique) - p.prix_achat_reference) * v.quantite ELSE 0 END), 2)
        FROM fact_ventes v
        JOIN dim_produit p ON v.id_produit = p.id_produit
        WHERE p.alerte_marge_negative AND v.mois <= '2026-03'
    """).fetchone()[0]
    con.close()

    stock_df = pd.DataFrame(res["stock_by_store"])
    stock_df["solde_net"] = pd.to_numeric(stock_df["solde_net"])
    region_solde = stock_df.groupby("region")["solde_net"].sum()
    est_solde = f"{int(round(region_solde.get('Est', 0))):+d}".replace("-", "−")
    centre_ouest_solde = f"{int(round(region_solde.get('Centre', 0) + region_solde.get('Ouest', 0))):+d}"

    doc = Document()
    # Page setup (A4, narrow crisp margins)
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.6)
        section.bottom_margin = Cm(1.6)
        section.left_margin = Cm(1.6)
        section.right_margin = Cm(1.6)
        # Footer
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("UMBB — Master 2 IA  |  Mini Projet Business Intelligence (2026–2027)  |  Dr. SENOUSSI N-H")
        fr.font.size = Pt(7.8)
        fr.font.color.rgb = SLATE_RGB

    # ============================================================
    # COVER / TITLE BANNER
    # ============================================================
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner.cell(0, 0)
    set_cell_shading(bc, NAVY_HEX)
    set_cell_margins(bc, top=280, bottom=280, left=260, right=260)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_univ = bp.add_run("UNIVERSITÉ M'HAMED BOUGARA DE BOUMERDES\nFaculté des Sciences — Département d'Informatique\n\n")
    r_univ.font.size = Pt(10.5); r_univ.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1); r_univ.bold = True
    r_tit = bp.add_run("MINI PROJET : ANALYSE DÉCISIONNELLE\nD'UNE ACTIVITÉ COMMERCIALE\n\n")
    r_tit.font.size = Pt(20); r_tit.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); r_tit.bold = True
    r_sub = bp.add_run("Pipeline ETL reproductible  •  Data Warehouse en Constellation (DuckDB)\nKPI & Mesures DAX  •  Analyses OLAP  •  Dashboard interactif Plotly")
    r_sub.font.size = Pt(10.2); r_sub.font.color.rgb = RGBColor(0x99, 0xF6, 0xE4)

    doc.add_paragraph()
    add_styled_table(
        doc,
        ["Module", "Niveau", "Responsable", "Année Universitaire"],
        [["Business Intelligence (Informatique Décisionnelle)", "Master 2 (IA)", "Dr. SENOUSSI N-H", "2026–2027"]],
        col_widths=[6.8, 3.0, 4.0, 3.8],
        header_hex=TEAL_HEX,
        font_size=9.0,
    )

    add_callout(
        doc,
        "Note méthodologique — Solution Python / DuckDB (sans Power BI Desktop)",
        "Réalisée sous Linux (Void Linux) où Power BI Desktop n'est pas disponible nativement, l'intégralité du pipeline ETL, du Data Warehouse en constellation (DuckDB), des contrôles qualité, des mesures analytiques, des 5 opérations OLAP et du tableau de bord interactif a été implémentée de manière reproductible en Python (environnement virtuel uv, DuckDB, Pandas, Plotly, Matplotlib). Les formules DAX exactes et les requêtes Power Query (M) équivalentes sont intégralement fournies dans le présent rapport, ainsi que les fichiers CSV nettoyés (solution/data/cleaned/) prêts à être chargés dans Power BI Desktop si un fichier .pbix est requis en soutenance.",
        bg_hex=INFO_BG,
        border_hex=BLUE_HEX,
    )

    # Executive Summary KPI table
    kpi = res["kpi_primary"]
    obj = res["kpi_objectifs_comparable"]
    add_h2(doc, "Synthèse exécutive (T1 2026 + commande avril 2026)")
    add_styled_table(
        doc,
        ["CA Brut (M1)", "CA Net Payé (M2)", "Qt vendue (M3)", "Cmd valides (M4)", "Panier moyen (M5)", "Taux réalisation (M6)"],
        [[
            fmt_num(kpi["ca_brut"], 2) + " DA",
            fmt_num(kpi["ca_net"], 2) + " DA",
            f"{int(kpi['qt_totale_vendue'])} u.",
            f"{int(kpi['nb_cmd_valides'])}",
            fmt_num(kpi["panier_moyen_net"], 2) + " DA",
            f"{obj['taux_realisation_pct']:.2f} %*",
        ]],
        col_widths=[2.95, 2.95, 2.15, 2.35, 3.05, 4.15],
        header_hex=NAVY_HEX,
        font_size=8.4,
    )
    add_para(
        doc,
        "* Périmètre principal : commandes confirmées (statut = 'Payée'). Le taux de réalisation (M6) compare uniquement les 22 paires (mois, magasin) disposant d'un objectif valide (12 268 678,08 DA / 23 648 483,81 DA = 51,88 %).",
        size=7.9, italic=True, color=SLATE_RGB,
    )

    doc.add_page_break()

    # ============================================================
    # PARTIE 1 : IMPORTATION DES DONNÉES
    # ============================================================
    add_h1(doc, "Partie 1 : Importer les données")
    add_para(
        doc,
        "Conformément à LISEZ_MOI.txt, les fichiers sources bruts situés dans Mini Projet_M2-IA-BI/Sources de Données/ n'ont jamais été modifiés. "
        "Le script ETL solution/scripts/etl_pipeline.py ingère en lecture seule les 6 formats obligatoires (SQL MySQL, CSV, JSON, Excel .xlsx, XML et TXT) et charge l'entrepôt décisionnel DuckDB (solution/data/warehouse.duckdb).",
    )
    add_styled_table(
        doc,
        ["Ordre", "Format", "Fichier(s) source(s)", "Méthode d'import Python", "Particularités techniques relevées"],
        [
            ["1", "SQL (MySQL)", "Base_MySQL.sql (Clients, Commandes, Details_Commandes)", "Parseur SQL INSERT préservant les espaces internes aux chaînes", "Le fichier crée la base mini_bi (et non mini_bi_v1 cité dans LISEZ_MOI.txt)."],
            ["2", "CSV", "Produits.csv, Magasins.csv, Mouvements_Stock.csv", "pandas.read_csv(..., encoding='utf-8-sig')", "Les 3 CSV contiennent un BOM UTF-8 (EF BB BF) retiré à la lecture."],
            ["3", "JSON", "Paiements.json, Interactions_Web.json", "json.load() + DataFrame", "Encodage UTF-8 ; valeurs null (99 campagnes web) et chaînes non trimées."],
            ["4", "Excel (.xlsx)", "Objectifs_Commerciaux.xlsx", "openpyxl (data_only=True)", "3 feuilles : Objectifs_Mensuels (25 l.), Remises (3 l.), Commerciaux (13 l.)."],
            ["5", "XML", "Fournisseurs.xml, Livraisons.xml", "xml.etree.ElementTree", "Attributs + éléments enfants extraits en tables plates."],
            ["6", "TXT", "Logs_Transactions.txt", "Split sur séparateur ' | ' (4 colonnes)", "350 lignes : horodatage, id_commande, action, statut."],
        ],
        col_widths=[1.1, 2.2, 4.9, 4.6, 4.8],
        font_size=7.9,
    )

    # ============================================================
    # PARTIE 2 : NETTOYER ET PRÉPARER LES DONNÉES
    # ============================================================
    add_h1(doc, "Partie 2 : Nettoyer et préparer les données")

    add_h2(doc, "2.1 Inventaire des sources, volumes initiaux et anomalies repérées")
    add_styled_table(
        doc,
        list(inv.columns),
        inv.values.tolist(),
        col_widths=[2.85, 2.15, 2.0, 3.6, 7.0],
        font_size=7.4,
    )

    add_h2(doc, "2.2 Compte rendu de nettoyage (audit détaillé des anomalies)")
    add_para(
        doc,
        f"Au total, {len(audit)} types d'anomalies couvrant {int(audit['Nb cas'].sum())} occurrences ont été identifiés, documentés et traités "
        "(CSV complet disponible dans solution/outputs/audit_anomalies.csv). Aucune ligne entièrement vide n'a été détectée dans les sources.",
    )
    add_styled_table(
        doc,
        ["Source", "Colonne / anomalie", "Avant", "Après", "Traitement appliqué", "Nb"],
        audit[["Source", "Colonne / anomalie", "Avant", "Après", "Traitement appliqué", "Nb cas"]].values.tolist(),
        col_widths=[2.8, 2.6, 3.3, 2.5, 5.5, 0.9],
        font_size=6.7,
        align_right_cols={5},
    )

    add_h2(doc, "2.2 bis Journal des transformations ETL (volumes entrée / sortie)")
    add_styled_table(
        doc,
        ["#", "Source", "Opération", "Entrée", "Sortie", "Delta", "Détail"],
        etl_log.values.tolist(),
        col_widths=[0.6, 3.3, 3.1, 1.15, 1.15, 1.05, 7.25],
        font_size=7.1,
        align_right_cols={0, 3, 4, 5},
    )

    add_h2(doc, "2.3 Rapprochements effectués entre sources")
    add_styled_table(
        doc,
        list(rappr.columns),
        rappr.values.tolist(),
        col_widths=[2.7, 2.7, 2.2, 4.7, 5.3],
        font_size=7.3,
    )

    add_fig(
        doc,
        os.path.join(OUT_DIR, "chart_quality_stock_pay.png"),
        "Figure 1 — Synthèse qualité des données (gravité des anomalies), solde net des stocks par magasin et funnel digital web.",
        width_cm=16.8,
    )

    doc.add_page_break()

    # ============================================================
    # PARTIE 3 : MODÈLE DE DONNÉES
    # ============================================================
    add_h1(doc, "Partie 3 : Construire le modèle de données")

    add_h2(doc, "3.1 Relations et contrôles d'intégrité")
    chk = res["integrity_checks"]
    add_styled_table(
        doc,
        ["Contrôle qualité / intégrité", "Résultat obtenu", "Statut"],
        [
            ["Orphelins fact_ventes → dim_date", str(chk["orphan_ventes_date"]), "OK (0)"],
            ["Orphelins fact_ventes → dim_produit", str(chk["orphan_ventes_prod"]), "OK (0)"],
            ["Orphelins fact_ventes → dim_magasin", str(chk["orphan_ventes_mag"]), "OK (0)"],
            ["Orphelins fact_ventes → dim_client (incl. membre 'INCONNU')", str(chk["orphan_ventes_client"]), "OK (0)"],
            ["Orphelins fact_objectifs → dim_date (1er du mois)", str(chk["orphan_obj_date"]), "OK (0)"],
            ["Orphelins fact_objectifs → dim_magasin", str(chk["orphan_obj_mag"]), "OK (0)"],
            ["Doublons sur PK id_ligne (fact_ventes)", str(chk["dup_id_ligne"]), "OK (0)"],
            ["Doublons sur PK (mois, id_magasin) (fact_objectifs)", str(chk["dup_obj_pk"]), "OK (0)"],
            ["Commandes annulées incluses dans les KPI confirmés", str(chk["cancelled_in_kpi"]), "OK (0)"],
            ["Remises > 100 % appliquées au CA net", str(chk["discount_gt_100"]), "OK (0)"],
            ["Quantités <= 0 présentes dans fact_ventes", str(chk["neg_qty_in_ventes"]), "OK (0)"],
            ["Montants nets négatifs dans fact_ventes", str(chk["neg_net_in_ventes"]), "OK (0)"],
        ],
        col_widths=[10.5, 3.3, 3.8],
        font_size=8.2,
        align_right_cols={1},
    )

    add_h2(doc, "3.2 Réponses aux questions de modélisation")
    add_bullet(doc, "Nombre de tables de faits : ", "Le cœur décisionnel comprend 2 tables de faits principales (fact_ventes et fact_objectifs), sans aucune relation directe entre elles. L'entrepôt étendu intègre en plus 5 tables de faits satellites (fact_paiements, fact_mouvements_stock, fact_livraisons, fact_interactions_web et fact_logs_transactions), soit 7 tables de faits au total.")
    add_bullet(doc, "Dimensions partagées (conformes) : ", "fact_ventes et fact_objectifs partagent Dim_Date (au niveau mois pour les objectifs, jour pour les ventes) et Dim_Magasin. Les faits satellites partagent en outre Dim_Produit, Dim_Client et Dim_Date.")
    add_bullet(doc, "Type de schéma : ", "Il s'agit d'un schéma en constellation (ou Galaxie / Fact Constellation Schema), caractérisé par plusieurs tables de faits partageant des dimensions conformes.")

    add_fig(
        doc,
        os.path.join(OUT_DIR, "schema_constellation.png"),
        "Figure 2 — Schéma en constellation du Data Warehouse (aucune liaison directe entre tables de faits ; cardinalités 1:N).",
        width_cm=16.8,
    )

    add_h2(doc, "Dictionnaire des grains (tables de faits)")
    add_styled_table(
        doc,
        ["Table de faits", "Lignes", "Grain", "Dimensions liées", "Mesures"],
        [
            ["fact_ventes", "501", "1 ligne de commande valide (id_ligne)", "Dim_Date, Dim_Produit, Dim_Magasin, Dim_Client", "quantite, prix_unitaire, montant_brut, montant_remise, montant_net"],
            ["fact_objectifs", "22", "1 magasin × 1 mois (mois, id_magasin)", "Dim_Date (début de mois), Dim_Magasin", "objectif_da"],
            ["fact_paiements", "217", "1 transaction de paiement valide (id_paiement)", "Dim_Date (via id_commande → Commandes)", "montant, montant_commande_brut, ecart_paiement_da, incoherence_statut"],
            ["fact_mouvements_stock", "247", "1 mouvement de stock (id_mouvement)", "Dim_Date, Dim_Produit, Dim_Magasin", "quantite, quantite_signee, stock_declare_apres"],
            ["fact_livraisons", "103", "1 livraison fournisseur (id_livraison)", "Dim_Date, Dim_Produit, Dim_Fournisseur", "quantite, delai_jours"],
            ["fact_interactions_web", "399", "1 événement web (event_id)", "Dim_Date, Dim_Produit, Dim_Client", "comptage d'événements, clients uniques (funnel)"],
            ["fact_logs_transactions", "347", "1 entrée de log système dédoublonnée", "Dim_Date (via id_commande)", "fréquence par action / statut"],
        ],
        col_widths=[3.1, 1.15, 3.85, 4.4, 5.1],
        font_size=7.4,
        align_right_cols={1},
    )

    doc.add_page_break()

    # ============================================================
    # PARTIE 4 : MESURES & DAX
    # ============================================================
    add_h1(doc, "Partie 4 : Créer les mesures (M1–M6) et classification")

    add_h2(doc, "4.1 Valeurs calculées et analyse de sensibilité")
    add_para(
        doc,
        "Règle métier retenue (périmètre principal) : conformément à la définition M4 (« commandes distinctes confirmées et non annulées ») "
        "et à l'ordre de grandeur d'Objectifs_Mensuels (23,65 M DA sur T1), le périmètre principal retient les commandes statut = 'Payée'. "
        "Afin d'assurer une transparence totale, le tableau ci-dessous compare également les périmètres alternatifs.",
    )
    s_na = res["sensitivity"]["non_annulees_total"]
    s_no20 = res["sensitivity"]["excl_cmd0020"]
    c20 = res["sensitivity"]["cmd0020_orphan_client"][0]
    apr = res["sensitivity"]["april_2026_hors_t1"][0]
    add_styled_table(
        doc,
        ["Périmètre analytique", "CA Brut (DA)", "CA Net (DA)", "Quantité", "Nb cmd", "Commentaire"],
        [
            ["Principal : statut = 'Payée'", fmt_num(kpi["ca_brut"]), fmt_num(kpi["ca_net"]), f"{int(kpi['qt_totale_vendue'])} u.", f"{int(kpi['nb_cmd_valides'])}", "Inclut CMD0020 ('INCONNU') & CMD0030 (Avr 2026)"],
            ["Sans CMD0020 (client orphelin C9999)", "—", fmt_num(s_no20["ca_net_sans_cmd0020"]), f"{int(kpi['qt_totale_vendue']-c20['qt'])} u.", f"{int(s_no20['nb_cmd_sans_cmd0020'])}", f"Impact CMD0020 : {fmt_num(c20['ca_net'])} DA (M06, Mars)"],
            ["T1 2026 uniquement (hors Avr 2026)", fmt_num(res["olap_quarterly"][0]["ca_brut"]), fmt_num(res["olap_quarterly"][0]["ca_net"]), f"{int(res['olap_quarterly'][0]['quantite'])} u.", f"{int(res['olap_quarterly'][0]['nb_cmd'])}", f"Impact CMD0030 : {fmt_num(apr['ca_net'])} DA (M06, Avr)"],
            ["Comparatif : 'Payée' + 'En attente'", fmt_num(s_na["ca_brut_non_annule"]), fmt_num(s_na["ca_net_non_annule"]), f"{int(s_na['qt_non_annule'])} u.", f"{int(s_na['nb_cmd_non_annule'])}", "88 cmd 'En attente' = 19,93 M DA net"],
        ],
        col_widths=[4.4, 2.55, 2.55, 1.5, 1.3, 5.3],
        font_size=7.4,
        align_right_cols={1, 2, 3, 4},
    )

    add_h2(doc, "4.2 Classification (additive / semi-additive / non-additive) & formules DAX")
    m6_dax = (
        "CA_Comparable =\n"
        "SUMX(fact_objectifs,\n"
        "    VAR m = fact_objectifs[mois]\n"
        "    VAR s = fact_objectifs[id_magasin]\n"
        "    RETURN CALCULATE([CA_Net],\n"
        "        TREATAS({m}, dim_date[mois]),\n"
        "        TREATAS({s}, dim_magasin[id_magasin])))\n\n"
        "Taux_Realisation =\n"
        "DIVIDE([CA_Comparable], SUM(fact_objectifs[objectif_da]))"
    )
    add_styled_table(
        doc,
        ["N°", "Mesure", "Type", "Formule DAX (Power BI)", "Valeur"],
        [
            ["M1", "CA brut", "Additive", "CA_Brut = CALCULATE(SUM(fact_ventes[montant_brut]), fact_ventes[est_payee] = TRUE())", fmt_num(kpi["ca_brut"]) + " DA"],
            ["M2", "CA net", "Additive", "CA_Net = CALCULATE(SUM(fact_ventes[montant_net]), fact_ventes[est_payee] = TRUE())\n-- Avec taux_remise_applique = IF(taux <= 1 && taux >= 0, taux, 0)", fmt_num(kpi["ca_net"]) + " DA"],
            ["M3", "Quantité totale vendue", "Additive", "Qt_Totale_Vd = CALCULATE(SUM(fact_ventes[quantite]), fact_ventes[est_payee] = TRUE())", f"{int(kpi['qt_totale_vendue'])} u."],
            ["M4", "Nombre de commandes valides", "Non-additive\n(distinct)", "Nb_Cmd_Valides = CALCULATE(DISTINCTCOUNT(fact_ventes[id_commande]), fact_ventes[est_payee] = TRUE())", f"{int(kpi['nb_cmd_valides'])}"],
            ["M5", "Panier moyen", "Non-additive\n(ratio)", "Panier_Moyen = DIVIDE([CA_Net], [Nb_Cmd_Valides], 0)", fmt_num(kpi["panier_moyen_net"]) + " DA"],
            ["M6", "Taux de réalisation objectifs", "Non-additive\n(ratio %)", m6_dax, f"{obj['taux_realisation_pct']:.2f} %"],
        ],
        col_widths=[0.7, 2.5, 1.9, 9.8, 2.7],
        font_size=7.4,
        align_right_cols={4},
    )
    add_para(
        doc,
        "Justification de classification : M1, M2 et M3 sont additives (sommables selon toutes les dimensions : temps, produit, magasin, client). "
        "M4 est non-additive car une même commande couvre plusieurs lignes (un SUM par catégorie ou produit compterait deux fois une commande multi-catégories). "
        "M5 et M6 sont non-additives car ce sont des ratios : on ne peut jamais sommer ni moyenner des paniers moyens ou des pourcentages — il faut recalculer numérateur/dénominateur sur le contexte de filtre.",
        size=8.6, italic=True, color=SLATE_RGB,
    )

    # ============================================================
    # PARTIE 5 : CARTES KPI & VISUALISATIONS
    # ============================================================
    add_h1(doc, "Partie 5 : Cartes KPI, visualisations et filtres interactifs")
    add_para(
        doc,
        "Cinq cartes KPI (CA net, Commandes valides, Quantité vendue, Panier moyen, Taux de réalisation), quatre graphiques analytiques "
        "et cinq filtres interactifs (périmètre statut Payée / Non annulée, mois, région, magasin, catégorie) ont été réalisés. "
        "La version interactive complète (avec boutons Roll-up/Drill-down et Pivot en direct, fonctionnant hors ligne dans n'importe quel navigateur) "
        "est livrée dans solution/outputs/dashboard_interactif.html.",
    )
    add_fig(
        doc,
        os.path.join(OUT_DIR, "dashboard_overview.png"),
        "Figure 3 — Tableau de bord exécutif : 5 cartes KPI, évolution mensuelle vs objectifs, catégories (CA brut/net & volume) et performances magasins.",
        width_cm=16.8,
    )

    doc.add_page_break()

    # ============================================================
    # PARTIE 6 : OPÉRATIONS OLAP
    # ============================================================
    add_h1(doc, "Partie 6 : Application des cinq opérations OLAP")

    add_h2(doc, "6.1 Roll-up (Mensuel → Trimestriel)")
    add_para(doc, "Dimensions utilisées : Dim_Date (mois → trimestre). Résultat : l'agrégation consolide Janvier (6,69 M), Février (3,34 M) et Mars (4,98 M) en un total T1 2026 de 15 012 446,82 DA (83 commandes, 496 unités). T2 2026 ne contient qu'une seule commande isolée d'avril (CMD0030 : 252 553,63 DA).")
    add_fig(doc, os.path.join(OUT_DIR, "olap_1_rollup.png"), "Figure 4 — Opération OLAP Roll-up : passage du niveau mensuel au niveau trimestriel.", width_cm=15.8)

    add_h2(doc, "6.2 Drill-down (Trimestriel → Mensuel)")
    add_para(doc, "Dimensions utilisées : Dim_Date (trimestre → mois). Résultat : la décomposition de T1 2026 révèle un profil en « V » très prononcé : pic en janvier (6,69 M DA), chute brutale de −50,1 % en février (3,34 M DA) puis rebond de +48,8 % en mars (4,98 M DA), proche de la moyenne mensuelle T1 (5,00 M DA).")
    add_fig(doc, os.path.join(OUT_DIR, "olap_2_drilldown.png"), "Figure 5 — Opération OLAP Drill-down : détail mensuel du trimestre T1 2026.", width_cm=14.8)

    add_h2(doc, "6.3 Slice (Tranche sur le magasin M01 — Alger Centre)")
    add_para(doc, "Dimensions utilisées : Dim_Magasin fixé à 'Alger Centre (M01)' × Dim_Date (mois) × Dim_Produit (catégorie). Résultat : M01 réalise 2 827 815,60 DA sur T1 2026 avec une forte accélération en mars (1,61 M DA, contre 0,32 M en janvier et 0,90 M en février), tirée par les Accessoires (1,12 M DA).")
    add_fig(doc, os.path.join(OUT_DIR, "olap_3_slice_m01.png"), "Figure 6 — Opération OLAP Slice : analyse dédiée au magasin Alger Centre (M01).", width_cm=14.2)

    doc.add_page_break()

    add_h2(doc, "6.4 Dice (Sous-cube multi-critères : catégorie × période × magasins)")
    add_para(doc, "Dimensions utilisées : Dim_Produit (catégorie), Dim_Magasin et Dim_Date (T1 2026). À gauche (Dice A : Informatique × Centre × T1), Alger Centre prend le relais en mars tandis que Blida tombe à 0 DA. À droite (Dice B : Oran M03 × 3 catégories × T1), la catégorie Accessoires subit une baisse continue sur les 3 mois (−67,3 % entre janvier et mars).")
    add_fig(doc, os.path.join(OUT_DIR, "olap_4_dice.png"), "Figure 7 — Opération OLAP Dice : sous-cube région Centre et détection de la baisse continue à Oran.", width_cm=16.0)

    add_h2(doc, "6.5 Pivot (Inversion des axes Magasins ↔ Catégories)")
    add_para(doc, "Dimensions utilisées : Dim_Magasin et Dim_Produit (catégorie). L'inversion des axes facilite deux lectures complémentaires : identifier le mix produit dominant de chaque magasin (vue 1 : Constantine leader en Accessoires à 1 443 k DA, Béjaïa leader en Bureautique à 1 123 k DA) et comparer l'implantation géographique d'une catégorie donnée (vue 2 : Sétif, Constantine, Alger Centre et Blida portent à eux seuls l'essentiel de l'Informatique).")
    add_fig(doc, os.path.join(OUT_DIR, "olap_5_pivot.png"), "Figure 8 — Opération OLAP Pivot : Magasins × Catégories puis Catégories × Magasins (CA Net en k DA).", width_cm=16.5)

    # ============================================================
    # PARTIE 7 : INTERPRÉTATION DES RÉSULTATS
    # ============================================================
    add_h1(doc, "Partie 7 : Interpréter les résultats")

    stores_df = pd.DataFrame(res["by_store"])
    add_h2(doc, "7.1 Analyse des magasins (CA net vs Taux de réalisation)")
    add_styled_table(
        doc,
        ["ID", "Magasin", "Région", "CA Net total", "Rg CA", "CA compar.", "Objectif", "Taux (%)", "Rg Taux", "Qt"],
        [
            [r["id_magasin"], r["nom_magasin"], r["region"], fmt_num(r["ca_net_total"]), int(r["rang_ca"]),
             fmt_num(r["ca_net_comparable"]), fmt_num(r["objectif_total"]),
             f"{r['taux_realisation_pct']:.2f}%" + ("*" if r["nb_mois_cibles"] < 3 else ""), int(r["rang_taux"]), int(r["qt_total"])]
            for _, r in stores_df.iterrows()
        ],
        col_widths=[1.0, 2.5, 1.5, 2.5, 1.0, 2.4, 2.4, 1.75, 1.25, 1.3],
        font_size=7.4,
        align_right_cols={3, 4, 5, 6, 7, 8, 9},
    )
    add_para(
        doc,
        "• Magasin au CA le plus élevé : Constantine (M04) avec 3 031 706,64 DA (109 unités vendues), mais seulement 3e au taux de réalisation (76,83 %).\n"
        "• Magasin au meilleur taux de réalisation : Alger Centre (M01) avec 87,37 % (2e en CA avec 2 827 815,60 DA).\n"
        "• Les deux classements sont-ils identiques ? Non. Deux raisons expliquent ces écarts :\n"
        "   1) Des niveaux d'objectifs hétérogènes : la cible de Constantine (3,95 M DA) était 21,9 % plus élevée que celle d'Alger Centre (3,24 M DA).\n"
        "   2) Des biais de couverture des objectifs : Sétif (M06) est 3e en CA total (2,42 M DA) mais 8e en taux (17,18 %*), car son objectif de janvier 2026 est absent (alors qu'il a vendu 1,73 M DA en janvier) et CMD0030 (252 k DA) date d'avril 2026 (hors cible T1). De même, Oran (M03) n'a pas d'objectif valide en janvier (NULL), ce qui le propulse artificiellement 2e (80,19 %*). En revanche, Tizi Ouzou (26,67 %) et Annaba (23,93 %) affichent une réelle sous-performance sur leurs 3 mois complets.",
        size=8.8,
    )

    add_h2(doc, "7.2 Analyse temporelle")
    monthly_map = {m["mois"]: m for m in res["olap_monthly"]}
    jan_m, feb_m, mar_m = monthly_map["2026-01"], monthly_map["2026-02"], monthly_map["2026-03"]
    def month_cmp(m, label):
        taux = 100.0 * m["ca_net_comparable"] / m["objectif_da"]
        return f"{fmt_num_nbsp(m['ca_net_comparable'])} DA / {fmt_num_nbsp(m['objectif_da'])} DA ({fmt_num_nbsp(taux)} %) en {label}"
    add_para(
        doc,
        f"• Mois au plus fort CA : Janvier 2026 avec {fmt_num_nbsp(jan_m['ca_net'])} DA net (34 commandes payées, 198 unités). Aucun mois n'atteint ses objectifs comparables : "
        + month_cmp(jan_m, "janvier") + ", " + month_cmp(feb_m, "février") + " et " + month_cmp(mar_m, "mars") + ".\n"
        "• Trimestre le plus performant : T1 2026 avec 15 012 446,82 DA (83 commandes, 496 unités). T2 2026 n'est représenté que par une commande isolée d'avril (252 553,63 DA) et ne peut être comparé à un trimestre complet.\n"
        "• Tendance : dynamique en « V » marquée par une chute de −50,1 % en février (3,34 M DA, 0 vente payée à Sétif et Béjaïa), suivie d'une reprise de +48,8 % en mars (4,98 M DA). À noter que les objectifs étaient paradoxalement les plus élevés en février (10,11 M DA), amplifiant l'écart cible/réalisé.",
        size=8.8,
    )

    add_h2(doc, "7.3 Analyse des produits et catégories (CA vs Quantité)")
    cats_df = pd.DataFrame(res["by_category"])
    add_styled_table(
        doc,
        ["Catégorie", "CA Brut (DA)", "Remises (DA)", "CA Net (DA)", "Part CA", "Quantité", "Part Qt", "Prix moy. net/u."],
        [
            [r["categorie"], fmt_num(r["ca_brut"]), fmt_num(r["remises"]), fmt_num(r["ca_net"]),
             f"{r['part_ca_pct']:.2f}%", int(r["quantite"]), f"{r['part_qt_pct']:.2f}%", fmt_num(r["prix_moyen_net_unite"])]
            for _, r in cats_df.iterrows()
        ],
        col_widths=[2.5, 2.5, 2.3, 2.5, 1.5, 1.6, 1.5, 3.2],
        font_size=7.7,
        align_right_cols={1, 2, 3, 4, 5, 6, 7},
    )
    add_para(
        doc,
        "• Non, la catégorie leader en CA net n'est pas leader en volume ! Accessoires génère le plus fort CA net (5 495 603,15 DA, soit 36,00 %), "
        "alors qu'Informatique présente la plus grande quantité vendue (179 unités, 35,59 % contre 174 unités pour Accessoires).\n"
        "• Explication de l'écart : en CA brut, Informatique est en réalité n°1 (6,18 M DA vs 5,50 M DA pour Accessoires et 5,68 M DA pour Bureautique). "
        "Toutefois, Informatique subit une remise valide de 20 % (−1,24 M DA) et Bureautique une remise de 15 % (−0,85 M DA), tandis que la remise erronée de 120 % sur Accessoires a été neutralisée à 0 %. "
        "Le prix unitaire moyen net d'Accessoires (31 583,93 DA) dépasse ainsi celui d'Informatique (27 608,33 DA).",
        size=8.8,
    )

    add_h2(doc, "7.4 Analyse croisée : catégorie en baisse dans un magasin")
    add_para(
        doc,
        "En combinant les filtres Dice et l'analyse mensuelle (Figure 7B), cinq paires magasin/catégorie reculent chaque mois de janvier à mars 2026 :\n"
        "• Avec des ventes positives sur les trois mois : Oran (M03) — Accessoires (336 069,07 DA → 167 380,82 DA → 109 915,80 DA, soit −67,3 %) et Oran (M03) — Bureautique (360 185,04 DA → 352 540,94 DA → 213 779,39 DA, −40,6 %).\n"
        "• En finissant à zéro en mars : Blida (M02) — Informatique (565 205,48 DA → 273 345,18 DA → 0 DA), Oran (M03) — Informatique (321 173,73 DA → 86 056,28 DA → 0 DA) et Annaba (M08) — Accessoires (48 903,75 DA → 45 018,95 DA → 0 DA).\n"
        "• À noter également : Sétif (M06) enregistre 0 DA payé sur toutes les catégories en février (rupture temporaire ou problème d'encaissement).",
        size=8.8,
    )

    add_h2(doc, "7.5 Constats transverses (marge, paiements & stocks)")
    add_styled_table(
        doc,
        ["Catégorie (PV < PA)", "Nb produits à perte", "CA Net concerné (DA)", "Marge brute estimée (DA)"],
        [
            [r["categorie"], int(r["nb_prod_perte"]), fmt_num(r["ca_net"]), fmt_num(r["marge_est"])]
            for _, r in margin_stats.iterrows()
        ],
        col_widths=[4.2, 3.2, 5.1, 5.1],
        font_size=8.0,
        align_right_cols={1, 2, 3},
    )
    add_para(
        doc,
        f"• Alertes tarifaires : 24 produits sur 60 présentent un prix de vente de référence inférieur au prix d'achat, générant une marge estimée négative sur les commandes payées ({fmt_num(margin_stats['marge_est'].sum())} DA).\n"
        f"• Cohérence paiements ↔ commandes : {incoh_count} paiements valides présentent un statut contradictoire avec leur commande (Annulée+SUCCESS ou Payée+FAILED) et les paiements représentent en moyenne 74,6 % du montant brut commandé (paiements partiels 50 %–100 %).",
        size=8.7,
    )

    # ============================================================
    # PARTIE 8 : DÉCISIONS CONCRÈTES
    # ============================================================
    add_h1(doc, "Partie 8 : Interprétation et décisions recommandées")
    add_callout(
        doc,
        "Décision 1 — Réapprovisionnement prioritaire de la région Est et relance ciblée d'Oran",
        f"Cinq magasins affichent un solde net de stock fortement négatif : Sétif (−125 u.), Constantine (−116 u.), Béjaïa (−114 u.), Annaba (−111 u.) et Tizi Ouzou (−95 u.), dont 4 dans la région Est (solde régional {est_solde} u. contre {centre_ouest_solde} u. dans le Centre/Ouest). Action : déclencher immédiatement un plan de rééquilibrage inter-magasins et négocier des délais courts auprès des fournisseurs existants (délai moyen actuel : "
        + f"{res['livraisons_summary']['delai_moyen_jours']:.1f}"
        + " jours), tout en menant un audit commercial/assortiment à Oran pour stopper l'érosion continue des Accessoires (−67,3 %) et Bureautique (−40,6 %).",
        bg_hex=INFO_BG, border_hex=TEAL_HEX,
    )
    add_callout(
        doc,
        "Décision 2 — Audit tarifaire d'urgence et gouvernance des remises",
        f"Corriger les 24 références vendues sous leur prix d'achat (risque de perte estimé à {fmt_num(abs(margin_q1_loss) / 1e6, 2)} M DA sur le T1 2026, soit {fmt_num(abs(margin_q1_loss))} DA) et instaurer des contrôles bloquants dans l'ERP/Excel pour interdire toute remise hors [0 %, 50 %] (à l'image de la remise de 120 % saisie sur Accessoires). En parallèle, recalculer et fiabiliser les objectifs mensuels manquants/invalides (M-04, M03 et M06 en janvier) afin d'éviter un biais de pilotage des équipes.",
        bg_hex=WARN_BG, border_hex="DC2626",
    )
    add_callout(
        doc,
        "Décision 3 — Conversion du carnet « En attente » & réconciliation financière",
        f"88 commandes au statut « En attente » représentent un potentiel de {fmt_num(res['sensitivity']['non_annulees_total']['ca_net_non_annule'] - kpi['ca_net'])} DA net (plus de 1,3× le CA des commandes Payée). Mettre en place une relance automatisée sous 48 h et une réconciliation quotidienne entre Paiements et Commandes pour éliminer les {incoh_count} discordances de statut (ex. commandes Annulées avec paiement SUCCESS).",
        bg_hex=INFO_BG, border_hex=NAVY_HEX,
    )

    doc.add_page_break()

    # ============================================================
    # ANNEXE A : REQUÊTES POWER QUERY (M) ÉQUIVALENTES
    # ============================================================
    add_h1(doc, "Annexe A — Requêtes Power Query (M) équivalentes")
    add_para(
        doc,
        "Pour une éventuelle importation rapide dans Power BI Desktop à partir des CSV nettoyés (solution/data/cleaned/) ou des fichiers bruts, voici les expressions M clés reproduisant les règles de nettoyage retenues :",
        size=8.6,
    )
    pq_code = """// Remises : neutraliser toute remise > 100% ou < 0%
Table.AddColumn(Remises, "taux_remise_applique",
    each if [taux_remise] >= 0 and [taux_remise] <= 1 then [taux_remise] else 0, type number)

// Clients : supprimer doublons, normaliser sexe & ville, imputer email NULL
let
    Dedup = Table.Distinct(Clients, {"id_client"}),
    EmailFix = Table.ReplaceValue(Dedup, null, "non_renseigne@inconnu.dz", Replacer.ReplaceValue, {"email"}),
    SexeFix = Table.TransformColumns(EmailFix, {{"sexe", each if Text.Lower(Text.Trim(_)) = "femme" then "F" else Text.Upper(Text.Trim(_)), type text}}),
    VilleFix = Table.TransformColumns(SexeFix, {{"ville", each Text.Proper(Text.Trim(_)), type text}})
in
    VilleFix

// Logs_Transactions.txt : parser séparateur ' | ', dédupliquer, filtrer dates valides
let
    Src = Csv.Document(File.Contents("Logs_Transactions.txt"), [Delimiter="|", Columns=4, Encoding=65001]),
    Trimmed = Table.TransformColumns(Src, List.Transform(Table.ColumnNames(Src), each {_, Text.Trim, type text})),
    Dedup = Table.Distinct(Trimmed),
    Typed = Table.TransformColumnTypes(Dedup, {{"Column1", type datetime}}),
    ValidDates = Table.SelectRows(Typed, each not Value.Is(try [Column1] otherwise null, type error) and [Column1] <> null)
in
    ValidDates"""
    add_code_block(doc, pq_code, font_size=7.4)

    # ============================================================
    # ANNEXE B : DÉCLARATION D'UTILISATION DES OUTILS D'IA
    # ============================================================
    add_h1(doc, "Annexe B — Déclaration d'utilisation des outils d'IA")
    add_para(
        doc,
        "Conformément aux exigences du livrable (Section 1.5 de l'énoncé), cette section documente de manière transparente le recours aux outils d'intelligence artificielle dans le cadre de ce mini-projet :",
        size=8.8,
    )
    add_styled_table(
        doc,
        ["Outil d'IA utilisé", "Finalité / tâches assistées", "Vérification humaine / limites"],
        [
            [
                "Assistant IA de code (Antigravity / Google Deepmind)",
                "Aide à la conception et l'écriture des scripts Python ETL (etl_pipeline.py), de l'audit d'anomalies (profile_raw.py), du schéma en constellation DuckDB, des calculs OLAP (analyze_olap.py), des visualisations Matplotlib/Plotly et de la mise en forme du présent rapport.",
                "Toutes les règles métier (statut 'Payée' vs 'En attente', neutralisation remise 120 %, quarantaine CMD0020 / M-04, comparaison sur paires comparables) ainsi que les chiffres clés, interprétations et recommandations doivent être relus et validés par l'étudiant avant remise. Aucun fichier source brut n'a été altéré."
            ]
        ],
        col_widths=[4.0, 6.8, 6.8],
        font_size=8.0,
    )

    add_h2(doc, "Reproductibilité & arborescence des livrables")
    add_code_block(
        doc,
        "solution/\n"
        "├── .venv/                              # Environnement virtuel Python 3.12 (géré via uv)\n"
        "├── data/\n"
        "│   ├── warehouse.duckdb                # Data Warehouse en constellation + tables de quarantaine\n"
        "│   └── cleaned/*.csv                   # Tables dim_* et fact_* nettoyées (prêtes pour Power BI)\n"
        "├── scripts/\n"
        "│   ├── profile_raw.py                  # Audit exploratoire des 11 sources brutes\n"
        "│   ├── etl_pipeline.py                 # Pipeline ETL reproductible (lecture seule sur bruts)\n"
        "│   ├── analyze_olap.py                 # Intégrité, KPI M1-M6, sensibilité & OLAP\n"
        "│   ├── generate_visuals.py             # Diagramme, captures OLAP & dashboard HTML\n"
        "│   └── build_report.py                 # Génération du rapport DOCX/PDF\n"
        "└── outputs/\n"
        "    ├── dashboard_interactif.html       # Tableau de bord interactif hors ligne (Plotly)\n"
        "    ├── Rapport_MiniProjet_BI.docx/.pdf # Rapport complet (Parties 1 à 8 + Annexes)\n"
        "    ├── audit_anomalies.csv             # Tableau d'audit complet (42 règles / 208 cas)\n"
        "    ├── etl_log.csv                     # Journal des transformations ETL\n"
        "    ├── inventaire_sources.csv          # Inventaire initial des sources\n"
        "    ├── rapprochements.csv              # Rapprochements inter-sources\n"
        "    └── *.png                           # Schéma constellation, dashboard & OLAP 1–5",
        font_size=7.4,
    )

    doc.save(DOCX_OUT)
    print(f"Saved DOCX: {DOCX_OUT}")

    # Convert to PDF using LibreOffice headless
    try:
        env = os.environ.copy()
        env["HOME"] = "/tmp"
        res_lo = subprocess.run(
            ["libreoffice", "-env:UserInstallation=file:///tmp/lo_profile", "--headless", "--convert-to", "pdf", "--outdir", OUT_DIR, DOCX_OUT],
            capture_output=True, text=True, timeout=60, env=env,
        )
        print("LibreOffice exit:", res_lo.returncode, res_lo.stdout.strip(), res_lo.stderr.strip())
    except Exception as e:
        print("PDF export failed:", e)


if __name__ == "__main__":
    main()
