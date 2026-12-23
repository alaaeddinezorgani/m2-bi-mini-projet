"""
Computes:
  - Referential integrity & quality control checks (Partie 3.1)
  - Measures M1–M6 (primary rule: statut = 'Payée', plus sensitivity check for non-annulées & excl. CMD0020)
  - All 5 OLAP operations (Roll-up, Drill-down, Slice, Dice, Pivot)
  - Answers to Partie 7 analytical questions (store ranking, temporal trend, category CA vs qty, declining category in a store)
  - Secondary domain metrics (payments coherence, stock movements, supplier lead times, web funnel)
Saves structured JSON to solution/outputs/analysis_results.json.
"""

import json
import os
from pathlib import Path

import duckdb
import pandas as pd

SOL_DIR = str(Path(__file__).resolve().parents[1])
DB_PATH = os.path.join(SOL_DIR, "data", "warehouse.duckdb")
OUT_DIR = os.path.join(SOL_DIR, "outputs")


def df_to_records(df):
    out = df.copy()
    for c in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[c]):
            out[c] = out[c].dt.strftime("%Y-%m-%d")
    return json.loads(out.to_json(orient="records", force_ascii=False))


def main():
    con = duckdb.connect(DB_PATH, read_only=True)

    # 1. INTEGRITY CHECKS (Partie 3.1)
    checks = {}
    checks["orphan_ventes_date"] = con.execute("SELECT COUNT(*) FROM fact_ventes v LEFT JOIN dim_date d ON v.date_key=d.date_key WHERE d.date_key IS NULL").fetchone()[0]
    checks["orphan_ventes_prod"] = con.execute("SELECT COUNT(*) FROM fact_ventes v LEFT JOIN dim_produit p ON v.id_produit=p.id_produit WHERE p.id_produit IS NULL").fetchone()[0]
    checks["orphan_ventes_mag"] = con.execute("SELECT COUNT(*) FROM fact_ventes v LEFT JOIN dim_magasin m ON v.id_magasin=m.id_magasin WHERE m.id_magasin IS NULL").fetchone()[0]
    checks["orphan_ventes_client"] = con.execute("SELECT COUNT(*) FROM fact_ventes v LEFT JOIN dim_client c ON v.id_client=c.id_client WHERE c.id_client IS NULL").fetchone()[0]
    checks["orphan_obj_date"] = con.execute("SELECT COUNT(*) FROM fact_objectifs o LEFT JOIN dim_date d ON o.date_key=d.date_key WHERE d.date_key IS NULL").fetchone()[0]
    checks["orphan_obj_mag"] = con.execute("SELECT COUNT(*) FROM fact_objectifs o LEFT JOIN dim_magasin m ON o.id_magasin=m.id_magasin WHERE m.id_magasin IS NULL").fetchone()[0]
    checks["dup_id_ligne"] = con.execute("SELECT COUNT(*) - COUNT(DISTINCT id_ligne) FROM fact_ventes").fetchone()[0]
    checks["cancelled_in_kpi"] = con.execute("SELECT COUNT(*) FROM fact_ventes WHERE est_payee AND est_annulee").fetchone()[0]
    checks["discount_gt_100"] = con.execute("SELECT COUNT(*) FROM fact_ventes WHERE taux_remise_applique > 1.0").fetchone()[0]
    checks["neg_qty_in_ventes"] = con.execute("SELECT COUNT(*) FROM fact_ventes WHERE quantite <= 0").fetchone()[0]
    checks["neg_net_in_ventes"] = con.execute("SELECT COUNT(*) FROM fact_ventes WHERE montant_net < 0").fetchone()[0]
    checks["dup_obj_pk"] = con.execute("SELECT COUNT(*) - COUNT(DISTINCT (mois || '|' || id_magasin)) FROM fact_objectifs").fetchone()[0]

    # 2. CORE KPIs M1-M6 (Primary: statut='Payée'; Taux de réalisation on exact (mois, id_magasin) intersection)
    kpi_primary = con.execute("""
        SELECT
            ROUND(SUM(CASE WHEN est_payee THEN montant_brut ELSE 0 END), 2) AS ca_brut,
            ROUND(SUM(CASE WHEN est_payee THEN montant_net ELSE 0 END), 2) AS ca_net,
            ROUND(SUM(CASE WHEN est_payee THEN montant_remise ELSE 0 END), 2) AS total_remises,
            SUM(CASE WHEN est_payee THEN quantite ELSE 0 END) AS qt_totale_vendue,
            COUNT(DISTINCT CASE WHEN est_payee THEN id_commande END) AS nb_cmd_valides,
            ROUND(SUM(CASE WHEN est_payee THEN montant_net ELSE 0 END) / NULLIF(COUNT(DISTINCT CASE WHEN est_payee THEN id_commande END), 0), 2) AS panier_moyen_net,
            ROUND(SUM(CASE WHEN est_payee THEN montant_brut ELSE 0 END) / NULLIF(COUNT(DISTINCT CASE WHEN est_payee THEN id_commande END), 0), 2) AS panier_moyen_brut
        FROM fact_ventes
    """).fetchdf().iloc[0].to_dict()

    # Taux de réalisation: exact matched (mois, id_magasin) pairs ONLY (22 valid target pairs)
    kpi_obj = con.execute("""
        WITH v AS (
            SELECT d.mois, v.id_magasin, SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END) AS ca_net
            FROM fact_ventes v JOIN dim_date d ON v.date_key = d.date_key
            GROUP BY d.mois, v.id_magasin
        ),
        o AS (
            SELECT mois, id_magasin, SUM(objectif_da) AS obj_da FROM fact_objectifs GROUP BY mois, id_magasin
        )
        SELECT
            COUNT(*) AS nb_paires_comparables,
            ROUND(SUM(o.obj_da), 2) AS objectif_total_comparable,
            ROUND(SUM(COALESCE(v.ca_net, 0)), 2) AS ca_net_comparable,
            ROUND(100.0 * SUM(COALESCE(v.ca_net, 0)) / NULLIF(SUM(o.obj_da), 0), 2) AS taux_realisation_pct
        FROM o
        LEFT JOIN v ON o.mois = v.mois AND o.id_magasin = v.id_magasin
    """).fetchdf().iloc[0].to_dict()

    # Sensitivity checks (CMD0020 impact & En attente impact)
    sens_cmd0020 = con.execute("""
        SELECT
            id_commande, id_magasin, strftime(date_commande, '%Y-%m-%d') AS date_commande, statut,
            COUNT(*) AS nb_lignes,
            SUM(quantite) AS qt,
            ROUND(SUM(montant_brut), 2) AS ca_brut,
            ROUND(SUM(montant_net), 2) AS ca_net
        FROM fact_ventes WHERE client_orphelin
        GROUP BY id_commande, id_magasin, date_commande, statut
    """).fetchdf()

    sens_apr = con.execute("""
        SELECT
            id_commande, id_magasin, strftime(date_commande, '%Y-%m-%d') AS date_commande, statut,
            COUNT(*) AS nb_lignes,
            SUM(quantite) AS qt,
            ROUND(SUM(montant_brut), 2) AS ca_brut,
            ROUND(SUM(montant_net), 2) AS ca_net
        FROM fact_ventes WHERE mois > '2026-03'
        GROUP BY id_commande, id_magasin, date_commande, statut
    """).fetchdf()

    sens_non_ann = con.execute("""
        SELECT
            ROUND(SUM(CASE WHEN est_valide_non_annulee THEN montant_brut ELSE 0 END), 2) AS ca_brut_non_annule,
            ROUND(SUM(CASE WHEN est_valide_non_annulee THEN montant_net ELSE 0 END), 2) AS ca_net_non_annule,
            SUM(CASE WHEN est_valide_non_annulee THEN quantite ELSE 0 END) AS qt_non_annule,
            COUNT(DISTINCT CASE WHEN est_valide_non_annulee THEN id_commande END) AS nb_cmd_non_annule
        FROM fact_ventes
    """).fetchdf().iloc[0].to_dict()

    sens_excl_c0020 = con.execute("""
        SELECT
            ROUND(SUM(CASE WHEN est_payee AND NOT client_orphelin THEN montant_net ELSE 0 END), 2) AS ca_net_sans_cmd0020,
            COUNT(DISTINCT CASE WHEN est_payee AND NOT client_orphelin THEN id_commande END) AS nb_cmd_sans_cmd0020
        FROM fact_ventes
    """).fetchdf().iloc[0].to_dict()

    # Order status breakdown
    by_status = con.execute("""
        SELECT
            statut,
            COUNT(DISTINCT id_commande) AS nb_commandes,
            COUNT(*) AS nb_lignes,
            SUM(quantite) AS quantite,
            ROUND(SUM(montant_brut), 2) AS ca_brut,
            ROUND(SUM(montant_net), 2) AS ca_net
        FROM fact_ventes
        GROUP BY statut
        ORDER BY ca_net DESC
    """).fetchdf()

    # Store performance (CA net Payé vs Objectif comparable)
    by_store = con.execute("""
        WITH v AS (
            SELECT
                v.id_magasin,
                SUM(CASE WHEN v.est_payee THEN v.montant_brut ELSE 0 END) AS ca_brut_total,
                SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END) AS ca_net_total,
                SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS qt_total,
                COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_cmd_total,
                SUM(CASE WHEN v.est_payee AND o.objectif_da IS NOT NULL THEN v.montant_net ELSE 0 END) AS ca_net_comparable,
                SUM(CASE WHEN v.est_valide_non_annulee THEN v.montant_net ELSE 0 END) AS ca_net_non_annule
            FROM fact_ventes v
            LEFT JOIN fact_objectifs o ON v.mois = o.mois AND v.id_magasin = o.id_magasin
            GROUP BY v.id_magasin
        ),
        o AS (
            SELECT id_magasin, COUNT(*) AS nb_mois_cibles, SUM(objectif_da) AS objectif_total
            FROM fact_objectifs
            GROUP BY id_magasin
        )
        SELECT
            m.id_magasin,
            m.nom_magasin,
            m.region,
            ROUND(v.ca_brut_total, 2) AS ca_brut_total,
            ROUND(v.ca_net_total, 2) AS ca_net_total,
            v.qt_total,
            v.nb_cmd_total,
            ROUND(v.ca_net_total / NULLIF(v.nb_cmd_total, 0), 2) AS panier_moyen,
            ROUND(v.ca_net_comparable, 2) AS ca_net_comparable,
            ROUND(o.objectif_total, 2) AS objectif_total,
            o.nb_mois_cibles,
            ROUND(100.0 * v.ca_net_comparable / NULLIF(o.objectif_total, 0), 2) AS taux_realisation_pct,
            ROUND(v.ca_net_non_annule, 2) AS ca_net_non_annule
        FROM dim_magasin m
        JOIN v ON m.id_magasin = v.id_magasin
        JOIN o ON m.id_magasin = o.id_magasin
        ORDER BY ca_net_total DESC
    """).fetchdf()
    by_store["rang_ca"] = by_store["ca_net_total"].rank(ascending=False, method="min").astype(int)
    by_store["rang_taux"] = by_store["taux_realisation_pct"].rank(ascending=False, method="min").astype(int)

    # Category performance
    by_category = con.execute("""
        SELECT
            p.categorie,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_brut ELSE 0 END), 2) AS ca_brut,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_remise ELSE 0 END), 2) AS remises,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
            SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite,
            COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_commandes,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END) / NULLIF(SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END), 0), 2) AS prix_moyen_net_unite,
            ROUND(100.0 * SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END) / SUM(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END)) OVER (), 2) AS part_ca_pct,
            ROUND(100.0 * SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) / SUM(SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END)) OVER (), 2) AS part_qt_pct
        FROM fact_ventes v
        JOIN dim_produit p ON v.id_produit = p.id_produit
        GROUP BY p.categorie
        ORDER BY ca_net DESC
    """).fetchdf()

    # OLAP 1: ROLL-UP (Monthly -> Quarterly)
    olap_monthly = con.execute("""
        SELECT
            d.trimestre, d.mois, d.nom_mois,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_brut ELSE 0 END), 2) AS ca_brut,
            SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite,
            COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_cmd
        FROM fact_ventes v JOIN dim_date d ON v.date_key = d.date_key
        GROUP BY d.trimestre, d.mois, d.nom_mois
        ORDER BY d.mois
    """).fetchdf()

    olap_quarterly = con.execute("""
        SELECT
            d.trimestre,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_brut ELSE 0 END), 2) AS ca_brut,
            SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite,
            COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_cmd
        FROM fact_ventes v JOIN dim_date d ON v.date_key = d.date_key
        GROUP BY d.trimestre
        ORDER BY d.trimestre
    """).fetchdf()

    # Also add target per month (for visual comparison!)
    # Comparable CA net is restricted to (mois, id_magasin) pairs carrying a valid objective.
    monthly_with_obj = con.execute("""
        WITH v AS (
            SELECT d.mois, d.nom_mois, d.trimestre, v.id_magasin,
                SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END) AS ca_net,
                SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite,
                COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_cmd
            FROM fact_ventes v JOIN dim_date d ON v.date_key = d.date_key
            GROUP BY d.mois, d.nom_mois, d.trimestre, v.id_magasin
        ),
        o AS (
            SELECT mois, id_magasin, SUM(objectif_da) AS objectif_da
            FROM fact_objectifs GROUP BY mois, id_magasin
        )
        SELECT
            v.mois,
            v.nom_mois,
            v.trimestre,
            ROUND(SUM(v.ca_net), 2) AS ca_net,
            ROUND(SUM(CASE WHEN o.id_magasin IS NOT NULL THEN v.ca_net ELSE 0 END), 2) AS ca_net_comparable,
            SUM(v.quantite) AS quantite,
            SUM(v.nb_cmd) AS nb_cmd,
            ROUND(SUM(o.objectif_da), 2) AS objectif_da,
            COUNT(o.id_magasin) AS nb_mag_cibles
        FROM v
        LEFT JOIN o ON v.mois = o.mois AND v.id_magasin = o.id_magasin
        GROUP BY v.mois, v.nom_mois, v.trimestre
        ORDER BY v.mois
    """).fetchdf()

    # OLAP 3: SLICE (Store M01 - Alger Centre)
    olap_slice_m01 = con.execute("""
        SELECT
            d.mois, d.nom_mois, p.categorie,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
            SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite,
            COUNT(DISTINCT CASE WHEN v.est_payee THEN v.id_commande END) AS nb_cmd
        FROM fact_ventes v
        JOIN dim_date d ON v.date_key = d.date_key
        JOIN dim_produit p ON v.id_produit = p.id_produit
        WHERE v.id_magasin = 'M01' AND v.est_payee
        GROUP BY d.mois, d.nom_mois, p.categorie
        ORDER BY d.mois, p.categorie
    """).fetchdf()

    # OLAP 4: DICE (Categories × Stores × Months in Q1 for finding declining category in a store!)
    store_cat_month = con.execute("""
        SELECT
            m.id_magasin, m.nom_magasin, p.categorie, d.mois,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net,
            SUM(CASE WHEN v.est_payee THEN v.quantite ELSE 0 END) AS quantite
        FROM dim_magasin m
        CROSS JOIN (SELECT DISTINCT categorie FROM dim_produit) p
        CROSS JOIN (SELECT DISTINCT mois FROM dim_date WHERE mois <= '2026-03') d
        LEFT JOIN (
            SELECT v.id_magasin, pr.categorie, v.mois, v.montant_net, v.quantite, v.est_payee
            FROM fact_ventes v JOIN dim_produit pr ON v.id_produit = pr.id_produit
        ) v ON v.id_magasin = m.id_magasin AND v.categorie = p.categorie AND v.mois = d.mois
        GROUP BY m.id_magasin, m.nom_magasin, p.categorie, d.mois
        ORDER BY m.id_magasin, p.categorie, d.mois
    """).fetchdf()

    # Pivot table of store × category × month to spot clearest decline (Jan > Feb > Mar or Jan -> Mar big drop)
    piv_decline = store_cat_month.pivot(index=["id_magasin", "nom_magasin", "categorie"], columns="mois", values="ca_net").reset_index()
    piv_decline["var_jan_mar"] = piv_decline["2026-03"] - piv_decline["2026-01"]
    piv_decline["strict_decline"] = (piv_decline["2026-01"] > piv_decline["2026-02"]) & (piv_decline["2026-02"] > piv_decline["2026-03"]) & (piv_decline["2026-03"] > 0)
    piv_decline_sorted = piv_decline.sort_values(["strict_decline", "var_jan_mar"], ascending=[False, True])

    # Specific Dice example: Informatique across Centre stores (M01, M02, M05) in Q1
    olap_dice = store_cat_month[
        (store_cat_month["categorie"] == "Informatique")
        & (store_cat_month["id_magasin"].isin(["M01", "M02", "M05"]))
    ].copy()

    # OLAP 5: PIVOT (Magasin × Categorie AND Categorie × Magasin)
    pivot_mag_cat = con.execute("""
        SELECT
            m.nom_magasin,
            ROUND(SUM(CASE WHEN v.est_payee AND p.categorie = 'Accessoires' THEN v.montant_net ELSE 0 END), 2) AS Accessoires,
            ROUND(SUM(CASE WHEN v.est_payee AND p.categorie = 'Bureautique' THEN v.montant_net ELSE 0 END), 2) AS Bureautique,
            ROUND(SUM(CASE WHEN v.est_payee AND p.categorie = 'Informatique' THEN v.montant_net ELSE 0 END), 2) AS Informatique,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS Total
        FROM fact_ventes v
        JOIN dim_magasin m ON v.id_magasin = m.id_magasin
        JOIN dim_produit p ON v.id_produit = p.id_produit
        GROUP BY m.nom_magasin
        ORDER BY Total DESC
    """).fetchdf()

    # Secondary domain insights
    pay_summary = con.execute("""
        SELECT
            statut,
            COUNT(*) AS nb_paiements,
            ROUND(SUM(montant), 2) AS total_montant,
            SUM(CASE WHEN incoherence_statut THEN 1 ELSE 0 END) AS nb_incoherences_statut
        FROM fact_paiements
        GROUP BY statut
        ORDER BY nb_paiements DESC
    """).fetchdf()

    pay_incoh_detail = con.execute("""
        SELECT statut_commande, statut AS statut_paiement, COUNT(*) AS nb
        FROM fact_paiements
        GROUP BY statut_commande, statut
        ORDER BY statut_commande, statut
    """).fetchdf()

    pay_modes = con.execute("""
        SELECT mode, COUNT(*) AS nb, ROUND(SUM(montant), 2) AS montant_total
        FROM fact_paiements GROUP BY mode ORDER BY montant_total DESC
    """).fetchdf()

    stock_summary = con.execute("""
        SELECT
            m.nom_magasin,
            m.region,
            SUM(CASE WHEN s.type_mouvement = 'ENTREE' THEN s.quantite ELSE 0 END) AS entrees,
            SUM(CASE WHEN s.type_mouvement = 'SORTIE' THEN s.quantite ELSE 0 END) AS sorties,
            SUM(s.quantite_signee) AS solde_net,
            COUNT(*) AS nb_mouvements
        FROM fact_mouvements_stock s
        JOIN dim_magasin m ON s.id_magasin = m.id_magasin
        GROUP BY m.nom_magasin, m.region
        ORDER BY solde_net ASC
    """).fetchdf()

    stock_cat = con.execute("""
        SELECT
            p.categorie,
            SUM(CASE WHEN s.type_mouvement = 'ENTREE' THEN s.quantite ELSE 0 END) AS entrees,
            SUM(CASE WHEN s.type_mouvement = 'SORTIE' THEN s.quantite ELSE 0 END) AS sorties,
            SUM(s.quantite_signee) AS solde_net
        FROM fact_mouvements_stock s
        JOIN dim_produit p ON s.id_produit = p.id_produit
        GROUP BY p.categorie
        ORDER BY solde_net ASC
    """).fetchdf()

    web_funnel = con.execute("""
        SELECT event_type, COUNT(*) AS nb_events, COUNT(DISTINCT id_client) AS clients_uniques
        FROM fact_interactions_web
        GROUP BY event_type
        ORDER BY nb_events DESC
    """).fetchdf()

    web_campaigns = con.execute("""
        SELECT campaign, COUNT(*) AS nb_events
        FROM fact_interactions_web
        GROUP BY campaign
        ORDER BY nb_events DESC
    """).fetchdf()

    liv_summary = con.execute("""
        SELECT
            COUNT(*) AS nb_livraisons,
            SUM(quantite) AS quantite_totale,
            ROUND(AVG(delai_jours), 2) AS delai_moyen_jours,
            MIN(delai_jours) AS delai_min,
            MAX(delai_jours) AS delai_max
        FROM fact_livraisons
    """).fetchdf().iloc[0].to_dict()

    margin_alert = con.execute("""
        SELECT
            p.categorie,
            COUNT(DISTINCT p.id_produit) AS nb_produits_perte,
            ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END), 2) AS ca_net_produits_perte,
            ROUND(SUM(CASE WHEN v.est_payee THEN (v.prix_unitaire * (1 - v.taux_remise_applique) - p.prix_achat_reference) * v.quantite ELSE 0 END), 2) AS marge_reelle_estimee
        FROM fact_ventes v
        JOIN dim_produit p ON v.id_produit = p.id_produit
        WHERE p.alerte_marge_negative
        GROUP BY p.categorie
        ORDER BY p.categorie
    """).fetchdf()

    results = {
        "integrity_checks": checks,
        "kpi_primary": kpi_primary,
        "kpi_objectifs_comparable": kpi_obj,
        "sensitivity": {
            "cmd0020_orphan_client": df_to_records(sens_cmd0020),
            "april_2026_hors_t1": df_to_records(sens_apr),
            "non_annulees_total": sens_non_ann,
            "excl_cmd0020": sens_excl_c0020,
        },
        "by_status": df_to_records(by_status),
        "by_store": df_to_records(by_store),
        "by_category": df_to_records(by_category),
        "olap_monthly": df_to_records(monthly_with_obj),
        "olap_quarterly": df_to_records(olap_quarterly),
        "olap_slice_m01": df_to_records(olap_slice_m01),
        "olap_dice_info_centre": df_to_records(olap_dice),
        "olap_pivot_mag_cat": df_to_records(pivot_mag_cat),
        "declining_candidates": df_to_records(piv_decline_sorted.head(10)),
        "payments_summary": df_to_records(pay_summary),
        "payments_coherence": df_to_records(pay_incoh_detail),
        "payments_modes": df_to_records(pay_modes),
        "stock_by_store": df_to_records(stock_summary),
        "stock_by_category": df_to_records(stock_cat),
        "web_funnel": df_to_records(web_funnel),
        "web_campaigns": df_to_records(web_campaigns),
        "livraisons_summary": liv_summary,
        "margin_alert": df_to_records(margin_alert),
    }

    with open(os.path.join(OUT_DIR, "analysis_results.json"), "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False, default=str)

    print("=== INTEGRITY CHECKS (ALL SHOULD BE 0) ===")
    for k, v in checks.items():
        print(f"  {k:25s}: {v}")

    print("\n=== PRIMARY KPIs (statut = 'Payée') ===")
    for k, v in kpi_primary.items():
        print(f"  {k:25s}: {v}")
    for k, v in kpi_obj.items():
        print(f"  {k:25s}: {v}")

    print("\n=== SENSITIVITY ===")
    print("  CMD0020:", df_to_records(sens_cmd0020))
    print("  April 2026:", df_to_records(sens_apr))
    print("  Non-annulées:", sens_non_ann)
    print("  Excl CMD0020:", sens_excl_c0020)

    print("\n=== STORES ===")
    print(by_store[["id_magasin", "nom_magasin", "region", "ca_net_total", "rang_ca", "ca_net_comparable", "objectif_total", "taux_realisation_pct", "rang_taux", "qt_total"]].to_string(index=False))

    print("\n=== CATEGORIES ===")
    print(by_category.to_string(index=False))

    print("\n=== MONTHLY (ROLL-UP/DRILL-DOWN) ===")
    print(monthly_with_obj.to_string(index=False))

    print("\n=== QUARTERLY ===")
    print(olap_quarterly.to_string(index=False))

    print("\n=== TOP DECLINING STORE x CATEGORY CANDIDATES ===")
    print(piv_decline_sorted.head(10).to_string(index=False))

    print("\n=== PIVOT (MAGASIN x CATEGORIE) ===")
    print(pivot_mag_cat.to_string(index=False))

    print("\n=== STOCK BY STORE ===")
    print(stock_summary.to_string(index=False))

    print("\n=== WEB FUNNEL ===")
    print(web_funnel.to_string(index=False))

    print("\n=== MARGIN ALERT (PV < PA) ===")
    print(margin_alert.to_string(index=False))

    con.close()


if __name__ == "__main__":
    main()
