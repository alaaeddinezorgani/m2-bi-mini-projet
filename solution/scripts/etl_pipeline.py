"""
Complete ETL Pipeline & Constellation Data Warehouse Builder (DuckDB).
Reads raw sources strictly read-only from Mini Projet_M2-IA-BI/Sources de Données/.
Outputs:
  - solution/data/warehouse.duckdb
  - solution/data/cleaned/*.csv
  - solution/outputs/audit_anomalies.csv
  - solution/outputs/etl_log.csv
  - solution/outputs/inventaire_sources.csv
  - solution/outputs/rapprochements.csv
"""

import csv
import json
import os
import re
from pathlib import Path
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

import duckdb
import openpyxl
import pandas as pd

SOL_DIR = str(Path(__file__).resolve().parents[1])
RAW_DIR = str(Path(__file__).resolve().parents[2] / "Mini Projet_M2-IA-BI" / "Sources de Données")
DATA_DIR = os.path.join(SOL_DIR, "data")
CLEAN_DIR = os.path.join(DATA_DIR, "cleaned")
OUT_DIR = os.path.join(SOL_DIR, "outputs")
DB_PATH = os.path.join(DATA_DIR, "warehouse.duckdb")

os.makedirs(CLEAN_DIR, exist_ok=True)
os.makedirs(OUT_DIR, exist_ok=True)

audit_rows = []
etl_log = []


def log_anomaly(source, col_or_rule, before_val, after_val, action, count=1, severity="Moyenne"):
    audit_rows.append(
        {
            "Source": source,
            "Colonne / anomalie": col_or_rule,
            "Avant": str(before_val),
            "Après": str(after_val),
            "Traitement appliqué": action,
            "Nb cas": int(count),
            "Gravité": severity,
        }
    )


def log_step(step_no, source, operation, rows_in, rows_out, detail):
    etl_log.append(
        {
            "Etape": step_no,
            "Source": source,
            "Operation": operation,
            "Lignes_entree": int(rows_in),
            "Lignes_sortie": int(rows_out),
            "Delta": int(rows_out - rows_in),
            "Detail": detail,
        }
    )


def parse_sql_inserts_raw(sql_text):
    """Parse SQL INSERT VALUES preserving exact whitespace inside quoted strings."""
    tables = {}
    for m in re.finditer(r"INSERT INTO (\w+)\s+VALUES\s*(.*?);", sql_text, re.S):
        tname = m.group(1)
        body = m.group(2).strip()
        rows = []
        i = 0
        n = len(body)
        while i < n:
            if body[i] == "(":
                i += 1
                vals = []
                cur = []
                in_str = False
                was_str = False
                while i < n:
                    ch = body[i]
                    if in_str:
                        if ch == "'" and i + 1 < n and body[i + 1] == "'":
                            cur.append("'")
                            i += 2
                            continue
                        elif ch == "'":
                            in_str = False
                            i += 1
                            continue
                        else:
                            cur.append(ch)
                            i += 1
                    else:
                        if ch == "'":
                            in_str = True
                            was_str = True
                            i += 1
                        elif ch == ",":
                            tok = "".join(cur)
                            if not was_str:
                                tok = tok.strip()
                                vals.append(None if tok.upper() == "NULL" else tok)
                            else:
                                vals.append(tok)
                            cur = []
                            was_str = False
                            i += 1
                        elif ch == ")":
                            tok = "".join(cur)
                            if not was_str:
                                tok = tok.strip()
                                vals.append(None if tok.upper() == "NULL" else tok)
                            else:
                                vals.append(tok)
                            rows.append(tuple(vals))
                            i += 1
                            break
                        else:
                            cur.append(ch)
                            i += 1
            else:
                i += 1
        tables[tname] = rows
    return tables


def is_valid_date(s, fmt="%Y-%m-%d"):
    if s is None or str(s).strip() == "":
        return False
    try:
        datetime.strptime(str(s).strip(), fmt)
        return True
    except ValueError:
        return False


def main():
    # ============================================================
    # 1. EXTRACT (strictly read-only from raw files)
    # ============================================================
    with open(os.path.join(RAW_DIR, "Base_MySQL.sql"), encoding="utf-8") as f:
        sql_tables = parse_sql_inserts_raw(f.read())

    df_clients_raw = pd.DataFrame(
        sql_tables["Clients"], columns=["id_client", "nom_client", "email", "sexe", "ville"]
    )
    df_cmd_raw = pd.DataFrame(
        sql_tables["Commandes"],
        columns=["id_commande", "id_client", "id_magasin", "date_commande", "statut"],
    )
    df_det_raw = pd.DataFrame(
        sql_tables["Details_Commandes"],
        columns=["id_ligne", "id_commande", "id_produit", "quantite", "prix_unitaire", "montant_ligne"],
    )

    df_prod_raw = pd.read_csv(os.path.join(RAW_DIR, "Produits.csv"), encoding="utf-8-sig")
    df_mag_raw = pd.read_csv(os.path.join(RAW_DIR, "Magasins.csv"), encoding="utf-8-sig")
    df_stk_raw = pd.read_csv(os.path.join(RAW_DIR, "Mouvements_Stock.csv"), encoding="utf-8-sig")

    with open(os.path.join(RAW_DIR, "Paiements.json"), encoding="utf-8-sig") as f:
        df_pay_raw = pd.DataFrame(json.load(f))
    with open(os.path.join(RAW_DIR, "Interactions_Web.json"), encoding="utf-8-sig") as f:
        df_web_raw = pd.DataFrame(json.load(f))

    wb = openpyxl.load_workbook(os.path.join(RAW_DIR, "Objectifs_Commerciaux.xlsx"), data_only=True)
    def sheet_to_df(name):
        rows = list(wb[name].iter_rows(values_only=True))
        return pd.DataFrame(rows[1:], columns=rows[0])

    df_obj_raw = sheet_to_df("Objectifs_Mensuels")
    df_rem_raw = sheet_to_df("Remises")
    df_com_raw = sheet_to_df("Commerciaux")

    f_root = ET.parse(os.path.join(RAW_DIR, "Fournisseurs.xml")).getroot()
    df_fourn_raw = pd.DataFrame(
        [
            {"id_fournisseur": el.attrib.get("id"), "nom": el.findtext("nom"), "ville": el.findtext("ville")}
            for el in f_root.findall("fournisseur")
        ]
    )
    l_root = ET.parse(os.path.join(RAW_DIR, "Livraisons.xml")).getroot()
    df_liv_raw = pd.DataFrame(
        [
            {
                "id_livraison": el.attrib.get("id"),
                "id_fournisseur": el.attrib.get("id_fournisseur"),
                "date_livraison": el.attrib.get("date"),
                "id_produit": el.findtext("produit"),
                "quantite": el.findtext("quantite"),
                "delai_jours": el.findtext("delai_jours"),
            }
            for el in l_root.findall("livraison")
        ]
    )

    with open(os.path.join(RAW_DIR, "Logs_Transactions.txt"), encoding="utf-8") as f:
        logs_lines = [line.rstrip("\r\n") for line in f]
    log_records = []
    for idx, line in enumerate(logs_lines, 1):
        if line.strip() == "":
            continue
        parts = line.split(" | ")
        log_records.append(
            {
                "line_no": idx,
                "raw_line": line,
                "event_time_raw": parts[0].strip() if len(parts) > 0 else None,
                "id_commande": parts[1].strip() if len(parts) > 1 else None,
                "action": parts[2].strip() if len(parts) > 2 else None,
                "statut_raw": parts[3] if len(parts) > 3 else None,
            }
        )
    df_log_raw = pd.DataFrame(log_records)

    # Note UTF-8 BOM on CSVs
    log_anomaly(
        "Produits / Magasins / Mouvements_Stock",
        "Encodage UTF-8 BOM",
        "En-tête avec préfixe EF BB BF (BOM)",
        "Lecture UTF-8 sans BOM (utf-8-sig)",
        "Lecture avec encodage utf-8-sig pour éviter la corruption du nom de la 1re colonne (id_produit, id_magasin, id_mouvement).",
        count=3,
        severity="Faible",
    )

    # ============================================================
    # 2. CLEAN DIMENSIONS
    # ============================================================
    step = 1

    # --- Magasins ---
    dim_magasin = df_mag_raw.dropna(how="all").copy()
    for c in ["id_magasin", "nom_magasin", "region"]:
        dim_magasin[c] = dim_magasin[c].astype(str).str.strip()
    log_step(step, "Magasins.csv", "Nettoyage & contrôle unicité", len(df_mag_raw), len(dim_magasin), "Aucune anomalie métier ; UTF-8 BOM retiré.")
    step += 1
    valid_mag_set = set(dim_magasin["id_magasin"])

    # --- Produits ---
    dim_produit = df_prod_raw.dropna(how="all").copy()
    for c in ["id_produit", "categorie", "nom_produit"]:
        dim_produit[c] = dim_produit[c].astype(str).str.strip()
    dim_produit["prix_vente_reference"] = pd.to_numeric(dim_produit["prix_vente_reference"])
    dim_produit["prix_achat_reference"] = pd.to_numeric(dim_produit["prix_achat_reference"])
    below_cost = dim_produit[dim_produit["prix_vente_reference"] < dim_produit["prix_achat_reference"]]
    dim_produit["alerte_marge_negative"] = dim_produit["prix_vente_reference"] < dim_produit["prix_achat_reference"]
    dim_produit["marge_reference_da"] = (dim_produit["prix_vente_reference"] - dim_produit["prix_achat_reference"]).round(2)
    log_anomaly(
        "Produits.csv",
        "prix_vente_reference < prix_achat_reference",
        f"{len(below_cost)} produits vendus à perte (ex: P005: PV 25 022,44 < PA 41 668,40)",
        "Marqués alerte_marge_negative = True (prix conservés)",
        "Signalement métier sans altération des prix sources (nécessite validation comptable/tarifaire).",
        count=len(below_cost),
        severity="Élevée",
    )
    log_step(step, "Produits.csv", "Nettoyage & indicateur marge", len(df_prod_raw), len(dim_produit), f"{len(below_cost)} alertes PV < PA signalées.")
    step += 1
    valid_prod_set = set(dim_produit["id_produit"])
    prod_cat_map = dict(zip(dim_produit["id_produit"], dim_produit["categorie"]))

    # --- Remises (Excel sheet 2) ---
    df_rem = df_rem_raw.dropna(how="all").copy()
    df_rem["categorie"] = df_rem["categorie"].astype(str).str.strip()
    df_rem["taux_remise_brut"] = pd.to_numeric(df_rem["taux_remise"])
    bad_rem = df_rem[(df_rem["taux_remise_brut"] < 0) | (df_rem["taux_remise_brut"] > 1.0)]
    df_rem["remise_valide"] = df_rem["taux_remise_brut"].between(0.0, 1.0)
    df_rem["taux_remise_applique"] = df_rem["taux_remise_brut"].where(df_rem["remise_valide"], 0.0)
    for _, r in bad_rem.iterrows():
        log_anomaly(
            "Objectifs_Commerciaux.xlsx (Remises)",
            f"taux_remise > 100% ({r['categorie']})",
            f"{r['taux_remise_brut']*100:.0f}% ({r['taux_remise_brut']})",
            "0% appliqué (flag remise_valide = False)",
            "Une remise > 100% rendrait le CA net négatif ; rejetée et neutralisée à 0% conformément à la règle métier (Partie 3.1 & M2).",
            count=1,
            severity="Critique",
        )
    dim_produit = dim_produit.merge(
        df_rem[["categorie", "taux_remise_brut", "taux_remise_applique", "remise_valide"]],
        on="categorie",
        how="left",
    )
    remise_map = dict(zip(df_rem["categorie"], df_rem["taux_remise_applique"]))
    log_step(step, "Objectifs_Commerciaux.xlsx (Remises)", "Validation taux de remise [0,1]", len(df_rem_raw), len(df_rem), "Accessoires=120% neutralisé à 0%.")
    step += 1

    # --- Clients ---
    c = df_clients_raw.dropna(how="all").copy()
    n_c_raw = len(c)
    dup_c_mask = c.duplicated(subset=["id_client"], keep="first")
    n_dup_c = int(dup_c_mask.sum())
    c = c[~dup_c_mask].copy()
    log_anomaly(
        "MySQL Clients",
        "id_client (doublon exact)",
        "C0020 présent 2 fois (101 lignes)",
        "C0020 unique (100 lignes)",
        "Suppression du doublon exact sur la clé primaire id_client (keep='first').",
        count=n_dup_c,
        severity="Élevée",
    )
    c["id_client"] = c["id_client"].astype(str).str.strip()
    c["nom_client"] = c["nom_client"].astype(str).str.strip()
    null_email_ids = c[c["email"].isna() | (c["email"].astype(str).str.strip() == "")]["id_client"].tolist()
    c["email"] = c["email"].fillna("non_renseigne@inconnu.dz").astype(str).str.strip().str.lower()
    log_anomaly(
        "MySQL Clients",
        "email (valeur manquante)",
        f"{', '.join(null_email_ids)} : NULL",
        "non_renseigne@inconnu.dz",
        "Imputation par une valeur sentinelle explicite pour préserver le client dans la dimension.",
        count=len(null_email_ids),
        severity="Faible",
    )
    bad_sexe = c[~c["sexe"].isin(["M", "F"])]
    log_anomaly(
        "MySQL Clients",
        "sexe (non standardisé)",
        f"{bad_sexe['id_client'].tolist()} : '{bad_sexe['sexe'].iloc[0]}'",
        "'F'",
        "Standardisation vers le référentiel {M, F} ('femme' → 'F').",
        count=len(bad_sexe),
        severity="Faible",
    )
    c["sexe"] = c["sexe"].astype(str).str.strip().str.upper().replace({"FEMME": "F", "HOMME": "M"})
    ws_ville = c[c["ville"].apply(lambda x: x is not None and (x != x.strip() or x != x.strip().title()))]
    log_anomaly(
        "MySQL Clients",
        "ville (espaces & casse)",
        f"{ws_ville['id_client'].tolist()} : {repr(ws_ville['ville'].iloc[0])}",
        "'Alger'",
        "Trim des espaces et normalisation en casse Titre (Trim + Proper).",
        count=len(ws_ville),
        severity="Faible",
    )
    c["ville"] = c["ville"].astype(str).str.strip().str.title()
    dim_client = c.reset_index(drop=True)
    valid_client_set = set(dim_client["id_client"])
    # Add unknown sentinel member so dimensional joins can preserve or flag orphan rows cleanly
    dim_client_with_unknown = pd.concat(
        [
            dim_client,
            pd.DataFrame(
                [
                    {
                        "id_client": "INCONNU",
                        "nom_client": "Client Inconnu (Orphelin)",
                        "email": "inconnu@inconnu.dz",
                        "sexe": "N/A",
                        "ville": "Inconnue",
                    }
                ]
            ),
        ],
        ignore_index=True,
    )
    log_step(step, "MySQL Clients", "Déduplication & standardisation", n_c_raw, len(dim_client), "Doublon C0020 retiré, email C0005 imputé, sexe/ville normalisés (+ membre INCONNU).")
    step += 1

    # --- Fournisseurs ---
    dim_fournisseur = df_fourn_raw.dropna(how="all").copy()
    for col in ["id_fournisseur", "nom", "ville"]:
        dim_fournisseur[col] = dim_fournisseur[col].astype(str).str.strip()
    dim_fournisseur["ville"] = dim_fournisseur["ville"].str.title()
    valid_fourn_set = set(dim_fournisseur["id_fournisseur"])
    log_step(step, "Fournisseurs.xml", "Extraction XML & contrôle", len(df_fourn_raw), len(dim_fournisseur), "15 fournisseurs uniques et valides.")
    step += 1

    # --- Commerciaux (Excel sheet 3) ---
    com = df_com_raw.dropna(how="all").copy()
    dup_com = int(com.duplicated(subset=["id_commercial"], keep="first").sum())
    com = com.drop_duplicates(subset=["id_commercial"], keep="first").copy()
    log_anomaly(
        "Objectifs_Commerciaux.xlsx (Commerciaux)",
        "id_commercial (doublon)",
        "COM02 présent 2 fois (13 lignes)",
        "COM02 unique (12 lignes)",
        "Suppression du doublon exact sur id_commercial.",
        count=dup_com,
        severity="Moyenne",
    )
    quarantine_commerciaux = com[~com["id_magasin"].isin(valid_mag_set)].copy()
    quarantine_commerciaux["motif_rejet"] = "id_magasin inexistant dans Magasins"
    dim_commercial = com[com["id_magasin"].isin(valid_mag_set)].reset_index(drop=True)
    for _, r in quarantine_commerciaux.iterrows():
        log_anomaly(
            "Objectifs_Commerciaux.xlsx (Commerciaux)",
            "id_magasin (référence orpheline)",
            f"{r['id_commercial']} → {r['id_magasin']}",
            "Isolé en quarantine_commerciaux",
            "Magasin M99 inexistant dans le référentiel Magasins.csv ; mis en quarantaine.",
            count=1,
            severity="Moyenne",
        )
    log_step(step, "Objectifs_Commerciaux.xlsx (Commerciaux)", "Déduplication & FK magasin", len(df_com_raw), len(dim_commercial), "COM02 dédoublonné, COM04 (M99) mis en quarantaine.")
    step += 1

    # ============================================================
    # 3. CLEAN COMMANDES & DETAILS_COMMANDES -> FACT_VENTES
    # ============================================================
    cmd = df_cmd_raw.dropna(how="all").copy()
    for col in ["id_commande", "id_client", "id_magasin", "date_commande", "statut"]:
        cmd[col] = cmd[col].astype(str).str.strip()
    bad_st = cmd[~cmd["statut"].isin(["Payée", "En attente", "Annulée"])]
    log_anomaly(
        "MySQL Commandes",
        "statut (casse / accent)",
        f"{bad_st['id_commande'].tolist()} : '{bad_st['statut'].iloc[0]}'",
        "'Annulée'",
        "Normalisation des libellés de statut ('annulee' → 'Annulée').",
        count=len(bad_st),
        severity="Moyenne",
    )
    cmd["statut"] = cmd["statut"].replace({"annulee": "Annulée", "payee": "Payée", "en attente": "En attente"})
    cmd["date_commande"] = pd.to_datetime(cmd["date_commande"], format="%Y-%m-%d")
    cmd["mois"] = cmd["date_commande"].dt.strftime("%Y-%m")
    cmd["client_orphelin"] = ~cmd["id_client"].isin(valid_client_set)

    # Quarantine orphan-client orders per section 2.3 (keep audit table + flag for transparency)
    quarantine_cmd_orphelines = cmd[cmd["client_orphelin"]].copy()
    quarantine_cmd_orphelines["motif_rejet"] = "id_client inexistant dans Clients (C9999)"
    for _, r in quarantine_cmd_orphelines.iterrows():
        log_anomaly(
            "MySQL Commandes",
            "id_client (référence orpheline)",
            f"{r['id_commande']} → {r['id_client']} ({r['statut']}, {r['id_magasin']}, {r['date_commande'].strftime('%Y-%m-%d')})",
            "Isolé dans quarantine_commandes_orphelines + rattaché à id_client='INCONNU'",
            "Rapprochement Left Join Commandes↔Clients (Partie 2.3). CMD0020 isolée pour audit qualité ; son montant est conservé dans l'analyse commerciale avec client='INCONNU' car la commande est Payée avec magasin/date/produits valides (impact documenté).",
            count=1,
            severity="Élevée",
        )
    # Note April 2026 order outside Q1 targets
    apr_cmds = cmd[cmd["mois"] > "2026-03"]
    if len(apr_cmds) > 0:
        log_anomaly(
            "MySQL Commandes",
            "date_commande (hors période cible T1)",
            f"{apr_cmds['id_commande'].tolist()} : {apr_cmds['date_commande'].dt.strftime('%Y-%m-%d').tolist()} ({apr_cmds['id_magasin'].tolist()})",
            "Conservée dans fact_ventes ; exclue du calcul Taux de réalisation T1",
            "Commande valide de avril 2026 mais absente d'Objectifs_Mensuels (T1 2026). Conservée pour le CA global, exclue de la comparaison ventes/objectifs T1.",
            count=len(apr_cmds),
            severity="Moyenne",
        )

    cmd["id_client_dim"] = cmd["id_client"].where(~cmd["client_orphelin"], "INCONNU")
    cmd_clean = cmd.copy()
    cmd_clean["id_client"] = cmd_clean["id_client_dim"]
    cmd_clean = cmd_clean.drop(columns=["id_client_dim"])
    valid_cmd_set = set(cmd_clean["id_commande"])
    cmd_status_map = dict(zip(cmd_clean["id_commande"], cmd_clean["statut"]))
    cmd_date_map = dict(zip(cmd_clean["id_commande"], cmd_clean["date_commande"]))
    log_step(step, "MySQL Commandes", "Standardisation statut & contrôle FK", len(df_cmd_raw), len(cmd_clean), "CMD0040 normalisée ('Annulée') ; CMD0020 (C9999) tracée en quarantaine & mappée 'INCONNU'.")
    step += 1

    # --- Details_Commandes ---
    det = df_det_raw.dropna(how="all").copy()
    det["id_ligne"] = det["id_ligne"].astype(str).str.strip()
    det["id_commande"] = det["id_commande"].astype(str).str.strip()
    det["id_produit"] = det["id_produit"].astype(str).str.strip()
    det["quantite"] = pd.to_numeric(det["quantite"])
    det["prix_unitaire"] = pd.to_numeric(det["prix_unitaire"])
    det["montant_ligne"] = pd.to_numeric(det["montant_ligne"])

    # Exact business duplicate (ignoring synthetic id_ligne L99999)
    dup_det_mask = det.duplicated(subset=["id_commande", "id_produit", "quantite", "prix_unitaire", "montant_ligne"], keep="first")
    dup_det_rows = det[dup_det_mask].copy()
    det = det[~dup_det_mask].copy()
    for _, r in dup_det_rows.iterrows():
        log_anomaly(
            "MySQL Details_Commandes",
            "Doublon fonctionnel (id_ligne synthétique)",
            f"{r['id_ligne']} ({r['id_commande']}, {r['id_produit']}, q={r['quantite']}, mt={r['montant_ligne']})",
            "Supprimé (doublon de L00031)",
            "Déduplication sur (id_commande, id_produit, quantite, prix_unitaire, montant_ligne).",
            count=1,
            severity="Critique",
        )

    # Orphan product -> quarantine
    quarantine_det = det[~det["id_produit"].isin(valid_prod_set) | ~det["id_commande"].isin(valid_cmd_set)].copy()
    quarantine_det["motif_rejet"] = "id_produit inexistant dans Produits.csv (P999)"
    for _, r in quarantine_det.iterrows():
        log_anomaly(
            "MySQL Details_Commandes",
            "id_produit (référence orpheline)",
            f"{r['id_ligne']} ({r['id_commande']}) → {r['id_produit']}",
            "Isolé dans quarantine_details_orphelins",
            "Produit P999 inexistant dans Produits.csv (et commande CMD0009 Annulée) ; exclu de fact_ventes.",
            count=1,
            severity="Élevée",
        )
    det = det[det["id_produit"].isin(valid_prod_set) & det["id_commande"].isin(valid_cmd_set)].copy()

    # Negative quantity -> quarantine (also cancelled CMD0004)
    neg_det = det[det["quantite"] <= 0].copy()
    neg_det["motif_rejet"] = "quantite <= 0 et incohérence montant_ligne"
    for _, r in neg_det.iterrows():
        log_anomaly(
            "MySQL Details_Commandes",
            "quantite <= 0",
            f"{r['id_ligne']} ({r['id_commande']}, q={r['quantite']}, pu={r['prix_unitaire']}, mt={r['montant_ligne']})",
            "Isolé dans quarantine_details_orphelins",
            "Quantité négative incohérente avec montant_ligne positif (3×PU) sur commande CMD0004 Annulée ; exclue.",
            count=1,
            severity="Critique",
        )
    quarantine_det = pd.concat([quarantine_det, neg_det], ignore_index=True)
    det = det[det["quantite"] > 0].copy()

    # Zero unit price -> impute from montant_ligne / quantite
    zero_pu_mask = det["prix_unitaire"] <= 0
    for _, r in det[zero_pu_mask].iterrows():
        pu_fix = round(r["montant_ligne"] / r["quantite"], 2)
        log_anomaly(
            "MySQL Details_Commandes",
            "prix_unitaire = 0",
            f"{r['id_ligne']} ({r['id_commande']}, {r['id_produit']}): PU=0.0, q={r['quantite']}, mt={r['montant_ligne']}",
            f"PU recalculé = {pu_fix:.2f} DA",
            "Imputation PU = montant_ligne / quantite (cohérent avec le prix de référence P018 = 1 249,52 DA, écart +4%).",
            count=1,
            severity="Élevée",
        )
    det.loc[zero_pu_mask, "prix_unitaire"] = (det.loc[zero_pu_mask, "montant_ligne"] / det.loc[zero_pu_mask, "quantite"]).round(2)

    # Recompute montant_ligne where abs(q*pu - mt) > 0.05
    calc_mt = (det["quantite"] * det["prix_unitaire"]).round(2)
    mismatch_mask = (det["montant_ligne"] - calc_mt).abs() > 0.05
    for _, r in det[mismatch_mask].iterrows():
        new_mt = round(r["quantite"] * r["prix_unitaire"], 2)
        log_anomaly(
            "MySQL Details_Commandes",
            "montant_ligne ≠ quantite × prix_unitaire",
            f"{r['id_ligne']} ({r['id_commande']}, {r['id_produit']}): {r['montant_ligne']:.2f} DA",
            f"{new_mt:.2f} DA (écart {r['montant_ligne']-new_mt:+.2f} DA)",
            "Recalcul déterministe : montant_brut = quantite × prix_unitaire.",
            count=1,
            severity="Moyenne",
        )
    det["montant_brut"] = calc_mt

    # Join Commandes & Remises to build fact_ventes
    fv = det.merge(
        cmd_clean[["id_commande", "id_client", "id_magasin", "date_commande", "mois", "statut", "client_orphelin"]],
        on="id_commande",
        how="inner",
    )
    fv["categorie"] = fv["id_produit"].map(prod_cat_map)
    fv["taux_remise_applique"] = fv["categorie"].map(remise_map).fillna(0.0)
    fv["montant_remise"] = (fv["montant_brut"] * fv["taux_remise_applique"]).round(2)
    fv["montant_net"] = (fv["montant_brut"] - fv["montant_remise"]).round(2)
    fv["est_payee"] = fv["statut"] == "Payée"
    fv["est_annulee"] = fv["statut"] == "Annulée"
    fv["est_valide_non_annulee"] = ~fv["est_annulee"]
    fv["date_key"] = fv["date_commande"].dt.strftime("%Y%m%d").astype(int)

    fact_ventes = fv[
        [
            "id_ligne",
            "id_commande",
            "date_key",
            "date_commande",
            "mois",
            "id_client",
            "id_produit",
            "id_magasin",
            "quantite",
            "prix_unitaire",
            "montant_brut",
            "taux_remise_applique",
            "montant_remise",
            "montant_net",
            "statut",
            "est_payee",
            "est_annulee",
            "est_valide_non_annulee",
            "client_orphelin",
        ]
    ].copy()

    log_step(
        step,
        "MySQL Details_Commandes → fact_ventes",
        "Dédup + FK + recalc brut/net + jointure Commandes/Remises",
        len(df_det_raw),
        len(fact_ventes),
        "L99999 supprimée, L00019 (P999) & L00006 (q=-2) en quarantaine, L00013 PU imputé, L00026 recalculée. Statut Payée/En attente/Annulée conservé avec flags explicites.",
    )
    step += 1

    # ============================================================
    # 4. CLEAN OBJECTIFS MENSUELS -> FACT_OBJECTIFS
    # ============================================================
    obj = df_obj_raw.dropna(how="all").copy()
    obj["mois"] = obj["mois"].astype(str).str.strip()
    obj["id_magasin"] = obj["id_magasin"].astype(str).str.strip()
    obj["objectif_da"] = pd.to_numeric(obj["objectif_DA"], errors="coerce")

    dup_obj_mask = obj.duplicated(subset=["mois", "id_magasin"], keep="first")
    for _, r in obj[dup_obj_mask].iterrows():
        log_anomaly(
            "Objectifs_Commerciaux.xlsx (Objectifs_Mensuels)",
            "Doublon (mois, id_magasin)",
            f"({r['mois']}, {r['id_magasin']}, {r['objectif_da']:.2f})",
            "Doublon supprimé",
            "Suppression du doublon exact sur la clé composite (mois, id_magasin).",
            count=1,
            severity="Élevée",
        )
    obj = obj[~dup_obj_mask].copy()

    q_obj_bad_mag = obj[~obj["id_magasin"].isin(valid_mag_set)].copy()
    q_obj_bad_mag["motif_rejet"] = "id_magasin invalide (M-04 absent de Magasins ; M06 absent en 2026-01)"
    for _, r in q_obj_bad_mag.iterrows():
        log_anomaly(
            "Objectifs_Commerciaux.xlsx (Objectifs_Mensuels)",
            "id_magasin invalide",
            f"({r['mois']}, '{r['id_magasin']}', {r['objectif_da']:.2f})",
            "Isolé dans quarantine_objectifs_invalides",
            "Code magasin 'M-04' invalide (M06 manquant sur 2026-01). Mis en quarantaine sans supposition non vérifiée.",
            count=1,
            severity="Élevée",
        )

    q_obj_null = obj[obj["id_magasin"].isin(valid_mag_set) & obj["objectif_da"].isna()].copy()
    q_obj_null["motif_rejet"] = "objectif_DA manquant (NULL)"
    for _, r in q_obj_null.iterrows():
        log_anomaly(
            "Objectifs_Commerciaux.xlsx (Objectifs_Mensuels)",
            "objectif_DA manquant (NULL)",
            f"({r['mois']}, {r['id_magasin']}, NULL)",
            "Isolé dans quarantine_objectifs_invalides",
            "Objectif absent ; non imputé afin de ne pas fausser le taux de réalisation.",
            count=1,
            severity="Moyenne",
        )
    quarantine_objectifs = pd.concat([q_obj_bad_mag, q_obj_null], ignore_index=True)[
        ["mois", "id_magasin", "objectif_da", "motif_rejet"]
    ]
    fact_objectifs = obj[obj["id_magasin"].isin(valid_mag_set) & obj["objectif_da"].notna()].copy()
    fact_objectifs["date_mois"] = pd.to_datetime(fact_objectifs["mois"] + "-01")
    fact_objectifs["date_key"] = fact_objectifs["date_mois"].dt.strftime("%Y%m%d").astype(int)
    fact_objectifs = fact_objectifs[["date_key", "mois", "date_mois", "id_magasin", "objectif_da"]].sort_values(["mois", "id_magasin"]).reset_index(drop=True)
    log_step(step, "Objectifs_Commerciaux.xlsx (Objectifs_Mensuels)", "Dédup + contrôle FK magasin + NULL", len(df_obj_raw), len(fact_objectifs), "Doublon (2026-01, M01) retiré ; M-04 & M03 NULL mis en quarantaine (22 objectifs valides / 24 attendus).")
    step += 1

    # ============================================================
    # 5. CLEAN MOUVEMENTS_STOCK -> FACT_MOUVEMENTS_STOCK
    # ============================================================
    stk = df_stk_raw.dropna(how="all").copy()
    for col in ["id_mouvement", "id_produit", "id_magasin", "date_mouvement", "type_mouvement"]:
        stk[col] = stk[col].astype(str).str.strip()
    stk["quantite"] = pd.to_numeric(stk["quantite"], errors="coerce")
    stk["stock_declare_apres"] = pd.to_numeric(stk["stock_declare_apres"], errors="coerce")

    dup_stk = stk.duplicated(subset=["id_mouvement"], keep="first")
    for _, r in stk[dup_stk].iterrows():
        log_anomaly(
            "Mouvements_Stock.csv",
            "id_mouvement (doublon exact)",
            f"{r['id_mouvement']} ({r['id_produit']}, {r['id_magasin']}, q={r['quantite']})",
            "Doublon supprimé",
            "Suppression du doublon exact sur id_mouvement.",
            count=1,
            severity="Élevée",
        )
    stk = stk[~dup_stk].copy()

    bad_type = stk[~df_stk_raw.loc[stk.index, "type_mouvement"].isin(["ENTREE", "SORTIE"])]
    for _, r in bad_type.iterrows():
        raw_t = df_stk_raw.loc[r.name, "type_mouvement"]
        log_anomaly(
            "Mouvements_Stock.csv",
            "type_mouvement (casse / espaces)",
            f"{r['id_mouvement']} : {repr(raw_t)}",
            "'SORTIE'",
            "Trim + Uppercase ('sortie ' → 'SORTIE').",
            count=1,
            severity="Faible",
        )
    stk["type_mouvement"] = stk["type_mouvement"].str.upper()

    q_stk_list = []
    # Orphan product
    m_orp = ~stk["id_produit"].isin(valid_prod_set)
    for _, r in stk[m_orp].iterrows():
        log_anomaly("Mouvements_Stock.csv", "id_produit (orphelin)", f"{r['id_mouvement']} → {r['id_produit']}", "quarantine_stock", "Produit P999 inexistant ; isolé.", 1, "Élevée")
        rr = r.copy(); rr["motif_rejet"] = "id_produit inexistant (P999)"; q_stk_list.append(rr)
    # Invalid date
    m_date = ~stk["date_mouvement"].apply(is_valid_date)
    for _, r in stk[m_date].iterrows():
        log_anomaly("Mouvements_Stock.csv", "date_mouvement (date impossible)", f"{r['id_mouvement']} : '{r['date_mouvement']}'", "quarantine_stock", "Date calendaire impossible (31 février) ; isolée.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "Date calendaire impossible"; q_stk_list.append(rr)
    # Negative qty
    m_neg = stk["quantite"] <= 0
    for _, r in stk[m_neg].iterrows():
        log_anomaly("Mouvements_Stock.csv", "quantite <= 0", f"{r['id_mouvement']} : q={r['quantite']}", "quarantine_stock", "Quantité négative sur SORTIE ; isolée.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "quantite <= 0"; q_stk_list.append(rr)

    quarantine_stock = pd.DataFrame(q_stk_list) if q_stk_list else pd.DataFrame()
    bad_idx = m_orp | m_date | m_neg
    fact_stock = stk[~bad_idx].copy()
    fact_stock["date_mouvement"] = pd.to_datetime(fact_stock["date_mouvement"], format="%Y-%m-%d")
    fact_stock["date_key"] = fact_stock["date_mouvement"].dt.strftime("%Y%m%d").astype(int)
    fact_stock["quantite_signee"] = fact_stock.apply(lambda r: r["quantite"] if r["type_mouvement"] == "ENTREE" else -r["quantite"], axis=1)
    fact_stock = fact_stock.reset_index(drop=True)
    log_step(step, "Mouvements_Stock.csv", "Dédup + trim + dates + FK + signe", len(df_stk_raw), len(fact_stock), "STK0026 dédoublonné, STK0016 normalisé, STK0009 (P999), STK0021 (31/02/2026) et STK0003 (q=-5) mis en quarantaine.")
    step += 1

    # ============================================================
    # 6. CLEAN PAIEMENTS -> FACT_PAIEMENTS
    # ============================================================
    pay = df_pay_raw.dropna(how="all").copy()
    pay["id_paiement"] = pay["id_paiement"].astype(str).str.strip()
    pay["id_commande"] = pay["id_commande"].astype(str).str.strip()
    pay["mode"] = pay["mode"].astype(str).str.strip()
    pay["statut_raw"] = pay["statut"]
    pay["statut"] = pay["statut"].astype(str).str.strip().str.upper()
    pay["montant"] = pd.to_numeric(pay["montant"], errors="coerce")
    pay["date_paiement_dt"] = pd.to_datetime(pay["date_paiement"], format="%Y-%m-%d", errors="coerce")

    ws_pay = pay[pay["statut_raw"] != pay["statut"]]
    for _, r in ws_pay.iterrows():
        log_anomaly("Paiements.json", "statut (casse / espaces)", f"{r['id_paiement']} : {repr(r['statut_raw'])}", f"'{r['statut']}'", "Trim + Uppercase ('success ' → 'SUCCESS').", 1, "Faible")

    q_pay_list = []
    # Duplicate synthetic payment PAY_DUP
    dup_pay = pay.duplicated(subset=["id_commande", "date_paiement", "montant", "mode", "statut"], keep="first")
    for _, r in pay[dup_pay].iterrows():
        log_anomaly("Paiements.json", "Doublon fonctionnel", f"{r['id_paiement']} ({r['id_commande']}, {r['montant']})", "Supprimé (doublon de PAY0011)", "Déduplication sur (id_commande, date, montant, mode, statut).", 1, "Élevée")
        rr = r.copy(); rr["motif_rejet"] = "Doublon fonctionnel de PAY0011"; q_pay_list.append(rr)
    # Extra anomalous payment PAY_EXTRA (999,999 DA on cancelled CMD0001)
    m_extra = pay["id_paiement"] == "PAY_EXTRA"
    for _, r in pay[m_extra].iterrows():
        log_anomaly("Paiements.json", "Paiement double / montant aberrant", f"{r['id_paiement']} ({r['id_commande']} Annulée, {r['montant']:,.0f} DA, SUCCESS)", "quarantine_paiements", "Second paiement aberrant (999 999 DA) sur commande Annulée ; isolé.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "Double paiement aberrant (999 999 DA)"; q_pay_list.append(rr)
    # Orphan order
    m_orp_p = ~pay["id_commande"].isin(valid_cmd_set)
    for _, r in pay[m_orp_p].iterrows():
        log_anomaly("Paiements.json", "id_commande (orphelin)", f"{r['id_paiement']} → {r['id_commande']}", "quarantine_paiements", "Commande CMD9999 inexistante dans Commandes ; isolée.", 1, "Élevée")
        rr = r.copy(); rr["motif_rejet"] = "id_commande inexistant (CMD9999)"; q_pay_list.append(rr)
    # Negative amount
    m_neg_p = pay["montant"] <= 0
    for _, r in pay[m_neg_p].iterrows():
        log_anomaly("Paiements.json", "montant <= 0", f"{r['id_paiement']} ({r['id_commande']}) : {r['montant']}", "quarantine_paiements", "Montant négatif (-1 500 DA) ; isolé.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "montant <= 0"; q_pay_list.append(rr)
    # Date before order date
    pay["date_commande"] = pay["id_commande"].map(cmd_date_map)
    m_early = pay["date_commande"].notna() & pay["date_paiement_dt"].notna() & (pay["date_paiement_dt"] < pay["date_commande"])
    for _, r in pay[m_early].iterrows():
        log_anomaly("Paiements.json", "date_paiement < date_commande", f"{r['id_paiement']} ({r['id_commande']}): {r['date_paiement']} < {r['date_commande'].strftime('%Y-%m-%d')}", "quarantine_paiements", "Incohérence chronologique (paiement antérieur à la commande de 65 jours) ; isolé.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "date_paiement < date_commande"; q_pay_list.append(rr)

    quarantine_paiements = pd.DataFrame(q_pay_list).drop(columns=["statut_raw"], errors="ignore")
    bad_pay = dup_pay | m_extra | m_orp_p | m_neg_p | m_early
    fact_paiements = pay[~bad_pay].copy()
    fact_paiements["date_paiement"] = fact_paiements["date_paiement_dt"]
    fact_paiements["date_key"] = fact_paiements["date_paiement"].dt.strftime("%Y%m%d").astype(int)
    fact_paiements["statut_commande"] = fact_paiements["id_commande"].map(cmd_status_map)
    fact_paiements["incoherence_statut"] = (
        ((fact_paiements["statut_commande"] == "Annulée") & (fact_paiements["statut"] == "SUCCESS"))
        | ((fact_paiements["statut_commande"] == "Payée") & (fact_paiements["statut"] == "FAILED"))
    )
    n_incoh = int(fact_paiements["incoherence_statut"].sum())
    log_anomaly(
        "Paiements.json ↔ Commandes",
        "Incohérence statut paiement / commande",
        f"{n_incoh} paiements (Annulée+SUCCESS ou Payée+FAILED)",
        "Drapeau incoherence_statut = True (conservés pour audit financier)",
        "Signalement des discordances métier inter-services (financier vs commercial) sans suppression arbitraire.",
        count=n_incoh,
        severity="Élevée",
    )
    # Also flag partial payment gap
    cmd_brut = fact_ventes.groupby("id_commande")["montant_brut"].sum().to_dict()
    fact_paiements["montant_commande_brut"] = fact_paiements["id_commande"].map(cmd_brut)
    fact_paiements["ecart_paiement_da"] = (fact_paiements["montant"] - fact_paiements["montant_commande_brut"]).round(2)
    fact_paiements = fact_paiements[["id_paiement", "id_commande", "date_key", "date_paiement", "montant", "montant_commande_brut", "ecart_paiement_da", "mode", "statut", "statut_commande", "incoherence_statut"]].reset_index(drop=True)
    log_step(step, "Paiements.json", "Dédup + trim + dates + FK + réconciliation", len(df_pay_raw), len(fact_paiements), f"5 paiements rejetés/quarantaine (PAY_DUP, PAY_EXTRA, PAY0008, PAY0006, PAY0003), {n_incoh} incohérences statut signalées.")
    step += 1

    # ============================================================
    # 7. CLEAN INTERACTIONS_WEB -> FACT_INTERACTIONS_WEB
    # ============================================================
    iw = df_web_raw.dropna(how="all").copy()
    iw["event_id"] = iw["event_id"].astype(str).str.strip()
    iw["client_id"] = iw["client_id"].astype(str).str.strip()
    iw["product_id"] = iw["product_id"].astype(str).str.strip()
    iw["event_type_raw"] = iw["event_type"]
    iw["event_type"] = iw["event_type"].astype(str).str.strip().str.lower().str.replace(" ", "_", regex=False)
    bad_et = iw[iw["event_type_raw"] != iw["event_type"]]
    for _, r in bad_et.iterrows():
        log_anomaly("Interactions_Web.json", "event_type (casse / espaces)", f"{r['event_id']} : '{r['event_type_raw']}'", f"'{r['event_type']}'", "Normalisation en snake_case minuscule.", 1, "Faible")

    n_null_camp = int(iw["campaign"].isna().sum())
    iw["campaign"] = iw["campaign"].fillna("Non attribuée").astype(str).str.strip()
    log_anomaly("Interactions_Web.json", "campaign (NULL)", f"{n_null_camp} événements avec campaign = null", "'Non attribuée'", "Imputation par catégorie explicite pour conserver les événements dans le funnel web.", count=n_null_camp, severity="Faible")

    iw["event_dt"] = pd.to_datetime(iw["event_time"], format="%Y-%m-%dT%H:%M:%S", errors="coerce")
    q_web_list = []
    m_bad_time = iw["event_dt"].isna()
    for _, r in iw[m_bad_time].iterrows():
        log_anomaly("Interactions_Web.json", "event_time invalide", f"{r['event_id']} : '{r['event_time']}'", "quarantine_web", "Horodatage non parsable ('date_inconnue') ; isolé.", 1, "Moyenne")
        rr = r.copy(); rr["motif_rejet"] = "event_time non parsable"; q_web_list.append(rr)
    m_orp_cli_w = ~iw["client_id"].isin(valid_client_set)
    for _, r in iw[m_orp_cli_w].iterrows():
        log_anomaly("Interactions_Web.json", "client_id (orphelin)", f"{r['event_id']} → {r['client_id']}", "quarantine_web", "Client C9999 inexistant dans Clients ; isolé.", 1, "Moyenne")
        rr = r.copy(); rr["motif_rejet"] = "client_id inexistant (C9999)"; q_web_list.append(rr)

    quarantine_web = pd.DataFrame(q_web_list).drop(columns=["event_type_raw"], errors="ignore")
    fact_web = iw[~(m_bad_time | m_orp_cli_w)].copy()
    fact_web["date_key"] = fact_web["event_dt"].dt.strftime("%Y%m%d").astype(int)
    fact_web = fact_web.rename(columns={"client_id": "id_client", "product_id": "id_produit"})[
        ["event_id", "id_client", "id_produit", "date_key", "event_dt", "event_type", "campaign"]
    ].reset_index(drop=True)
    log_step(step, "Interactions_Web.json", "Normalisation + NULL campaign + dates + FK", len(df_web_raw), len(fact_web), "EV00013 normalisé, 99 campaigns imputées, EV00009 & EV00004 mis en quarantaine.")
    step += 1

    # ============================================================
    # 8. CLEAN LIVRAISONS.XML -> FACT_LIVRAISONS
    # ============================================================
    liv = df_liv_raw.dropna(how="all").copy()
    for col in ["id_livraison", "id_fournisseur", "date_livraison", "id_produit"]:
        liv[col] = liv[col].astype(str).str.strip()
    liv["quantite"] = pd.to_numeric(liv["quantite"], errors="coerce")
    liv["delai_jours"] = pd.to_numeric(liv["delai_jours"], errors="coerce")
    q_liv_list = []
    m_orp_p_l = ~liv["id_produit"].isin(valid_prod_set)
    for _, r in liv[m_orp_p_l].iterrows():
        log_anomaly("Livraisons.xml", "produit (orphelin)", f"{r['id_livraison']} → {r['id_produit']}", "quarantine_livraisons", "Produit P999 inexistant dans Produits.csv ; isolé.", 1, "Élevée")
        rr = r.copy(); rr["motif_rejet"] = "id_produit inexistant (P999)"; q_liv_list.append(rr)
    m_neg_l = liv["quantite"] <= 0
    for _, r in liv[m_neg_l].iterrows():
        log_anomaly("Livraisons.xml", "quantite <= 0", f"{r['id_livraison']} : q={r['quantite']}", "quarantine_livraisons", "Quantité livrée négative (-35) ; isolée.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "quantite <= 0"; q_liv_list.append(rr)
    quarantine_livraisons = pd.DataFrame(q_liv_list)
    fact_livraisons = liv[~(m_orp_p_l | m_neg_l)].copy()
    fact_livraisons["date_livraison"] = pd.to_datetime(fact_livraisons["date_livraison"], format="%Y-%m-%d")
    fact_livraisons["date_key"] = fact_livraisons["date_livraison"].dt.strftime("%Y%m%d").astype(int)
    fact_livraisons = fact_livraisons.reset_index(drop=True)
    log_step(step, "Livraisons.xml", "Parsing XML + FK + contrôle quantités", len(df_liv_raw), len(fact_livraisons), "LIV009_04 (P999) et LIV002_07 (q=-35) mis en quarantaine.")
    step += 1

    # ============================================================
    # 9. CLEAN LOGS_TRANSACTIONS.TXT -> FACT_LOGS_TRANSACTIONS
    # ============================================================
    lg = df_log_raw.copy()
    lg["statut"] = lg["statut_raw"].astype(str).str.strip().str.upper()
    dup_lg = lg.duplicated(subset=["raw_line"], keep="first")
    for _, r in lg[dup_lg].iterrows():
        log_anomaly("Logs_Transactions.txt", "Ligne dupliquée", f"Ligne {r['line_no']}: {r['raw_line']}", "Supprimée", "Déduplication exacte des logs.", 1, "Moyenne")
    lg = lg[~dup_lg].copy()

    ws_lg = lg[lg["statut_raw"] != lg["statut"]]
    for _, r in ws_lg.iterrows():
        log_anomaly("Logs_Transactions.txt", "statut (casse / espaces)", f"Ligne {r['line_no']}: {repr(r['statut_raw'])}", f"'{r['statut']}'", "Trim + Uppercase ('success ' → 'SUCCESS').", 1, "Faible")

    lg["event_dt"] = pd.to_datetime(lg["event_time_raw"], format="%Y-%m-%d %H:%M:%S", errors="coerce")
    q_lg_list = []
    m_dt_lg = lg["event_dt"].isna()
    for _, r in lg[m_dt_lg].iterrows():
        log_anomaly("Logs_Transactions.txt", "date_heure impossible", f"Ligne {r['line_no']}: {r['event_time_raw']} ({r['id_commande']})", "quarantine_logs", "Date impossible (2026-02-31) ; isolée.", 1, "Critique")
        rr = r.copy(); rr["motif_rejet"] = "Date impossible (2026-02-31)"; q_lg_list.append(rr)
    m_orp_lg = ~lg["id_commande"].isin(valid_cmd_set)
    for _, r in lg[m_orp_lg].iterrows():
        log_anomaly("Logs_Transactions.txt", "id_commande (orphelin)", f"Ligne {r['line_no']}: {r['id_commande']}", "quarantine_logs", "Commande CMD9999 inexistante dans Commandes ; isolée.", 1, "Élevée")
        rr = r.copy(); rr["motif_rejet"] = "id_commande inexistant (CMD9999)"; q_lg_list.append(rr)
    quarantine_logs = pd.DataFrame(q_lg_list)
    fact_logs = lg[~(m_dt_lg | m_orp_lg)].copy()
    fact_logs["date_key"] = fact_logs["event_dt"].dt.strftime("%Y%m%d").astype(int)
    fact_logs = fact_logs[["line_no", "date_key", "event_dt", "id_commande", "action", "statut"]].reset_index(drop=True)
    log_step(step, "Logs_Transactions.txt", "Parsing pipe + dédup + dates + FK", len(df_log_raw), len(fact_logs), "1 doublon exact supprimé, 1 statut normalisé, 2 lignes rejetées (date 2026-02-31, CMD9999).")
    step += 1

    # ============================================================
    # 10. BUILD DIM_DATE (Conformed Dimension: 2026-01-01 .. 2026-04-30)
    # ============================================================
    mois_fr = {1: "Janvier", 2: "Février", 3: "Mars", 4: "Avril"}
    jour_fr = {0: "Lundi", 1: "Mardi", 2: "Mercredi", 3: "Jeudi", 4: "Vendredi", 5: "Samedi", 6: "Dimanche"}
    dates = pd.date_range("2026-01-01", "2026-04-30", freq="D")
    dim_date = pd.DataFrame(
        {
            "date_key": dates.strftime("%Y%m%d").astype(int),
            "date_complete": dates,
            "annee": dates.year,
            "trimestre_num": dates.quarter,
            "trimestre": "T" + dates.quarter.astype(str) + " " + dates.year.astype(str),
            "mois_num": dates.month,
            "mois": dates.strftime("%Y-%m"),
            "nom_mois": [mois_fr[m] for m in dates.month],
            "semaine": dates.isocalendar().week.astype(int),
            "jour": dates.day,
            "jour_semaine": [jour_fr[d] for d in dates.weekday],
            "est_debut_mois": dates.day == 1,
            "est_t1_cible": dates.month <= 3,
        }
    )

    # ============================================================
    # 11. BUILD INVENTORY & RECONCILIATION TABLES
    # ============================================================
    inventaire = pd.DataFrame(
        [
            {"Source": "MySQL Clients", "Format": "SQL (MySQL)", "Nb lignes initial": len(df_clients_raw), "Champs contrôlés": "id_client, email, sexe, ville", "Remarque (les anomalies)": "1 doublon (C0020), 1 email NULL (C0005), sexe non standard ('femme'), ville ' ALGER ' (espaces/casse)."},
            {"Source": "MySQL Commandes", "Format": "SQL (MySQL)", "Nb lignes initial": len(df_cmd_raw), "Champs contrôlés": "id_commande, id_client, id_magasin, date_commande, statut", "Remarque (les anomalies)": "1 id_client orphelin (CMD0020→C9999), 1 statut 'annulee' (CMD0040), 1 date hors T1 (CMD0030 : 2026-04-15)."},
            {"Source": "MySQL Details_Commandes", "Format": "SQL (MySQL)", "Nb lignes initial": len(df_det_raw), "Champs contrôlés": "id_ligne, id_commande, id_produit, quantite, prix_unitaire, montant_ligne", "Remarque (les anomalies)": "1 doublon fonctionnel (L99999=L00031), 1 produit orphelin (L00019→P999), 1 q négative (L00006 q=-2), 1 PU=0 (L00013), 1 écart calcul montant (L00026 +500 DA)."},
            {"Source": "Produits", "Format": "CSV (UTF-8 BOM)", "Nb lignes initial": len(df_prod_raw), "Champs contrôlés": "id_produit, categorie, prix_vente_reference, prix_achat_reference", "Remarque (les anomalies)": "UTF-8 BOM. 24 produits avec prix_vente < prix_achat (marge négative à vérifier)."},
            {"Source": "Magasins", "Format": "CSV (UTF-8 BOM)", "Nb lignes initial": len(df_mag_raw), "Champs contrôlés": "id_magasin, nom_magasin, region", "Remarque (les anomalies)": "UTF-8 BOM. Aucune anomalie structurelle ou métier (8 magasins, 3 régions)."},
            {"Source": "Mouvements_Stock", "Format": "CSV (UTF-8 BOM)", "Nb lignes initial": len(df_stk_raw), "Champs contrôlés": "id_mouvement, id_produit, id_magasin, date_mouvement, type_mouvement, quantite", "Remarque (les anomalies)": "UTF-8 BOM. 1 doublon (STK0026), 1 produit orphelin (STK0009→P999), 1 type 'sortie ' (STK0016), 1 date impossible (STK0021: 31/02/2026), 1 q=-5 (STK0003)."},
            {"Source": "Paiements", "Format": "JSON", "Nb lignes initial": len(df_pay_raw), "Champs contrôlés": "id_paiement, id_commande, date_paiement, montant, mode, statut", "Remarque (les anomalies)": f"1 doublon (PAY_DUP), 1 double paiement aberrant (PAY_EXTRA 999 999 DA), 1 CMD orpheline (PAY0008→CMD9999), 1 montant négatif (PAY0006), 1 date antérieure (PAY0003), 1 'success ' (PAY0010), {n_incoh} statuts discordants & paiements partiels."},
            {"Source": "Interactions_Web", "Format": "JSON", "Nb lignes initial": len(df_web_raw), "Champs contrôlés": "event_id, client_id, event_time, event_type, product_id, campaign", "Remarque (les anomalies)": "1 client orphelin (EV00004→C9999), 1 date invalide (EV00009: 'date_inconnue'), 1 casse 'ADD TO CART' (EV00013), 99 campagnes NULL."},
            {"Source": "Objectifs_Commerciaux", "Format": "Excel (.xlsx, 3 feuilles)", "Nb lignes initial": f"{len(df_obj_raw)} obj / {len(df_rem_raw)} rem / {len(df_com_raw)} com", "Champs contrôlés": "mois, id_magasin, objectif_DA, taux_remise, id_commercial", "Remarque (les anomalies)": "Objectifs : doublon (2026-01, M01), NULL (2026-01, M03), code invalide 'M-04' (M06 absent). Remises : Accessoires=120% (>100%). Commerciaux : doublon COM02, M99 orphelin (COM04)."},
            {"Source": "Fournisseurs", "Format": "XML", "Nb lignes initial": len(df_fourn_raw), "Champs contrôlés": "id, nom, ville", "Remarque (les anomalies)": "Aucune anomalie (15 fournisseurs uniques). Complété par Livraisons.xml (105 lignes : P999 sur LIV009_04, q=-35 sur LIV002_07)."},
            {"Source": "Logs_Transactions", "Format": "TXT (séparateur ' | ')", "Nb lignes initial": len(df_log_raw), "Champs contrôlés": "timestamp, id_commande, action, statut", "Remarque (les anomalies)": "1 ligne dupliquée (CMD0005), 1 statut 'success ', 1 date impossible (2026-02-31), 1 commande orpheline (CMD9999)."},
        ]
    )

    rapprochements = pd.DataFrame(
        [
            {"Source 1": "Commandes (MySQL)", "Source 2": "Clients (MySQL)", "Clé de rapprochement": "id_client", "Difficulté": "CMD0020 référence C9999 inexistant dans Clients.", "Solution": "Left Join → CMD0020 isolée dans quarantine_commandes_orphelines et rattachée à id_client='INCONNU' dans Dim_Client (impact CA documenté)."},
            {"Source 1": "Details_Commandes (MySQL)", "Source 2": "Produits (CSV)", "Clé de rapprochement": "id_produit", "Difficulté": "L00019 référence P999 inexistant dans Produits.csv.", "Solution": "Left Join → ligne isolée dans quarantine_details_orphelins (exclue de fact_ventes)."},
            {"Source 1": "Details_Commandes (MySQL)", "Source 2": "Remises (Excel)", "Clé de rapprochement": "categorie (via Produits)", "Difficulté": "Accessoires possède un taux de remise de 1,2 (120%) qui rendrait le CA net négatif.", "Solution": "Règle métier : neutralisation de tout taux hors [0, 1] à 0% avec indicateur remise_valide = False."},
            {"Source 1": "fact_ventes", "Source 2": "fact_objectifs (Excel)", "Clé de rapprochement": "mois + id_magasin (via dimensions partagées)", "Difficulté": "M-04 invalide et M03 NULL en 2026-01, M06 absent en 2026-01, et CMD0030 datée 2026-04-15 (hors T1).", "Solution": "Aucune jointure directe entre faits ; comparaison via Dim_Date (mois) et Dim_Magasin sur l'intersection des 22 paires (mois, magasin) dotées d'un objectif valide."},
            {"Source 1": "Paiements (JSON)", "Source 2": "Commandes (MySQL)", "Clé de rapprochement": "id_commande", "Difficulté": f"PAY0008→CMD9999, PAY0003 antérieur à CMD0003, PAY_EXTRA (999 999 DA), {n_incoh} discordances de statut et paiements partiels (50%–100%).", "Solution": "5 paiements invalides en quarantaine ; discordances statut marquées incoherence_statut = True et écarts de montant calculés (ecart_paiement_da)."},
            {"Source 1": "Mouvements_Stock (CSV)", "Source 2": "Produits & Magasins (CSV)", "Clé de rapprochement": "id_produit, id_magasin", "Difficulté": "STK0009 référence P999 inexistant.", "Solution": "Left Join → isolé dans quarantine_stock."},
            {"Source 1": "Livraisons (XML)", "Source 2": "Fournisseurs (XML) & Produits (CSV)", "Clé de rapprochement": "id_fournisseur, id_produit", "Difficulté": "LIV009_04 référence P999 inexistant.", "Solution": "Left Join → isolé dans quarantine_livraisons."},
            {"Source 1": "Interactions_Web (JSON)", "Source 2": "Clients (MySQL) & Produits (CSV)", "Clé de rapprochement": "client_id, product_id", "Difficulté": "EV00004 référence C9999 inexistant.", "Solution": "Left Join → isolé dans quarantine_web."},
            {"Source 1": "Logs_Transactions (TXT)", "Source 2": "Commandes (MySQL)", "Clé de rapprochement": "id_commande", "Difficulté": "1 ligne référence CMD9999 inexistant.", "Solution": "Left Join → isolée dans quarantine_logs."},
        ]
    )

    df_audit = pd.DataFrame(audit_rows)
    df_etl_log = pd.DataFrame(etl_log)

    # ============================================================
    # 12. SAVE TO DUCKDB CONSTELLATION WAREHOUSE & CSVs
    # ============================================================
    if os.path.exists(DB_PATH):
        os.remove(DB_PATH)
    con = duckdb.connect(DB_PATH)

    tables_to_save = {
        "dim_date": dim_date,
        "dim_produit": dim_produit,
        "dim_magasin": dim_magasin,
        "dim_client": dim_client_with_unknown,
        "dim_fournisseur": dim_fournisseur,
        "dim_commercial": dim_commercial,
        "fact_ventes": fact_ventes,
        "fact_objectifs": fact_objectifs,
        "fact_paiements": fact_paiements,
        "fact_mouvements_stock": fact_stock,
        "fact_livraisons": fact_livraisons,
        "fact_interactions_web": fact_web,
        "fact_logs_transactions": fact_logs,
        "quarantine_commandes_orphelines": quarantine_cmd_orphelines,
        "quarantine_details_orphelins": quarantine_det,
        "quarantine_objectifs_invalides": quarantine_objectifs,
        "quarantine_stock": quarantine_stock,
        "quarantine_paiements": quarantine_paiements,
        "quarantine_web": quarantine_web,
        "quarantine_livraisons": quarantine_livraisons,
        "quarantine_logs": quarantine_logs,
        "quarantine_commerciaux": quarantine_commerciaux,
        "etl_audit_anomalies": df_audit,
        "etl_journal_transformations": df_etl_log,
        "etl_inventaire_sources": inventaire,
        "etl_rapprochements": rapprochements,
    }

    for name, df in tables_to_save.items():
        if len(df) == 0:
            continue
        con.register("_tmp_df", df)
        con.execute(f"CREATE TABLE {name} AS SELECT * FROM _tmp_df")
        con.unregister("_tmp_df")
        if name.startswith(("dim_", "fact_")):
            df.to_csv(os.path.join(CLEAN_DIR, f"{name}.csv"), index=False, encoding="utf-8")

    # Export audit tables for reporting
    df_audit.to_csv(os.path.join(OUT_DIR, "audit_anomalies.csv"), index=False, encoding="utf-8")
    df_etl_log.to_csv(os.path.join(OUT_DIR, "etl_log.csv"), index=False, encoding="utf-8")
    inventaire.to_csv(os.path.join(OUT_DIR, "inventaire_sources.csv"), index=False, encoding="utf-8")
    rapprochements.to_csv(os.path.join(OUT_DIR, "rapprochements.csv"), index=False, encoding="utf-8")

    # Create analytical SQL views for convenience
    con.execute("""
        CREATE VIEW v_kpi_mensuel_magasin AS
        WITH v AS (
            SELECT
                d.mois,
                fv.id_magasin,
                SUM(CASE WHEN fv.est_payee THEN fv.montant_brut ELSE 0 END) AS ca_brut_paye,
                SUM(CASE WHEN fv.est_payee THEN fv.montant_net ELSE 0 END) AS ca_net_paye,
                SUM(CASE WHEN fv.est_payee THEN fv.quantite ELSE 0 END) AS qt_vendue_paye,
                COUNT(DISTINCT CASE WHEN fv.est_payee THEN fv.id_commande END) AS nb_cmd_payees,
                SUM(CASE WHEN fv.est_valide_non_annulee THEN fv.montant_net ELSE 0 END) AS ca_net_non_annule
            FROM fact_ventes fv
            JOIN dim_date d ON fv.date_key = d.date_key
            GROUP BY d.mois, fv.id_magasin
        ),
        o AS (
            SELECT mois, id_magasin, SUM(objectif_da) AS objectif_da
            FROM fact_objectifs
            GROUP BY mois, id_magasin
        )
        SELECT
            COALESCE(v.mois, o.mois) AS mois,
            COALESCE(v.id_magasin, o.id_magasin) AS id_magasin,
            m.nom_magasin,
            m.region,
            COALESCE(v.ca_brut_paye, 0) AS ca_brut_paye,
            COALESCE(v.ca_net_paye, 0) AS ca_net_paye,
            COALESCE(v.qt_vendue_paye, 0) AS qt_vendue_paye,
            COALESCE(v.nb_cmd_payees, 0) AS nb_cmd_payees,
            COALESCE(v.ca_net_non_annule, 0) AS ca_net_non_annule,
            o.objectif_da,
            CASE WHEN o.objectif_da > 0 THEN ROUND(100.0 * COALESCE(v.ca_net_paye, 0) / o.objectif_da, 2) END AS taux_realisation_pct
        FROM v
        FULL OUTER JOIN o ON v.mois = o.mois AND v.id_magasin = o.id_magasin
        JOIN dim_magasin m ON COALESCE(v.id_magasin, o.id_magasin) = m.id_magasin
        ORDER BY mois, id_magasin
    """)

    # Verify referential integrity
    print("=== ETL COMPLETE ===")
    for name, df in tables_to_save.items():
        if name.startswith(("dim_", "fact_", "quarantine_")):
            print(f"  {name:35s} : {len(df):4d} rows")
    print(f"\nAudit anomalies logged: {len(df_audit)} entries (total cases: {df_audit['Nb cas'].sum()})")
    print(f"DuckDB warehouse saved: {DB_PATH}")
    con.close()


if __name__ == "__main__":
    main()
