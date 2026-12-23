import csv
import json
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path

RAW_DIR = str(Path(__file__).resolve().parents[2] / "Mini Projet_M2-IA-BI" / "Sources de Données")


def parse_sql_inserts(sql_text):
    tables = {}
    for m in re.finditer(r"INSERT INTO (\w+)\s+VALUES\s*(.*?);", sql_text, re.S):
        tname = m.group(1)
        body = m.group(2).strip()
        rows = []
        # Parse tuple by tuple
        i = 0
        n = len(body)
        while i < n:
            if body[i] == "(":
                i += 1
                vals = []
                cur = []
                in_str = False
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
                            i += 1
                        elif ch == ",":
                            tok = "".join(cur).strip()
                            vals.append(None if tok.upper() == "NULL" else tok)
                            cur = []
                            i += 1
                        elif ch == ")":
                            tok = "".join(cur).strip()
                            vals.append(None if tok.upper() == "NULL" else tok)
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


def valid_date(s, fmt="%Y-%m-%d"):
    if s is None or s == "":
        return False
    try:
        datetime.strptime(s, fmt)
        return True
    except ValueError:
        return False


def main():
    with open(os.path.join(RAW_DIR, "Base_MySQL.sql"), encoding="utf-8") as f:
        sql_tables = parse_sql_inserts(f.read())

    clients = sql_tables["Clients"]
    commandes = sql_tables["Commandes"]
    details = sql_tables["Details_Commandes"]

    # Check BOMs across raw files
    print("=== ENCODING / BOM CHECK ===")
    for fn in sorted(os.listdir(RAW_DIR)):
        p = os.path.join(RAW_DIR, fn)
        with open(p, "rb") as bf:
            head = bf.read(4)
        if head.startswith(b"\xef\xbb\xbf"):
            print(f"BOM UTF-8: {fn}")

    # CSVs
    with open(os.path.join(RAW_DIR, "Produits.csv"), encoding="utf-8-sig") as f:
        produits = list(csv.DictReader(f))
    with open(os.path.join(RAW_DIR, "Magasins.csv"), encoding="utf-8-sig") as f:
        magasins = list(csv.DictReader(f))
    with open(os.path.join(RAW_DIR, "Mouvements_Stock.csv"), encoding="utf-8-sig") as f:
        mouvements = list(csv.DictReader(f))

    # JSONs
    with open(os.path.join(RAW_DIR, "Paiements.json"), encoding="utf-8-sig") as f:
        paiements = json.load(f)
    with open(os.path.join(RAW_DIR, "Interactions_Web.json"), encoding="utf-8-sig") as f:
        interactions = json.load(f)

    # XMLs
    f_root = ET.parse(os.path.join(RAW_DIR, "Fournisseurs.xml")).getroot()
    fournisseurs = [
        {
            "id": el.attrib.get("id"),
            "nom": el.findtext("nom"),
            "ville": el.findtext("ville"),
        }
        for el in f_root.findall("fournisseur")
    ]
    l_root = ET.parse(os.path.join(RAW_DIR, "Livraisons.xml")).getroot()
    livraisons = [
        {
            "id": el.attrib.get("id"),
            "id_fournisseur": el.attrib.get("id_fournisseur"),
            "date": el.attrib.get("date"),
            "produit": el.findtext("produit"),
            "quantite": el.findtext("quantite"),
            "delai_jours": el.findtext("delai_jours"),
        }
        for el in l_root.findall("livraison")
    ]

    # TXT
    with open(os.path.join(RAW_DIR, "Logs_Transactions.txt"), encoding="utf-8") as f:
        logs_raw = [line.rstrip("\r\n") for line in f]

    # Reference sets
    valid_clients_set = {r[0] for r in clients if r[0]}
    valid_cmd_set = {r[0] for r in commandes if r[0]}
    valid_prod_set = {r["id_produit"] for r in produits if r["id_produit"]}
    valid_mag_set = {r["id_magasin"] for r in magasins if r["id_magasin"]}
    valid_fourn_set = {r["id"] for r in fournisseurs if r["id"]}

    print("=== 1. CLIENTS ===")
    print("rows:", len(clients))
    c_ids = Counter(r[0] for r in clients)
    print("dup id_client:", {k: v for k, v in c_ids.items() if v > 1})
    print("exact dup rows:", len(clients) - len(set(clients)))
    print("null/empty emails:", [(r[0], r[2]) for r in clients if not r[2]])
    print("bad emails:", [(r[0], r[2]) for r in clients if r[2] and "@" not in r[2]])
    print("sexe dist:", Counter(r[3] for r in clients))
    print("ville dist:", Counter(r[4] for r in clients))
    print("null nom:", [r for r in clients if not r[1]])

    print("\n=== 2. COMMANDES ===")
    print("rows:", len(commandes))
    cmd_ids = Counter(r[0] for r in commandes)
    print("dup id_commande:", {k: v for k, v in cmd_ids.items() if v > 1})
    print("exact dup rows:", len(commandes) - len(set(commandes)))
    print("statut dist:", Counter(r[4] for r in commandes))
    print("bad dates:", [(r[0], r[3]) for r in commandes if not valid_date(r[3])])
    print("date range:", min(r[3] for r in commandes if valid_date(r[3])), max(r[3] for r in commandes if valid_date(r[3])))
    print("orphan id_client:", [(r[0], r[1]) for r in commandes if r[1] not in valid_clients_set])
    print("orphan id_magasin:", [(r[0], r[2]) for r in commandes if r[2] not in valid_mag_set])
    print("null fields:", [r for r in commandes if any(x is None or x == "" for x in r)])

    print("\n=== 3. DETAILS_COMMANDES ===")
    print("rows:", len(details))
    l_ids = Counter(r[0] for r in details)
    print("dup id_ligne:", {k: v for k, v in l_ids.items() if v > 1})
    print("orphan id_commande:", [(r[0], r[1]) for r in details if r[1] not in valid_cmd_set])
    print("orphan id_produit:", [(r[0], r[2]) for r in details if r[2] not in valid_prod_set])
    neg_qty = [r for r in details if int(r[3]) <= 0]
    print("qty <= 0:", len(neg_qty), neg_qty)
    zero_pu = [r for r in details if float(r[4]) <= 0]
    print("prix_unitaire <= 0:", len(zero_pu), zero_pu)
    mismatch = []
    for r in details:
        q = int(r[3])
        pu = float(r[4])
        ml = float(r[5])
        if abs(q * pu - ml) > 0.05:
            mismatch.append((r, round(q * pu, 2)))
    print("montant_ligne != q*pu:", len(mismatch), mismatch[:15])
    # Check commandes without details
    cmds_with_details = {r[1] for r in details}
    print("commandes without details:", sorted(valid_cmd_set - cmds_with_details))
    # Check exact dup business keys (id_commande, id_produit)
    cp_pairs = Counter((r[1], r[2]) for r in details)
    print("dup (id_commande, id_produit):", len({k: v for k, v in cp_pairs.items() if v > 1}), list({k: v for k, v in cp_pairs.items() if v > 1}.items())[:10])

    print("\n=== 4. PRODUITS ===")
    print("rows:", len(produits))
    print("dup id_produit:", {k: v for k, v in Counter(r["id_produit"] for r in produits).items() if v > 1})
    print("categories:", Counter(r["categorie"] for r in produits))
    print("pv <= 0:", [r for r in produits if float(r["prix_vente_reference"]) <= 0])
    print("pa <= 0:", [r for r in produits if float(r["prix_achat_reference"]) <= 0])
    below_cost = [r for r in produits if float(r["prix_vente_reference"]) < float(r["prix_achat_reference"])]
    print("prix_vente < prix_achat count:", len(below_cost))

    print("\n=== 5. MAGASINS ===")
    print("rows:", len(magasins))
    print("dup id_magasin:", {k: v for k, v in Counter(r["id_magasin"] for r in magasins).items() if v > 1})
    print("regions:", Counter(r["region"] for r in magasins))

    print("\n=== 6. MOUVEMENTS_STOCK ===")
    print("rows:", len(mouvements))
    print("dup id_mouvement:", {k: v for k, v in Counter(r["id_mouvement"] for r in mouvements).items() if v > 1})
    print("orphan id_produit:", [(r["id_mouvement"], r["id_produit"]) for r in mouvements if r["id_produit"] not in valid_prod_set])
    print("orphan id_magasin:", [(r["id_mouvement"], r["id_magasin"]) for r in mouvements if r["id_magasin"] not in valid_mag_set])
    print("type_mouvement dist:", Counter(r["type_mouvement"] for r in mouvements))
    print("bad dates:", [(r["id_mouvement"], r["date_mouvement"]) for r in mouvements if not valid_date(r["date_mouvement"])])
    print("qty <= 0:", [(r["id_mouvement"], r["quantite"]) for r in mouvements if float(r["quantite"]) <= 0])
    print("stock_declare_apres < 0:", [(r["id_mouvement"], r["stock_declare_apres"]) for r in mouvements if float(r["stock_declare_apres"]) < 0])
    print("blank rows:", [i for i, r in enumerate(mouvements) if all(not v for v in r.values())])

    print("\n=== 7. PAIEMENTS ===")
    print("rows:", len(paiements))
    print("dup id_paiement:", {k: v for k, v in Counter(r["id_paiement"] for r in paiements).items() if v > 1})
    print("orphan id_commande:", [(r["id_paiement"], r["id_commande"]) for r in paiements if r["id_commande"] not in valid_cmd_set])
    print("dup id_commande:", len({k: v for k, v in Counter(r["id_commande"] for r in paiements).items() if v > 1}))
    print("mode dist:", Counter(r["mode"] for r in paiements))
    print("statut dist:", Counter(r["statut"] for r in paiements))
    print("bad dates:", [(r["id_paiement"], r["date_paiement"]) for r in paiements if not valid_date(r["date_paiement"])])
    print("montant <= 0:", [(r["id_paiement"], r["montant"]) for r in paiements if r["montant"] is None or float(r["montant"]) <= 0])
    cmd_dates = {r[0]: r[3] for r in commandes}
    cmd_statuts = {r[0]: r[4] for r in commandes}
    before_cmd = [
        (r["id_paiement"], r["id_commande"], r["date_paiement"], cmd_dates[r["id_commande"]])
        for r in paiements
        if r["id_commande"] in cmd_dates and valid_date(r["date_paiement"]) and r["date_paiement"] < cmd_dates[r["id_commande"]]
    ]
    print("date_paiement < date_commande:", len(before_cmd), before_cmd[:10])
    # Payment status vs order status coherence
    pair_dist = Counter(
        (cmd_statuts[r["id_commande"]], (r["statut"] or "").strip().upper())
        for r in paiements
        if r["id_commande"] in cmd_statuts
    )
    print("order_statut x pay_statut:", dict(pair_dist))
    # Payment amount vs order total
    cmd_totals = Counter()
    for r in details:
        cmd_totals[r[1]] += float(r[5])
    pay_mismatch = []
    for r in paiements:
        cid = r["id_commande"]
        if cid in cmd_totals and r["montant"] is not None:
            diff = round(float(r["montant"]) - cmd_totals[cid], 2)
            if abs(diff) > 1.0:
                pay_mismatch.append((r["id_paiement"], cid, r["montant"], round(cmd_totals[cid], 2), diff))
    print("paiement montant != cmd total (diff > 1):", len(pay_mismatch), pay_mismatch[:10])

    print("\n=== 8. INTERACTIONS_WEB ===")
    print("rows:", len(interactions))
    print("dup event_id:", {k: v for k, v in Counter(r["event_id"] for r in interactions).items() if v > 1})
    print("orphan client_id:", len([r for r in interactions if r["client_id"] not in valid_clients_set]),
          Counter(r["client_id"] for r in interactions if r["client_id"] not in valid_clients_set))
    print("orphan product_id:", len([r for r in interactions if r["product_id"] not in valid_prod_set]),
          Counter(r["product_id"] for r in interactions if r["product_id"] not in valid_prod_set))
    print("event_type dist:", Counter(r["event_type"] for r in interactions))
    print("campaign dist:", Counter(r["campaign"] for r in interactions))
    bad_et = []
    for r in interactions:
        et = r["event_time"]
        try:
            datetime.strptime(et, "%Y-%m-%dT%H:%M:%S")
        except Exception:
            bad_et.append((r["event_id"], et))
    print("bad event_time:", len(bad_et), bad_et[:10])

    print("\n=== 9. FOURNISSEURS ===")
    print("rows:", len(fournisseurs))
    print("dup id:", {k: v for k, v in Counter(r["id"] for r in fournisseurs).items() if v > 1})
    print("villes:", Counter(r["ville"] for r in fournisseurs))
    print("nulls:", [r for r in fournisseurs if any(not v for v in r.values())])

    print("\n=== 10. LIVRAISONS ===")
    print("rows:", len(livraisons))
    print("dup id:", {k: v for k, v in Counter(r["id"] for r in livraisons).items() if v > 1})
    print("orphan id_fournisseur:", [r for r in livraisons if r["id_fournisseur"] not in valid_fourn_set])
    print("orphan produit:", [r for r in livraisons if r["produit"] not in valid_prod_set])
    print("bad dates:", [(r["id"], r["date"]) for r in livraisons if not valid_date(r["date"])])
    print("qty <= 0:", [(r["id"], r["quantite"]) for r in livraisons if float(r["quantite"]) <= 0])
    print("delai <= 0:", [(r["id"], r["delai_jours"]) for r in livraisons if float(r["delai_jours"]) <= 0])
    print("delai > 30:", [(r["id"], r["delai_jours"]) for r in livraisons if float(r["delai_jours"]) > 30])

    print("\n=== 11. LOGS_TRANSACTIONS ===")
    print("total lines:", len(logs_raw))
    print("blank lines:", sum(1 for l in logs_raw if not l.strip()))
    print("exact dup lines:", len(logs_raw) - len(set(logs_raw)))
    dup_lines = {k: v for k, v in Counter(logs_raw).items() if v > 1}
    print("dup line samples:", list(dup_lines.items())[:10])
    malformed = []
    bad_log_dates = []
    orphan_log_cmds = []
    actions = Counter()
    statuses = Counter()
    for idx, line in enumerate(logs_raw, 1):
        if not line.strip():
            continue
        parts = line.split(" | ")
        if len(parts) != 4:
            malformed.append((idx, line))
            continue
        ts, cid, act, st = parts
        try:
            datetime.strptime(ts.strip(), "%Y-%m-%d %H:%M:%S")
        except Exception:
            bad_log_dates.append((idx, ts, line))
        if cid.strip() not in valid_cmd_set:
            orphan_log_cmds.append((idx, cid, line))
        actions[act] += 1
        statuses[st] += 1
    print("malformed lines:", len(malformed), malformed[:10])
    print("bad log dates:", len(bad_log_dates), bad_log_dates[:10])
    print("orphan cmd in logs:", len(orphan_log_cmds), Counter(x[1] for x in orphan_log_cmds))
    print("actions:", actions)
    print("statuses:", statuses)


if __name__ == "__main__":
    main()
