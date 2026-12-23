# Approach — Step-by-Step Methodology

This document explains every step taken to solve the M2 IA Business Intelligence mini-project in **Python + DuckDB** (without installing Power BI Desktop on Linux) and to **cross-check** results produced in Power BI.

---

## Step 1 — Archive Extraction & Context Ingestion
1. Listed `/home/alaaeddine/ws/m2/bi/projet` and found `Mini Projet_M2-IA-BI.rar` (RAR v5, 526,944 bytes).
2. Extracted the archive into `Mini Projet_M2-IA-BI/` (initially tested via `libarchive.so.13`, then verified with `unrar t` and re-extracted cleanly with `unrar x -o+`). All 13 files passed CRC integrity checks.
3. Read `Enonce_MiniProjet_BI.pdf` (5 pages) and `LISEZ_MOI.txt` to extract all requirements (Parties 1–8, required deliverables, constellation schema rules, M1–M6 definitions, OLAP operations, and the strict rule **never to modify raw source files**).
4. Inspected the structure of `Enonce_MiniProjet_BI_Réponse_Etudiants.docx` (confirmed it mirrors the PDF template).

---

## Step 2 — Environment Setup (`uv`)
1. Created an isolated workspace under `solution/` so raw files in `Mini Projet_M2-IA-BI/` remained completely untouched.
2. Initialized a Python 3.12 virtual environment with `uv venv --python 3.12` (`.venv/`).
3. Installed the BI stack via `uv pip install`: `pandas`, `openpyxl`, `duckdb`, `plotly`, `matplotlib`, `seaborn`, `python-docx`, `lxml`, `tabulate`, `pillow` (pinned in `solution/requirements.txt`).
4. Confirmed `libreoffice` and `sqlite3` were available for DOCX→PDF conversion.

---

## Step 3 — Exploratory Profiling of All 11 Raw Sources
Wrote and ran `solution/scripts/profile_raw.py` (strictly read-only) plus targeted deep-dive checks on Excel sheets, whitespace, duplicates, and cross-source keys.

**Key discoveries before writing ETL:**
- **Encoding:** All 3 CSVs (`Produits.csv`, `Magasins.csv`, `Mouvements_Stock.csv`) start with a UTF-8 BOM (`EF BB BF`) → must be read with `utf-8-sig`.
- **Database name mismatch:** `LISEZ_MOI.txt` mentions `mini_bi_v1`, whereas `Base_MySQL.sql` creates `mini_bi`.
- **MySQL `Clients` (101 rows):** exact duplicate `C0020`, `NULL` email on `C0005`, `'femme'` instead of `'F'` on `C0010`, `' ALGER '` (spaces + uppercase) on `C0015`.
- **MySQL `Commandes` (250 rows):** orphan `id_client = 'C9999'` on `CMD0020` (`Payée`, `M06`, `2026-03-10`), lowercase `'annulee'` on `CMD0040` (`M01`, `2026-03-15`), single April 2026 order `CMD0030` (`Payée`, `M06`, `2026-04-15` — outside Q1 targets).
- **MySQL `Details_Commandes` (504 rows):** synthetic duplicate `L99999` identical to `L00031` (`CMD0015`, `P025`), orphan `P999` on `L00019` (`CMD0009`, `Annulée`), negative qty `q = -2` on `L00006` (`CMD0004`, `Annulée`, inconsistent positive total `36,810.36`), corrupted unit price `0.0` on `L00013` (`CMD0007`, `Payée`, `P018`, `montant_ligne = 2,599.62`), and arithmetic mismatch on `L00026` (`CMD0012`, `Payée`: raw `140,975.50` vs `5 × 28,095.10 = 140,475.50`, +500 DA error).
- **`Produits.csv` (60 rows):** 24 products have `prix_vente_reference < prix_achat_reference` (flagged as negative margin alerts without altering source prices).
- **`Magasins.csv` (8 rows):** clean aside from UTF-8 BOM.
- **`Mouvements_Stock.csv` (251 rows):** duplicate `STK0026`, orphan `P999` (`STK0009`), `'sortie '` (`STK0016`), impossible date `31/02/2026` (`STK0021`), negative qty `-5` (`STK0003`).
- **`Paiements.json` (222 rows):** duplicate `PAY_DUP` (= `PAY0011`), aberrant extra payment `PAY_EXTRA` (`999,999 DA`, `SUCCESS` on cancelled `CMD0001`), orphan `CMD9999` (`PAY0008`), negative amount `-1,500` (`PAY0006`), payment date before order date (`PAY0003`: `2025-12-20 < 2026-02-23`), `'success '` (`PAY0010`), 45 order/payment status contradictions, and partial payments ranging 50%–100% of gross order totals (mean 74.6%).
- **`Interactions_Web.json` (401 rows):** orphan `C9999` (`EV00004`), unparseable `event_time = "date_inconnue"` (`EV00009`), `'ADD TO CART'` (`EV00013`), 99 `null` campaigns.
- **`Objectifs_Commerciaux.xlsx` (3 sheets):**
  - `Objectifs_Mensuels` (25 rows): duplicate `(2026-01, M01)`, `NULL` target on `(2026-01, M03)`, invalid store code `M-04` on `2026-01` (with `M06` missing for `2026-01`).
  - `Remises` (3 rows): **`Accessoires = 1.2` (120% > 100%)**, `Bureautique = 0.15`, `Informatique = 0.20`.
  - `Commerciaux` (13 rows): duplicate `COM02`, orphan store `M99` on `COM04`.
- **`Fournisseurs.xml` (15 rows):** clean.
- **`Livraisons.xml` (105 rows):** orphan `P999` (`LIV009_04`), negative qty `-35` (`LIV002_07`).
- **`Logs_Transactions.txt` (350 lines):** 1 exact duplicate line (`CMD0005`), `'success '`, impossible date `2026-02-31` (`CMD0010`), orphan `CMD9999`.

---

## Step 4 — ETL Pipeline & Constellation Data Warehouse (`etl_pipeline.py`)
Wrote `solution/scripts/etl_pipeline.py` to transform all sources reproducibly into `solution/data/warehouse.duckdb` and export clean CSVs to `solution/data/cleaned/`:

- **Preserved raw whitespace during SQL parsing** so anomalies like `' ALGER '` were caught accurately instead of silently stripped.
- **Quarantine-first strategy** (never silently dropped records): isolated invalid/orphan rows into dedicated `quarantine_*` tables (9 tables total), following the PDF Section 2.3 Left-Join example.
- **Key business rules applied:**
  1. Neutralized any discount outside `[0, 1]` to `0.0` (`Accessoires` 120% → 0%) with `remise_valide = False`.
  2. Imputed `L00013` unit price as `montant_ligne / quantite = 1,299.81 DA` (consistent with `P018` reference price `1,249.52 DA`, +4%).
  3. Recomputed `montant_brut = round(quantite × prix_unitaire, 2)` (correcting `L00026` by `−500.00 DA` gross / `−425.00 DA` net).
  4. Standardized `Commandes.statut` (`'annulee'` → `'Annulée'`).
  5. Mapped `CMD0020` (`C9999`) to a sentinel `'INCONNU'` member in `dim_client` while also logging it in `quarantine_commandes_orphelines` so its revenue impact (`251,833.25 DA`) stays auditable.
  6. Quarantined `M-04` and `2026-01 / M03` (`NULL`) instead of guessing `M-04 = M06`, leaving 22 valid `(mois, id_magasin)` target pairs (`23,648,483.81 DA`).
  7. Built a conformed `dim_date` table covering `2026-01-01` through `2026-04-30` (120 days).
- **Schema built (Constellation / Galaxy):**
  - 6 dimensions: `dim_date`, `dim_produit`, `dim_magasin`, `dim_client`, `dim_fournisseur`, `dim_commercial`.
  - 2 core fact tables (no direct link between them): `fact_ventes` (501 rows), `fact_objectifs` (22 rows).
  - 5 satellite fact tables: `fact_paiements` (217), `fact_mouvements_stock` (247), `fact_livraisons` (103), `fact_interactions_web` (399), `fact_logs_transactions` (347).
  - 4 audit/metadata tables exported to CSV: `audit_anomalies.csv` (42 rules / 208 occurrences), `etl_log.csv`, `inventaire_sources.csv`, `rapprochements.csv`.

---

## Step 5 — Integrity Checks, KPIs & OLAP Analysis (`analyze_olap.py`)
1. Ran **12 referential integrity and business-rule checks** on DuckDB — all returned **0** violations (0 orphans, 0 duplicate PKs, 0 cancelled orders in KPI, 0 discounts > 100%, 0 negative quantities/net amounts).
2. Chose **`statut = 'Payée'`** as the primary confirmed-sales scope because it matches M4's wording (*"confirmées et non annulées"*) and aligns with the scale of Q1 targets (`23.65 M DA` vs `15.27 M DA` paid / `35.19 M DA` paid+pending). Also computed full sensitivity figures for `Payée` without `CMD0020`, T1-only without `CMD0030`, and `Payée + En attente`.
3. Computed **M6 (`Taux de réalisation`)** strictly on the matched intersection of the 22 `(mois, id_magasin)` pairs with valid targets (`12,268,678.08 / 23,648,483.81 = 51.88%`).
4. Computed all 5 OLAP operations (`Roll-up`, `Drill-down`, `Slice M01`, `Dice`, `Pivot`) and saved structured results to `solution/outputs/analysis_results.json`.

---

## Step 6 — Visuals, Offline Dashboard & Report (`generate_visuals.py`, `build_report.py`)
1. Generated static publication-quality PNGs with Matplotlib/Seaborn: `schema_constellation.png`, `dashboard_overview.png`, `chart_quality_stock_pay.png`, and `olap_1_rollup.png` through `olap_5_pivot.png`.
2. Built `solution/outputs/dashboard_interactif.html` (4.8 MB) with **Plotly.js embedded inline** so it works completely offline with live slicers (scope toggle, month, region, store, category) and interactive Roll-up/Drill-down and Pivot buttons.
3. Built `solution/outputs/Rapport_MiniProjet_BI.docx` using `python-docx` and exported `Rapport_MiniProjet_BI.pdf` via headless LibreOffice (`-env:UserInstallation=file:///tmp/lo_profile`).

### Visual QA Bug Caught & Fixed
After inspecting the rendered PNGs, caught and fixed **two issues**:
- **`olap_4_dice.png` (data bug):** The Dice B query joined `dim_date` (daily grain) on `mois`, multiplying monthly sales by the number of days in each month (`×31`, `×28`, `×31`). Fixed by selecting `DISTINCT mois FROM dim_date` first, producing exact values (`Oran Accessoires: 336k → 167k → 110k DA`).
- **`schema_constellation.png` (layout):** Wrapped the bottom satellite-facts banner onto two lines to avoid text overflowing its rounded box.
- Also noted a minor LibreOffice/sandbox write restriction on overwrite and re-ran cleanly outside the sandbox.

---

## Step 7 — Independent Pure-`pandas` Cross-Check (Zero Code Reuse)
To independently guarantee the headline Chiffre d'Affaires numbers were bug-free, ran a fresh standalone Python script using only `pandas` and a minimal line-by-line SQL parser — completely separate from `etl_pipeline.py` and DuckDB.

Every figure matched to the **exact centime (0.00 DA discrepancy)**:

- **Raw `SUM(montant_ligne)` across all 504 lines:** `57,111,242.38 DA`
  - `Payée` (84 cmds, 171 lines): `17,526,772.51 DA`
  - `En attente` (88 cmds, 181 lines): `22,562,963.60 DA`
  - `Annulée` (77 cmds, 149 lines): `16,744,766.58 DA`
  - `annulee` (1 cmd `CMD0040`, 3 lines): `276,739.69 DA`
- **Reconciliation waterfall (`Payée`):**
  - `17,526,772.51` − `173,886.39` (`L99999`) − `500.00` (`L00026`) = **`17,352,386.12 DA` (CA Brut)**
  - `17,352,386.12` − `2,087,385.67` (valid discounts) = **`15,265,000.45 DA` (CA Net)** *(unrounded: `15,265,000.46 DA`)*
- **Alternative totals for Power BI comparison:**
  - `Payée + En attente`: **`39,915,349.72 DA` brut** / **`35,194,397.50 DA` net**
  - All clean incl. cancelled: `56,653,599.67 DA` brut / `49,801,993.80 DA` net
  - If `Accessoires` 120% discount is **not** neutralized: `8,670,276.68 DA` (`Payée`) / `19,500,831.86 DA` (`Payée + En attente`)
  - `Paiements.json` raw sum (unrelated partial payments 50%–100%): `37,577,740.66 DA` all / `11,441,964.75 DA` `SUCCESS`

---

## Step 8 — Repository Publication
1. Added `.gitignore` (excluding `solution/.venv/`, `__pycache__/`, and the redundant `Mini Projet_M2-IA-BI.rar`), `solution/requirements.txt`, and `README.md`.
2. Initialized a Git repo on `main`, committed the 51 project files (`3cdbb96`), created the public repository [`alaaeddinezorgani/m2-bi-mini-projet`](https://github.com/alaaeddinezorgani/m2-bi-mini-projet) via `gh repo create`, and pushed `main`.
3. Added this `APPROACH.md` documenting the complete process step by step.
