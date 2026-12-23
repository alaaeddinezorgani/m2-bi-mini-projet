# M2 IA — Mini Projet Business Intelligence (2026–2027)

Analyse décisionnelle d'une activité commerciale (Université M'hamed Bougara de Boumerdes, Module BI — Dr. SENOUSSI N-H).

Implémentation reproductible en **Python + DuckDB** (environnement `uv`) réalisée pour **recouper et vérifier les résultats Power BI** : audit d'anomalies, pipeline ETL en lecture seule sur les sources brutes, entrepôt en constellation, mesures M1–M6 (avec formules DAX/M équivalentes), opérations OLAP et tableau de bord interactif hors ligne.

## Résultats clés (vérifiés par deux scripts indépendants)

| Périmètre | CA Brut (DA) | CA Net (DA) | Qt | Cmd | Panier moyen | Taux réal. (vs 23 648 483,81 DA) |
|---|---:|---:|---:|---:|---:|---:|
| **`Payée` uniquement** *(incl. `CMD0020` & Avr)* | **17 352 386,12** | **15 265 000,45** | 503 | 84 | 181 726,20 | **51,88%** *(12 268 678,08)* |
| **`Payée` sans `CMD0020`** *(client orphelin `C9999`)* | 17 100 552,87 | 15 013 167,20 | 497 | 83 | 180 881,53 | 50,81% |
| **`Payée` T1 2026 seul** *(hors `CMD0030` Avr)* | 17 036 694,08 | 15 012 446,82 | 496 | 83 | 180 872,85 | 51,88% |
| **`Payée` + `En attente`** *(non annulées)* | **39 915 349,72** | **35 194 397,50** | 1 065 | 172 | 204 618,59 | **128,12%** *(30 298 378,46)* |

*(Taux de réalisation calculé sur les 22 paires `(mois, id_magasin)` disposant d'un objectif valide. Remise `Accessoires = 120%` neutralisée à `0%`. Si la remise de 120% n'était pas neutralisée, le CA Net `Payée` chuterait à `8 670 276,68 DA`.)*

### Points d'attention qui font souvent diverger Power BI
- **`L99999`** (doublon de `L00031`, `CMD0015` `Payée`) : `+173 886,39 DA` / `+3 u.` si non dédoublonné.
- **`L00013`** (`CMD0007` `Payée`, `P018`) : `prix_unitaire = 0.0` vs `montant_ligne = 2 599,62` (`−2 079,70 DA` net si recalculé aveuglément depuis `PU = 0`).
- **`L00026`** (`CMD0012` `Payée`, `P056`) : `montant_ligne = 140 975,50` vs `5 × 28 095,10 = 140 475,50` (`+500,00 DA` brut / `+425,00 DA` net).
- **`CMD0040`** (`annulee` en minuscule sans accent, `M01`, `2026-03-15`) : `221 391,75 DA` net inclus par erreur si seul `'Annulée'` est filtré.
- **`Objectifs_Mensuels`** : doublon `(2026-01, M01)` (`+640 859,48 DA`), `M03` NULL en janvier, code invalide `M-04` (`+614 253,83 DA`, `M06` absent en janvier).

## Arborescence

```text
.
├── Mini Projet_M2-IA-BI/               # Énoncé et sources de données brutes (jamais modifiées)
└── solution/
    ├── requirements.txt
    ├── data/
    │   ├── warehouse.duckdb            # Data Warehouse en constellation + tables de quarantaine
    │   └── cleaned/*.csv               # Tables dim_* et fact_* nettoyées (prêtes pour Power BI)
    ├── scripts/
    │   ├── profile_raw.py              # Audit exploratoire des sources brutes
    │   ├── etl_pipeline.py             # Pipeline ETL reproductible (lecture seule sur bruts)
    │   ├── analyze_olap.py             # Contrôles d'intégrité, KPI M1–M6 & OLAP
    │   ├── generate_visuals.py         # Schéma, captures OLAP & dashboard HTML
    │   └── build_report.py             # Génération du rapport DOCX/PDF
    └── outputs/
        ├── dashboard_interactif.html   # Tableau de bord interactif hors ligne (Plotly)
        ├── Rapport_MiniProjet_BI.pdf   # Rapport complet (+ .docx)
        ├── audit_anomalies.csv         # 42 règles / 208 occurrences détectées
        ├── etl_log.csv                 # Journal ETL
        ├── inventaire_sources.csv      # Inventaire des 11 sources
        ├── rapprochements.csv          # Rapprochements inter-sources
        └── *.png                       # Schéma constellation, dashboard & OLAP 1–5
```

## Reproduire l'exécution

```bash
cd solution
uv venv --python 3.12
uv pip install -r requirements.txt
.venv/bin/python scripts/profile_raw.py
.venv/bin/python scripts/etl_pipeline.py
.venv/bin/python scripts/analyze_olap.py
.venv/bin/python scripts/generate_visuals.py
.venv/bin/python scripts/build_report.py
```

Ouvrir directement `solution/outputs/dashboard_interactif.html` dans un navigateur (aucun serveur requis).
