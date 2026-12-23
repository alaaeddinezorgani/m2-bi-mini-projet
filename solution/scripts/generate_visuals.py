"""
Generates all publication-grade PNG figures (for PDF/DOCX report & OLAP screenshots)
and a self-contained interactive HTML dashboard (dashboard_interactif.html) with
live slicers (Mois, Magasin, Région, Catégorie, Statut) — zero server required.
"""

import json
import os
from pathlib import Path

import duckdb
import matplotlib
matplotlib.use("Agg")
import matplotlib.patches as patches
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns

SOL_DIR = str(Path(__file__).resolve().parents[1])
DB_PATH = os.path.join(SOL_DIR, "data", "warehouse.duckdb")
OUT_DIR = os.path.join(SOL_DIR, "outputs")
os.makedirs(OUT_DIR, exist_ok=True)

# Consistent executive color palette
NAVY = "#1B365D"
BLUE = "#2B6CB0"
TEAL = "#0D9488"
AMBER = "#D97706"
CORAL = "#DC2626"
SLATE = "#64748B"
LIGHT_BG = "#F8FAFC"
BORDER = "#CBD5E1"
PURPLE = "#6D28D9"

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 180,
})


def fmt_da(val):
    if val >= 1e6:
        return f"{val/1e6:.2f} M DA"
    if val >= 1e3:
        return f"{val/1e3:.0f} k DA"
    return f"{val:.0f} DA"


def draw_box(ax, x, y, w, h, title, lines, header_color=NAVY, body_color="#FFFFFF", lw=1.4, fontsize=8.0, header_fs=9.0):
    hh = 0.50
    # Shadow
    shadow = patches.FancyBboxPatch((x + 0.06, y - 0.06), w, h, boxstyle="round,pad=0.04,rounding_size=0.14",
                                    facecolor="#CBD5E1", edgecolor="none", alpha=0.35, zorder=1)
    ax.add_patch(shadow)
    # Body
    body = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.04,rounding_size=0.14",
                                  facecolor=body_color, edgecolor=header_color, linewidth=lw, zorder=2)
    ax.add_patch(body)
    # Header bar
    hdr = patches.FancyBboxPatch((x, y + h - hh), w, hh, boxstyle="round,pad=0.04,rounding_size=0.12",
                                 facecolor=header_color, edgecolor=header_color, linewidth=0.8, zorder=3)
    ax.add_patch(hdr)
    # Square off bottom of header
    rect = patches.Rectangle((x - 0.04, y + h - hh - 0.04), w + 0.08, 0.16, facecolor=header_color, edgecolor="none", zorder=3)
    ax.add_patch(rect)
    ax.text(x + w / 2, y + h - hh / 2, title, ha="center", va="center", color="white",
            fontsize=header_fs, fontweight="bold", zorder=4)
    # Body lines
    top = y + h - hh - 0.24
    step = (h - hh - 0.30) / max(len(lines), 1)
    for i, ln in enumerate(lines):
        fw = "bold" if ln.startswith(("PK ", "FK ")) else "normal"
        col = NAVY if ln.startswith("PK ") else (TEAL if ln.startswith("FK ") else "#334155")
        ax.text(x + 0.14, top - i * step, ln, ha="left", va="center", color=col,
                fontsize=fontsize, fontweight=fw, zorder=4)


def connect_boxes(ax, p1, p2, label="1 : N", color="#475569", ls="-", lw=1.5, rad=0.0, lpos=0.5):
    ax.annotate("", xy=p2, xytext=p1,
                arrowprops=dict(arrowstyle="-|>", color=color, lw=lw, ls=ls,
                                connectionstyle=f"arc3,rad={rad}", shrinkA=2, shrinkB=2),
                zorder=1.5)
    mx = p1[0] + (p2[0] - p1[0]) * lpos
    my = p1[1] + (p2[1] - p1[1]) * lpos
    ax.text(mx, my + 0.12, label, fontsize=7.5, fontweight="bold", color=color, ha="center", va="center",
            bbox=dict(boxstyle="round,pad=0.14", fc="white", ec=color, lw=0.6, alpha=0.95), zorder=5)


def make_schema_diagram():
    fig, ax = plt.subplots(figsize=(16, 10.5))
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 10.5)
    ax.axis("off")

    ax.text(8, 10.05, "Schéma en Constellation du Data Warehouse (mini_bi — DuckDB)",
            ha="center", va="center", fontsize=15.5, fontweight="bold", color=NAVY)
    ax.text(8, 9.65, "Aucune relation directe entre tables de faits  •  Dimensions partagées (conformes) : Dim_Date, Dim_Magasin, Dim_Produit, Dim_Client",
            ha="center", va="center", fontsize=9.8, color=SLATE)

    # Central Shared Dimensions
    draw_box(ax, 6.2, 6.8, 3.6, 2.35, "DIM_DATE  (Partagée)", [
        "PK  date_key (INT YYYYMMDD)",
        "date_complete (DATE)",
        "annee, trimestre, trimestre_num",
        "mois (YYYY-MM), nom_mois",
        "semaine, jour, jour_semaine",
        "est_debut_mois, est_t1_cible",
    ], header_color=TEAL, body_color="#F0FDFA")

    draw_box(ax, 6.2, 3.7, 3.6, 1.80, "DIM_MAGASIN  (Partagée)", [
        "PK  id_magasin (M01..M08)",
        "nom_magasin",
        "region (Centre / Est / Ouest)",
    ], header_color=TEAL, body_color="#F0FDFA")

    # Core Fact Tables
    draw_box(ax, 0.7, 5.0, 4.1, 3.4, "FACT_VENTES  (Fait principal)", [
        "PK  id_ligne (grain: 1 ligne cmd)",
        "FK  date_key → Dim_Date",
        "FK  id_magasin → Dim_Magasin",
        "FK  id_produit → Dim_Produit",
        "FK  id_client → Dim_Client",
        "id_commande, statut, est_payee",
        "quantite, prix_unitaire",
        "montant_brut, taux_remise_applique",
        "montant_remise, montant_net",
    ], header_color=NAVY, body_color="#EFF6FF")

    draw_box(ax, 11.2, 5.4, 4.1, 2.55, "FACT_OBJECTIFS  (Fait cible)", [
        "PK  (mois, id_magasin)",
        "FK  date_key → Dim_Date (1er mois)",
        "FK  id_magasin → Dim_Magasin",
        "mois (YYYY-MM)",
        "objectif_da (DECIMAL)",
        "(22 objectifs T1 valides)",
    ], header_color=NAVY, body_color="#EFF6FF")

    # Other Dimensions
    draw_box(ax, 0.7, 2.1, 3.6, 2.25, "DIM_PRODUIT", [
        "PK  id_produit (P001..P060)",
        "categorie, nom_produit",
        "prix_vente_ref, prix_achat_ref",
        "taux_remise_applique, valide",
        "alerte_marge_negative (24 prod)",
    ], header_color=BLUE, body_color="#F8FAFC")

    draw_box(ax, 6.2, 1.0, 3.6, 1.95, "DIM_CLIENT", [
        "PK  id_client (+ 'INCONNU')",
        "nom_client, email",
        "sexe (M / F)",
        "ville (normalisée)",
    ], header_color=BLUE, body_color="#F8FAFC")

    draw_box(ax, 11.7, 2.8, 3.6, 1.70, "DIM_COMMERCIAL", [
        "PK  id_commercial (11 valides)",
        "nom_commercial",
        "FK  id_magasin → Dim_Magasin",
    ], header_color=BLUE, body_color="#F8FAFC")

    # Secondary / Satellite Facts Strip (Bottom)
    ax.add_patch(patches.FancyBboxPatch((0.5, 0.06), 15.0, 0.78, boxstyle="round,pad=0.04,rounding_size=0.1",
                                        facecolor="#FEF3C7", edgecolor=AMBER, linewidth=1.0, zorder=1))
    ax.text(8.0, 0.45,
            "Faits satellites intégrés (constellation étendue) :\n"
            "FACT_PAIEMENTS (217) [date, id_cmd]  •  FACT_MOUVEMENTS_STOCK (247) [date, prod, mag]  •  FACT_LIVRAISONS (103) [date, prod, fourn.]\n"
            "FACT_INTERACTIONS_WEB (399) [date, client, prod]  •  FACT_LOGS (347) [date, id_cmd]",
            ha="center", va="center", fontsize=7.4, color="#78350F", fontweight="bold", zorder=2, linespacing=1.45)

    # Relationships (1:N from Dim -> Fact)
    connect_boxes(ax, (6.2, 7.9), (4.8, 7.6), "1 : N", color=TEAL, lpos=0.5)
    connect_boxes(ax, (9.8, 7.7), (11.2, 7.2), "1 : N (mois)", color=TEAL, lpos=0.5)
    connect_boxes(ax, (6.2, 4.9), (4.8, 5.7), "1 : N", color=TEAL, lpos=0.5)
    connect_boxes(ax, (9.8, 4.9), (11.2, 5.8), "1 : N", color=TEAL, lpos=0.5)
    connect_boxes(ax, (2.5, 4.35), (2.5, 5.0), "1 : N", color=BLUE, lpos=0.5)
    connect_boxes(ax, (6.2, 2.3), (4.3, 5.0), "1 : N", color=BLUE, lpos=0.52)
    connect_boxes(ax, (9.8, 4.05), (11.7, 3.85), "1 : N", color=BLUE, lpos=0.5)

    # Explicit "NO DIRECT LINK" badge between facts
    ax.text(8.0, 6.18, "✕  PAS DE RELATION DIRECTE\nFACT_VENTES ↔ FACT_OBJECTIFS",
            ha="center", va="center", fontsize=7.6, color=CORAL, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.28", fc="#FEF2F2", ec=CORAL, lw=1.0, ls="--"), zorder=6)

    # Legend
    legend_items = [
        patches.Patch(fc=NAVY, label="Tables de faits principales"),
        patches.Patch(fc=TEAL, label="Dimensions partagées (conformes)"),
        patches.Patch(fc=BLUE, label="Autres dimensions"),
        patches.Patch(fc="#FEF3C7", ec=AMBER, label="Faits satellites (audit & ops)"),
    ]
    ax.legend(handles=legend_items, loc="upper left", bbox_to_anchor=(0.03, 0.90),
              frameon=True, facecolor="white", edgecolor=BORDER, fontsize=8.0)

    out = os.path.join(OUT_DIR, "schema_constellation.png")
    fig.savefig(out, bbox_inches="tight", pad_inches=0.2)
    plt.close(fig)
    print("Saved:", out)


def make_dashboard_overview(res):
    kpi = res["kpi_primary"]
    obj = res["kpi_objectifs_comparable"]
    stores = pd.DataFrame(res["by_store"])
    cats = pd.DataFrame(res["by_category"])
    monthly = pd.DataFrame(res["olap_monthly"])

    fig = plt.figure(figsize=(16, 9.6), facecolor="#F1F5F9")
    gs = fig.add_gridspec(3, 12, height_ratios=[0.95, 2.3, 2.3], hspace=0.45, wspace=0.75)

    # Title banner
    fig.text(0.03, 0.96, "TABLEAU DE BORD DÉCISIONNEL — PERFORMANCE COMMERCIALE (Janvier–Avril 2026)",
             fontsize=16, fontweight="bold", color=NAVY)
    fig.text(0.03, 0.932, "Périmètre KPI principal : Commandes confirmées (statut = 'Payée')  •  Remise Accessoires 120% neutralisée à 0%  •  Objectifs comparés sur 22 paires (mois, magasin)",
             fontsize=9.3, color=SLATE)

    # 5 KPI Cards (row 0)
    cards = [
        ("CA NET RÉALISÉ (M2)", fmt_da(kpi["ca_net"]), f"CA brut : {fmt_da(kpi['ca_brut'])}", NAVY),
        ("COMMANDES VALIDES (M4)", f"{int(kpi['nb_cmd_valides'])}", "Statut = Payée (distinct)", BLUE),
        ("QUANTITÉ VENDUE (M3)", f"{int(kpi['qt_totale_vendue'])} u.", "Lignes valides (q > 0)", TEAL),
        ("PANIER MOYEN NET (M5)", fmt_da(kpi["panier_moyen_net"]), "CA net / nb commandes", PURPLE),
        ("RÉALISATION OBJ. (M6)", f"{obj['taux_realisation_pct']:.1f} %", f"Cible : {fmt_da(obj['objectif_total_comparable'])}", CORAL),
    ]
    for i, (lbl, val, sub, col) in enumerate(cards):
        ax = fig.add_subplot(gs[0, i * 2 + (i // 2 if False else 0):])
        ax.remove()
    # Position KPI cards evenly with fig.add_axes for crisp alignment
    cw = 0.18
    gap = 0.015
    left0 = 0.025
    for i, (lbl, val, sub, col) in enumerate(cards):
        ax = fig.add_axes([left0 + i * (cw + gap), 0.785, cw, 0.125])
        ax.set_xlim(0, 1); ax.set_ylim(0, 1); ax.axis("off")
        ax.add_patch(patches.FancyBboxPatch((0.01, 0.04), 0.98, 0.92, boxstyle="round,pad=0.02,rounding_size=0.06",
                                            facecolor="white", edgecolor=BORDER, lw=1.0))
        ax.add_patch(patches.Rectangle((0.01, 0.88), 0.98, 0.08, facecolor=col, edgecolor="none"))
        ax.text(0.5, 0.71, lbl, ha="center", va="center", fontsize=8.0, fontweight="bold", color=SLATE)
        ax.text(0.5, 0.43, val, ha="center", va="center", fontsize=17.5, fontweight="bold", color=col)
        ax.text(0.5, 0.18, sub, ha="center", va="center", fontsize=7.8, color="#64748B")

    # Chart 1: Monthly CA total / comparable vs Target
    ax1 = fig.add_axes([0.055, 0.44, 0.44, 0.285])
    x = np.arange(len(monthly))
    w = 0.26
    total_vals = monthly["ca_net"] / 1e6
    comp_vals = monthly["ca_net_comparable"].where(monthly["nb_mag_cibles"] > 0) / 1e6
    obj_vals = monthly["objectif_da"].fillna(0) / 1e6
    b0 = ax1.bar(x - w, total_vals, w, color="#CBD5E1", label="CA Net total (M DA)")
    b1 = ax1.bar(x, comp_vals, w, color=NAVY, label="CA Net comparable (M DA)")
    b2 = ax1.bar(x + w, obj_vals, w, color="#93C5FD", label="Objectif (M DA)")
    ax1.set_xticks(x)
    ax1.set_xticklabels([f"{r['nom_mois']}\n({r['mois']})" for _, r in monthly.iterrows()], fontsize=8.5)
    ax1.set_ylabel("Millions DA", fontsize=9, color=NAVY)
    ax1.set_title("Évolution mensuelle : CA comparable vs Objectifs (et CA total)", fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    ax1.grid(axis="y", linestyle="--", alpha=0.45)
    ax1.set_axisbelow(True)
    ax1.legend(fontsize=7.2, frameon=True, loc="upper left")
    for bar in b0:
        h = bar.get_height()
        if np.isfinite(h):
            ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.14, f"{h:.2f}", ha="center", va="bottom", fontsize=6.8, color=SLATE)
    for bar in b1:
        h = bar.get_height()
        if np.isfinite(h):
            ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.14, f"{h:.2f}", ha="center", va="bottom", fontsize=7.2, fontweight="bold", color=NAVY)
    for i, bar in enumerate(b2):
        h = bar.get_height()
        if h > 0:
            ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.14, f"{h:.2f}", ha="center", va="bottom", fontsize=7.2, color=BLUE)
        else:
            ax1.text(bar.get_x() + bar.get_width() / 2, 0.14, "N/D", ha="center", va="bottom", fontsize=7.0, color=SLATE)
    max_val = np.nanmax([total_vals.max(), obj_vals.max(), comp_vals.max()])
    ax1.set_ylim(0, max_val * 1.42)

    # Chart 2: Category CA brut vs net vs Quantity
    ax2 = fig.add_axes([0.56, 0.44, 0.41, 0.285])
    cats_s = cats.sort_values("ca_net", ascending=False)
    xc = np.arange(len(cats_s))
    ax2.bar(xc - 0.18, cats_s["ca_brut"] / 1e6, 0.34, color="#CBD5E1", label="CA Brut (M DA)")
    bars_n = ax2.bar(xc + 0.18, cats_s["ca_net"] / 1e6, 0.34, color=[TEAL, BLUE, AMBER], label="CA Net (M DA)")
    ax2.set_xticks(xc)
    ax2.set_xticklabels(cats_s["categorie"], fontsize=9.2, fontweight="bold")
    ax2.set_ylabel("Millions DA", fontsize=9, color=NAVY)
    ax2.set_title("Catégories : CA Brut vs CA Net (et Quantité)", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax2.grid(axis="y", linestyle="--", alpha=0.45)
    ax2.set_axisbelow(True)
    for i, (_, r) in enumerate(cats_s.iterrows()):
        ax2.text(i + 0.18, r["ca_net"] / 1e6 + 0.12, f"{r['ca_net']/1e6:.2f} M\n({int(r['quantite'])} u.)",
                 ha="center", va="bottom", fontsize=7.7, fontweight="bold", color=NAVY)
        ax2.text(i - 0.18, r["ca_brut"] / 1e6 + 0.12, f"{r['ca_brut']/1e6:.2f}",
                 ha="center", va="bottom", fontsize=7.3, color=SLATE)
    ax2.set_ylim(0, cats_s["ca_brut"].max() / 1e6 * 1.25)
    ax2.legend(fontsize=8.2, frameon=True, loc="upper right")

    # Chart 3: Store CA Net ranking
    ax3 = fig.add_axes([0.09, 0.075, 0.39, 0.285])
    st_ca = stores.sort_values("ca_net_total", ascending=True)
    cols3 = [NAVY if r["rang_ca"] == 1 else (TEAL if r["rang_ca"] == 2 else BLUE) for _, r in st_ca.iterrows()]
    ax3.barh(st_ca["nom_magasin"], st_ca["ca_net_total"] / 1e6, color=cols3)
    ax3.set_xlabel("CA Net Total (Millions DA)", fontsize=9, color=NAVY)
    ax3.set_title("Classement des magasins par CA Net", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax3.grid(axis="x", linestyle="--", alpha=0.45)
    ax3.set_axisbelow(True)
    for i, (_, r) in enumerate(st_ca.iterrows()):
        ax3.text(r["ca_net_total"] / 1e6 + 0.05, i, f"{r['ca_net_total']/1e6:.2f} M DA", va="center", fontsize=8.0, color=NAVY, fontweight="bold")
    ax3.set_xlim(0, st_ca["ca_net_total"].max() / 1e6 * 1.28)

    # Chart 4: Store Target Achievement %
    ax4 = fig.add_axes([0.585, 0.075, 0.385, 0.285])
    st_tx = stores.sort_values("taux_realisation_pct", ascending=True)
    cols4 = [TEAL if v >= 75 else (AMBER if v >= 45 else CORAL) for v in st_tx["taux_realisation_pct"]]
    ax4.barh(st_tx["nom_magasin"], st_tx["taux_realisation_pct"], color=cols4)
    ax4.axvline(100, color=NAVY, linestyle="--", lw=1.2, label="Cible 100%")
    ax4.set_xlabel("Taux de réalisation (% — mois comparables)", fontsize=9, color=NAVY)
    ax4.set_title("Taux de réalisation des objectifs par magasin", fontsize=11, fontweight="bold", color=NAVY, pad=10)
    ax4.grid(axis="x", linestyle="--", alpha=0.45)
    ax4.set_axisbelow(True)
    for i, (_, r) in enumerate(st_tx.iterrows()):
        note = "*" if r["nb_mois_cibles"] < 3 else ""
        ax4.text(r["taux_realisation_pct"] + 1.5, i, f"{r['taux_realisation_pct']:.1f}%{note}", va="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax4.set_xlim(0, 118)
    ax4.legend(fontsize=8.0, loc="lower right")
    fig.text(0.585, 0.015, "* Moins de 3 mois d'objectifs valides (Oran M03 : Jan NULL ; Sétif M06 : Jan absent)", fontsize=7.6, color=SLATE, style="italic")

    out = os.path.join(OUT_DIR, "dashboard_overview.png")
    fig.savefig(out, dpi=180, facecolor="#F1F5F9")
    plt.close(fig)
    print("Saved:", out)


def make_olap_screenshots(res):
    # OLAP 1: ROLL-UP (Monthly -> Quarterly)
    monthly = pd.DataFrame(res["olap_monthly"])
    quarterly = pd.DataFrame(res["olap_quarterly"])
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.0), gridspec_kw={"width_ratios": [1.35, 1]})
    fig.suptitle("OLAP 1 — ROLL-UP : Agrégation du niveau Mensuel vers le niveau Trimestriel", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)

    b1 = ax1.bar(monthly["nom_mois"], monthly["ca_net"] / 1e6, color=[NAVY, BLUE, TEAL, "#94A3B8"])
    ax1.set_title("Avant Roll-up : Niveau MOIS", fontsize=10.8, fontweight="bold", color=NAVY)
    ax1.set_ylabel("CA Net (Millions DA)")
    ax1.grid(axis="y", ls="--", alpha=0.4); ax1.set_axisbelow(True)
    for bar, (_, r) in zip(b1, monthly.iterrows()):
        ax1.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.14,
                 f"{r['ca_net']/1e6:.2f} M\n({int(r['nb_cmd'])} cmd)", ha="center", va="bottom", fontsize=8.3, fontweight="bold")
    ax1.set_ylim(0, monthly["ca_net"].max() / 1e6 * 1.25)

    b2 = ax2.bar(quarterly["trimestre"], quarterly["ca_net"] / 1e6, color=[NAVY, "#94A3B8"], width=0.5)
    ax2.set_title("Après Roll-up : Niveau TRIMESTRE", fontsize=10.8, fontweight="bold", color=TEAL)
    ax2.set_ylabel("CA Net (Millions DA)")
    ax2.grid(axis="y", ls="--", alpha=0.4); ax2.set_axisbelow(True)
    for bar, (_, r) in zip(b2, quarterly.iterrows()):
        lbl = f"{r['ca_net']/1e6:.2f} M DA\n({int(r['nb_cmd'])} cmd, {int(r['quantite'])} u.)"
        if "T2" in r["trimestre"]:
            lbl += "\n(partiel)"
        ax2.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.3, lbl, ha="center", va="bottom", fontsize=8.6, fontweight="bold")
    ax2.set_ylim(0, quarterly["ca_net"].max() / 1e6 * 1.25)
    fig.text(0.5, 0.02, "Dimensions : Dim_Date (mois → trimestre)  •  Mesure : CA Net (M2)", ha="center", fontsize=9, color=SLATE)
    fig.tight_layout(rect=[0, 0.04, 1, 0.93])
    fig.savefig(os.path.join(OUT_DIR, "olap_1_rollup.png"))
    plt.close(fig)

    # OLAP 2: DRILL-DOWN (Quarterly T1 -> Monthly detail with trend line)
    m_t1 = monthly[monthly["trimestre"] == "T1 2026"].copy()
    fig, ax = plt.subplots(figsize=(11.5, 4.8))
    fig.suptitle("OLAP 2 — DRILL-DOWN : Décomposition de T1 2026 (15,01 M DA) par Mois", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)
    ax.bar(m_t1["nom_mois"], m_t1["ca_net"] / 1e6, color=[TEAL, CORAL, BLUE], width=0.5, label="CA Net mensuel (M DA)")
    ax.plot(m_t1["nom_mois"], m_t1["ca_net"] / 1e6, color=NAVY, marker="o", lw=2.2, markersize=8)
    ax.axhline(m_t1["ca_net"].mean() / 1e6, color=AMBER, ls="--", lw=1.4, label=f"Moyenne mensuelle T1 ({m_t1['ca_net'].mean()/1e6:.2f} M DA)")
    for i, (_, r) in enumerate(m_t1.iterrows()):
        delta = "" if i == 0 else f"\n({(r['ca_net']-m_t1.iloc[i-1]['ca_net'])/m_t1.iloc[i-1]['ca_net']*100:+.1f}% vs m-1)"
        ax.text(i, r["ca_net"] / 1e6 + 0.18, f"{r['ca_net']/1e6:.2f} M DA{delta}", ha="center", va="bottom", fontsize=9.0, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.85), zorder=5)
    ax.set_ylabel("CA Net (Millions DA)")
    ax.set_ylim(0, m_t1["ca_net"].max() / 1e6 * 1.25)
    ax.grid(axis="y", ls="--", alpha=0.4); ax.set_axisbelow(True)
    ax.legend(fontsize=9)
    fig.text(0.5, 0.02, "Dimensions : Dim_Date (trimestre → mois)  •  Janvier = pic (6,69 M), Février = creux (−50,1%), Mars = rebond (+48,8%)", ha="center", fontsize=8.8, color=SLATE)
    fig.tight_layout(rect=[0, 0.05, 1, 0.93])
    fig.savefig(os.path.join(OUT_DIR, "olap_2_drilldown.png"))
    plt.close(fig)

    # OLAP 3: SLICE (Magasin M01 - Alger Centre)
    sl = pd.DataFrame(res["olap_slice_m01"])
    piv_sl = sl.pivot(index="nom_mois", columns="categorie", values="ca_net").fillna(0)
    order_m = [m for m in ["Janvier", "Février", "Mars", "Avril"] if m in piv_sl.index]
    piv_sl = piv_sl.reindex(order_m)
    fig, ax = plt.subplots(figsize=(10.5, 4.9))
    fig.suptitle("OLAP 3 — SLICE : Filtrage sur le magasin M01 — Alger Centre (2,83 M DA)", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)
    piv_sl.div(1e6).plot(kind="bar", stacked=True, ax=ax, color=[TEAL, AMBER, BLUE], width=0.52)
    ax.set_ylabel("CA Net (Millions DA)")
    ax.set_xlabel("")
    ax.set_xticklabels(order_m, rotation=0, fontsize=9.8, fontweight="bold")
    ax.grid(axis="y", ls="--", alpha=0.4); ax.set_axisbelow(True)
    for i, m in enumerate(order_m):
        tot = piv_sl.loc[m].sum() / 1e6
        ax.text(i, tot + 0.04, f"{tot:.2f} M DA", ha="center", va="bottom", fontsize=9.2, fontweight="bold", color=NAVY)
    ax.set_ylim(0, piv_sl.sum(axis=1).max() / 1e6 * 1.22)
    ax.legend(title="Catégorie", fontsize=8.8)
    fig.text(0.5, 0.02, "Tranche fixe : Dim_Magasin = 'Alger Centre (M01)'  •  Croisement : Dim_Date (mois) × Dim_Produit (catégorie)", ha="center", fontsize=8.8, color=SLATE)
    fig.tight_layout(rect=[0, 0.05, 1, 0.93])
    fig.savefig(os.path.join(OUT_DIR, "olap_3_slice_m01.png"))
    plt.close(fig)

    # OLAP 4: DICE (Informatique × Centre M01/M02/M05 × T1 2026) + Oran declining highlight
    dice = pd.DataFrame(res["olap_dice_info_centre"])
    piv_d = dice.pivot(index="mois", columns="nom_magasin", values="ca_net").fillna(0) / 1e3
    con = duckdb.connect(DB_PATH, read_only=True)
    oran_cat = con.execute("""
        SELECT d.mois, p.categorie, ROUND(SUM(CASE WHEN v.est_payee THEN v.montant_net ELSE 0 END)/1e3, 2) AS ca_k
        FROM (SELECT DISTINCT mois FROM dim_date WHERE mois <= '2026-03') d
        CROSS JOIN (SELECT DISTINCT categorie FROM dim_produit) p
        LEFT JOIN (
            SELECT v.mois, pr.categorie, v.montant_net, v.est_payee
            FROM fact_ventes v JOIN dim_produit pr ON v.id_produit = pr.id_produit
            WHERE v.id_magasin = 'M03'
        ) v ON v.mois = d.mois AND v.categorie = p.categorie
        GROUP BY d.mois, p.categorie ORDER BY d.mois, p.categorie
    """).fetchdf()
    con.close()
    piv_oran = oran_cat.pivot(index="mois", columns="categorie", values="ca_k").fillna(0)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 5.0))
    fig.suptitle("OLAP 4 — DICE : Sous-cube Multi-critères & Détection de baisse (T1 2026)", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)
    piv_d.plot(kind="bar", ax=ax1, color=[NAVY, BLUE, TEAL], width=0.68)
    ax1.set_title("Dice A : Informatique × Région Centre × T1 2026", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_ylabel("CA Net (Milliers DA)")
    ax1.set_xticklabels(["Jan 2026", "Fév 2026", "Mar 2026"], rotation=0)
    ax1.grid(axis="y", ls="--", alpha=0.4); ax1.set_axisbelow(True)
    ax1.legend(title="Magasin", fontsize=8.3)

    piv_oran.plot(ax=ax2, marker="o", lw=2.3, markersize=7, color=[CORAL, AMBER, BLUE])
    ax2.set_title("Dice B (Partie 7.4) : Oran (M03) — Baisse continue", fontsize=10.5, fontweight="bold", color=CORAL)
    ax2.set_ylabel("CA Net (Milliers DA)")
    ax2.set_xticks(range(3)); ax2.set_xticklabels(["Jan 2026", "Fév 2026", "Mar 2026"])
    ax2.grid(ls="--", alpha=0.4)
    for col, color in [("Accessoires", CORAL), ("Bureautique", AMBER), ("Informatique", BLUE)]:
        if col in piv_oran.columns:
            for xi, v in enumerate(piv_oran[col].values):
                if col == "Accessoires" and "Bureautique" in piv_oran.columns and abs(v - piv_oran["Bureautique"].iloc[xi]) < 40:
                    ax2.text(xi - 0.10, v, f"{v:.0f} k", ha="right", va="center", fontsize=7.8, color=color, fontweight="bold")
                    continue
                if col == "Informatique" and v > 20:
                    yoff, va = -16, "top"
                else:
                    yoff, va = 12, "bottom"
                ax2.text(xi, v + yoff, f"{v:.0f} k", ha="center", va=va, fontsize=7.8, color=color, fontweight="bold")
    ax2.set_ylim(0, piv_oran.values.max() * 1.2)
    ax2.legend(title="Catégorie", fontsize=8.3)
    fig.text(0.5, 0.02, "À Oran (M03), Accessoires chute de −67,3% (336k → 167k → 110k DA) et Bureautique de −40,6% sur tout le T1 2026.", ha="center", fontsize=8.8, color=SLATE)
    fig.tight_layout(rect=[0, 0.05, 1, 0.93])
    fig.savefig(os.path.join(OUT_DIR, "olap_4_dice.png"))
    plt.close(fig)

    # OLAP 5: PIVOT (Magasin × Catégorie  vs  Catégorie × Magasin)
    piv = pd.DataFrame(res["olap_pivot_mag_cat"]).set_index("nom_magasin")[["Accessoires", "Bureautique", "Informatique"]] / 1e3
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.8, 5.6), gridspec_kw={"width_ratios": [1, 1.35]})
    fig.suptitle("OLAP 5 — PIVOT : Inversion des axes d'analyse (CA Net en k DA)", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)
    sns.heatmap(piv, annot=True, fmt=".0f", cmap="YlGnBu", ax=ax1, cbar_kws={"label": "k DA"}, linewidths=0.6)
    ax1.set_title("Vue 1 : Magasins (lignes) × Catégories (colonnes)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.set_xlabel(""); ax1.set_ylabel("")

    sns.heatmap(piv.T, annot=True, fmt=".0f", cmap="YlGnBu", ax=ax2, cbar_kws={"label": "k DA"}, linewidths=0.6)
    ax2.set_title("Vue 2 (Pivotée) : Catégories (lignes) × Magasins (colonnes)", fontsize=10.5, fontweight="bold", color=TEAL)
    ax2.set_xlabel(""); ax2.set_ylabel("")
    ax2.set_xticklabels(ax2.get_xticklabels(), rotation=28, ha="right", fontsize=8.5)
    fig.text(0.5, 0.02, "Dimensions croisées : Dim_Magasin ↔ Dim_Produit (catégorie)  •  Mesure : CA Net Payé (k DA)", ha="center", fontsize=8.8, color=SLATE)
    fig.tight_layout(rect=[0, 0.05, 1, 0.93])
    fig.savefig(os.path.join(OUT_DIR, "olap_5_pivot.png"))
    plt.close(fig)
    print("Saved OLAP 1-5 screenshots.")


def make_ops_quality_chart(res):
    audit = pd.read_csv(os.path.join(OUT_DIR, "audit_anomalies.csv"))
    stock = pd.DataFrame(res["stock_by_store"])
    web = pd.DataFrame(res["web_funnel"])

    fig, axes = plt.subplots(1, 3, figsize=(15.5, 4.9))
    fig.suptitle("Diagnostic Qualité des Données & Opérations Annexes (Stock & Web)", fontsize=13.5, fontweight="bold", color=NAVY, y=0.98)

    # Panel 1: Anomalies by severity
    sev_order = ["Critique", "Élevée", "Moyenne", "Faible"]
    sev_cnt = audit.groupby("Gravité").size().reindex(sev_order).fillna(0)
    cols = [CORAL, AMBER, BLUE, TEAL]
    bars = axes[0].bar(sev_cnt.index, sev_cnt.values, color=cols)
    axes[0].set_title(f"Anomalies détectées ({len(audit)} règles / {int(audit['Nb cas'].sum())} cas)", fontsize=10.2, fontweight="bold", color=NAVY)
    axes[0].set_ylabel("Nb types d'anomalies")
    axes[0].grid(axis="y", ls="--", alpha=0.4); axes[0].set_axisbelow(True)
    for b in bars:
        axes[0].text(b.get_x() + b.get_width() / 2, b.get_height() + 0.3, f"{int(b.get_height())}", ha="center", fontweight="bold", fontsize=9.5)
    axes[0].set_ylim(0, sev_cnt.max() * 1.25)

    # Panel 2: Stock net balance
    s_cols = [CORAL if v < 0 else TEAL for v in stock["solde_net"]]
    axes[1].barh(stock["nom_magasin"], stock["solde_net"], color=s_cols)
    axes[1].axvline(0, color=NAVY, lw=1.0)
    axes[1].set_title("Solde net des mouvements de stock (unités)", fontsize=10.2, fontweight="bold", color=NAVY)
    axes[1].grid(axis="x", ls="--", alpha=0.4); axes[1].set_axisbelow(True)
    for i, v in enumerate(stock["solde_net"]):
        off = -5 if v < 0 else 5
        ha = "right" if v < 0 else "left"
        axes[1].text(v + off, i, f"{int(v):+d}", va="center", ha=ha, fontsize=8.0, fontweight="bold", color=NAVY)
    axes[1].set_xlim(stock["solde_net"].min() * 1.32, stock["solde_net"].max() * 1.32)

    # Panel 3: Web funnel
    order_w = ["search", "view_product", "add_to_cart", "checkout"]
    labels_w = ["Recherche\n(search)", "Vue produit\n(view_product)", "Panier\n(add_to_cart)", "Checkout\n(checkout)"]
    wf = web.set_index("event_type").reindex(order_w)
    bw = axes[2].bar(labels_w, wf["nb_events"], color=[SLATE, BLUE, TEAL, NAVY])
    axes[2].set_title("Funnel digital (Interactions_Web nettoyé)", fontsize=10.2, fontweight="bold", color=NAVY)
    axes[2].set_ylabel("Nombre d'événements")
    axes[2].grid(axis="y", ls="--", alpha=0.4); axes[2].set_axisbelow(True)
    for b, (_, r) in zip(bw, wf.iterrows()):
        axes[2].text(b.get_x() + b.get_width() / 2, b.get_height() + 2, f"{int(r['nb_events'])}\n({int(r['clients_uniques'])} cli.)", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    axes[2].set_ylim(0, wf["nb_events"].max() * 1.25)

    fig.tight_layout(rect=[0, 0.02, 1, 0.93])
    out = os.path.join(OUT_DIR, "chart_quality_stock_pay.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)


def make_interactive_html():
    """Creates a completely self-contained interactive BI HTML dashboard using embedded Plotly.js."""
    con = duckdb.connect(DB_PATH, read_only=True)
    df_v = con.execute("""
        SELECT
            v.id_ligne, v.id_commande, d.mois, d.nom_mois, d.trimestre,
            v.id_magasin, m.nom_magasin, m.region,
            p.categorie, p.id_produit,
            v.quantite, v.montant_brut, v.montant_net,
            v.statut
        FROM fact_ventes v
        JOIN dim_date d ON v.date_key = d.date_key
        JOIN dim_magasin m ON v.id_magasin = m.id_magasin
        JOIN dim_produit p ON v.id_produit = p.id_produit
    """).fetchdf()
    df_o = con.execute("""
        SELECT o.mois, o.id_magasin, m.nom_magasin, m.region, o.objectif_da
        FROM fact_objectifs o
        JOIN dim_magasin m ON o.id_magasin = m.id_magasin
    """).fetchdf()
    con.close()

    # Use plotly's bundled JS? Check if CDN or inline works cleanly (let's inline plotly.min.js so it works 100% offline!)
    import plotly
    plotly_js_path = os.path.join(os.path.dirname(plotly.__file__), "package_data", "plotly.min.js")
    with open(plotly_js_path, encoding="utf-8") as f:
        plotly_js = f.read()

    ventes_json = df_v.to_json(orient="records", force_ascii=False)
    obj_json = df_o.to_json(orient="records", force_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard BI — Analyse commerciale (Janvier–Avril 2026)</title>
<style>
  :root {{ --navy:#1B365D; --blue:#2B6CB0; --teal:#0D9488; --amber:#D97706; --coral:#DC2626; --bg:#F1F5F9; --card:#FFFFFF; --border:#E2E8F0; --text:#1E293B; --muted:#64748B; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--text); padding: 20px; }}
  header {{ background: linear-gradient(135deg, var(--navy), var(--blue)); color: white; padding: 20px 26px; border-radius: 12px; margin-bottom: 18px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }}
  header h1 {{ font-size: 1.45rem; letter-spacing: -0.01em; }}
  header p {{ font-size: 0.85rem; opacity: 0.88; margin-top: 4px; }}
  .badge {{ background: rgba(255,255,255,0.16); padding: 6px 12px; border-radius: 999px; font-size: 0.78rem; font-weight: 600; }}
  .filters {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px 18px; margin-bottom: 18px; display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; align-items: end; }}
  .fgroup label {{ display: block; font-size: 0.74rem; font-weight: 700; color: var(--muted); text-transform: uppercase; margin-bottom: 5px; letter-spacing: 0.03em; }}
  .fgroup select {{ width: 100%; padding: 8px 10px; border: 1px solid #CBD5E1; border-radius: 7px; font-size: 0.88rem; background: #FFF; color: var(--text); }}
  .btn-reset {{ padding: 8px 14px; border: none; border-radius: 7px; background: var(--navy); color: white; font-weight: 600; cursor: pointer; font-size: 0.86rem; }}
  .btn-reset:hover {{ background: var(--blue); }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 14px; margin-bottom: 18px; }}
  .kpi {{ background: var(--card); border: 1px solid var(--border); border-top: 4px solid var(--navy); border-radius: 10px; padding: 16px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }}
  .kpi.teal {{ border-top-color: var(--teal); }} .kpi.blue {{ border-top-color: var(--blue); }} .kpi.amber {{ border-top-color: var(--amber); }} .kpi.coral {{ border-top-color: var(--coral); }}
  .kpi-lbl {{ font-size: 0.73rem; font-weight: 700; color: var(--muted); text-transform: uppercase; letter-spacing: 0.03em; }}
  .kpi-val {{ font-size: 1.55rem; font-weight: 800; color: var(--navy); margin: 6px 0 4px; }}
  .kpi-sub {{ font-size: 0.77rem; color: var(--muted); }}
  .grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 16px; margin-bottom: 16px; }}
  .card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 16px; box-shadow: 0 1px 3px rgba(0,0,0,0.04); }}
  .card h2 {{ font-size: 0.96rem; color: var(--navy); margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }}
  .card.full {{ grid-column: span 2; }}
  @media (max-width: 980px) {{ .grid {{ grid-template-columns: 1fr; }} .card.full {{ grid-column: span 1; }} }}
  .note {{ font-size: 0.76rem; color: var(--muted); margin-top: 8px; }}
  .toggle-btn {{ font-size: 0.75rem; padding: 4px 10px; border-radius: 6px; border: 1px solid var(--blue); color: var(--blue); background: #EFF6FF; cursor: pointer; font-weight: 600; }}
</style>
<script>{plotly_js}</script>
</head>
<body>
<header>
  <div>
    <h1>Analyse décisionnelle commerciale — Dashboard interactif BI</h1>
    <p>M2 IA · Université M'hamed Bougara de Boumerdes · Schéma en constellation DuckDB (Python / Plotly offline)</p>
  </div>
  <span class="badge">Données nettoyées · 0 orphelin · Remise Accessoires 120% neutralisée</span>
</header>

<section class="filters">
  <div class="fgroup">
    <label for="f-statut">Périmètre commandes</label>
    <select id="f-statut">
      <option value="PAYEE" selected>Confirmées uniquement (Payée)</option>
      <option value="NON_ANNULEE">Non annulées (Payée + En attente)</option>
    </select>
  </div>
  <div class="fgroup">
    <label for="f-mois">Mois (Slice / Dice)</label>
    <select id="f-mois">
      <option value="ALL">Tous les mois (T1 + Avr)</option>
      <option value="2026-01">Janvier 2026 (2026-01)</option>
      <option value="2026-02">Février 2026 (2026-02)</option>
      <option value="2026-03">Mars 2026 (2026-03)</option>
      <option value="2026-04">Avril 2026 (2026-04 — hors cible)</option>
    </select>
  </div>
  <div class="fgroup">
    <label for="f-region">Région</label>
    <select id="f-region">
      <option value="ALL">Toutes régions</option>
      <option value="Centre">Centre</option>
      <option value="Est">Est</option>
      <option value="Ouest">Ouest</option>
    </select>
  </div>
  <div class="fgroup">
    <label for="f-mag">Magasin (Slice)</label>
    <select id="f-mag">
      <option value="ALL">Tous magasins</option>
    </select>
  </div>
  <div class="fgroup">
    <label for="f-cat">Catégorie (Dice)</label>
    <select id="f-cat">
      <option value="ALL">Toutes catégories</option>
      <option value="Accessoires">Accessoires</option>
      <option value="Bureautique">Bureautique</option>
      <option value="Informatique">Informatique</option>
    </select>
  </div>
  <div>
    <button class="btn-reset" onclick="resetFilters()">Réinitialiser filtres</button>
  </div>
</section>

<section class="kpis">
  <div class="kpi"><div class="kpi-lbl">CA Net (M2)</div><div class="kpi-val" id="k-canet">—</div><div class="kpi-sub" id="k-cabrut">—</div></div>
  <div class="kpi blue"><div class="kpi-lbl">Commandes valides (M4)</div><div class="kpi-val" id="k-cmd">—</div><div class="kpi-sub">ID commandes distincts</div></div>
  <div class="kpi teal"><div class="kpi-lbl">Quantité vendue (M3)</div><div class="kpi-val" id="k-qty">—</div><div class="kpi-sub">Unités vendues (q &gt; 0)</div></div>
  <div class="kpi amber"><div class="kpi-lbl">Panier moyen net (M5)</div><div class="kpi-val" id="k-pm">—</div><div class="kpi-sub">CA net / nb commandes</div></div>
  <div class="kpi coral"><div class="kpi-lbl">Taux réalisation obj. (M6)</div><div class="kpi-val" id="k-taux">—</div><div class="kpi-sub" id="k-obj">—</div></div>
</section>

<section class="grid">
  <div class="card">
    <h2>Évolution temporelle <button class="toggle-btn" id="btn-gran" onclick="toggleGranularity()">Roll-up → Trimestre</button></h2>
    <div id="ch-time" style="height:310px;"></div>
  </div>
  <div class="card">
    <h2>Performance par catégorie (CA Brut vs CA Net)</h2>
    <div id="ch-cat" style="height:310px;"></div>
  </div>
  <div class="card">
    <h2>CA Net par magasin</h2>
    <div id="ch-store" style="height:320px;"></div>
  </div>
  <div class="card">
    <h2>Taux de réalisation des objectifs par magasin (%)</h2>
    <div id="ch-taux" style="height:320px;"></div>
  </div>
  <div class="card full">
    <h2>Matrice OLAP interactive <button class="toggle-btn" id="btn-piv" onclick="togglePivot()">Pivoter axes (Cat × Mag)</button></h2>
    <div id="ch-pivot" style="height:340px;"></div>
    <p class="note">Note : le taux de réalisation compare uniquement les paires (mois, magasin) disposant d'un objectif valide dans Fact_Objectifs (M-04 invalide et M03 NULL en 2026-01 exclus, avril 2026 hors cible).</p>
  </div>
</section>

<script>
const VENTES = {ventes_json};
const OBJECTIFS = {obj_json};
let granularity = "MOIS";
let pivotTransposed = false;

const magMap = [...new Map(VENTES.map(d => [d.id_magasin, d.nom_magasin])).entries()].sort();
const selMag = document.getElementById("f-mag");
magMap.forEach(([id, nm]) => {{
  const o = document.createElement("option");
  o.value = id; o.textContent = `${{id}} — ${{nm}}`;
  selMag.appendChild(o);
}});

function fmtDA(v) {{
  if (v >= 1e6) return (v/1e6).toFixed(2) + " M DA";
  if (v >= 1e3) return (v/1e3).toFixed(0) + " k DA";
  return Math.round(v).toLocaleString("fr-FR") + " DA";
}}

function resetFilters() {{
  document.getElementById("f-statut").value = "PAYEE";
  document.getElementById("f-mois").value = "ALL";
  document.getElementById("f-region").value = "ALL";
  document.getElementById("f-mag").value = "ALL";
  document.getElementById("f-cat").value = "ALL";
  render();
}}

function toggleGranularity() {{
  granularity = granularity === "MOIS" ? "TRIMESTRE" : "MOIS";
  document.getElementById("btn-gran").textContent = granularity === "MOIS" ? "Roll-up → Trimestre" : "Drill-down → Mois";
  render();
}}

function togglePivot() {{
  pivotTransposed = !pivotTransposed;
  document.getElementById("btn-piv").textContent = pivotTransposed ? "Pivoter axes (Mag × Cat)" : "Pivoter axes (Cat × Mag)";
  render();
}}

function render() {{
  const st = document.getElementById("f-statut").value;
  const fMois = document.getElementById("f-mois").value;
  const fReg = document.getElementById("f-region").value;
  const fMag = document.getElementById("f-mag").value;
  const fCat = document.getElementById("f-cat").value;

  const data = VENTES.filter(r => {{
    if (st === "PAYEE" && r.statut !== "Payée") return false;
    if (st === "NON_ANNULEE" && r.statut === "Annulée") return false;
    if (fMois !== "ALL" && r.mois !== fMois) return false;
    if (fReg !== "ALL" && r.region !== fReg) return false;
    if (fMag !== "ALL" && r.id_magasin !== fMag) return false;
    if (fCat !== "ALL" && r.categorie !== fCat) return false;
    return true;
  }});

  const objF = OBJECTIFS.filter(o => {{
    if (fMois !== "ALL" && o.mois !== fMois) return false;
    if (fReg !== "ALL" && o.region !== fReg) return false;
    if (fMag !== "ALL" && o.id_magasin !== fMag) return false;
    return true;
  }});
  const objKeySet = new Set(objF.map(o => o.mois + "|" + o.id_magasin));

  // KPIs
  const caNet = data.reduce((s, r) => s + r.montant_net, 0);
  const caBrut = data.reduce((s, r) => s + r.montant_brut, 0);
  const qty = data.reduce((s, r) => s + r.quantite, 0);
  const cmdSet = new Set(data.map(r => r.id_commande));
  const nbCmd = cmdSet.size;
  const pm = nbCmd > 0 ? caNet / nbCmd : 0;

  const objSum = objF.reduce((s, o) => s + o.objectif_da, 0);
  const caComp = data.filter(r => objKeySet.has(r.mois + "|" + r.id_magasin)).reduce((s, r) => s + r.montant_net, 0);
  const taux = (objSum > 0 && fCat === "ALL") ? (100 * caComp / objSum) : null;

  document.getElementById("k-canet").textContent = fmtDA(caNet);
  document.getElementById("k-cabrut").textContent = "CA brut : " + fmtDA(caBrut);
  document.getElementById("k-cmd").textContent = nbCmd.toLocaleString("fr-FR");
  document.getElementById("k-qty").textContent = qty.toLocaleString("fr-FR") + " u.";
  document.getElementById("k-pm").textContent = fmtDA(pm);
  if (taux !== null) {{
    document.getElementById("k-taux").textContent = taux.toFixed(1) + " %";
    document.getElementById("k-obj").textContent = "Cible : " + fmtDA(objSum) + ` (${{objF.length}} paires)`;
  }} else {{
    document.getElementById("k-taux").textContent = "N/A";
    document.getElementById("k-obj").textContent = fCat !== "ALL" ? "Objectifs non ventilés par catégorie" : "Aucun objectif sur ce filtre";
  }}

  // Time chart
  const gKey = granularity === "MOIS" ? "mois" : "trimestre";
  const timeAgg = {{}};
  const timeCompAgg = {{}};
  data.forEach(r => {{
    timeAgg[r[gKey]] = (timeAgg[r[gKey]] || 0) + r.montant_net;
    if (granularity === "MOIS" && objKeySet.has(r.mois + "|" + r.id_magasin)) {{
      timeCompAgg[r.mois] = (timeCompAgg[r.mois] || 0) + r.montant_net;
    }}
  }});
  const tLabels = Object.keys(timeAgg).sort();
  const objTime = {{}};
  if (granularity === "MOIS" && fCat === "ALL") {{
    objF.forEach(o => {{ objTime[o.mois] = (objTime[o.mois] || 0) + o.objectif_da; }});
  }}
  const tracesTime = [];
  if (granularity === "MOIS" && fCat === "ALL") {{
    tracesTime.push({{ x: tLabels, y: tLabels.map(k => timeAgg[k]), name: "CA Net total (DA)", type: "bar", marker: {{ color: "#CBD5E1" }} }});
    tracesTime.push({{ x: tLabels, y: tLabels.map(k => timeCompAgg[k] || 0), name: "CA Net comparable (DA)", type: "bar", marker: {{ color: "#1B365D" }} }});
    if (objF.length > 0) {{
      tracesTime.push({{ x: tLabels, y: tLabels.map(k => objTime[k] || null), name: "Objectif (DA)", type: "scatter", mode: "lines+markers", line: {{ color: "#D97706", width: 2.5 }} }});
    }}
  }} else {{
    const lbl = granularity === "MOIS" ? "CA Net total — filtre catégorie (DA)" : "CA Net total (DA)";
    tracesTime.push({{ x: tLabels, y: tLabels.map(k => timeAgg[k]), name: lbl, type: "bar", marker: {{ color: "#1B365D" }} }});
  }}
  Plotly.newPlot("ch-time", tracesTime, {{ barmode: "group", margin: {{ t: 15, r: 15, l: 55, b: 40 }}, legend: {{ orientation: "h", y: 1.13 }}, yaxis: {{ title: "DA" }} }}, {{ responsive: true }});

  // Category chart
  const cats = ["Accessoires", "Bureautique", "Informatique"];
  const cBrut = {{}}, cNet = {{}}, cQty = {{}};
  data.forEach(r => {{
    cBrut[r.categorie] = (cBrut[r.categorie] || 0) + r.montant_brut;
    cNet[r.categorie] = (cNet[r.categorie] || 0) + r.montant_net;
    cQty[r.categorie] = (cQty[r.categorie] || 0) + r.quantite;
  }});
  Plotly.newPlot("ch-cat", [
    {{ x: cats, y: cats.map(c => cBrut[c] || 0), name: "CA Brut", type: "bar", marker: {{ color: "#CBD5E1" }} }},
    {{ x: cats, y: cats.map(c => cNet[c] || 0), name: "CA Net", type: "bar", marker: {{ color: ["#0D9488", "#D97706", "#2B6CB0"] }},
       text: cats.map(c => `${{cQty[c] || 0}} u.`), textposition: "outside" }}
  ], {{ barmode: "group", margin: {{ t: 25, r: 15, l: 55, b: 35 }}, legend: {{ orientation: "h", y: 1.14 }}, yaxis: {{ title: "DA" }} }}, {{ responsive: true }});

  // Store CA chart
  const stAgg = {{}};
  data.forEach(r => {{ stAgg[r.nom_magasin] = (stAgg[r.nom_magasin] || 0) + r.montant_net; }});
  const stSorted = Object.entries(stAgg).sort((a, b) => a[1] - b[1]);
  Plotly.newPlot("ch-store", [{{
    y: stSorted.map(d => d[0]), x: stSorted.map(d => d[1]), type: "bar", orientation: "h",
    marker: {{ color: "#2B6CB0" }}, text: stSorted.map(d => fmtDA(d[1])), textposition: "outside"
  }}], {{ margin: {{ t: 10, r: 65, l: 105, b: 40 }}, xaxis: {{ title: "CA Net (DA)" }} }}, {{ responsive: true }});

  // Store Taux chart
  const stObj = {{}}, stComp = {{}};
  objF.forEach(o => {{ stObj[o.nom_magasin] = (stObj[o.nom_magasin] || 0) + o.objectif_da; }});
  data.forEach(r => {{ if (objKeySet.has(r.mois + "|" + r.id_magasin)) stComp[r.nom_magasin] = (stComp[r.nom_magasin] || 0) + r.montant_net; }});
  const hasTaux = fCat === "ALL";
  const txRows = Object.keys(stObj).map(nm => [nm, hasTaux ? 100 * (stComp[nm] || 0) / stObj[nm] : null]).sort((a, b) => (a[1] ?? -1) - (b[1] ?? -1));
  const txX = txRows.map(d => hasTaux ? d[1] : 0);
  const txText = txRows.map(d => hasTaux ? d[1].toFixed(1) + "%" : "N/A");
  Plotly.newPlot("ch-taux", [{{
    y: txRows.map(d => d[0]), x: txX, type: "bar", orientation: "h",
    marker: {{ color: hasTaux ? txRows.map(d => d[1] >= 75 ? "#0D9488" : (d[1] >= 45 ? "#D97706" : "#DC2626")) : "#CBD5E1" }},
    text: txText, textposition: "outside", cliponaxis: false
  }}], {{ margin: {{ t: 10, r: 50, l: 105, b: 40 }}, xaxis: {{ title: "Taux (%)", range: hasTaux ? undefined : [0, 110] }},
          shapes: hasTaux ? [{{ type: "line", x0: 100, x1: 100, y0: -0.5, y1: Math.max(txRows.length - 0.5, 0.5), line: {{ color: "#1B365D", dash: "dash", width: 1.5 }} }}] : [] }}, {{ responsive: true }});

  // Pivot heatmap
  const magsPresent = [...new Set(data.map(r => r.nom_magasin))].sort();
  const zMat = magsPresent.map(m => cats.map(c => data.filter(r => r.nom_magasin === m && r.categorie === c).reduce((s, r) => s + r.montant_net, 0) / 1000));
  const zDisp = pivotTransposed ? cats.map((_, ci) => magsPresent.map((_, mi) => zMat[mi][ci])) : zMat;
  const xLab = pivotTransposed ? magsPresent : cats;
  const yLab = pivotTransposed ? cats : magsPresent;
  Plotly.newPlot("ch-pivot", [{{
    z: zDisp, x: xLab, y: yLab, type: "heatmap", colorscale: "YlGnBu",
    text: zDisp.map(row => row.map(v => Math.round(v).toLocaleString("fr-FR") + " k")),
    texttemplate: "%{{text}}", hovertemplate: "%{{y}} × %{{x}} : %{{z:.1f}} k DA<extra></extra>"
  }}], {{ margin: {{ t: 15, r: 20, l: 110, b: 55 }} }}, {{ responsive: true }});
}}

["f-statut", "f-mois", "f-region", "f-mag", "f-cat"].forEach(id => document.getElementById(id).addEventListener("change", render));
render();
</script>
</body>
</html>
"""
    out = os.path.join(OUT_DIR, "dashboard_interactif.html")
    with open(out, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Saved: {out} ({len(html)/1e6:.2f} MB)")


def main():
    with open(os.path.join(OUT_DIR, "analysis_results.json"), encoding="utf-8") as f:
        res = json.load(f)
    make_schema_diagram()
    make_dashboard_overview(res)
    make_olap_screenshots(res)
    make_ops_quality_chart(res)
    make_interactive_html()


if __name__ == "__main__":
    main()
