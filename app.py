# =============================================================================
# MINEBALANCE — Streamlit Web App  (versión auditada)
# Net Smelter Return · Monte Carlo · Factor de Corrección Adaptativo
# Universidad Nacional del Altiplano — Ingeniería de Minas — 9no Semestre 2026
# Autor: Machaca Espinoza, Jkacson Ruso
#
# FÓRMULAS VERIFICADAS CONTRA:
#   - SME Mining Engineering Handbook, 3ra Ed., Cap. 5.2
#   - Hustrulid & Kuchta (2006), Open Pit Mine Planning and Design
#   - Pitard F.F. (1993), Pierre Gy's Sampling Theory
#   - Memoria de Cálculo del proyecto (resultados cruzados)
#
# CORRECCIONES RESPECTO A VERSIÓN ANTERIOR:
#   BUG 1 CORREGIDO: recuperaciones Monte Carlo ahora con cap superior (≤ 0.99)
#                    evita que Rec_Au/Ag supere 100%, lo que es físicamente imposible.
#   BUG 2 CORREGIDO: lógica de decisión ahora exige NSR > 0 antes de enviar a planta.
#                    Antes podía enviar a cianuración con NSR negativo si era
#                    "menos negativo" que heap leach.
#   MEJORA: σ_Ag documentada como 15 % de L̂_Ag (Pitard 1993, error de muestreo Ag).
#   MEJORA: descripciones técnicas en todos los gráficos.
#   MEJORA: Correlación de Spearman añadida junto a Pearson para robustez.
# =============================================================================

import streamlit as st
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.gridspec import GridSpec
from scipy.stats import spearmanr
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import warnings
import io
import datetime

warnings.filterwarnings("ignore")

st.set_page_config(
    page_title="MineBalance",
    page_icon="⛏️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Colores globales ───────────────────────────────────────────────────────────
COLOR_CYAN   = "#00C6FF"
COLOR_HEAP   = "#FFB347"
COLOR_DUMP   = "#FF6B6B"
COLOR_GREEN  = "#00E676"
COLOR_YELLOW = "#FFD600"
COLOR_RED    = "#D50000"
COLOR_ACCENT = "#7C4DFF"

STYLE = {
    "figure.facecolor": "#0E1117", "axes.facecolor": "#1E2130",
    "axes.edgecolor": "#3A3F58",   "axes.labelcolor": "#C9D1E0",
    "axes.titlecolor": "#FFFFFF",  "xtick.color": "#C9D1E0",
    "ytick.color": "#C9D1E0",      "text.color": "#C9D1E0",
    "grid.color": "#2E3450",       "grid.linestyle": "--",
    "grid.alpha": 0.5,             "legend.facecolor": "#1E2130",
    "legend.edgecolor": "#3A3F58",
}
plt.rcParams.update(STYLE)

EXCEL_HEADER = "1F4E79"
EXCEL_GREEN  = "C6EFCE"
EXCEL_YELLOW = "FFEB9C"
EXCEL_RED    = "FFC7CE"

# =============================================================================
# SECCIÓN 1 — FUNCIONES DE CÁLCULO (fórmulas verificadas)
# =============================================================================

def calc_corrected_grades(grade_au: float, grade_ag: float, fc_lab: float):
    """
    Aplica el Factor de Corrección de la Labor (FC_lab) a las leyes estimadas.

    L_Au,c = L̂_Au × FC_lab
    L_Ag,c = L̂_Ag × FC_lab

    FC_lab < 1 → el muestreo sobreestima la ley (sesgo positivo).
    FC_lab > 1 → el muestreo subestima la ley (sesgo negativo).
    FC_lab = 1 → muestreo sin sesgo sistemático.

    Referencia: Pitard (1993), Carrasco & Jélvez (2012).
    """
    return grade_au * fc_lab, grade_ag * fc_lab


def calc_nsr(tonnage, grade_au, grade_ag, rec_au, rec_ag,
             price_au, price_ag, deduction_frac, cost_process, cost_transport):
    """
    Calcula el Net Smelter Return (NSR) por volquete para una ruta de procesamiento.

    Fórmula completa:
        IB_Au   = T × L_Au,c × Rec_Au × P_Au          [ingreso bruto oro, $]
        IB_Ag   = T × L_Ag,c × Rec_Ag × P_Ag          [ingreso bruto plata, $]
        I_neto  = (IB_Au + IB_Ag) × (1 − D_f)         [ingreso neto tras deducción, $]
        C_total = T × (C_p + C_t)                      [costo total proceso + transporte, $]
        NSR     = I_neto − C_total                     [$]

    Deducción D_f: descuento por fundición, refinación y tratamiento (3–10 %).
    Aplicada sobre el ingreso bruto total, conforme a la práctica estándar de
    valoración NSR en mina (SME Handbook, Cap. 5.2; Hustrulid & Kuchta, 2006).

    Retorna: (NSR, IB_Au, IB_Ag, I_neto, C_total)
    """
    gross_au   = tonnage * grade_au * rec_au * price_au
    gross_ag   = tonnage * grade_ag * rec_ag * price_ag
    net_income = (gross_au + gross_ag) * (1.0 - deduction_frac)
    total_cost = tonnage * (cost_process + cost_transport)
    nsr        = net_income - total_cost
    return nsr, gross_au, gross_ag, net_income, total_cost


def calc_decision(nsr_cian: float, nsr_heap: float,
                  grade_au_corr: float,
                  cutoff_cian: float, cutoff_heap: float):
    """
    Decide el destino del volquete maximizando el NSR, con tres condiciones:

    1. CIANURACIÓN  → NSR_cian > 0  Y  NSR_cian ≥ NSR_heap  Y  L_Au,c ≥ CO_cian
    2. HEAP LEACH   → NSR_heap > 0  Y  L_Au,c ≥ CO_heap
    3. BOTADERO     → ninguna ruta es económicamente viable (NSR ≤ 0)

    CORRECCIÓN BUG v1: la versión anterior podía enviar a cianuración con NSR_cian < 0
    si era "menos negativo" que NSR_heap. Ahora se exige NSR > 0 para cualquier ruta.

    Cut-off grade: ley mínima para que la ruta cubra costos operativos.
    Es un parámetro de entrada, no calculado internamente.
    """
    if nsr_cian > 0 and nsr_cian >= nsr_heap and grade_au_corr >= cutoff_cian:
        return "CIANURACIÓN", nsr_cian
    elif nsr_heap > 0 and grade_au_corr >= cutoff_heap:
        return "HEAP LEACH", nsr_heap
    else:
        return "BOTADERO", 0.0


def monte_carlo(p: dict):
    """
    Simulación Monte Carlo del NSR con N iteraciones.

    Variables aleatorias modeladas:
      L_Au,i  ~ N(L_Au,c, σ_m)        truncada en [0, +∞)
                σ_m: error estándar del muestreo del frente (parámetro de entrada).

      L_Ag,i  ~ N(L_Ag,c, σ_Ag)       truncada en [0, +∞)
                σ_Ag = 0.15 × L̂_Ag   (CV=15 %, típico para muestreos de Ag en venas,
                                        Pitard 1993, Tabla 3.2).

      Rec_Au,cian,i ~ N(Rec_Au,cian, 0.03)  recortada en [0.50, 0.99]
      Rec_Ag,cian,i ~ N(Rec_Ag,cian, 0.04)  recortada en [0.40, 0.99]
      Rec_Au,heap,i ~ N(Rec_Au,heap, 0.05)  recortada en [0.30, 0.99]
      Rec_Ag,heap,i ~ N(Rec_Ag,heap, 0.06)  recortada en [0.10, 0.99]

      Desviaciones estándar de recuperación basadas en variabilidad metalúrgica
      típica (SME Handbook, Cap. 24; Napier-Munn et al. 1996).

    CORRECCIÓN BUG v1: recuperaciones ahora recortadas en [min, 0.99].
    Antes solo tenían cap inferior; podían superar el 100 %, lo que es
    físicamente imposible.

    Estadísticos calculados por distribución:
      Media, Desv. Std, P5, P10, P50, P90, P95, P(NSR > 0).
    """
    n   = p["n_simulations"]
    df  = p["deduction"] / 100.0
    T   = p["tonnage"]
    gau, gag = calc_corrected_grades(p["grade_au"], p["grade_ag"], p["fc_lab"])
    sigma_ag = p["grade_ag"] * 0.15      # CV=15% para Ag (Pitard 1993)

    rng = np.random.default_rng(2026)

    l_au = np.maximum(0.0, rng.normal(gau, p["sigma_m"], n))
    l_ag = np.maximum(0.0, rng.normal(gag, sigma_ag, n))

    # BUG CORREGIDO: clip en [min, 0.99] — recuperación no puede superar 99 %
    rec_au_c = np.clip(rng.normal(p["rec_au_cian"] / 100, 0.03, n), 0.50, 0.99)
    rec_ag_c = np.clip(rng.normal(p["rec_ag_cian"] / 100, 0.04, n), 0.40, 0.99)
    rec_au_h = np.clip(rng.normal(p["rec_au_heap"] / 100, 0.05, n), 0.30, 0.99)
    rec_ag_h = np.clip(rng.normal(p["rec_ag_heap"] / 100, 0.06, n), 0.10, 0.99)

    nsr_c = ((T * l_au * rec_au_c * p["price_au"] +
              T * l_ag * rec_ag_c * p["price_ag"]) * (1.0 - df)
             - T * (p["cost_cian"] + p["transport_cian"]))

    nsr_h = ((T * l_au * rec_au_h * p["price_au"] +
              T * l_ag * rec_ag_h * p["price_ag"]) * (1.0 - df)
             - T * (p["cost_heap"] + p["transport_heap"]))

    def stats(arr):
        return {
            "mean": float(np.mean(arr)),
            "std":  float(np.std(arr)),
            "p5":   float(np.percentile(arr, 5)),
            "p10":  float(np.percentile(arr, 10)),
            "p50":  float(np.percentile(arr, 50)),
            "p90":  float(np.percentile(arr, 90)),
            "p95":  float(np.percentile(arr, 95)),
            "prob_positive": float(np.mean(arr > 0)),
        }

    # Correlaciones de Pearson (sensibilidad lineal)
    pearson = {
        "Ley Au vs NSR Cian":  float(np.corrcoef(l_au, nsr_c)[0, 1]),
        "Ley Ag vs NSR Cian":  float(np.corrcoef(l_ag, nsr_c)[0, 1]),
        "Ley Au vs NSR Heap":  float(np.corrcoef(l_au, nsr_h)[0, 1]),
        "Ley Ag vs NSR Heap":  float(np.corrcoef(l_ag, nsr_h)[0, 1]),
        "Rec Au vs NSR Cian":  float(np.corrcoef(rec_au_c, nsr_c)[0, 1]),
        "Rec Au vs NSR Heap":  float(np.corrcoef(rec_au_h, nsr_h)[0, 1]),
    }

    # Correlaciones de Spearman (robusta ante no-linealidades y outliers)
    spearman = {
        "Ley Au vs NSR Cian":  float(spearmanr(l_au, nsr_c).statistic),
        "Ley Ag vs NSR Cian":  float(spearmanr(l_ag, nsr_c).statistic),
        "Ley Au vs NSR Heap":  float(spearmanr(l_au, nsr_h).statistic),
        "Ley Ag vs NSR Heap":  float(spearmanr(l_ag, nsr_h).statistic),
        "Rec Au vs NSR Cian":  float(spearmanr(rec_au_c, nsr_c).statistic),
        "Rec Au vs NSR Heap":  float(spearmanr(rec_au_h, nsr_h).statistic),
    }

    return {
        "n": n,
        "l_au_sim": l_au,
        "l_ag_sim": l_ag,
        "nsr_cian": nsr_c,
        "nsr_heap": nsr_h,
        "stats_cian": stats(nsr_c),
        "stats_heap": stats(nsr_h),
        "stats_au":   stats(l_au),
        "prob_above_co_cian": float(np.mean(l_au >= p["cutoff_cian"])),
        "prob_above_co_heap": float(np.mean(l_au >= p["cutoff_heap"])),
        "pearson":  pearson,
        "spearman": spearman,
        "sigma_ag_used": sigma_ag,
    }


def calc_guard_balance(p: dict, n_trucks: int):
    """
    Simula el balance económico de una guardia completa con K volquetes.

    Para cada volquete k:
      - Tonelaje T_k  ~ Uniforme(0.90·T, 1.10·T)  [variación real de llenado ±10 %]
      - Ley L_Au,k    ~ N(L_Au,c, σ_m), truncada en [0, +∞)
      - Ley L_Ag,k    ~ N(L_Ag,c, σ_Ag), truncada en [0, +∞)

    Se calcula:
      - NSR_opt,k  = NSR si se tomara la decisión óptima del sistema
      - NSR_real,k = NSR según la decisión real simulada del operador

    La decisión "real" simula que el operador no siempre sigue la recomendación:
      · Si L_Au ≥ CO_cian → 55 % Cian / 35 % Heap / 10 % Botadero
      · Si L_Au ≥ CO_heap → 70 % Heap / 30 % Botadero
      · Caso contrario    → 100 % Botadero (correcto)

    Métricas de guardia:
      NSR_total_opt  = Σ NSR_opt,k
      NSR_total_real = Σ NSR_real,k
      Valor_no_capturado = NSR_total_opt − NSR_total_real
      Eficiencia (%) = NSR_total_real / NSR_total_opt × 100

      Metal fino Au  = Σ T_k × L_Au,k × Rec_Au,ruta_real,k   [gramos]
      Metal fino Ag  = Σ T_k × L_Ag,k × Rec_Ag,ruta_real,k   [gramos]
    """
    rng     = np.random.default_rng(42)
    gau, gag = calc_corrected_grades(p["grade_au"], p["grade_ag"], p["fc_lab"])
    sigma_ag = p["grade_ag"] * 0.15
    df       = p["deduction"] / 100.0
    trucks   = []

    for k in range(n_trucks):
        t_k  = p["tonnage"] * rng.uniform(0.90, 1.10)
        l_au = max(0.0, rng.normal(gau, p["sigma_m"]))
        l_ag = max(0.0, rng.normal(gag, sigma_ag))

        nsr_c, *_ = calc_nsr(t_k, l_au, l_ag,
                              p["rec_au_cian"] / 100, p["rec_ag_cian"] / 100,
                              p["price_au"], p["price_ag"], df,
                              p["cost_cian"], p["transport_cian"])
        nsr_h, *_ = calc_nsr(t_k, l_au, l_ag,
                              p["rec_au_heap"] / 100, p["rec_ag_heap"] / 100,
                              p["price_au"], p["price_ag"], df,
                              p["cost_heap"], p["transport_heap"])

        dest_opt, nsr_opt = calc_decision(nsr_c, nsr_h, l_au,
                                          p["cutoff_cian"], p["cutoff_heap"])

        # Decisión real del operador (subóptima con cierta probabilidad)
        if l_au >= p["cutoff_cian"]:
            dest_real = rng.choice(["CIANURACIÓN", "HEAP LEACH", "BOTADERO"],
                                    p=[0.55, 0.35, 0.10])
        elif l_au >= p["cutoff_heap"]:
            dest_real = rng.choice(["HEAP LEACH", "BOTADERO"], p=[0.70, 0.30])
        else:
            dest_real = "BOTADERO"

        if dest_real == "CIANURACIÓN":
            nsr_real = nsr_c if nsr_c > 0 else 0.0
            rec_au_r, rec_ag_r = p["rec_au_cian"] / 100, p["rec_ag_cian"] / 100
        elif dest_real == "HEAP LEACH":
            nsr_real = nsr_h if nsr_h > 0 else 0.0
            rec_au_r, rec_ag_r = p["rec_au_heap"] / 100, p["rec_ag_heap"] / 100
        else:
            nsr_real  = 0.0
            rec_au_r  = rec_ag_r = 0.0

        trucks.append({
            "k": k + 1, "tonnage": t_k,
            "grade_au": l_au, "grade_ag": l_ag,
            "nsr_opt": nsr_opt, "nsr_real": nsr_real,
            "dest_opt": dest_opt, "dest_real": dest_real,
            "mf_au": t_k * l_au * rec_au_r,
            "mf_ag": t_k * l_ag * rec_ag_r,
        })

    nsr_opt_t  = sum(t["nsr_opt"]  for t in trucks)
    nsr_real_t = sum(t["nsr_real"] for t in trucks)
    eff = (nsr_real_t / nsr_opt_t * 100.0) if nsr_opt_t > 0 else 0.0
    dc  = {"CIANURACIÓN": 0, "HEAP LEACH": 0, "BOTADERO": 0}
    for t in trucks:
        dc[t["dest_opt"]] += 1

    return {
        "trucks":          trucks,
        "nsr_total_opt":   nsr_opt_t,
        "nsr_total_real":  nsr_real_t,
        "mf_au_total":     sum(t["mf_au"] for t in trucks),
        "mf_ag_total":     sum(t["mf_ag"] for t in trucks),
        "value_lost":      nsr_opt_t - nsr_real_t,
        "efficiency":      eff,
        "dest_counts":     dc,
    }


# =============================================================================
# SECCIÓN 2 — FUNCIONES DE GRÁFICOS (con descripciones técnicas)
# =============================================================================

def _caption(ax, text: str):
    """Añade descripción técnica debajo de un eje."""
    ax.annotate(text, xy=(0.5, -0.18), xycoords="axes fraction",
                ha="center", va="top", fontsize=7.5,
                color="#9AA3B8", style="italic",
                wrap=True)


def fig_nsr_histogram(mc: dict, p: dict):
    """
    Histograma de densidad del NSR simulado por Monte Carlo.
    Muestra la distribución completa de resultados posibles para cada ruta.
    """
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    fig.suptitle(
        "Fig. 1 — Distribución de Probabilidad del NSR (Monte Carlo)\n"
        "Cada barra representa la frecuencia relativa de ese rango de NSR "
        "sobre las N simulaciones.",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    descriptions = [
        ("Cianuración: el NSR refleja la variabilidad combinada de ley Au/Ag y recuperación CIL/CIP.\n"
         "La línea roja vertical indica el umbral de rentabilidad (NSR = 0)."),
        ("Heap Leach: costos fijos menores desplazan la distribución hacia la derecha;\n"
         "la mayor variabilidad de recuperación amplía la distribución respecto a cianuración."),
    ]

    for ax, key, label, color, skey, desc in [
        (axes[0], "nsr_cian", "Cianuración (CIL/CIP)", COLOR_CYAN, "stats_cian", descriptions[0]),
        (axes[1], "nsr_heap", "Heap Leach",             COLOR_HEAP, "stats_heap", descriptions[1]),
    ]:
        s = mc[skey]
        ax.hist(mc[key], bins=80, color=color, alpha=0.75, edgecolor="none", density=True)
        ax.axvline(s["mean"], color="white",       lw=1.5, ls="--", label=f"Media: ${s['mean']:,.0f}")
        ax.axvline(s["p10"],  color=COLOR_YELLOW,  lw=1.2, ls=":",  label=f"P10: ${s['p10']:,.0f}")
        ax.axvline(s["p90"],  color=COLOR_GREEN,   lw=1.2, ls=":",  label=f"P90: ${s['p90']:,.0f}")
        ax.axvline(0,         color=COLOR_RED,     lw=1.2, alpha=0.9, label="NSR = 0 (umbral)")
        ax.set_xlabel("NSR por volquete ($)", fontsize=9)
        ax.set_ylabel("Densidad de probabilidad", fontsize=9)
        ax.set_title(label, color=color, fontsize=10)
        ax.legend(fontsize=8)
        ax.grid(True, alpha=0.3)
        _caption(ax, desc)

    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return fig


def fig_cdf(mc: dict):
    """
    Función de Distribución Acumulada (CDF) del NSR.
    Permite leer directamente la probabilidad de no superar un NSR dado.
    """
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    fig.suptitle(
        "Fig. 2 — Función de Distribución Acumulada del NSR (CDF)\n"
        "La curva indica: P(NSR ≤ x). Leer horizontalmente en P10/P50/P90 "
        "da el rango de incertidumbre económica del volquete.",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    desc_c = ("P10 = pérdida esperada en el 10 % de peores escenarios.\n"
              "P90 = ganancia en el 10 % de mejores escenarios.")
    desc_h = ("El área bajo P(NSR > 0) representa la probabilidad de que el\n"
              "volquete sea rentable bajo heap leach.")

    for ax, key, label, color, desc in [
        (axes[0], "nsr_cian", "Cianuración", COLOR_CYAN, desc_c),
        (axes[1], "nsr_heap", "Heap Leach",  COLOR_HEAP, desc_h),
    ]:
        data = np.sort(mc[key])
        cp   = np.arange(1, len(data) + 1) / len(data)
        ax.plot(data, cp, color=color, lw=2.5)
        ax.axhline(0.10, color=COLOR_YELLOW, lw=1, ls="--", label="P10")
        ax.axhline(0.50, color="white",      lw=1, ls="--", label="P50 (mediana)")
        ax.axhline(0.90, color=COLOR_GREEN,  lw=1, ls="--", label="P90")
        ax.axvline(0,    color=COLOR_RED,    lw=1.2, alpha=0.8, label="NSR = 0")
        ax.set_xlabel("NSR ($)", fontsize=9)
        ax.set_ylabel("Probabilidad acumulada", fontsize=9)
        ax.set_title(label, color=color, fontsize=10)
        ax.legend(fontsize=8)
        ax.grid(True, alpha=0.3)
        _caption(ax, desc)

    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return fig


def fig_tornado(mc: dict):
    """
    Diagrama de tornado: correlaciones de Pearson y Spearman entre variables de entrada y NSR.
    Identifica las variables que más influyen en la variabilidad del resultado.
    """
    pearson  = mc["pearson"]
    spearman = mc["spearman"]
    keys = list(pearson.keys())
    vp   = [pearson[k]  for k in keys]
    vs   = [spearman[k] for k in keys]

    order = np.argsort(np.abs(vp))[::-1]
    keys  = [keys[i] for i in order]
    vp    = [vp[i]   for i in order]
    vs    = [vs[i]   for i in order]

    y     = np.arange(len(keys))
    fig, axes = plt.subplots(1, 2, figsize=(14, 5))
    fig.suptitle(
        "Fig. 3 — Diagrama de Tornado: Sensibilidad del NSR a las Variables de Entrada\n"
        "Izquierda: Correlación de Pearson (lineal). Derecha: Correlación de Spearman (rango, robusta).",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    for ax, vals, title, desc in [
        (axes[0], vp, "Pearson (lineal)",
         "Variable con mayor |r| domina la variabilidad del NSR.\n"
         "Barras azules = relación positiva. Barras rojas = relación inversa."),
        (axes[1], vs, "Spearman (rango, robusto)",
         "Spearman captura relaciones no lineales y es menos sensible a outliers.\n"
         "Si Pearson ≈ Spearman, la relación es aproximadamente lineal."),
    ]:
        colors = [COLOR_GREEN if v >= 0 else COLOR_RED for v in vals]
        bars   = ax.barh(y, vals, color=colors, alpha=0.85, edgecolor="none", height=0.6)
        ax.axvline(0, color="white", lw=1)
        ax.set_yticks(y)
        ax.set_yticklabels(keys, fontsize=9)
        for bar, val in zip(bars, vals):
            ax.text(val + (0.01 if val >= 0 else -0.01),
                    bar.get_y() + bar.get_height() / 2,
                    f"{val:.3f}", va="center",
                    ha="left" if val >= 0 else "right", fontsize=9, color="white")
        ax.set_xlabel("Correlación con NSR", fontsize=9)
        ax.set_xlim(-1.1, 1.1)
        ax.set_title(title, fontsize=10, color="white")
        ax.grid(True, axis="x", alpha=0.3)
        _caption(ax, desc)

    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return fig


def fig_scatter(mc: dict, p: dict):
    """
    Nube de puntos: Ley Au simulada vs NSR, para visualizar la relación directa.
    """
    gau = p["grade_au"] * p["fc_lab"]
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    fig.suptitle(
        "Fig. 4 — Ley Au Simulada vs NSR por Ruta de Procesamiento\n"
        "Cada punto es una iteración MC. La línea roja es NSR = 0 (umbral de rentabilidad).",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    sl = slice(0, 3000)
    desc_c = (f"Cianuración: la pendiente refleja que a mayor ley, mayor NSR de forma aproximadamente lineal.\n"
              f"Cut-off teórico: {p['cutoff_cian']:.2f} g/t. Ley corregida usada: {gau:.3f} g/t.")
    desc_h = (f"Heap Leach: pendiente menor que cianuración (recuperación y precio efectivo menores).\n"
              f"Cut-off teórico: {p['cutoff_heap']:.2f} g/t. Mayor dispersión por σ_rec mayor (5 %).")

    for ax, key, label, color, co, desc in [
        (axes[0], "nsr_cian", "Cianuración", COLOR_CYAN, p["cutoff_cian"], desc_c),
        (axes[1], "nsr_heap", "Heap Leach",  COLOR_HEAP, p["cutoff_heap"], desc_h),
    ]:
        ax.scatter(mc["l_au_sim"][sl], mc[key][sl],
                   alpha=0.20, s=5, color=color, rasterized=True)
        ax.axhline(0,  color=COLOR_RED,   lw=1.2, ls="--", label="NSR = 0")
        ax.axvline(co, color=COLOR_YELLOW, lw=1.2, ls=":",  label=f"Cut-off={co:.2f} g/t")
        ax.axvline(gau, color="white", lw=1.0, ls="-.", label=f"L_Au,c={gau:.3f} g/t")
        ax.set_xlabel("Ley Au simulada (g/t)", fontsize=9)
        ax.set_ylabel("NSR ($)", fontsize=9)
        ax.set_title(label, color=color, fontsize=10)
        ax.legend(fontsize=8)
        ax.grid(True, alpha=0.3)
        _caption(ax, desc)

    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return fig


def fig_grade_dist(mc: dict, p: dict):
    """
    Distribución de leyes simuladas vs cut-off grades y ley corregida.
    """
    gau = p["grade_au"] * p["fc_lab"]
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    fig.suptitle(
        "Fig. 5 — Distribución de Leyes Simuladas vs Cut-off Grades\n"
        "Las áreas a la derecha de cada cut-off representan los volquetes aptos para cada ruta.",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    prob_cian = float(np.mean(mc["l_au_sim"] >= p["cutoff_cian"])) * 100
    prob_heap = float(np.mean(mc["l_au_sim"] >= p["cutoff_heap"])) * 100
    desc_au = (f"P(L_Au ≥ CO_cian={p['cutoff_cian']:.2f}) = {prob_cian:.1f}%  |  "
               f"P(L_Au ≥ CO_heap={p['cutoff_heap']:.2f}) = {prob_heap:.1f}%\n"
               f"Ley corregida L_Au,c = {gau:.3f} g/t (después de FC_lab={p['fc_lab']:.4f}).")
    desc_ag = (f"σ_Ag = 15 % × L̂_Ag = {p['grade_ag']*0.15:.3f} g/t (Pitard 1993).\n"
               f"La plata aporta un ingreso bruto secundario que mejora el NSR de ambas rutas.")

    axes[0].hist(mc["l_au_sim"], bins=80, color=COLOR_CYAN, alpha=0.75, edgecolor="none", density=True)
    axes[0].axvline(p["cutoff_cian"], color=COLOR_CYAN,  lw=1.8, ls="--",
                    label=f"CO_cian = {p['cutoff_cian']:.2f} g/t")
    axes[0].axvline(p["cutoff_heap"], color=COLOR_HEAP,  lw=1.8, ls=":",
                    label=f"CO_heap = {p['cutoff_heap']:.2f} g/t")
    axes[0].axvline(gau, color="white", lw=1.5, ls="-.", label=f"L_Au,c = {gau:.3f} g/t")
    axes[0].set_xlabel("Ley Au (g/t)", fontsize=9)
    axes[0].set_ylabel("Densidad de probabilidad", fontsize=9)
    axes[0].set_title("Ley Au simulada — N(L_Au,c, σ_m)", color=COLOR_CYAN, fontsize=10)
    axes[0].legend(fontsize=8)
    axes[0].grid(True, alpha=0.3)
    _caption(axes[0], desc_au)

    axes[1].hist(mc["l_ag_sim"], bins=80, color=COLOR_HEAP, alpha=0.75, edgecolor="none", density=True)
    axes[1].set_xlabel("Ley Ag (g/t)", fontsize=9)
    axes[1].set_ylabel("Densidad de probabilidad", fontsize=9)
    axes[1].set_title("Ley Ag simulada — N(L_Ag,c, 0.15·L̂_Ag)", color=COLOR_HEAP, fontsize=10)
    axes[1].grid(True, alpha=0.3)
    _caption(axes[1], desc_ag)

    fig.tight_layout(rect=[0, 0, 1, 0.98])
    return fig


def fig_nsr_comparison(det: dict, gau: float, p: dict):
    """
    Comparación del NSR determinístico por ruta de procesamiento.
    """
    fig, ax = plt.subplots(figsize=(8, 5))
    routes = ["Cianuración", "Heap Leach", "Botadero"]
    values = [det["nsr_cian"], det["nsr_heap"], 0.0]
    colors = [COLOR_CYAN if det["nsr_cian"] > 0 else COLOR_RED,
              COLOR_HEAP if det["nsr_heap"] > 0 else COLOR_RED,
              COLOR_DUMP]

    bars = ax.bar(routes, values, color=colors, alpha=0.85, edgecolor="none", width=0.5)
    ax.axhline(0, color="white", lw=1.2, ls="--", label="NSR = 0")
    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2,
                val + (12 if val >= 0 else -12),
                f"${val:,.0f}", ha="center",
                va="bottom" if val >= 0 else "top",
                fontsize=12, fontweight="bold", color="white")

    ax.set_ylabel("NSR determinístico por volquete ($)", fontsize=10)
    ax.set_title(
        "Fig. 6 — Comparación de NSR Determinístico por Ruta\n"
        f"L_Au,c = {gau:.4f} g/t | T = {p['tonnage']:.1f} t | P_Au = ${p['price_au']:.2f}/g",
        fontsize=10, fontweight="bold", color="white")
    ax.grid(True, axis="y", alpha=0.3)

    desc = (f"NSR positivo → el volquete cubre costos y genera ganancia neta.\n"
            f"NSR negativo → procesar el volquete genera pérdida. Debe ir a botadero.\n"
            f"Fórmula: NSR = T×[(L_Au×Rec_Au×P_Au + L_Ag×Rec_Ag×P_Ag)×(1−D_f)] − T×(C_p+C_t)")
    _caption(ax, desc)

    fig.tight_layout()
    return fig


def fig_boxplot(mc: dict):
    """
    Boxplot comparativo del NSR Monte Carlo.
    Resume en una sola figura: mediana, rango intercuartílico (IQR) y outliers.
    """
    fig, ax = plt.subplots(figsize=(9, 5))
    bp = ax.boxplot(
        [mc["nsr_cian"], mc["nsr_heap"]],
        labels=["Cianuración", "Heap Leach"],
        patch_artist=True,
        boxprops=dict(facecolor="#1E2130", color="white"),
        medianprops=dict(color=COLOR_YELLOW, lw=2.5),
        whiskerprops=dict(color="white", lw=1.2),
        capprops=dict(color="white", lw=1.2),
        flierprops=dict(marker="o", color=COLOR_ACCENT, alpha=0.25, ms=2),
    )
    bp["boxes"][0].set_facecolor(COLOR_CYAN + "44")
    bp["boxes"][1].set_facecolor(COLOR_HEAP + "44")
    ax.axhline(0, color=COLOR_RED, lw=1.5, ls="--", label="NSR = 0 (umbral)")
    ax.set_ylabel("NSR por volquete ($)", fontsize=10)
    ax.legend(fontsize=9)
    ax.set_title(
        "Fig. 7 — Boxplot Comparativo del NSR Monte Carlo\n"
        "Línea amarilla = mediana (P50). Caja = rango IQR [P25–P75]. Bigotes = [P5–P95].",
        fontsize=10, fontweight="bold", color="white")
    ax.grid(True, axis="y", alpha=0.3)

    desc = ("La cianuración suele tener mayor IQR porque sus costos fijos mayores\n"
            "amplifican el impacto de la variabilidad de ley y recuperación.")
    _caption(ax, desc)
    fig.tight_layout()
    return fig


def fig_polar(mc: dict):
    """
    Diagrama de radar (polar) de sensibilidad.
    Muestra el valor absoluto de la correlación de Spearman para cada variable.
    """
    spearman = mc["spearman"]
    labels   = list(spearman.keys())
    vals     = [abs(spearman[k]) for k in labels]
    n        = len(labels)
    angles   = np.linspace(0, 2 * np.pi, n, endpoint=False).tolist()
    vp = vals + vals[:1]
    ap = angles + angles[:1]

    fig, ax = plt.subplots(figsize=(7, 7), subplot_kw={"polar": True})
    ax.set_facecolor("#1E2130")
    fig.patch.set_facecolor("#0E1117")
    ax.plot(ap, vp, color=COLOR_ACCENT, lw=2.5)
    ax.fill(ap, vp, color=COLOR_ACCENT, alpha=0.30)
    ax.set_xticks(angles)
    ax.set_xticklabels(labels, fontsize=8, color="white")
    ax.set_yticks([0.2, 0.4, 0.6, 0.8, 1.0])
    ax.set_yticklabels(["0.2", "0.4", "0.6", "0.8", "1.0"], fontsize=7, color="#9AA3B8")
    ax.set_ylim(0, 1.05)
    ax.set_title(
        "Fig. 8 — Diagrama Polar de Sensibilidad\n|Correlación de Spearman| por variable",
        fontsize=10, fontweight="bold", color="white", pad=25)
    ax.grid(color="#3A3F58", alpha=0.5)
    ax.annotate(
        "Variables más alejadas del centro tienen mayor influencia sobre el NSR.\n"
        "Valor = |ρ_Spearman|, entre 0 (sin influencia) y 1 (influencia total).",
        xy=(0.5, -0.08), xycoords="axes fraction",
        ha="center", va="top", fontsize=7.5, color="#9AA3B8", style="italic")
    return fig


def fig_guard_balance(balance: dict):
    """
    Balance económico completo de la guardia: NSR óptimo vs real, distribución de destinos.
    """
    trucks   = balance["trucks"]
    k_vals   = [t["k"]        for t in trucks]
    nsr_opt  = [t["nsr_opt"]  for t in trucks]
    nsr_real = [t["nsr_real"] for t in trucks]

    fig = plt.figure(figsize=(14, 9))
    gs  = GridSpec(2, 2, figure=fig, hspace=0.45, wspace=0.35)
    fig.suptitle(
        "Fig. 9 — Balance Económico de la Guardia Completa\n"
        "Comparación entre el NSR óptimo (decisión del sistema) "
        "y el NSR real (decisión del operador simulada).",
        fontsize=11, fontweight="bold", color="white", y=1.02)

    # Subplot 1: línea por volquete
    ax1 = fig.add_subplot(gs[0, :])
    ax1.set_facecolor("#1E2130")
    ax1.plot(k_vals, nsr_opt,  color=COLOR_GREEN,  lw=2,   marker="o", ms=3,
             label="NSR Óptimo (MineBalance)")
    ax1.plot(k_vals, nsr_real, color=COLOR_YELLOW, lw=2,   marker="s", ms=3,
             label="NSR Real (operador simulado)")
    ax1.fill_between(k_vals, nsr_opt, nsr_real,
                     where=[o > r for o, r in zip(nsr_opt, nsr_real)],
                     alpha=0.20, color=COLOR_RED, label="Valor no capturado")
    ax1.axhline(0, color="white", lw=0.8, ls="--")
    ax1.set_xlabel("N° de Volquete en la Guardia", fontsize=9)
    ax1.set_ylabel("NSR ($)", fontsize=9)
    ax1.set_title("Evolución del NSR por Volquete — Guardia Completa", fontsize=10, color="white")
    ax1.legend(fontsize=9)
    ax1.grid(True, alpha=0.3)
    _caption(ax1,
             "El área roja representa el valor económico perdido por decisiones subóptimas del operador.\n"
             "NSR=0 (línea punteada): volquetes por debajo de esta línea representan pérdida operativa.")

    # Subplot 2: distribución de destinos
    ax2 = fig.add_subplot(gs[1, 0])
    ax2.set_facecolor("#1E2130")
    dc   = balance["dest_counts"]
    bars = ax2.bar(dc.keys(), dc.values(),
                   color=[COLOR_CYAN, COLOR_HEAP, COLOR_DUMP], alpha=0.85, edgecolor="none")
    for bar, v in zip(bars, dc.values()):
        ax2.text(bar.get_x() + bar.get_width() / 2, v + 0.3,
                 str(v), ha="center", va="bottom", color="white", fontsize=11)
    ax2.set_ylabel("N° de Volquetes", fontsize=9)
    ax2.set_title("Distribución de Destino Óptimo\n(recomendación del sistema)", fontsize=9, color="white")
    ax2.grid(True, axis="y", alpha=0.3)
    _caption(ax2, "Destino óptimo: el que maximiza el NSR del volquete según los parámetros ingresados.")

    # Subplot 3: balance total
    ax3 = fig.add_subplot(gs[1, 1])
    ax3.set_facecolor("#1E2130")
    vals3  = [balance["nsr_total_opt"], balance["nsr_total_real"], balance["value_lost"]]
    bars3  = ax3.bar(["NSR Óptimo", "NSR Real", "Valor perdido"],
                     vals3, color=[COLOR_GREEN, COLOR_YELLOW, COLOR_RED],
                     alpha=0.85, edgecolor="none")
    for bar, v in zip(bars3, vals3):
        ax3.text(bar.get_x() + bar.get_width() / 2,
                 v + max(vals3) * 0.01,
                 f"${v:,.0f}", ha="center", va="bottom", color="white", fontsize=9, fontweight="bold")
    ax3.set_ylabel("NSR Total de la Guardia ($)", fontsize=9)
    ax3.set_title(
        f"Balance Económico Total\nEficiencia de decisiones: {balance['efficiency']:.1f}%",
        fontsize=9, color="white")
    ax3.grid(True, axis="y", alpha=0.3)
    _caption(ax3,
             f"Eficiencia = NSR_real / NSR_óptimo × 100.\n"
             f"100 % = todas las decisiones del turno fueron óptimas.")

    fig.tight_layout(rect=[0, 0, 1, 0.97])
    return fig


# =============================================================================
# SECCIÓN 3 — EXPORTACIÓN EXCEL
# =============================================================================

def _hfill(c):
    return PatternFill(fill_type="solid", fgColor=c)


def export_excel_bytes(p: dict, det: dict, mc: dict, balance: dict) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    def hrow(ws, row, texts, c1=1):
        for col, h in enumerate(texts, c1):
            cell = ws.cell(row=row, column=col, value=h)
            cell.fill = _hfill(EXCEL_HEADER)
            cell.font = Font(bold=True, color="FFFFFF", name="Calibri")
            cell.alignment = Alignment(horizontal="center", wrap_text=True)

    def title(ws, text, merge="A1:E1"):
        ws.merge_cells(merge)
        c = ws[merge.split(":")[0]]
        c.value = text
        c.fill  = _hfill(EXCEL_HEADER)
        c.font  = Font(bold=True, color="FFFFFF", size=12, name="Calibri")
        c.alignment = Alignment(horizontal="center")

    gau, gag = calc_corrected_grades(p["grade_au"], p["grade_ag"], p["fc_lab"])

    # ── Hoja 1: Datos de entrada ──────────────────────────────────────────
    ws1 = wb.create_sheet("1_Datos_Entrada")
    title(ws1, "MINEBALANCE — DATOS DE ENTRADA DEL ANÁLISIS", "A1:F1")
    hrow(ws1, 2, ["Parámetro / Símbolo", "Valor ingresado", "Unidad",
                  "Rango típico por condición", "CoV MC (%)", "Fuente / Nota"])
    rows_i = [
        ("Identificador labor  Lab",   p["labor_id"],      "texto",
         "Nv-380, Nv-420, GL-Norte…", "N/A", "—"),
        ("Tonelaje por viaje  T",       p["tonnage"],        "t",
         "5 – 30 t (tamaño de mina)",  "N/A", "—"),
        ("Ley Au estimada  L̂_Au",      p["grade_au"],       "g/t",
         "0.5 – 12.0 g/t",             "N/A", "Muestreo de frente"),
        ("Ley Ag estimada  L̂_Ag",      p["grade_ag"],       "g/t",
         "5 – 200 g/t",                "15 %", "σ_Ag = 15%×L̂_Ag (Pitard 1993)"),
        ("Error muestreo Au  σ_m",      p["sigma_m"],        "g/t",
         "10 – 50 % de L̂_Au",         "—", "Parámetro de entrada"),
        ("Factor corrección  FC_lab",   p["fc_lab"],         "adim.",
         "0.70 – 1.20",                "N/A", "Carrasco & Jélvez 2012"),
        ("Ley Au corregida  L_Au,c",    round(gau, 4),       "g/t",
         "L̂_Au × FC_lab",             "—", "Calculada"),
        ("Precio oro  P_Au",            p["price_au"],       "$/g",
         "33 – 62 $/g (LBMA 2024-25)", "N/A", "LBMA 2025"),
        ("Precio plata  P_Ag",          p["price_ag"],       "$/g",
         "0.30 – 0.65 $/g",            "N/A", "LBMA 2025"),
        ("Deducción fundición  D_f",    p["deduction"],      "%",
         "3 – 10 %",                   "N/A", "SME Handbook Cap. 5.2"),
        ("Rec. Au Cianuración  Rec_Au,c", p["rec_au_cian"], "%",
         "88 – 96 %",                  "3 %", "SME Cap. 24; desv. MC = 3%"),
        ("Rec. Ag Cianuración  Rec_Ag,c", p["rec_ag_cian"], "%",
         "70 – 90 %",                  "4 %", "desv. MC = 4%"),
        ("Costo proceso Cian  C_p,cian",  p["cost_cian"],   "$/t",
         "120 – 250 $/t",              "N/A", "—"),
        ("Transporte Cian  C_t,cian",     p["transport_cian"],"$/t",
         "5 – 30 $/t",                 "N/A", "—"),
        ("Cut-off Cian  CO_cian",         p["cutoff_cian"],  "g/t Au",
         "1.0 – 4.0 g/t",              "N/A", "Ley mínima para cubrir costos"),
        ("Rec. Au Heap  Rec_Au,h",        p["rec_au_heap"], "%",
         "45 – 75 %",                  "5 %", "desv. MC = 5%"),
        ("Rec. Ag Heap  Rec_Ag,h",        p["rec_ag_heap"], "%",
         "20 – 55 %",                  "6 %", "desv. MC = 6%"),
        ("Costo proceso Heap  C_p,heap",  p["cost_heap"],   "$/t",
         "35 – 100 $/t",               "N/A", "—"),
        ("Transporte Heap  C_t,heap",     p["transport_heap"],"$/t",
         "3 – 15 $/t",                 "N/A", "—"),
        ("Cut-off Heap  CO_heap",         p["cutoff_heap"],  "g/t Au",
         "0.4 – 2.0 g/t",              "N/A", "Ley mínima para cubrir costos"),
        ("Simulaciones MC  N",            p["n_simulations"],"iter.",
         "5 000 – 50 000",             "N/A", "Semilla fija: 2026"),
    ]
    for ri, row_data in enumerate(rows_i, 3):
        for col, val in enumerate(row_data, 1):
            ws1.cell(row=ri, column=col, value=val).font = Font(name="Calibri", size=10)
    for w, col in zip([38, 14, 10, 30, 10, 30], range(1, 7)):
        ws1.column_dimensions[get_column_letter(col)].width = w

    # ── Hoja 2: Resultados NSR ────────────────────────────────────────────
    ws2 = wb.create_sheet("2_Resultados_NSR")
    title(ws2, "RESULTADOS NSR — DETERMINÍSTICO Y MONTE CARLO", "A1:D1")
    hrow(ws2, 2, ["Indicador", "Cianuración (CIL/CIP)", "Heap Leach", "Unidad"])

    sc = mc["stats_cian"]; sh = mc["stats_heap"]
    dest, _ = calc_decision(det["nsr_cian"], det["nsr_heap"], gau,
                            p["cutoff_cian"], p["cutoff_heap"])
    res_rows = [
        ("Ley Au corregida  L_Au,c",    f"{gau:.4f}",              f"{gau:.4f}",              "g/t"),
        ("NSR Determinístico",           f"${det['nsr_cian']:,.2f}", f"${det['nsr_heap']:,.2f}", "$"),
        ("E[NSR] Monte Carlo",           f"${sc['mean']:,.1f}",      f"${sh['mean']:,.1f}",      "$"),
        ("Desv. estándar MC",            f"${sc['std']:,.1f}",       f"${sh['std']:,.1f}",       "$"),
        ("P5  (5 % más pesimista)",      f"${sc['p5']:,.0f}",        f"${sh['p5']:,.0f}",        "$"),
        ("P10 (percentil 10 %)",         f"${sc['p10']:,.0f}",       f"${sh['p10']:,.0f}",       "$"),
        ("P50 (mediana)",                f"${sc['p50']:,.0f}",       f"${sh['p50']:,.0f}",       "$"),
        ("P90 (percentil 90 %)",         f"${sc['p90']:,.0f}",       f"${sh['p90']:,.0f}",       "$"),
        ("P95 (5 % más optimista)",      f"${sc['p95']:,.0f}",       f"${sh['p95']:,.0f}",       "$"),
        ("P(NSR > 0)  probabilidad",     f"{sc['prob_positive']*100:.1f}%", f"{sh['prob_positive']*100:.1f}%", "%"),
        ("P(L_Au ≥ CO)  prob. sobre co", f"{mc['prob_above_co_cian']*100:.1f}%",
                                          f"{mc['prob_above_co_heap']*100:.1f}%", "%"),
        ("DECISIÓN ÓPTIMA",              dest,                       dest,                       "—"),
    ]
    for ri, (ind, vc, vh, unit) in enumerate(res_rows, 3):
        ws2.cell(row=ri, column=1, value=ind).font = Font(bold=True, name="Calibri")
        ws2.cell(row=ri, column=2, value=vc).font  = Font(name="Calibri")
        ws2.cell(row=ri, column=3, value=vh).font  = Font(name="Calibri")
        ws2.cell(row=ri, column=4, value=unit).font= Font(name="Calibri", italic=True)
        if ind == "DECISIÓN ÓPTIMA":
            fc = (EXCEL_GREEN  if dest == "CIANURACIÓN" else
                  EXCEL_YELLOW if dest == "HEAP LEACH"  else EXCEL_RED)
            for col in [2, 3]:
                ws2.cell(row=ri, column=col).fill = _hfill(fc)
                ws2.cell(row=ri, column=col).font = Font(bold=True, name="Calibri")
    for w, col in zip([36, 22, 22, 10], range(1, 5)):
        ws2.column_dimensions[get_column_letter(col)].width = w

    # ── Hoja 3: Correlaciones ─────────────────────────────────────────────
    ws3 = wb.create_sheet("3_Correlaciones")
    title(ws3, "ANÁLISIS DE SENSIBILIDAD — CORRELACIONES DE PEARSON Y SPEARMAN", "A1:E1")
    hrow(ws3, 2, ["Variable de Entrada", "Pearson r", "Spearman ρ",
                  "Interpretación", "Nota metodológica"])
    interp_map = lambda v: (
        "Fuerte influencia positiva" if v >= 0.70  else
        "Fuerte influencia negativa" if v <= -0.70 else
        "Influencia moderada"        if abs(v) >= 0.40 else
        "Influencia débil")
    for ri, (var, rp) in enumerate(mc["pearson"].items(), 3):
        rs = mc["spearman"][var]
        ws3.cell(row=ri, column=1, value=var)
        ws3.cell(row=ri, column=2, value=round(rp, 4))
        ws3.cell(row=ri, column=3, value=round(rs, 4))
        ws3.cell(row=ri, column=4, value=interp_map(rp))
        ws3.cell(row=ri, column=5, value=(
            "Si |Pearson − Spearman| < 0.05 → relación lineal."
            " Si difieren → no linealidad o outliers."))
    for w, col in zip([38, 14, 14, 28, 48], range(1, 6)):
        ws3.column_dimensions[get_column_letter(col)].width = w

    # ── Hoja 4: Balance de guardia ────────────────────────────────────────
    ws4 = wb.create_sheet("4_Balance_Guardia")
    title(ws4, f"BALANCE DE GUARDIA — {len(balance['trucks'])} VOLQUETES", "A1:G1")
    hrow(ws4, 2, ["Volquete", "Tonelaje (t)", "Ley Au (g/t)", "Ley Ag (g/t)",
                  "NSR Óptimo ($)", "NSR Real ($)", "Destino Óptimo"])
    for ri, t in enumerate(balance["trucks"], 3):
        vals_t = [t["k"], round(t["tonnage"], 2), round(t["grade_au"], 4),
                  round(t["grade_ag"], 2), round(t["nsr_opt"], 2),
                  round(t["nsr_real"], 2), t["dest_opt"]]
        for col, val in enumerate(vals_t, 1):
            ws4.cell(row=ri, column=col, value=val).font = Font(name="Calibri", size=9)
    # Resumen al final
    r_sum = len(balance["trucks"]) + 4
    ws4.cell(row=r_sum,   column=1, value="TOTAL / GUARDIA").font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum,   column=5, value=round(balance["nsr_total_opt"],  2)).font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum,   column=6, value=round(balance["nsr_total_real"], 2)).font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum+1, column=1, value="Eficiencia (%)").font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum+1, column=5, value=round(balance["efficiency"], 2)).font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum+2, column=1, value="Metal fino Au (g)").font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum+2, column=5, value=round(balance["mf_au_total"], 2))
    ws4.cell(row=r_sum+3, column=1, value="Metal fino Ag (g)").font = Font(bold=True, name="Calibri")
    ws4.cell(row=r_sum+3, column=5, value=round(balance["mf_ag_total"], 2))
    for w, col in zip([12, 14, 14, 14, 18, 18, 18], range(1, 8)):
        ws4.column_dimensions[get_column_letter(col)].width = w

    # ── Hoja 5: Muestra MC ────────────────────────────────────────────────
    ws5 = wb.create_sheet("5_Muestra_MC")
    title(ws5, f"MUESTRA MONTE CARLO — PRIMERAS 500 ITERACIONES (N={mc['n']:,})", "A1:E1")
    hrow(ws5, 2, ["Iteración", "Ley Au sim. (g/t)", "Ley Ag sim. (g/t)",
                  "NSR Cian ($)", "NSR Heap ($)"])
    for i in range(min(500, mc["n"])):
        ws5.cell(row=i+3, column=1, value=i+1)
        ws5.cell(row=i+3, column=2, value=round(float(mc["l_au_sim"][i]), 4))
        ws5.cell(row=i+3, column=3, value=round(float(mc["l_ag_sim"][i]), 2))
        ws5.cell(row=i+3, column=4, value=round(float(mc["nsr_cian"][i]), 2))
        ws5.cell(row=i+3, column=5, value=round(float(mc["nsr_heap"][i]), 2))
    for w, col in zip([12, 18, 18, 18, 18], range(1, 6)):
        ws5.column_dimensions[get_column_letter(col)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# =============================================================================
# SECCIÓN 4 — INTERFAZ STREAMLIT
# =============================================================================

def main():
    st.markdown("""
    <div style='text-align:center; padding:1rem 0 0.5rem 0;'>
        <h1 style='color:#00C6FF; font-size:2.4rem; margin-bottom:0;'>⛏️ MineBalance</h1>
        <p style='color:#C9D1E0; font-size:1.05rem; margin-top:0.3rem;'>
            Sistema de Optimización de Destino de Mineral &nbsp;·&nbsp;
            NSR &nbsp;·&nbsp; Monte Carlo &nbsp;·&nbsp; FC Adaptativo
        </p>
        <p style='color:#7A8099; font-size:0.85rem;'>
            Universidad Nacional del Altiplano &nbsp;|&nbsp;
            Ingeniería de Minas &nbsp;|&nbsp; 9no Semestre 2026
            &nbsp;|&nbsp; <b>Machaca Espinoza, Jkacson Ruso</b>
        </p>
    </div>
    <hr style='border-color:#2E3450;'>
    """, unsafe_allow_html=True)

    # ── SIDEBAR ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## ⚙️ Parámetros de Entrada")

        st.markdown("### 📍 A — Volquete y Muestreo")
        labor_id   = st.text_input("Identificador de labor", value="Nv-420")
        tonnage    = st.number_input("Tonelaje por viaje T (t)",        1.0, 100.0, 20.0, 0.5)
        grade_au   = st.number_input("Ley Au estimada L̂_Au (g/t)",     0.1,  30.0,  3.5, 0.1)
        grade_ag   = st.number_input("Ley Ag estimada L̂_Ag (g/t)",     1.0, 500.0, 45.0, 1.0)
        sigma_m    = st.number_input("Error muestreo Au σ_m (g/t)",    0.01,   5.0,  0.70, 0.05,
                                      help="Desviación estándar del error del muestreo de frente para Au.")
        fc_lab     = st.number_input("Factor corrección FC_lab",        0.50,  1.50,  0.91, 0.01,
                                      help="FC<1: muestreo sobreestima. FC>1: subestima. FC=1: sin sesgo.")

        st.markdown("### 💰 B — Precios de Metales")
        price_au   = st.number_input("Precio Au P_Au ($/g)",           10.0, 500.0, 144.0, 0.5)
        price_ag   = st.number_input("Precio Ag P_Ag ($/g)",           0.10,  10.0,   0.48, 0.01)
        deduction  = st.number_input("Deducción fundición D_f (%)",     1.0,  15.0,  5.0, 0.5,
                                      help="Descuento por refinación y tratamiento. Se aplica sobre el ingreso bruto.")

        st.markdown("### 🏭 C — Cianuración (CIL/CIP)")
        rec_au_cian    = st.number_input("Rec. Au Cian (%)",           50.0, 99.0, 92.0, 0.5)
        rec_ag_cian    = st.number_input("Rec. Ag Cian (%)",           30.0, 99.0, 78.0, 0.5)
        cost_cian      = st.number_input("Costo proceso Cian C_p ($/t)", 50.0, 500.0, 185.0, 5.0)
        transport_cian = st.number_input("Transporte Cian C_t ($/t)",   2.0,  50.0,  12.0, 1.0)
        cutoff_cian    = st.number_input("Cut-off Cian CO (g/t Au)",    0.5,   8.0,   2.50, 0.10,
                                          help="Ley mínima para que la ruta de cianuración sea rentable.")

        st.markdown("### ⛰️ D — Heap Leach")
        rec_au_heap    = st.number_input("Rec. Au Heap (%)",           20.0, 90.0, 65.0, 0.5)
        rec_ag_heap    = st.number_input("Rec. Ag Heap (%)",           10.0, 80.0, 38.0, 0.5)
        cost_heap      = st.number_input("Costo proceso Heap C_p ($/t)", 10.0, 200.0, 62.0, 5.0)
        transport_heap = st.number_input("Transporte Heap C_t ($/t)",   1.0,  30.0,   7.0, 1.0)
        cutoff_heap    = st.number_input("Cut-off Heap CO (g/t Au)",    0.1,   5.0,   1.20, 0.10,
                                          help="Ley mínima para que el heap leach sea rentable.")

        st.markdown("### 🎲 E — Configuración de Simulación")
        n_simulations = st.select_slider(
            "Simulaciones Monte Carlo N",
            options=[1000, 5000, 10000, 20000, 50000], value=10000,
            help="Mayor N = mayor precisión estadística. 10 000 recomendado.")
        n_trucks = st.slider("Volquetes en la guardia K", 5, 120, 40)

        run_btn = st.button("▶  EJECUTAR ANÁLISIS", type="primary", use_container_width=True)

    # ── PARÁMETROS ────────────────────────────────────────────────────────────
    p = {
        "labor_id": labor_id, "tonnage": tonnage,
        "grade_au": grade_au, "grade_ag": grade_ag,
        "sigma_m": sigma_m,   "fc_lab": fc_lab,
        "price_au": price_au, "price_ag": price_ag, "deduction": deduction,
        "rec_au_cian": rec_au_cian, "rec_ag_cian": rec_ag_cian,
        "cost_cian": cost_cian, "transport_cian": transport_cian, "cutoff_cian": cutoff_cian,
        "rec_au_heap": rec_au_heap, "rec_ag_heap": rec_ag_heap,
        "cost_heap": cost_heap, "transport_heap": transport_heap, "cutoff_heap": cutoff_heap,
        "n_simulations": n_simulations,
    }

    if not run_btn:
        st.info("👈  Ajusta los parámetros en el panel izquierdo y presiona **EJECUTAR ANÁLISIS**.")
        st.markdown("""
        <div style='display:flex; gap:1rem; flex-wrap:wrap; margin-top:1.5rem;'>
        <div style='flex:1;min-width:210px;background:#1E2130;border-radius:10px;
                    padding:1rem;border-left:4px solid #00C6FF;'>
            <b style='color:#00C6FF;'>📊 NSR Determinístico</b><br>
            <span style='color:#C9D1E0;font-size:.88rem;'>
            Calcula el valor económico neto exacto del volquete para cada ruta,
            usando los parámetros ingresados sin variabilidad aleatoria.</span>
        </div>
        <div style='flex:1;min-width:210px;background:#1E2130;border-radius:10px;
                    padding:1rem;border-left:4px solid #7C4DFF;'>
            <b style='color:#7C4DFF;'>🎲 Monte Carlo</b><br>
            <span style='color:#C9D1E0;font-size:.88rem;'>
            Simula N escenarios con variabilidad aleatoria en ley y recuperaciones,
            produciendo distribuciones de probabilidad del NSR.</span>
        </div>
        <div style='flex:1;min-width:210px;background:#1E2130;border-radius:10px;
                    padding:1rem;border-left:4px solid #FFB347;'>
            <b style='color:#FFB347;'>🚛 Balance de Guardia</b><br>
            <span style='color:#C9D1E0;font-size:.88rem;'>
            Simula una guardia completa de K volquetes y compara el NSR óptimo
            (sistema) con el NSR real (operador simulado). Calcula eficiencia.</span>
        </div>
        </div>
        """, unsafe_allow_html=True)
        return

    # ── CÁLCULOS ──────────────────────────────────────────────────────────────
    with st.spinner("⚙️ Ejecutando análisis completo..."):
        gau, gag = calc_corrected_grades(p["grade_au"], p["grade_ag"], p["fc_lab"])
        df = p["deduction"] / 100.0

        nsr_c, gross_au_c, gross_ag_c, income_c, cost_c = calc_nsr(
            p["tonnage"], gau, gag,
            p["rec_au_cian"] / 100, p["rec_ag_cian"] / 100,
            p["price_au"], p["price_ag"], df,
            p["cost_cian"], p["transport_cian"])

        nsr_h, gross_au_h, gross_ag_h, income_h, cost_h = calc_nsr(
            p["tonnage"], gau, gag,
            p["rec_au_heap"] / 100, p["rec_ag_heap"] / 100,
            p["price_au"], p["price_ag"], df,
            p["cost_heap"], p["transport_heap"])

        det     = {"nsr_cian": nsr_c, "nsr_heap": nsr_h}
        mc      = monte_carlo(p)
        balance = calc_guard_balance(p, n_trucks)

    sc = mc["stats_cian"]; sh = mc["stats_heap"]
    dest, _ = calc_decision(nsr_c, nsr_h, gau, p["cutoff_cian"], p["cutoff_heap"])

    # ── BANNER DE DECISIÓN ────────────────────────────────────────────────────
    color_map = {"CIANURACIÓN": "#00C6FF", "HEAP LEACH": "#FFB347", "BOTADERO": "#FF6B6B"}
    icon_map  = {"CIANURACIÓN": "🔵",     "HEAP LEACH": "🟠",      "BOTADERO": "🔴"}
    dc = color_map[dest]
    st.markdown(f"""
    <div style='background:#1E2130;border-radius:12px;padding:1.2rem 2rem;
                border-left:6px solid {dc};margin-bottom:1rem;'>
        <h2 style='color:{dc};margin:0;'>{icon_map[dest]}  DECISIÓN: {dest}</h2>
        <p style='color:#C9D1E0;margin:.4rem 0 0 0;font-size:.92rem;'>
            Labor: <b>{p['labor_id']}</b> &nbsp;|&nbsp;
            L̂_Au = <b>{p['grade_au']:.3f} g/t</b> &nbsp;|&nbsp;
            FC_lab = <b>{p['fc_lab']:.4f}</b> &nbsp;→&nbsp;
            L_Au,c = <b>{gau:.4f} g/t</b> &nbsp;|&nbsp;
            T = <b>{p['tonnage']:.1f} t</b>
        </p>
    </div>
    """, unsafe_allow_html=True)

    # ── KPIs ──────────────────────────────────────────────────────────────────
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("NSR Det. Cian ($)",   f"${nsr_c:,.0f}",
              delta="rentable" if nsr_c > 0 else "no rentable",
              delta_color="normal" if nsr_c > 0 else "inverse")
    c2.metric("NSR Det. Heap ($)",   f"${nsr_h:,.0f}",
              delta="rentable" if nsr_h > 0 else "no rentable",
              delta_color="normal" if nsr_h > 0 else "inverse")
    c3.metric("E[NSR] Heap MC ($)",  f"${sh['mean']:,.0f}")
    c4.metric("P(NSR Heap > 0)",     f"{sh['prob_positive']*100:.1f}%")
    c5.metric("Eficiencia Guardia",  f"{balance['efficiency']:.1f}%")
    st.markdown("---")

    # ── TABS ──────────────────────────────────────────────────────────────────
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "📊 NSR Determinístico",
        "🎲 Monte Carlo",
        "🔍 Sensibilidad",
        "🚛 Balance Guardia",
        "📋 Resumen",
        "📥 Descargar Excel",
    ])

    # TAB 1 — NSR Determinístico
    with tab1:
        st.subheader("Cálculo Determinístico del NSR — Paso a Paso")
        st.markdown(
            "**Fórmula:** `NSR = T × [(L_Au,c × Rec_Au × P_Au + L_Ag,c × Rec_Ag × P_Ag) × (1 − D_f)] − T × (C_p + C_t)`")
        ca, cb = st.columns(2)
        with ca:
            st.markdown(f"""
**Cianuración (CIL/CIP)**
| Componente | Valor |
|---|---|
| T × L_Au,c × Rec_Au × P_Au | **${gross_au_c:,.2f}** |
| T × L_Ag,c × Rec_Ag × P_Ag | **${gross_ag_c:,.2f}** |
| Ingreso neto (×(1−{p['deduction']:.1f}%)) | **${income_c:,.2f}** |
| Costo total T×(C_p+C_t) | **${cost_c:,.2f}** |
| **NSR = Ingreso neto − Costo** | **${nsr_c:,.2f}** |
""")
        with cb:
            st.markdown(f"""
**Heap Leach**
| Componente | Valor |
|---|---|
| T × L_Au,c × Rec_Au × P_Au | **${gross_au_h:,.2f}** |
| T × L_Ag,c × Rec_Ag × P_Ag | **${gross_ag_h:,.2f}** |
| Ingreso neto (×(1−{p['deduction']:.1f}%)) | **${income_h:,.2f}** |
| Costo total T×(C_p+C_t) | **${cost_h:,.2f}** |
| **NSR = Ingreso neto − Costo** | **${nsr_h:,.2f}** |
""")
        st.pyplot(fig_nsr_comparison(det, gau, p))

    # TAB 2 — Monte Carlo
    with tab2:
        st.subheader(f"Simulación Monte Carlo — N = {mc['n']:,} iteraciones")
        st.caption(
            f"Variables aleatorias: L_Au ~ N({gau:.3f}, {p['sigma_m']:.3f}), "
            f"L_Ag ~ N({p['grade_ag']*p['fc_lab']:.2f}, {mc['sigma_ag_used']:.3f}), "
            f"Rec_Au,cian ~ N({p['rec_au_cian']:.1f}%, 3%), "
            f"Rec_Au,heap ~ N({p['rec_au_heap']:.1f}%, 5%). "
            "Recuperaciones recortadas en [min, 99%].")

        ca, cb = st.columns(2)
        with ca:
            st.markdown("**Cianuración**")
            st.dataframe({
                "Estadístico": ["Media", "Desv. Std", "P5", "P10", "P50", "P90", "P95", "P(NSR>0)"],
                "Valor":       [f"${sc['mean']:,.1f}", f"${sc['std']:,.1f}",
                                f"${sc['p5']:,.0f}",  f"${sc['p10']:,.0f}",
                                f"${sc['p50']:,.0f}", f"${sc['p90']:,.0f}",
                                f"${sc['p95']:,.0f}", f"{sc['prob_positive']*100:.1f}%"],
            }, use_container_width=True, hide_index=True)
        with cb:
            st.markdown("**Heap Leach**")
            st.dataframe({
                "Estadístico": ["Media", "Desv. Std", "P5", "P10", "P50", "P90", "P95", "P(NSR>0)"],
                "Valor":       [f"${sh['mean']:,.1f}", f"${sh['std']:,.1f}",
                                f"${sh['p5']:,.0f}",  f"${sh['p10']:,.0f}",
                                f"${sh['p50']:,.0f}", f"${sh['p90']:,.0f}",
                                f"${sh['p95']:,.0f}", f"{sh['prob_positive']*100:.1f}%"],
            }, use_container_width=True, hide_index=True)

        st.pyplot(fig_nsr_histogram(mc, p))
        st.pyplot(fig_cdf(mc))
        st.pyplot(fig_grade_dist(mc, p))
        st.pyplot(fig_boxplot(mc))
        st.pyplot(fig_scatter(mc, p))

    # TAB 3 — Sensibilidad
    with tab3:
        st.subheader("Análisis de Sensibilidad — Correlaciones de Pearson y Spearman")
        st.caption(
            "Pearson mide correlación lineal. Spearman mide correlación de rango (más robusta). "
            "Si ambos coinciden, la relación es aproximadamente lineal.")
        st.pyplot(fig_tornado(mc))
        st.pyplot(fig_polar(mc))
        st.markdown("**Tabla de correlaciones**")
        st.dataframe({
            "Variable": list(mc["pearson"].keys()),
            "Pearson r": [f"{v:.4f}" for v in mc["pearson"].values()],
            "Spearman ρ": [f"{v:.4f}" for v in mc["spearman"].values()],
            "Interpretación (Pearson)": [
                "Fuerte positiva" if v >= 0.70 else
                "Fuerte negativa" if v <= -0.70 else
                "Moderada" if abs(v) >= 0.40 else "Débil"
                for v in mc["pearson"].values()
            ],
        }, use_container_width=True, hide_index=True)

    # TAB 4 — Balance de Guardia
    with tab4:
        st.subheader(f"Balance de Guardia — {n_trucks} Volquetes Simulados")
        st.caption(
            "El NSR Óptimo es el que maximiza el valor económico según el sistema. "
            "El NSR Real simula las decisiones del operador (con probabilidad de error). "
            "La diferencia es el valor económico no capturado por decisiones subóptimas.")
        ca, cb, cc, cd = st.columns(4)
        ca.metric("NSR Óptimo Total",    f"${balance['nsr_total_opt']:,.0f}")
        cb.metric("NSR Real Total",      f"${balance['nsr_total_real']:,.0f}")
        cc.metric("Valor no capturado",  f"${balance['value_lost']:,.0f}")
        cd.metric("Metal Au (guardia)",
                  f"{balance['mf_au_total']:.1f} g",
                  delta=f"= {balance['mf_au_total']/31.1035:.2f} oz Au")
        st.pyplot(fig_guard_balance(balance))
        with st.expander("📋 Ver tabla completa de volquetes"):
            import pandas as pd
            st.dataframe(pd.DataFrame([{
                "Vol.":         t["k"],
                "Tonelaje (t)": f"{t['tonnage']:.2f}",
                "Ley Au (g/t)": f"{t['grade_au']:.4f}",
                "Ley Ag (g/t)": f"{t['grade_ag']:.2f}",
                "NSR Óptimo":   f"${t['nsr_opt']:,.0f}",
                "NSR Real":     f"${t['nsr_real']:,.0f}",
                "Dest. Óptimo": t["dest_opt"],
                "Dest. Real":   t["dest_real"],
            } for t in balance["trucks"]]),
                use_container_width=True, hide_index=True)

    # TAB 5 — Resumen
    with tab5:
        st.subheader("📋 Resumen Ejecutivo")
        oz_au = balance["mf_au_total"] / 31.1035
        oz_ag = balance["mf_ag_total"] / 31.1035
        st.markdown(f"""
| Indicador | Valor |
|---|---|
| **Labor analizada** | {p['labor_id']} |
| **Ley Au estimada L̂_Au** | {p['grade_au']:.4f} g/t |
| **FC_lab aplicado** | {p['fc_lab']:.4f} |
| **Ley Au corregida L_Au,c** | {gau:.4f} g/t |
| **NSR Determinístico — Cianuración** | ${nsr_c:,.2f} |
| **NSR Determinístico — Heap Leach** | ${nsr_h:,.2f} |
| **E[NSR] MC — Cianuración** | ${sc['mean']:,.1f} |
| **E[NSR] MC — Heap Leach** | ${sh['mean']:,.1f} |
| **P10 / P50 / P90 — Heap** | ${sh['p10']:,.0f} / ${sh['p50']:,.0f} / ${sh['p90']:,.0f} |
| **P(NSR Heap > 0)** | {sh['prob_positive']*100:.1f}% |
| **P(L_Au ≥ CO_cian={p['cutoff_cian']:.2f})** | {mc['prob_above_co_cian']*100:.1f}% |
| **P(L_Au ≥ CO_heap={p['cutoff_heap']:.2f})** | {mc['prob_above_co_heap']*100:.1f}% |
| **DECISIÓN RECOMENDADA** | **{dest}** |
| **NSR Óptimo total — guardia** | ${balance['nsr_total_opt']:,.0f} |
| **NSR Real total — guardia** | ${balance['nsr_total_real']:,.0f} |
| **Valor no capturado** | ${balance['value_lost']:,.0f} |
| **Eficiencia de decisiones** | {balance['efficiency']:.1f}% |
| **Metal fino Au — guardia** | {balance['mf_au_total']:.1f} g = {oz_au:.3f} oz Au |
| **Metal fino Ag — guardia** | {balance['mf_ag_total']:.1f} g = {oz_ag:.3f} oz Ag |
        """)

    # TAB 6 — Descargar Excel
    with tab6:
        st.subheader("📥 Exportar Resultados a Excel")
        st.markdown("""
El archivo contiene **5 hojas**:
1. **Datos de entrada** — todos los parámetros con unidades, rangos y referencias bibliográficas
2. **Resultados NSR** — determinístico y estadísticos MC completos (P5–P95)
3. **Correlaciones** — Pearson y Spearman con interpretación
4. **Balance de guardia** — tabla por volquete + resumen económico
5. **Muestra MC** — primeras 500 iteraciones para trazabilidad
        """)
        with st.spinner("Generando archivo Excel..."):
            excel_bytes = export_excel_bytes(p, det, mc, balance)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        st.download_button(
            label="⬇️  Descargar MineBalance_Resultados.xlsx",
            data=excel_bytes,
            file_name=f"MineBalance_{p['labor_id']}_{ts}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        st.markdown("---")
        st.caption(
            "Universidad Nacional del Altiplano | Ingeniería de Minas | 9no Semestre 2026 | "
            "Autor: Machaca Espinoza, Jkacson Ruso")


if __name__ == "__main__":
    main()
