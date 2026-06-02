# MineBalance ⛏️
### Sistema de Optimización de Destino de Mineral por Volquete en Tiempo Real

> **NSR · Monte Carlo · Factor de Corrección Adaptativo**
> Universidad Nacional del Altiplano — Escuela Profesional de Ingeniería de Minas
> Noveno Semestre · Área: Operaciones Mineras · 2026
> **Autor:** Machaca Espinoza, Jkacson Ruso

---

## 📋 Descripción

**MineBalance** es una aplicación web desarrollada en Python/Streamlit para optimizar en tiempo real el destino económico de cada volquete extraído en minas subterráneas Au-Ag. El sistema integra tres módulos:

1. **NSR Determinístico** — Calcula el valor económico neto por volquete para cada ruta de procesamiento usando parámetros fijos.
2. **Simulación Monte Carlo** — Evalúa la incertidumbre probabilística en ley y recuperaciones con N iteraciones configurables.
3. **Balance de Guardia** — Simula una guardia completa de K volquetes y mide la eficiencia de las decisiones del operador.

---

## 🐛 Correcciones Aplicadas (vs. versión anterior)

| # | Bug / Mejora | Descripción | Impacto |
|---|---|---|---|
| BUG 1 | Recuperación sin cap superior | `np.maximum(min, x)` → `np.clip(x, min, 0.99)` | Recuperación podía superar 100%, físicamente imposible |
| BUG 2 | Decisión incorrecta con NSR negativo | Ahora exige `NSR > 0` antes de enviar a planta | Antes enviaba a cianuración aunque fuera pérdida |
| MEJORA 1 | σ_Ag documentada | σ_Ag = 15% × L̂_Ag (Pitard 1993) visible en interfaz | Transparencia metodológica |
| MEJORA 2 | Correlación de Spearman añadida | Complementa a Pearson para relaciones no lineales | Análisis de sensibilidad más robusto |
| MEJORA 3 | Descripciones técnicas en gráficos | Cada figura tiene caption con interpretación ingenieril | Legibilidad y rigor académico |
| MEJORA 4 | Excel con 6 columnas en hoja 1 | Añade columna "Fuente / Nota" bibliográfica | Trazabilidad y verificabilidad |

---

## 🎯 Criterio de Decisión por Volquete

```
1. CIANURACIÓN  →  NSR_cian > 0  Y  NSR_cian ≥ NSR_heap  Y  L_Au,c ≥ CO_cian
2. HEAP LEACH   →  NSR_heap > 0  Y  L_Au,c ≥ CO_heap
3. BOTADERO     →  ninguna ruta es económicamente viable
```

> La condición `NSR > 0` es obligatoria. En la versión anterior, si ambos NSR eran negativos pero NSR_cian > NSR_heap, el sistema enviaba el volquete a cianuración generando pérdida. **Corregido.**

---

## 🧮 Fórmulas Implementadas (verificadas)

### 1. Corrección de Ley por FC_lab
```
L_Au,c = L̂_Au × FC_lab
L_Ag,c = L̂_Ag × FC_lab

FC_lab < 1 → muestreo sobreestima la ley
FC_lab > 1 → muestreo subestima la ley
FC_lab = 1 → sin sesgo sistemático
```
*Ref.: Pitard (1993); Carrasco & Jélvez (2012)*

### 2. Net Smelter Return (NSR) por Volquete
```
IB_Au  = T × L_Au,c × Rec_Au × P_Au          [ingreso bruto oro, $]
IB_Ag  = T × L_Ag,c × Rec_Ag × P_Ag          [ingreso bruto plata, $]
I_neto = (IB_Au + IB_Ag) × (1 − D_f)         [ingreso neto, $]
C_tot  = T × (C_p + C_t)                      [costo total, $]
NSR    = I_neto − C_tot                        [$]
```
*Ref.: SME Mining Engineering Handbook, 3ra Ed., Cap. 5.2; Hustrulid & Kuchta (2006)*

### 3. Simulación Monte Carlo
```
L_Au,i  ~  N(L_Au,c, σ_m)          truncada en [0, +∞)
L_Ag,i  ~  N(L_Ag,c, σ_Ag)         truncada en [0, +∞)
           σ_Ag = 0.15 × L̂_Ag     (CV=15%, Pitard 1993)

Rec_Au,cian,i  ~  N(Rec_Au,cian, 0.03)  recortada en [0.50, 0.99]
Rec_Ag,cian,i  ~  N(Rec_Ag,cian, 0.04)  recortada en [0.40, 0.99]
Rec_Au,heap,i  ~  N(Rec_Au,heap, 0.05)  recortada en [0.30, 0.99]
Rec_Ag,heap,i  ~  N(Rec_Ag,heap, 0.06)  recortada en [0.10, 0.99]

E[NSR] = (1/N) × Σ NSR_i
VaR    = P10(NSR_i)
```
*Ref.: Napier-Munn et al. (1996); SME Handbook Cap. 24*

### 4. Balance de Guardia
```
T_k     ~  Uniforme(0.90·T, 1.10·T)          [variación de llenado ±10%]
MF_Au   = Σ T_k × L_Au,k × Rec_Au,ruta,k     [gramos]
MF_Ag   = Σ T_k × L_Ag,k × Rec_Ag,ruta,k     [gramos]
Efic.   = (NSR_real / NSR_óptimo) × 100       [%]
```

### 5. Correlaciones de Sensibilidad
```
Pearson r  = Cov(X, NSR) / (σ_X × σ_NSR)      [sensibilidad lineal]
Spearman ρ = Pearson aplicado a rangos          [robusto a no-linealidades]
```

---

## 🗂️ Estructura del Repositorio

```
minebalance/
├── app.py               # Aplicación web Streamlit — 1277 líneas auditadas
├── requirements.txt     # Dependencias del proyecto
└── README.md            # Documentación completa
```

---

## 🖥️ Pestañas de la Aplicación

| Pestaña | Contenido |
|---|---|
| 📊 NSR Determinístico | Cálculo paso a paso con tabla de componentes |
| 🎲 Monte Carlo | Histograma, CDF, distribución de leyes, boxplot, scatter |
| 🔍 Sensibilidad | Tornado (Pearson + Spearman), diagrama polar |
| 🚛 Balance Guardia | Gráfico por volquete, distribución de destinos, tabla completa |
| 📋 Resumen | Tabla ejecutiva completa de todos los indicadores |
| 📥 Descargar Excel | Archivo con 5 hojas de resultados |

---

## 📊 Gráficos Generados

| Fig. | Nombre | Descripción técnica |
|---|---|---|
| 1 | Histograma NSR MC | Distribución de probabilidad del NSR. Líneas P10, media, P90 y umbral NSR=0 |
| 2 | CDF NSR | Probabilidad acumulada. Permite leer P(NSR ≤ x) directamente |
| 3 | Tornado de sensibilidad | Pearson y Spearman por variable. Identifica qué variable domina la variabilidad |
| 4 | Scatter Ley Au vs NSR | Nube de puntos MC. Muestra relación ley-valor y cut-off |
| 5 | Distribución de leyes | L_Au y L_Ag simuladas vs cut-offs y ley corregida |
| 6 | Comparación NSR | Barras comparativas NSR determinístico por ruta |
| 7 | Boxplot NSR | Mediana, IQR [P25–P75] y bigotes [P5–P95] por ruta |
| 8 | Radar de sensibilidad | |Spearman| por variable en coordenadas polares |
| 9 | Balance de guardia | NSR óptimo vs real + distribución de destinos + balance total |

---

## ⚙️ Instalación y Uso

### 1. Clonar el repositorio
```bash
git clone https://github.com/tu_usuario/minebalance.git
cd minebalance
```

### 2. Instalar dependencias
```bash
pip install -r requirements.txt
```

### 3. Ejecutar la aplicación
```bash
streamlit run app.py
```

Se abre automáticamente en `http://localhost:8501`

---

## 📦 Dependencias

| Librería | Versión mínima | Uso principal |
|---|---|---|
| `numpy` | 1.24.0 | Cálculos vectoriales, distribuciones, correlaciones |
| `matplotlib` | 3.7.0 | Todos los gráficos (9 figuras) |
| `openpyxl` | 3.1.0 | Exportación Excel con 5 hojas formateadas |
| `scipy` | 1.11.0 | Correlación de Spearman (`scipy.stats.spearmanr`) |
| `streamlit` | 1.32.0 | Interfaz web interactiva |
| `pandas` | 2.0.0 | Tabla de volquetes en pestaña Balance de Guardia |

---

## ✅ Tests de Verificación

El código incluye 8 tests unitarios ejecutables:

```bash
python3 -c "
import sys, unittest.mock as mock
sys.modules['streamlit'] = mock.MagicMock()
import importlib.util
spec = importlib.util.spec_from_file_location('app', 'app.py')
app = importlib.util.module_from_spec(spec)
spec.loader.exec_module(app)

# Test NSR vs memoria de cálculo
gau, _ = app.calc_corrected_grades(3.5, 45.0, 0.91)
nsr_h, *_ = app.calc_nsr(20, gau, 45.0*0.91, 0.65, 0.38, 39.0, 0.48, 0.05, 62.0, 7.0)
assert abs(nsr_h - 295.97) < 1.0
print('✔ NSR Heap verificado:', round(nsr_h, 2))

# Test bug 2 corregido
dest, _ = app.calc_decision(-100.0, -200.0, 3.5, 2.5, 1.2)
assert dest == 'BOTADERO'
print('✔ Bug 2 corregido: NSR negativos → BOTADERO')
"
```

---

## 📚 Referencias Bibliográficas

- Hustrulid, W. & Kuchta, M. (2006). *Open Pit Mine Planning and Design*. 2nd Ed. Taylor & Francis.
- SME Mining Engineering Handbook (2011). 3rd Ed. Society for Mining, Metallurgy and Exploration. Cap. 5.2, 24.
- Pitard, F.F. (1993). *Pierre Gy's Sampling Theory and Sampling Practice*. 2nd Ed. CRC Press. Tabla 3.2.
- Napier-Munn, T.J. et al. (1996). *Mineral Comminution Circuits*. JKMRC, University of Queensland.
- Hammersley, J.M. & Handscomb, D.C. (1964). *Monte Carlo Methods*. Methuen & Co., London.
- Ang, A.H. & Tang, W.H. (1984). *Probability Concepts in Engineering Planning and Design*. Vol. 1. Wiley.
- Carrasco, P. & Jélvez, E. (2012). Reconciliation in underground mining. *Int. J. Mining Sci. Technol.*, 22(5), 691–697.
- LBMA (2025). Gold and Silver Price Statistics. https://www.lbma.org.uk

---

## 📄 Licencia

Proyecto académico — Universidad Nacional del Altiplano, Puno, Perú.
Uso libre para fines educativos e investigación en ingeniería de minas.
