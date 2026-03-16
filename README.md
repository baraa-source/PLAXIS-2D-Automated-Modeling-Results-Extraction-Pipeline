# PLAXIS 2D Model Builder — Excel-Driven Automated FEM Analysis

Builds a complete PLAXIS 2D geotechnical model from a single Excel workbook — no manual GUI interaction required. Reads borehole stratigraphy, Mohr-Coulomb soil properties, and staged loading from three structured sheets, then automates the full analysis pipeline through to Factor of Safety and CSV result export.

Developed as part of MSc geotechnical engineering research for automating parametric ground response studies.

---

## What this does

```
Soil_input.xlsx
      │
      ├── OHE Ground Profile   → boreholes + layer elevations
      ├── Soil properties      → Mohr-Coulomb parameters (E, ν, c, φ, K0)
      └── Loads                → line load extents, magnitudes, phase labels
                │
                ▼
  plaxis_model_builder.py
      │
      ├─ [1] Launch PLAXIS 2D, create new project
      ├─ [2] Read Excel input
      ├─ [3] Build soil contour, boreholes, stratigraphy
      ├─ [4] Create + assign Mohr-Coulomb materials (anisotropic K0 supported)
      ├─ [5] Add line loads with staged-phase assignment
      ├─ [6] Generate mesh
      ├─ [7] Create + calculate staged-construction phases
      ├─ [8] Extract full field results (displacements + stress/strain, all nodes)
      ├─ [9] Extract monitoring point histories (user-defined locations)
      ├─ [10] Run phi-c reduction → Factor of Safety
      └─ [11] Export 4 CSV files + key indicators summary
```

---

## Geotechnical context

The workflow targets **multi-borehole ground models** with staged surface loading — typical for infrastructure corridor assessments, embankment loading studies, or any project where stratigraphy varies laterally and loads are applied in construction sequences.

The included example (`Soil_input.xlsx`) models a **sandstone rock mass** with 5 Mohr-Coulomb classes (SZ through SSI), 4 boreholes capturing lateral variation, and two staged UDL loads (surface UDL in Phase 1, strip load in Phase 2).

Key outputs generated automatically:

| File | Contents |
|---|---|
| `results_displacements.csv` | Ux, Uy, Utot, incremental displacements at every node, every phase |
| `results_stress_strain.csv` | σ'xx, σ'yy, τxy, σ'1, σ'3, p', q, plastic strains, excess pore pressure, τ_rel, plastic status — all stress points |
| `results_monitoring_points.csv` | Displacement and stress history at user-defined locations |
| `key_indicators_summary.csv` | Max settlement, heave, Ux, min σ'1, max excess u, max τ_rel, FoS — one row per phase |

---

## Excel input format

### Sheet 1 — `OHE Ground Profile`

| Name | BH1 | BH2 | BH3 | BH4 |
|---|---|---|---|---|
| x coord | 7 | 5 | 0 | -4 |
| Top | 8 | 8 | 8 | 9 |
| SZ | 6 | 6 | 5 | 5 |
| SSIV | 4 | 4 | 4 | 4 |
| ... | | | | |

- Row 0 = borehole x-coordinates
- Row 1 = ground surface elevations (y) — the script auto-detects `surface_y = max(Top)`
- Rows 2+ = bottom elevation of each layer at each borehole
- Column A = layer name (must match `Identification` in Soil properties sheet)

### Sheet 2 — `Soil properties`

| Description | Name | Model | γ (kN/m³) | E' (kPa) | ν' | c' (kPa) | φ (°) | Tensile (kPa) | Rinter | K0 auto? | K0x=K0y? | K0x | K0y |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Sandstone Class 5 | SZ | MC | 22 | 100000 | 0.30 | 15 | 40 | 2 | 0.67 | F | F | 1.0 | 0.5 |

- `K0 auto?` = `A` for automatic (Jaky), `F` for fixed
- `K0x=K0y?` = `T` for isotropic, `F` for anisotropic (K0x ≠ K0y)
- `Rinter` > 0 = Manual interface strength; ≤ 0 = Rigid

### Sheet 3 — `Loads`

| LoadName | x_start | x_end | qy_start | qx_start | PhaseApplied |
|---|---|---|---|---|---|
| Surface UDL | -15 | -5 | -50 | 0 | Phase 1 |
| Strip Load | -15 | -11 | -50 | 0 | Phase 2 |

- `qy_start` negative = downward (compression)
- `PhaseApplied` must be a consistent label — the script creates one PLAXIS phase per unique label, in order of first appearance
- Loads are activated cumulatively (Phase 2 inherits Phase 1 loads)

---

## Requirements

- **PLAXIS 2D 2024** — installed and licensed
- **Python 3.9+**
- `plxscripting` — bundled with PLAXIS, no separate install
- Python packages:

```
pip install pandas openpyxl
```

---

## Setup and usage

1. Clone or download this repository.
2. Open `plaxis_model_builder.py` and update **USER SETTINGS**:

```python
PLAXIS_PATH = r'C:\Program Files\Seequent\PLAXIS 2D 2024\Plaxis2DXInput.exe'
EXCEL_PATH  = r'C:\path\to\your\Soil_input.xlsx'
OUTPUT_DIR  = r'C:\path\to\output\folder'
```

3. Edit `Soil_input.xlsx` with your project data (or use the included example).
4. Run:

```bash
python plaxis_model_builder.py
```

PLAXIS 2D will launch automatically. The script prints progress to the console and saves results to `OUTPUT_DIR` when complete.

---

## Monitoring point configuration

Edit `MONITORING_NODES` and `MONITORING_STRESS_PTS` in USER SETTINGS to place displacement and stress monitoring points at any location. y-coordinate is computed as `surface_y - offset` so monitoring points track the model automatically if the ground surface elevation changes.

```python
MONITORING_NODES = [
    ("centre_surface",  0,   0.1),   # (name, x, depth_below_surface)
    ("left_edge",      -7,   2.0),
]
```

---

## Extending this workflow

- **Parametric studies:** loop over E or φ ranges in the soil properties sheet, re-run `build_materials()` and `build_phases_and_calculate()`, collect FoS into a results table
- **Additional structure types:** add plate elements (retaining walls, slabs) by extending `add_loads()` with `g_i.plate()` calls after the load loop
- **Groundwater:** add `g_i.waterlevel()` calls in the geometry section and set `g_i.InitialPhase.WaterConditions` to activate pore pressure
- **Report automation:** pipe `key_indicators_summary.csv` into `matplotlib` or `reportlab` to generate a PDF summary automatically

---

## Project structure

```
plaxis-model-builder/
├── plaxis_model_builder.py   # Main script — full pipeline
├── Soil_input.xlsx           # Excel input template (editable)
├── requirements.txt
└── results/                  # Output folder (created on first run)
    ├── results_displacements.csv
    ├── results_stress_strain.csv
    ├── results_monitoring_points.csv
    └── key_indicators_summary.csv
```

---

## Key PLAXIS scripting API calls used

| Call | Purpose |
|---|---|
| `s_i.new()` | Create a new PLAXIS project |
| `g_i.SoilContour.initializerectangular(x1,y1,x2,y2)` | Define model domain |
| `g_i.borehole(x)` | Add a borehole at x-coordinate |
| `g_i.soillayer(n)` | Add a soil layer |
| `g_i.Soillayers[i].Zones[j].Top/Bottom.set(y)` | Set layer elevations per borehole |
| `g_i.soilmat()` + `mat.setproperties(...)` | Create and configure a soil material |
| `g_i.Soils[i].setmaterial(mat)` | Assign material to a soil layer |
| `g_i.lineload((x1,y1),(x2,y2), "qy_start", v)` | Add a distributed line load |
| `g_i.LineLoads[i].Active[phase] = True` | Activate a load in a specific phase |
| `g_i.mesh(factor)` | Generate mesh with refinement factor |
| `g_i.phase(parent)` | Create a staged-construction phase |
| `g_i.calculate()` | Run all phases |
| `g_o.getresults(ph, ResultType, "node")` | Extract field results |
| `g_o.addcurvepoint("node", (x,y))` | Register a monitoring point |
| `fos_phase.DeformCalcType.safety` | Switch phase to phi-c reduction |

---

## Author

MSc Geotechnical Engineering  
Python automation for PLAXIS 2D numerical modelling
email : chalalbaraa@gmail.com
---

## License

MIT — free to use and adapt. Attribution appreciated.
