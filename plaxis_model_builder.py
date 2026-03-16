"""
plaxis_model_builder.py
-----------------------
Reads a structured Excel workbook and builds a complete PLAXIS 2D model
from scratch — no manual GUI interaction required.

Pipeline
--------
  1. Launch PLAXIS 2D and create a new project
  2. Read borehole profile, soil properties, and loads from Excel
  3. Build soil contour, boreholes, and stratigraphy
  4. Create and assign Mohr-Coulomb soil materials (with anisotropic K0 support)
  5. Add line loads from Excel; assign each to its staged-construction phase
  6. Generate mesh
  7. Create and calculate staged-construction phases
  8. Extract full field results: displacements, stresses, strains (all nodes)
  9. Extract monitoring point history (user-defined locations)
 10. Run phi-c reduction → Factor of Safety
 11. Export 4 CSV files + key indicators summary

Excel input format  (see Soil_input.xlsx)
------------------------------------------
  Sheet "OHE Ground Profile"  — borehole x-positions in row 0,
                                layer top/bottom elevations in subsequent rows
  Sheet "Soil properties"     — Mohr-Coulomb parameters per layer
  Sheet "Loads"               — line load extents, magnitudes, phase labels

Usage
-----
  1. Edit USER SETTINGS below.
  2. Ensure PLAXIS 2D 2024 is installed and licensed.
  3. pip install pandas openpyxl
  4. python plaxis_model_builder.py

Requirements
------------
  plxscripting   (bundled with PLAXIS — no pip install needed)
  pandas >= 2.0
  openpyxl >= 3.1
"""

from plxscripting.easy import *
import subprocess
import time
import pandas as pd

# ── USER SETTINGS ─────────────────────────────────────────────────────────────
PLAXIS_PATH  = r'C:\Program Files\Seequent\PLAXIS 2D 2024\Plaxis2DXInput.exe'
EXCEL_PATH   = r'C:\Users\rufus\Desktop\crazy\Soil_input.xlsx'
OUTPUT_DIR   = r'C:\Users\rufus\Desktop\crazy'

PORT_i       = 10000
PORT_o       = 10001
PASSWORD     = 'SxDBR<TYKRAX834~'

# Model domain — extend as needed for your geometry
DOMAIN_X_MIN = -15
DOMAIN_X_MAX =  15
DOMAIN_Y_MIN = -10
DOMAIN_Y_MAX =  10

# Mesh coarseness factor (0 = very coarse, 0.05 = fine)
MESH_FACTOR  = 0.05

# Monitoring point locations [name, x, y_offset_below_surface]
# y is computed as surface_y minus the offset
MONITORING_NODES = [
    ("centre_surface",  0,   0.1),
    ("centre_mid",      0,   5.0),
    ("left_quarter",   -7,   2.0),
    ("right_quarter",   7,   2.0),
]
MONITORING_STRESS_PTS = [
    ("sp_centre_mid",   0,   5.0),
    ("sp_left",        -7,   3.0),
    ("sp_right",        7,   3.0),
]
# ─────────────────────────────────────────────────────────────────────────────


# ── SECTION 1: LAUNCH ─────────────────────────────────────────────────────────

def launch_plaxis():
    print("[1/8] Launching PLAXIS 2D and creating new project...")
    subprocess.Popen(
        [PLAXIS_PATH,
         f'--AppServerPassword={PASSWORD}',
         f'--AppServerPort={PORT_i}'],
        shell=False
    )
    time.sleep(10)
    s_i, g_i = new_server('localhost', PORT_i, password=PASSWORD)
    s_i.new()
    print("      New project created.")
    return s_i, g_i


# ── SECTION 2: READ EXCEL ─────────────────────────────────────────────────────

def read_excel(filepath):
    print(f"[2/8] Reading input from: {filepath}")
    df_soil    = pd.read_excel(filepath, sheet_name="OHE Ground Profile", engine="openpyxl")
    df_soilmat = pd.read_excel(filepath, sheet_name="Soil properties",    engine="openpyxl")
    df_loads   = pd.read_excel(filepath, sheet_name="Loads",              engine="openpyxl")

    # Ground surface = maximum Top value across all boreholes
    surface_y = float(df_soil.iloc[1, 1:].max())
    print(f"      Ground surface y = {surface_y} m")
    print(f"      Boreholes: {len(df_soil.columns) - 1}")
    print(f"      Soil layers: {df_soil.count()[0] - 2}")
    print(f"      Soil materials: {len(df_soilmat)}")
    print(f"      Load entries: {len(df_loads)}")
    return df_soil, df_soilmat, df_loads, surface_y


# ── SECTION 3: GEOMETRY ───────────────────────────────────────────────────────

def build_geometry(g_i, df_soil):
    print("[3/8] Building soil contour, boreholes, and stratigraphy...")
    g_i.SoilContour.initializerectangular(
        DOMAIN_X_MIN, DOMAIN_Y_MIN,
        DOMAIN_X_MAX, DOMAIN_Y_MAX
    )

    n_bh     = len(df_soil.columns) - 1
    n_layers = df_soil.count()[0] - 2

    # First borehole
    g_i.borehole(df_soil.iloc[0, 1])
    g_i.soillayer(0)
    g_i.Soillayers[0].Zones[0].Top.set(df_soil.iloc[1, 1])

    # Remaining boreholes + tops
    for j in range(1, n_bh):
        g_i.borehole(df_soil.iloc[0, j + 1])
        g_i.Soillayers[0].Zones[j].Top.set(df_soil.iloc[1, j + 1])

    # Layer bottoms — first borehole column
    for i in range(n_layers):
        if i < n_layers - 1:
            g_i.soillayer(1)
        g_i.Soillayers[i].Zones[0].Bottom.set(df_soil.iloc[i + 2, 1])

    # Layer bottoms — remaining boreholes
    for j in range(1, n_bh):
        for i in range(n_layers):
            g_i.Soillayers[i].Zones[j].Bottom.set(df_soil.iloc[i + 2, j + 1])

    print(f"      {n_layers} layers across {n_bh} boreholes created.")


# ── SECTION 4: MATERIALS ──────────────────────────────────────────────────────

def build_materials(g_i, df_soilmat, df_soil):
    print("[4/8] Creating and assigning soil materials...")

    for i in range(len(df_soilmat)):
        row  = df_soilmat.iloc[i]
        name = row.iloc[1]

        materialmodel = 2  # Mohr-Coulomb
        gammaUnsat    = float(row.iloc[3])
        gammaSat      = float(row.iloc[3])
        Eref          = float(row.iloc[4])
        nu            = float(row.iloc[5])
        cref          = float(row.iloc[6])
        phi           = float(row.iloc[7])
        TensileStr    = float(row.iloc[8])

        # Interface strength
        rinter_val = float(row.iloc[9])
        if rinter_val > 0:
            InterfaceStrength = 'Manual'
            Rinter            = rinter_val
        else:
            InterfaceStrength = 'Rigid'
            Rinter            = 1.0

        # K0 determination
        if str(row.iloc[10]) == 'F':
            K0Determination = 1
            K0PrimaryIsK0Secondary = (str(row.iloc[11]) == 'T')
            K0Primary   = float(row.iloc[12])
            K0Secondary = float(row.iloc[12]) if K0PrimaryIsK0Secondary else float(row.iloc[13])
        else:
            K0Determination        = 0
            K0PrimaryIsK0Secondary = True
            K0Primary              = 0.5
            K0Secondary            = 0.5

        mat = g_i.soilmat()
        mat.setproperties(
            "Identification",                 name,
            "SoilModel",                      materialmodel,
            "gammaUnsat",                     gammaUnsat,
            "gammaSat",                       gammaSat,
            "Eref",                           Eref,
            "nu",                             nu,
            "cref",                           cref,
            "phi",                            phi,
            "psi",                            0,
            "TensileStrength",                TensileStr,
            "InterfaceStrengthDetermination", InterfaceStrength,
            "Rinter",                         Rinter,
            "K0Determination",                K0Determination,
            "K0PrimaryIsK0Secondary",         K0PrimaryIsK0Secondary,
            "K0Primary",                      K0Primary,
            "K0Secondary",                    K0Secondary,
        )
        print(f"      Material created: {name}  (E={Eref:.0f} kPa, φ={phi}°, c={cref} kPa)")

    # Assign materials to soil layers by matching layer name in ground profile
    soilmat_list = [m for m in g_i.Materials[:] if m.TypeName.value == 'SoilMat']
    n_layers = df_soil.count()[0] - 2
    assigned = 0
    for j in range(n_layers):
        layer_name = df_soil.iloc[j + 2, 0]
        for m in soilmat_list:
            if layer_name == m.Name:
                g_i.Soils[j].setmaterial(m)
                assigned += 1
                break

    print(f"      Materials assigned to {assigned}/{n_layers} layers.")


# ── SECTION 5: LOADS ──────────────────────────────────────────────────────────

def add_loads(g_i, df_loads, surface_y):
    print("[5/8] Adding line loads from Excel...")
    g_i.gotostructures()
    load_objects = []

    for i in range(len(df_loads)):
        row         = df_loads.iloc[i]
        load_name   = str(row.iloc[0])
        x_start     = float(row.iloc[1])
        x_end       = float(row.iloc[2])
        qy          = float(row.iloc[3])
        qx          = float(row.iloc[4])
        phase_label = str(row.iloc[5])
        y           = surface_y

        g_i.lineload(
            (x_start, y), (x_end, y),
            "qy_start", qy,
            "qx_start", qx,
        )
        load_index = len(list(g_i.LineLoads)) - 1
        load_objects.append((load_name, phase_label, load_index))
        print(f"      [{i}] {load_name}: x=[{x_start}, {x_end}]  qy={qy} kPa  → {phase_label}")

    return load_objects


# ── SECTION 6: MESH ───────────────────────────────────────────────────────────

def generate_mesh(g_i):
    print(f"[6/8] Generating mesh (factor={MESH_FACTOR})...")
    g_i.gotomesh()
    g_i.mesh(MESH_FACTOR)
    print("      Mesh generated.")


# ── SECTION 7: PHASES + CALCULATION ──────────────────────────────────────────

def build_phases_and_calculate(g_i, load_objects):
    print("[7/8] Creating staged-construction phases and calculating...")
    g_i.gotostages()

    phase0 = g_i.InitialPhase
    phase0.Identification = "Initial Stress (K0)"

    # Unique phases in appearance order
    seen, phase_order = {}, []
    for _, label, _ in load_objects:
        if label not in seen:
            seen[label] = None
            phase_order.append(label)

    plaxis_phases = {}
    parent = phase0
    for label in phase_order:
        ph = g_i.phase(parent)
        ph.Identification = label
        plaxis_phases[label] = ph
        parent = ph
        print(f"      Phase created: '{label}'")

    # Activate loads in their assigned phases (PLAXIS carries activation forward)
    for load_name, phase_label, load_idx in load_objects:
        ph = plaxis_phases[phase_label]
        g_i.LineLoads[load_idx].Active[ph] = True
        print(f"      Activated '{load_name}' in '{phase_label}'")

    g_i.calculate()
    print("      Calculation complete.")
    return plaxis_phases


# ── SECTION 8: RESULTS ────────────────────────────────────────────────────────

NODE_TYPES = [
    ("Ux",    "Ux_m",    "node"),
    ("Uy",    "Uy_m",    "node"),
    ("Utot",  "Utot_m",  "node"),
    ("dUx",   "dUx_m",   "node"),
    ("dUy",   "dUy_m",   "node"),
    ("dUtot", "dUtot_m", "node"),
]

STRESS_TYPES = [
    ("SigxxE",             "SigxxEff_kPa",      "stresspoint"),
    ("SigyyE",             "SigyyEff_kPa",      "stresspoint"),
    ("Sigxy",              "Sigxy_kPa",         "stresspoint"),
    ("SigmaEffective1",    "SigEff1_kPa",       "stresspoint"),
    ("SigmaEffective3",    "SigEff3_kPa",       "stresspoint"),
    ("MeanEffStress",      "MeanEffStress_kPa", "stresspoint"),
    ("DeviatoricStress",   "q_kPa",             "stresspoint"),
    ("Eps1",               "Eps1",              "stresspoint"),
    ("Eps2",               "Eps2",              "stresspoint"),
    ("PEpsxx",             "PlasticEpsxx",      "stresspoint"),
    ("PEpsyy",             "PlasticEpsyy",      "stresspoint"),
    ("PExcess",            "PExcess_kPa",       "stresspoint"),
    ("PActive",            "PActive_kPa",       "stresspoint"),
    ("RelativeShearStress","TauRel",             "stresspoint"),
    ("PlasticPoint",       "PlasticStatus",     "stresspoint"),
]


def safe_get(g_o, ph_o, attr, pt_type):
    try:
        rt = getattr(g_o.ResultTypes.Soil, attr)
        return list(g_o.getresults(ph_o, rt, pt_type))
    except Exception as e:
        print(f"        SKIP {attr}: {e}")
        return None


def extract_results(g_i, g_o, plaxis_phases, surface_y):
    print("[8/8] Extracting field results...")
    field_rows, stress_rows = [], []

    for label, ph_s in plaxis_phases.items():
        ph_o = get_equivalent(ph_s, g_o)

        # Displacement fields
        node_data = {col: safe_get(g_o, ph_o, attr, pt) for attr, col, pt in NODE_TYPES}
        uy   = node_data.get("Uy_m")   or []
        ux   = node_data.get("Ux_m")   or []
        utot = node_data.get("Utot_m") or []
        n    = len(uy)

        print(f"\n      Phase: {label}  ({n} nodes)")
        if uy:   print(f"        Max settlement : {min(uy):.6f} m")
        if uy:   print(f"        Max heave      : {max(uy):.6f} m")
        if utot: print(f"        Max |Utot|     : {max(utot):.6f} m")
        if ux:   print(f"        Max |Ux|       : {max(abs(v) for v in ux):.6f} m")

        for k in range(n):
            row = {"Phase": label, "Node": k}
            for attr, col, pt in NODE_TYPES:
                row[col] = node_data[col][k] if node_data[col] else None
            field_rows.append(row)

        # Stress/strain fields
        sp_data = {col: safe_get(g_o, ph_o, attr, pt) for attr, col, pt in STRESS_TYPES}
        n_sp  = next((len(v) for v in sp_data.values() if v), 0)
        sig1  = sp_data.get("SigEff1_kPa") or []
        pex   = sp_data.get("PExcess_kPa") or []
        tau   = sp_data.get("TauRel")      or []
        print(f"        Stress points  : {n_sp}")
        if sig1: print(f"        Min σ'1        : {min(sig1):.3f} kPa")
        if pex:  print(f"        Max excess u   : {max(pex):.3f} kPa")
        if tau:  print(f"        Max τ_rel      : {max(tau):.4f}")

        for k in range(n_sp):
            row = {"Phase": label, "StressPoint": k}
            for attr, col, pt in STRESS_TYPES:
                row[col] = sp_data[col][k] if sp_data[col] else None
            stress_rows.append(row)

    return field_rows, stress_rows


def extract_monitoring(g_i, g_o, plaxis_phases, surface_y):
    print("\n      Setting up monitoring points...")
    g_i.gotostages()
    g_i.selectmeshpoints()

    curve_pts, sp_pts = {}, {}
    for name, x, offset in MONITORING_NODES:
        y = surface_y - offset
        try:
            curve_pts[name] = g_o.addcurvepoint("node", (x, y))
            print(f"        Node '{name}' at ({x}, {y:.1f})")
        except Exception as e:
            print(f"        SKIP node '{name}': {e}")

    for name, x, offset in MONITORING_STRESS_PTS:
        y = surface_y - offset
        try:
            sp_pts[name] = g_o.addcurvepoint("Stress point", (x, y))
            print(f"        Stress pt '{name}' at ({x}, {y:.1f})")
        except Exception as e:
            print(f"        SKIP sp '{name}': {e}")

    g_o.update()

    # Recalculate with monitoring points active
    for ph in plaxis_phases.values():
        ph.ShouldCalculate = True
    g_i.calculate()

    POINT_NODE_TYPES = [
        ("Ux",    "Ux_m"),
        ("Uy",    "Uy_m"),
        ("Utot",  "Utot_m"),
        ("dUy",   "dUy_m"),
    ]
    POINT_SP_TYPES = [
        ("SigxxE",             "SigxxEff_kPa"),
        ("SigyyE",             "SigyyEff_kPa"),
        ("Sigxy",              "Sigxy_kPa"),
        ("SigmaEffective1",    "SigEff1_kPa"),
        ("SigmaEffective3",    "SigEff3_kPa"),
        ("MeanEffStress",      "MeanEffStress_kPa"),
        ("DeviatoricStress",   "q_kPa"),
        ("Eps1",               "Eps1"),
        ("PExcess",            "PExcess_kPa"),
        ("RelativeShearStress","TauRel"),
        ("PlasticPoint",       "PlasticStatus"),
    ]

    # Re-open output after recalculation
    last_ph = list(plaxis_phases.values())[-1]
    out_port = g_i.view(last_ph)
    _, g_o2  = new_server('localhost', out_port, password=PASSWORD)

    point_rows = []
    for label, ph_s in plaxis_phases.items():
        ph_o = get_equivalent(ph_s, g_o2)
        for pt_name, cp in curve_pts.items():
            row = {"Phase": label, "Point": pt_name}
            for attr, col in POINT_NODE_TYPES:
                try:
                    rt       = getattr(g_o2.ResultTypes.Soil, attr)
                    row[col] = g_o2.getcurveresults(cp, ph_o, rt)
                except Exception:
                    row[col] = None
            point_rows.append(row)

        for pt_name, sp in sp_pts.items():
            row = {"Phase": label, "Point": pt_name}
            for attr, col in POINT_SP_TYPES:
                try:
                    rt       = getattr(g_o2.ResultTypes.Soil, attr)
                    row[col] = g_o2.getcurveresults(sp, ph_o, rt)
                except Exception:
                    row[col] = None
            point_rows.append(row)

    return point_rows


def run_fos(g_i, plaxis_phases):
    print("\n      Running Factor of Safety (phi-c reduction)...")
    g_i.gotostages()
    fos_phase = g_i.phase(list(plaxis_phases.values())[-1])
    fos_phase.Identification    = "Safety (FoS)"
    fos_phase.DeformCalcType    = fos_phase.DeformCalcType.safety
    g_i.calculate(fos_phase)

    fos_port   = g_i.view(fos_phase)
    _, g_of    = new_server('localhost', fos_port, password=PASSWORD)
    fos_ph_o   = get_equivalent(fos_phase, g_of)
    reached    = fos_ph_o.Reached

    fos_value = None
    for attr in ["SumMsf", "Msf", "StrengthReductionFactor", "Value", "FoS"]:
        try:
            fos_value = getattr(reached, attr).value
            print(f"      FoS (Reached.{attr}) = {fos_value:.4f}")
            break
        except Exception:
            continue

    if fos_value is None:
        print("      Could not read FoS automatically. Check reached.echo() in PLAXIS.")

    return fos_value


# ── SECTION 9: SAVE ───────────────────────────────────────────────────────────

def save_results(field_rows, stress_rows, point_rows, plaxis_phases, fos_value, output_dir):
    df_field  = pd.DataFrame(field_rows)
    df_stress = pd.DataFrame(stress_rows)
    df_points = pd.DataFrame(point_rows)

    # Key indicators summary
    summary_rows = []
    for label in plaxis_phases:
        fn  = df_field[df_field["Phase"] == label]
        sp  = df_stress[df_stress["Phase"] == label]
        row = {
            "Phase":           label,
            "Max_Settlement_m": fn["Uy_m"].min()           if not fn.empty else None,
            "Max_Heave_m":      fn["Uy_m"].max()           if not fn.empty else None,
            "Max_Ux_m":         fn["Ux_m"].abs().max()     if not fn.empty else None,
            "Max_Utot_m":       fn["Utot_m"].max()         if not fn.empty else None,
            "Min_SigEff1_kPa":  sp["SigEff1_kPa"].min()   if "SigEff1_kPa" in sp.columns and not sp.empty else None,
            "Max_PExcess_kPa":  sp["PExcess_kPa"].max()   if "PExcess_kPa" in sp.columns and not sp.empty else None,
            "Max_TauRel":       sp["TauRel"].max()         if "TauRel"      in sp.columns and not sp.empty else None,
            "FoS":              fos_value if label == list(plaxis_phases.keys())[-1] else "",
        }
        summary_rows.append(row)

    df_summary = pd.DataFrame(summary_rows)
    files = {
        "results_displacements.csv":     df_field,
        "results_stress_strain.csv":     df_stress,
        "results_monitoring_points.csv": df_points,
        "key_indicators_summary.csv":    df_summary,
    }

    print("\n=== FILES SAVED ===")
    for fname, df in files.items():
        path = f"{output_dir}\\{fname}"
        df.to_csv(path, index=False)
        print(f"  {fname:45s} {len(df):>6} rows  →  {path}")

    print("\n=== KEY INDICATORS SUMMARY ===")
    print(df_summary.to_string(index=False))
    if fos_value:
        print(f"\nFactor of Safety (FoS) = {fos_value:.4f}")


# ── MAIN ──────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    s_i, g_i = launch_plaxis()
    df_soil, df_soilmat, df_loads, surface_y = read_excel(EXCEL_PATH)
    build_geometry(g_i, df_soil)
    build_materials(g_i, df_soilmat, df_soil)
    load_objects = add_loads(g_i, df_loads, surface_y)
    generate_mesh(g_i)
    plaxis_phases = build_phases_and_calculate(g_i, load_objects)

    # Open output server for results
    last_ph = list(plaxis_phases.values())[-1]
    out_port = g_i.view(last_ph)
    _, g_o   = new_server('localhost', out_port, password=PASSWORD)

    field_rows, stress_rows = extract_results(g_i, g_o, plaxis_phases, surface_y)
    point_rows              = extract_monitoring(g_i, g_o, plaxis_phases, surface_y)
    fos_value               = run_fos(g_i, plaxis_phases)
    save_results(field_rows, stress_rows, point_rows, plaxis_phases, fos_value, OUTPUT_DIR)

    print("\nAll done.")
