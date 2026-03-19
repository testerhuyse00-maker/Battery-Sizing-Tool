import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
# PAGE CONFIG
# ─────────────────────────────────────────────
st.set_page_config(page_title="Substation Battery Engineering Tool", layout="wide")

st.title("🔋 Substation DC System Design Tool")
st.markdown("""
**Comprehensive engineering tool based on:**
- **IEEE 485 / IEEE 1115**: Sizing of Lead-Acid / NiCd Batteries for Stationary Applications
- **IEC 62485-2**: Safety requirements & ventilation for stationary batteries
- **Eskom DSP 34-1299**: Design standard for DC & auxiliary supplies
""")

# ─────────────────────────────────────────────
# IED REFERENCE DATA  (from Eskom Reference sheet)
# ─────────────────────────────────────────────
IED_REFERENCE = {
    "ABB REF615":        {"power_w": 15.1,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "ABB RED670":        {"power_w": 50.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "ABB REF620":        {"power_w": 40.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "SEL 751":           {"power_w": 25.0,  "v_min": 88,  "v_max": 137, "type": "Protection"},
    "SEL 851":           {"power_w": 12.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "SEL 487E":          {"power_w": 35.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "SEL 8010 ICON":     {"power_w": 65.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "SEL 3530 RTAC":     {"power_w": 30.0,  "v_min": 88,  "v_max": 132, "type": "RTU/SCADA"},
    "SEL 3555 RTAC":     {"power_w": 188.0, "v_min": 88,  "v_max": 132, "type": "RTU/SCADA"},
    "ABB RTU560 CMR01":  {"power_w": 25.0,  "v_min": 88,  "v_max": 132, "type": "RTU/SCADA"},
    "ABB RTU560 CMR02":  {"power_w": 30.0,  "v_min": 88,  "v_max": 132, "type": "RTU/SCADA"},
    "ABB 5AGW3100":      {"power_w": 40.0,  "v_min": 88,  "v_max": 132, "type": "Gateway"},
    "ABB 5AGW5100":      {"power_w": 210.0, "v_min": 88,  "v_max": 132, "type": "Gateway"},
    "ABB 5FZD3920":      {"power_w": 19.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "ABB 5FZD5820":      {"power_w": 80.0,  "v_min": 88,  "v_max": 132, "type": "Protection"},
    "ABB 5BZ3900 Buszone":{"power_w": 19.0, "v_min": 88,  "v_max": 132, "type": "Protection"},
    "Emergency Lighting (per fitting)": {"power_w": 55.0, "v_min": 0, "v_max": 999, "type": "Lighting"},
    "DC Emergency Lighting 58W": {"power_w": 58.0, "v_min": 88, "v_max": 132, "type": "Lighting"},
    "Ethernet Switch":   {"power_w": 30.0,  "v_min": 88,  "v_max": 132, "type": "Telecoms"},
    "Moxa Serial Server":{"power_w": 8.0,   "v_min": 88,  "v_max": 132, "type": "Telecoms"},
}

# mV/A/m voltage drop factors for copper DC cables (single-core, from IEC 60228)
CABLE_VD = {
    "4 mm²":   9.561,
    "6 mm²":   6.510,
    "10 mm²":  3.930,
    "16 mm²":  2.390,
    "25 mm²":  1.540,
    "35 mm²":  1.100,
    "50 mm²":  0.780,
    "70 mm²":  0.550,
    "95 mm²":  0.410,
    "120 mm²": 0.320,
    "150 mm²": 0.260,
    "185 mm²": 0.210,
    "240 mm²": 0.163,
}
CABLE_SIZES = list(CABLE_VD.keys())

# ─────────────────────────────────────────────
# SECTION 0 — PROJECT HEADER
# ─────────────────────────────────────────────
with st.expander("📋 Project Information", expanded=False):
    pc1, pc2, pc3 = st.columns(3)
    project_name  = pc1.text_input("Project Name", value="")
    doc_ref       = pc2.text_input("Document Reference", value="")
    engineer_name = pc3.text_input("Engineer", value="")
    pc4, pc5, pc6 = st.columns(3)
    client_name   = pc4.text_input("Client", value="")
    revision      = pc5.text_input("Revision", value="Rev 0")
    import datetime
    issue_date    = pc6.date_input("Date of Issue", value=datetime.date.today())

# ─────────────────────────────────────────────
# SIDEBAR — SYSTEM CONFIGURATION
# ─────────────────────────────────────────────
st.sidebar.header("1. System Configuration")

chemistry = st.sidebar.selectbox("Battery Chemistry", ["Lead Acid", "NiCd"])
nominal_voltage = st.sidebar.selectbox("Nominal DC System Voltage (V)", [110, 50, 220])

cells = st.sidebar.number_input(
    "Number of Cells",
    value=52 if nominal_voltage == 110 else 24,
    help=(
        "**Lead Acid 110 V:** typically 52 cells (52 × 2.25 V/cell ≈ 117 V float).\n\n"
        "**NiCd 110 V:** typically 85 cells (85 × 1.40 V/cell ≈ 119 V float).\n\n"
        "**Lead Acid 50 V:** typically 24 cells (24 × 2.25 V/cell ≈ 54 V float).\n\n"
        "Use the Cell Count Calculator below to derive this from voltage bounds."
    )
)

standby_hours = st.sidebar.number_input(
    "Standby Autonomy (hours)",
    value=18.0,
    help=(
        "Required battery backup duration after loss of AC supply.\n\n"
        "Per Eskom DSP 34-1299 §4.2:\n"
        "- **Distribution substations:** 8 hrs\n"
        "- **Transmission/EHV (>200 km from local DC TSS):** 18 hrs\n"
        "- **Substations with supervisory >200 km:** 18 hrs"
    )
)

# ─────────────────────────────────────────────
# SIDEBAR — VOLTAGE SETTINGS
# ─────────────────────────────────────────────
st.sidebar.header("2. Voltage Settings")

calc_voltage = st.sidebar.number_input(
    "Calculation Voltage (V)",
    value=88.0 if nominal_voltage == 110 else 42.0,
    help=(
        "Voltage used to convert load Power (W) → Current (A) via I = P/V.\n\n"
        "**Use the minimum bus voltage** for a conservative (higher) current result.\n\n"
        "Typical values:\n"
        "- 110 V Lead Acid: **88 V** (1.75 V/cell × ~50 cells)\n"
        "- 110 V NiCd: **89.25 V** (1.05 V/cell × 85 cells)\n"
        "- 50 V Lead Acid: **42 V** (1.75 V/cell × 24 cells)\n\n"
        "Note: Cable volt drop must also be subtracted when calculating minimum "
        "voltage at each IED — use the Cable Volt Drop section below."
    )
)

# ─────────────────────────────────────────────
# SIDEBAR — DERATING FACTORS
# ─────────────────────────────────────────────
st.sidebar.header("3. Derating Factors")

site_temperature = st.sidebar.number_input(
    "Site Temperature (°C)",
    value=15.0,
    help=(
        "Minimum expected electrolyte/ambient temperature. Battery capacity decreases "
        "below 25 °C (the IEEE 485 reference temperature).\n\n"
        "IEEE 485 §5.2 — Temperature correction factor Kt:\n"
        "- 25 °C → Kt = 1.00 → no derating\n"
        "- 15 °C → Kt ≈ 0.90 → +11% required\n"
        "- 10 °C → Kt ≈ 0.85 → +18% required\n"
        "- 0 °C → Kt ≈ 0.75 → +33% required\n\n"
        "Eskom DSP: use minimum ambient temperature of battery room."
    )
)

# IEEE 485 §5.2: Kt ≈ 1% per °C below 25 for LA; 0.6% for NiCd
rate_per_deg  = 0.010 if chemistry == "Lead Acid" else 0.006
Kt            = max(0.50, 1.0 - rate_per_deg * max(0.0, 25.0 - site_temperature))
temp_multiplier = 1.0 / Kt

age_derating = st.sidebar.number_input(
    "Ageing Derating (%)",
    value=25.0,
    help=(
        "Reserve for capacity fade over service life.\n\n"
        "**Formula used:** `multiplier = 1 + (age% / 100)`\n"
        "So 25% → ×1.25, matching industry practice (Eskom DECS, GOU model).\n\n"
        "IEEE 485 / IEEE 1115 basis:\n"
        "- **Lead Acid:** replace when capacity < 80% of rated → 25% upsize recommended\n"
        "- **NiCd:** similar basis, 25% standard reserve\n\n"
        "Eskom DECS uses 23% — set 23 for Eskom compliance."
    )
)

design_margin = st.sidebar.number_input(
    "Engineering Design Margin (%)",
    value=20.0,
    help=(
        "Additional contingency for future load growth and uncertainty.\n\n"
        "**Formula used:** `multiplier = 1 + (margin% / 100)`\n\n"
        "Eskom DSP 34-1299: design margin (Df) = 1.2 (i.e. 20%).\n"
        "Typical range: 10–20%."
    )
)

# ── FIX: Derating formula corrected to match industry standard ────────────────
# Industry standard (Eskom DECS, GOU model, Battery Sizing Sheet):
#   multiplier = (1 + temp_factor) × (1 + age%) × (1 + margin%)
# where temp_factor = (1/Kt - 1) expressed equivalently as 1/Kt directly.
# We keep 1/Kt for temperature (physically correct per IEEE 485)
# and use (1+age/100) for age/margin (matching all three reference files).
# Old wrong formula:  1/(1-age%) gives 1.333 for 25%, but industry expects 1.25.
age_multiplier    = 1.0 + age_derating / 100.0      # FIX: was 1/(1-age%)
design_multiplier = 1.0 + design_margin / 100.0
derating_multiplier = temp_multiplier * age_multiplier * design_multiplier
total_derating_pct  = (derating_multiplier - 1.0) * 100.0

# ─────────────────────────────────────────────
# SIDEBAR — CHARGER
# ─────────────────────────────────────────────
st.sidebar.header("4. Charger Parameters")

recharge_hours = st.sidebar.number_input(
    "Battery Recharge Time (hrs)",
    value=10.0,
    help=(
        "Maximum time to recharge from fully discharged.\n\n"
        "Per Eskom DSP 34-1299 §4.1.4: **10 hours** standard.\n"
        "Typical range: 8–12 hours."
    )
)

charger_efficiency = st.sidebar.number_input(
    "Charger/Battery Efficiency (η)",
    value=0.90,
    min_value=0.70, max_value=1.00, step=0.01,
    help=(
        "Recharge efficiency (η) used in IEEE charger formula.\n\n"
        "- Lead Acid flat plate: **0.90** (90%)\n"
        "- NiCd pocket plate: **0.80** (80%) — per Eskom GOU model\n"
        "- VRLA: **0.85** typical\n\n"
        "K = (1−η)+1 = efficiency loss factor."
    )
)

# ─────────────────────────────────────────────
# SECTION 1 — CELL COUNT CALCULATOR
# ─────────────────────────────────────────────
st.subheader("🔢 Cell Count Calculator")
st.caption("Derives required number of cells from system voltage limits. Source: Eskom DECS §8, GOU Model §Row31.")

with st.expander("Calculate number of cells from voltage bounds", expanded=False):
    cc1, cc2, cc3, cc4 = st.columns(4)

    if chemistry == "Lead Acid":
        v_charge_default, v_end_default = 2.40, 1.75
    else:
        v_charge_default, v_end_default = 1.47, 1.05

    v_sys_max  = cc1.number_input("Max allowable system voltage (V)", value=float(nominal_voltage) * 1.20,
                                   help="Max voltage rating of RTUs/relays. Common: 132V for 110V systems.")
    v_charge_cell = cc2.number_input("Cell charge voltage (V/cell)", value=v_charge_default,
                                      help="LA: 2.35–2.40 V/cell. NiCd: 1.40–1.55 V/cell.")
    v_sys_min  = cc3.number_input("Min required system voltage (V)", value=float(nominal_voltage) * 0.80,
                                   help="Minimum voltage at which protection relays still operate. Common: 88V for 110V.")
    v_end_cell = cc4.number_input("Cell end voltage (V/cell)", value=v_end_default,
                                   help="LA: 1.75 V/cell. NiCd: 1.00–1.05 V/cell.")

    # Formulas from DECS: N_cells = V_max_system / V_charge_per_cell  (round DOWN)
    n_from_max = v_sys_max / v_charge_cell
    n_from_min = v_sys_min / v_end_cell
    n_recommended = int(np.floor(n_from_max))

    ca, cb, cc_col = st.columns(3)
    ca.metric("Cells from V_max / V_charge", f"{n_from_max:.1f} → {int(np.floor(n_from_max))} cells",
              help="N = V_sys_max / V_charge_per_cell (Eskom DECS §8 Row 31)")
    cb.metric("Cross-check: V_min / V_end_cell", f"{n_from_min:.1f} cells",
              help="Should be close to the above — confirms consistency")
    cc_col.metric("Actual V_end with chosen cells (V)",
                  f"{cells * v_end_cell:.1f} V",
                  delta=f"{'✅ OK' if cells * v_end_cell >= v_sys_min else '⚠️ Below min'}",
                  delta_color="off")

    if abs(n_recommended - cells) > 2:
        st.warning(f"⚠️ Calculated cells ({n_recommended}) differs from sidebar setting ({int(cells)}) by more than 2. "
                   f"Consider updating the sidebar 'Number of Cells' to {n_recommended}.")

# ─────────────────────────────────────────────
# SECTION 3 — SPECIAL LOADS AUTO-CALCULATOR
# ─────────────────────────────────────────────
st.divider()
st.subheader("⚙️ Special Loads Calculator")
st.caption("Spring rewind motors and emergency lighting — calculated per Eskom GOU model §Row 19, 21, 26.")

with st.expander("Spring Rewind Motors & Emergency Lighting", expanded=False):
    sl1, sl2 = st.columns(2)

    with sl1:
        st.markdown("**Spring Rewind Motors**")
        n_motors = st.number_input("Number of spring rewind motors", value=2, min_value=0,
                                    help="GOU model: 2.5 A per motor, 5-minute duration (minimum Kt window).")
        motor_current = st.number_input("Current per motor (A)", value=2.5,
                                         help="Standard: 2.5 A per motor. Verify with switchgear supplier.")
        motor_duration_min = st.number_input("Motor operation duration (min)", value=5.0,
                                              help="Minimum 5 min — Kt values not available below 5 min per GOU model.")
        i_sr = n_motors * motor_current
        st.metric("Total Spring Rewind Current (I_SR)", f"{i_sr:.2f} A",
                  help="I_SR = N_motors × I_per_motor")
        st.info(f"Load Type: **Non-Continuous** · Duration: {motor_duration_min} min · "
                f"Ah contribution: {i_sr * motor_duration_min/60:.3f} Ah")

    with sl2:
        st.markdown("**Emergency Lighting**")
        n_fittings = st.number_input("Number of emergency light fittings", value=1, min_value=0,
                                      help="Eskom DSP 34-1299 §4.2.2: 0.5 A suggested per fitting.")
        iel_per_fitting = st.number_input("Current per fitting (A)", value=0.5,
                                           help="Eskom GOU model: 0.5 A per fitting. Verify with fitting datasheet.")
        iel_duration_hrs = st.number_input("Emergency light duration (hrs)", value=4.0,
                                            help="Eskom DSP 34-1299 §4.2.2: minimum 4 hours for emergency lighting.")
        i_el = n_fittings * iel_per_fitting
        st.metric("Total Emergency Light Current (I_EL)", f"{i_el:.2f} A")
        st.info(f"Load Type: **Non-Continuous** · Duration: {iel_duration_hrs} hrs · "
                f"Ah: {i_el * iel_duration_hrs:.3f} Ah")

# ─────────────────────────────────────────────
# SECTION 4 — LOAD DUTY CYCLE PROFILING
# ─────────────────────────────────────────────
st.divider()
st.subheader("⚡ Load Duty Cycle Profiling")
st.caption(
    "**Step 1:** Select IED quantities and adjust power values in the reference table below. "
    "Selected rows are automatically added to the calculation. "
    "**Step 2:** Add any additional loads manually in the table at the bottom."
)

# ── TIER 1: IED SELECTOR ────────────────────────────────────────────────────
st.markdown("##### 📋 Step 1 — IED / Device Selection")
st.caption(
    "Set **Qty** > 0 to include a device. Edit **Power/Unit (W)** if your device differs "
    "from the reference value. Set **Load Type** and **Duration** per device. "
    "V_min / V_max are checked in the Voltage Limits section below."
)

# Build the editable IED selector dataframe
ied_selector_default = pd.DataFrame([
    {
        "IED / Device":     name,
        "Type":             data["type"],
        "Power/Unit (W)":   data["power_w"],
        "Qty":              0,
        "Load Type":        "Continuous" if data["type"] in
                            ["Protection", "RTU/SCADA", "Gateway", "Telecoms"] else "Non-Continuous",
        "Duration (hrs)":   standby_hours,
    }
    for name, data in IED_REFERENCE.items()
])

ied_selector = st.data_editor(
    ied_selector_default,
    num_rows="fixed",
    use_container_width=True,
    column_config={
        "IED / Device": st.column_config.TextColumn(
            "IED / Device", disabled=True, width="large"
        ),
        "Type": st.column_config.TextColumn(
            "Type", disabled=True, width="small"
        ),
        "Power/Unit (W)": st.column_config.NumberColumn(
            "Power/Unit (W)", min_value=0.0, step=0.5, format="%.1f",
            help="Edit this if your specific device has a different power draw"
        ),
        "Qty": st.column_config.NumberColumn(
            "Qty", min_value=0, step=1, format="%d",
            help="Number of this device in the substation. Set 0 to exclude."
        ),
        "Load Type": st.column_config.SelectboxColumn(
            "Load Type",
            options=["Continuous", "Non-Continuous"],
            help="Continuous = active for full standby period. Non-Continuous = intermittent."
        ),
        "Duration (hrs)": st.column_config.NumberColumn(
            "Duration (hrs)", min_value=0.0, step=0.5, format="%.2f",
            help="Active duration during standby. Use full standby hours for continuous loads."
        ),
    },
    hide_index=True,
    key="ied_selector_table",
)

# Generate load rows from selected IEDs (Qty > 0)
ied_selected = ied_selector[ied_selector["Qty"] > 0].copy()

ied_load_rows = []
for _, row in ied_selected.iterrows():
    total_power = row["Power/Unit (W)"] * row["Qty"]
    label = f"{int(row['Qty'])}× {row['IED / Device']}"
    ied_load_rows.append({
        "Load Name":      label,
        "Load Type":      row["Load Type"],
        "Power (W)":      round(total_power, 2),
        "Current (A)":    0.0,
        "Duration (hrs)": row["Duration (hrs)"],
        "Source":         "IED Selector",
    })

# Show live summary of what was selected
if ied_load_rows:
    total_ied_power = (ied_selected["Power/Unit (W)"] * ied_selected["Qty"]).sum()
    st.success(
        f"✅ **{len(ied_load_rows)} device type(s) selected** — "
        f"{int(ied_selected['Qty'].sum())} total units — "
        f"Total power: {total_ied_power:.1f} W"
    )
else:
    st.info("ℹ️ No IEDs selected yet. Set Qty > 0 above, or add loads manually below.")

# ── TIER 2: MANUAL ADDITIONS ─────────────────────────────────────────────────
st.markdown("##### ✏️ Step 2 — Manual Load Additions")
st.caption(
    "Add any loads not in the IED list above. "
    "Use **Power (W)** for constant-power devices — converted via Calculation Voltage. "
    "Use **Current (A)** directly for spring rewind, emergency lighting, or any "
    "load where current is known (set Power = 0 in that row)."
)

default_manual = pd.DataFrame({
    "Load Name":      ["Spring Charging", "Emergency Lighting", "Additional Load"],
    "Load Type":      ["Non-Continuous",  "Non-Continuous",     "Continuous"],
    "Power (W)":      [0.0,               0.0,                  0.0],
    "Current (A)":    [round(i_sr, 3),    round(i_el, 3),       0.0],
    "Duration (hrs)": [round(motor_duration_min / 60, 4),
                       iel_duration_hrs,  standby_hours],
    "Source":         ["Manual",          "Manual",             "Manual"],
})

manual_loads = st.data_editor(
    default_manual,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "Load Name": st.column_config.TextColumn("Load Name"),
        "Load Type": st.column_config.SelectboxColumn(
            "Load Type", options=["Continuous", "Non-Continuous"]
        ),
        "Power (W)": st.column_config.NumberColumn(
            "Power (W)", min_value=0.0, format="%.2f",
            help="Total power. Converted to current using Calculation Voltage."
        ),
        "Current (A)": st.column_config.NumberColumn(
            "Current (A)", min_value=0.0, format="%.3f",
            help="Direct current entry. Only used when Power (W) = 0."
        ),
        "Duration (hrs)": st.column_config.NumberColumn(
            "Duration (hrs)", min_value=0.0, format="%.4f"
        ),
        "Source": st.column_config.TextColumn("Source", disabled=True),
    },
    hide_index=True,
    key="manual_load_table",
)

# ── COMBINE IED + MANUAL LOADS ────────────────────────────────────────────────
ied_loads_df = pd.DataFrame(ied_load_rows) if ied_load_rows else pd.DataFrame(
    columns=["Load Name", "Load Type", "Power (W)", "Current (A)",
             "Duration (hrs)", "Source"]
)

# Ensure manual table has Source column
if "Source" not in manual_loads.columns:
    manual_loads = manual_loads.copy()
    manual_loads["Source"] = "Manual"

# Drop completely empty manual rows
manual_loads_clean = manual_loads.dropna(
    subset=["Load Name"]
).query("`Load Name` != ''")

loads = pd.concat(
    [ied_loads_df, manual_loads_clean],
    ignore_index=True
)

# Fill any NaN from concat
loads["Power (W)"]   = loads["Power (W)"].fillna(0.0)
loads["Current (A)"] = loads["Current (A)"].fillna(0.0)

# Current calculation: Power (W) takes priority; fall back to direct Current (A)
loads["Calculated Current (A)"] = np.where(
    loads["Power (W)"] > 0,
    loads["Power (W)"] / calc_voltage,
    loads["Current (A)"]
)

# ── IEEE 485 §5.1 Duty Cycle Capacity ───────────────────────────────────────
# Conservative planning method: C = I × T for each load, summed.
# This is the approach used in all three reference files (Battery Sizing Sheet,
# Eskom DECS, and GOU model simplified path) and is appropriate for planning.
#
# ⚠️  NOTE ON Kt (capacity factor) AND THE FULL IEEE 485 METHOD:
# The full IEEE 485 / IEEE 1115 method uses: C = I × Kt
# where Kt is a dimensioned factor (Ah/A) from MANUFACTURER DATASHEETS,
# not a unit-less correction multiplier.  Real values:
#   - Continuous load at 18 hrs → Kt ≈ 18.0  (not 0.90)
#   - Spring rewind at 5 min   → Kt ≈ 0.905 (not 1.30)
#   - Emergency lights at 4 hrs → Kt ≈ 4.12  (not 1.05)
# Source: GOU Model rows 42–44, verified against Alcad VTX1-L tables.
# Formula C = I × T × Kt is WRONG — it triple-counts the time dimension.
# Implementing a generic Kt table is not possible without manufacturer data;
# the conservative I × T method produces equivalent or larger results and
# is accepted in Eskom practice for planning calculations.
loads["Capacity (Ah)"] = loads["Calculated Current (A)"] * loads["Duration (hrs)"]

base_capacity        = loads["Capacity (Ah)"].sum()
derated_capacity     = base_capacity * derating_multiplier
recommended_capacity = np.ceil(derated_capacity / 50) * 50

# ── Load grouping (Change 7) ─────────────────────────────────────────────────
continuous_loads     = loads[loads["Load Type"] == "Continuous"]
non_continuous_loads = loads[loads["Load Type"] != "Continuous"]

continuous_current    = continuous_loads["Calculated Current (A)"].sum()
non_cont_peak_current = non_continuous_loads["Calculated Current (A)"].max() \
                        if not non_continuous_loads.empty else 0.0
total_current         = loads["Calculated Current (A)"].sum()

# ── Chart ────────────────────────────────────────────────────────────────────
if not loads.empty and "Calculated Current (A)" in loads.columns:
    fig = px.bar(
        loads,
        x="Load Name",
        y="Calculated Current (A)",
        color="Load Type",
        pattern_shape="Source",
        pattern_shape_map={"IED Selector": "/", "Manual": ""},
        title="Load Current by Type  (striped = from IED selector, solid = manual)",
        text_auto=".2f",
    )
    fig.update_layout(xaxis_tickangle=-35)
    st.plotly_chart(fig, use_container_width=True)
else:
    st.info("Add loads above to see the current profile chart.")

# ── Load summary (Change 7) ──────────────────────────────────────────────────
lg1, lg2, lg3, lg4 = st.columns(4)
lg1.metric("Continuous Load",     f"{continuous_current:.2f} A",
           help="Sum of all Continuous loads — basis for charger float sizing")
lg2.metric("Non-Continuous Peak", f"{non_cont_peak_current:.2f} A",
           help="Largest single Non-Continuous load — governs worst-case surge current")
lg3.metric("Total Simultaneous",  f"{total_current:.2f} A",
           help="All loads at once — use for cable sizing from battery to distribution")
lg4.metric("Non-Cont. Load Count", f"{len(non_continuous_loads)}",
           help="Number of intermittent/momentary loads in the schedule")

# ── Methodology note ────────────────────────────────────────────────────────
with st.expander("ℹ️ Calculation Methodology — Planning Method vs Full IEEE 485"):
    st.info("""
**Method used: Conservative Planning (I × T summation)**

This tool uses `C = I × T` for each load — the same approach used in the
Eskom Battery Sizing Sheet, DECS standard, and the simplified path of the
GOU DC Design Model. It is accepted practice for substation DC planning.

**What the full IEEE 485 / IEEE 1115 duty cycle method adds:**

The complete method uses `C = I × Kt` where Kt is a **capacity factor**
(in Ah per amp) taken directly from the **battery manufacturer's discharge
tables**, indexed by discharge rate and time. Real values from GOU model
(Alcad VTX1-L cells) are:

| Load | Duration | Kt used | Ah = I × Kt |
|---|---|---|---|
| Continuous (ISD) | 18 hrs (1080 min) | **18.0** | 8.598 × 18.0 = 154.8 Ah |
| Spring rewind (ISR) | 5 min | **0.905** | 2.5 × 0.905 = 2.26 Ah |
| Emergency lights (IEL) | 4 hrs (240 min) | **4.12** | 0.5 × 4.12 = 2.06 Ah |

Note that Kt is **not** a unit-less correction multiplier — it already
encodes the full time contribution. The formula `C = I × T × Kt` (as
sometimes proposed) is incorrect; it double-counts the time dimension
and produces results up to 10× wrong for short-duration loads.

**Why we use I × T here:**
Manufacturer Kt tables are specific to each cell type (Alcad VTX1, Hoppecke
OSP.HC, Chloride FCP, Haze 2V AGM, etc.) and must be obtained from the
supplier. For planning purposes, `I × T` gives a result equal to or
slightly conservative versus the Kt method for long-duration continuous
loads, which dominate the sizing. For detailed design with a confirmed
cell type, use the manufacturer's Kt table in the full IEEE 485 procedure.
    """)
    st.caption(
        "Source: GOU DC Design Model rows 40–57 (Alcad VTX1-L), "
        "IEEE 485-2010 §5.1, IEEE 1115-2000 Annex A."
    )

# ─────────────────────────────────────────────
# SECTION 5 — BATTERY SIZING RESULTS
# ─────────────────────────────────────────────
st.subheader("📊 Battery Sizing Results")

c1, c2, c3 = st.columns(3)
c1.metric("Base Capacity (Ah)", f"{base_capacity:.1f}")
c2.metric("Derated Capacity (Ah)", f"{derated_capacity:.1f}",
          f"+{total_derating_pct:.1f}% (compounded)", delta_color="off")
c3.metric("Recommended Battery Size", f"{recommended_capacity:.0f} Ah",
          "Rounded up to nearest 50 Ah")

with st.expander("🔍 Derating Factor Breakdown"):
    dering_df = pd.DataFrame({
        "Factor": [
            "Temperature (IEEE 485 §5.2 / Kt)",
            "Ageing / End-of-Life (IEEE 485 §5.3)",
            "Engineering Design Margin (Eskom DSP Df)",
        ],
        "Formula": [
            f"1/Kt = 1/{Kt:.3f} at {site_temperature:.0f}°C",
            f"1 + {age_derating:.0f}% = {age_multiplier:.4f}",
            f"1 + {design_margin:.0f}% = {design_multiplier:.4f}",
        ],
        "Multiplier": [
            f"×{temp_multiplier:.4f}",
            f"×{age_multiplier:.4f}",
            f"×{design_multiplier:.4f}",
        ],
        "Reference": [
            "IEEE 485 §5.2",
            "IEEE 485 §5.3 / Eskom DECS",
            "Eskom DSP 34-1299 (Df=1.20)",
        ],
    })
    st.table(dering_df)
    st.caption(
        f"**Combined multiplier:** {temp_multiplier:.3f} × {age_multiplier:.3f} × "
        f"{design_multiplier:.3f} = **×{derating_multiplier:.3f}** "
        f"(+{total_derating_pct:.1f}% on base capacity)"
    )
    st.info(
        "**Formula fixed vs original:** Age multiplier changed from `1/(1-age%)` → `(1+age%)` "
        "to match Eskom DECS, GOU model, and Battery Sizing Sheet reference files. "
        "The old formula gave ×1.333 for 25% input; correct value is ×1.250. "
        "Temperature still uses the rigorous `1/Kt` divisor per IEEE 485 §5.2."
    )

# ─────────────────────────────────────────────
# SECTION 6 — CHARGER SIZING (TWO METHODS)
# ─────────────────────────────────────────────
st.divider()
st.subheader("🔌 Charger Sizing")
st.caption("Two methods shown — from Eskom GOU DC Design Model §Charger Calculation row 189.")

# Float charging current: 2 mA/Ah per Eskom DECS charger section
# DECS: Float Charging Current = 0.002 × C_ah (verified: 521.46 × 0.002 = 1.04 A ✓)
i_float = 0.002 * recommended_capacity

# ── Method A: IEEE method (from GOU model row 194–198) ──────────────────────
# I1 = I_load + (K × Q_excl_Af) / T
# where K = (1 − η) + 1,  Q = derated capacity EXCLUDING aging factor
# Reference: GOU Model row 194: "K = Recharger efficiency constant: K = (1-ŋ)+1"
K_ieee       = (1 - charger_efficiency) + 1
Q_excl_af    = derated_capacity / age_multiplier   # remove aging factor from Q
charger_ieee = continuous_current + (K_ieee * Q_excl_af) / recharge_hours
charger_ieee_rounded = np.ceil(charger_ieee / 5) * 5

# ── Method B: Traditional Eskom method (from GOU model row 194 right column) ─
# I_ch = I_lc + (K × C_rated / T)  where K = 0.8 (80% of rated capacity)
# Reference: GOU Model row 194: "K = recharge factor = 80% of Rated capacity in 10Hrs"
K_trad       = 0.8
charger_trad = continuous_current + i_float + (K_trad * recommended_capacity / recharge_hours)
charger_trad_rounded = np.ceil(charger_trad / 5) * 5

ch1, ch2 = st.columns(2)

with ch1:
    st.markdown("**Method A: IEEE 485 / IEEE 1115**")
    st.markdown(f"`I_ch = I_load + (K × Q_excl_Af) / T`")
    st.markdown(f"K = (1−η)+1 = (1−{charger_efficiency})+1 = **{K_ieee:.2f}**")
    st.markdown(f"Q_excl_Af = {derated_capacity:.1f} / {age_multiplier:.3f} = **{Q_excl_af:.1f} Ah**")
    st.markdown(f"I_ch = {continuous_current:.2f} + ({K_ieee:.2f} × {Q_excl_af:.1f}) / {recharge_hours:.0f}")
    st.metric("IEEE Charger Rating", f"{charger_ieee_rounded:.0f} A",
              f"Raw: {charger_ieee:.2f} A → rounded to next 5 A")

with ch2:
    st.markdown("**Method B: Traditional Eskom (DSP 34-1299)**")
    st.markdown(f"`I_ch = I_load + I_float + (K × C_rated / T)`")
    st.markdown(f"I_float = 0.002 × {recommended_capacity:.0f} Ah = **{i_float:.2f} A**")
    st.markdown(f"K = 0.8 (recover 80% capacity in {recharge_hours:.0f} hrs)")
    st.markdown(f"I_ch = {continuous_current:.2f} + {i_float:.2f} + (0.8 × {recommended_capacity:.0f}) / {recharge_hours:.0f}")
    st.metric("Traditional Charger Rating", f"{charger_trad_rounded:.0f} A",
              f"Raw: {charger_trad:.2f} A → rounded to next 5 A")

st.info(
    f"**Recommended charger: {max(charger_ieee_rounded, charger_trad_rounded):.0f} A** "
    f"(use the higher of the two methods for conservatism). "
    f"Float current I_float = 2 mA/Ah × {recommended_capacity:.0f} Ah = {i_float:.2f} A "
    f"(per Eskom DECS charger section)."
)

# ─────────────────────────────────────────────
# SECTION 7 — VOLTAGE LIMITS
# ─────────────────────────────────────────────
st.divider()
st.subheader("📝 DC Bus Voltage Limits")

if chemistry == "Lead Acid":
    v_min_cell, v_float_cell, v_boost_cell = 1.75, 2.25, 2.40
else:
    v_min_cell, v_float_cell, v_boost_cell = 1.05, 1.40, 1.55

min_bus   = v_min_cell   * cells
float_bus = v_float_cell * cells
boost_bus = v_boost_cell * cells

spec_df = pd.DataFrame({
    "Parameter": [
        "Minimum / End-of-Discharge Voltage",
        "Float Voltage (normal standby)",
        "Boost / Equalise Voltage",
    ],
    "Per Cell (V/cell)": [
        f"{v_min_cell:.2f}",
        f"{v_float_cell:.2f}",
        f"{v_boost_cell:.2f}",
    ],
    "DC Bus (V)": [
        f"{min_bus:.1f}",
        f"{float_bus:.1f}",
        f"{boost_bus:.1f}",
    ],
    "Notes": [
        "Use as Calculation Voltage (conservative I = P/V)",
        "Normal operating voltage — charger set-point",
        "⚠️ Check ALL IED & relay max input voltage ratings against this value",
    ],
})
st.table(spec_df)

# Check IED compatibility
if boost_bus > 0:
    fail_ieds = [name for name, data in IED_REFERENCE.items()
                 if data["v_max"] < boost_bus and data["v_max"] > 0]
    if fail_ieds:
        st.error(f"⚠️ Boost voltage {boost_bus:.1f} V exceeds the rated max input of: "
                 f"**{', '.join(fail_ieds)}**. Verify with manufacturer datasheets.")
    else:
        st.success(f"✅ Boost/equalise voltage {boost_bus:.1f} V is within the rated "
                   f"input of all standard IEDs in the reference table.")

# ─────────────────────────────────────────────
# SECTION 8 — AUTONOMY & VENTILATION
# ─────────────────────────────────────────────
st.divider()
st.subheader("💨 Autonomy Check & Battery Room Ventilation")

col_v1, col_v2 = st.columns(2)

with col_v1:
    st.markdown("**1. System Autonomy**")
    installed_capacity = st.number_input(
        "Actual Installed Battery Capacity (Ah)",
        value=float(recommended_capacity)
    )
    actual_autonomy = installed_capacity / continuous_current if continuous_current > 0 else 0.0
    st.metric("Estimated Standby Autonomy", f"{actual_autonomy:.1f} hours")
    if actual_autonomy < standby_hours:
        st.warning(f"⚠️ Installed {installed_capacity:.0f} Ah provides only "
                   f"{actual_autonomy:.1f} h — below required {standby_hours:.1f} h.")
    else:
        st.success(f"✅ Autonomy {actual_autonomy:.1f} h ≥ required {standby_hours:.1f} h.")

with col_v2:
    st.markdown("**2. Hydrogen Ventilation (IEC 62485-2 §10.3)**")
    room_volume = st.number_input("Battery Room Free Volume (m³)", value=50.0)

    # IEC 62485-2 §10.3: Qg = 0.00045 × n_cells × I_overcharge [m³/hr]
    # Overcharge current = 5 mA/Ah × installed_capacity
    overcharge_current = 0.005 * installed_capacity
    h2_rate       = cells * overcharge_current * 0.00045
    airflow_req   = h2_rate / 0.01
    concentration = (h2_rate / room_volume) * 100

    v1, v2, v3 = st.columns(3)
    v1.metric("H₂ Generation", f"{h2_rate:.5f} m³/hr")
    v2.metric("Req. Airflow",  f"{airflow_req:.2f} m³/hr",
              help="To maintain H₂ < 1% (IEC 62485-2 Annex A)")
    v3.metric("H₂ Concentration", f"{concentration:.4f} %",
              help="If room has no ventilation. LEL = 4%.")

    if concentration > 4:
        st.error("🚨 DANGER: Exceeds 4% LEL. Forced ventilation strictly required!")
    elif concentration > 1:
        st.warning("⚠️ Elevated H₂. Ensure adequate passive or forced ventilation.")
    else:
        st.success("✅ H₂ within safe limits. Natural ventilation is adequate.")

# ─────────────────────────────────────────────
# SECTION 9 — CABLE VOLTAGE DROP CALCULATOR
# ─────────────────────────────────────────────
st.divider()
st.subheader("🔗 Cable Voltage Drop Calculator")
st.caption(
    "Per Eskom Battery Sizing Sheet (Cable sizing tab). "
    "Formula: Vd% = (I × L × mV/A/m) / (10 × V_nom). "
    "Max allowed: 5% (end-of-discharge voltage including cable drop must remain ≥ V_min of IEDs)."
)

default_cables = pd.DataFrame({
    "Circuit":        ["Battery to Charger", "Charger to 33kV Panel",
                       "Charger to Protection Panel", "Charger to RTU/SCADA"],
    "Length (m)":     [10.0, 20.0, 25.0, 30.0],
    "Current (A)":    [float(recommended_capacity / recharge_hours),
                       continuous_current * 0.6, continuous_current * 0.3,
                       continuous_current * 0.1],
    "Cable Size":     ["16 mm²", "4 mm²", "4 mm²", "4 mm²"],
})

cable_table = st.data_editor(
    default_cables,
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "Cable Size": st.column_config.SelectboxColumn(
            "Cable Size", options=CABLE_SIZES
        )
    }
)

# Calculate volt drop for each row
vd_results = []
for _, row in cable_table.iterrows():
    mv_am = CABLE_VD.get(row["Cable Size"], 9.561)
    # Vd% = (I × L × mV/A/m) / (10 × V_nom)
    vd_pct = (row["Current (A)"] * row["Length (m)"] * mv_am) / (10 * nominal_voltage)
    v_at_end = min_bus - (vd_pct / 100 * nominal_voltage)
    vd_results.append({
        "Circuit":       row["Circuit"],
        "Vd (%)":        round(vd_pct, 3),
        "V at IED (V)":  round(v_at_end, 1),
        "Status":        "✅ OK" if vd_pct <= 5.0 else "❌ EXCEEDS 5%",
    })

vd_df = pd.DataFrame(vd_results)
st.dataframe(vd_df, use_container_width=True, hide_index=True)

if any(r["Vd (%)"] > 5.0 for r in vd_results):
    st.error("⚠️ One or more circuits exceed the 5% volt drop limit. "
             "Increase cable size or shorten cable run.")
else:
    st.success("✅ All circuits within 5% volt drop limit.")

# ─────────────────────────────────────────────
# SECTION 10 — EXPORT (XLSX)
# ─────────────────────────────────────────────
st.divider()


def build_excel():
    """Build a formatted multi-sheet Excel engineering report."""
    wb = openpyxl.Workbook()

    # ── Common styles ─────────────────────────────────────────────────────
    DARK    = "1E2A3A"
    ACCENT  = "0078D4"
    WHITE   = "FFFFFF"
    ALT     = "EAF3FB"
    GREEN   = "D6F0DB"
    AMBER   = "FFF3CD"
    RED_BG  = "FDDCDC"
    YELLOW  = "FFF9C4"

    def thin_border():
        s = Side(style="thin", color="AAAAAA")
        return Border(left=s, right=s, top=s, bottom=s)

    def hfont(bold=True, sz=10, color=WHITE):
        return Font(name="Calibri", bold=bold, size=sz, color=color)

    def bfont(bold=False, sz=10, color="000000"):
        return Font(name="Calibri", bold=bold, size=sz, color=color)

    def cfill(color):
        return PatternFill("solid", fgColor=color)

    def cal(h="left", v="center", wrap=False):
        return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

    def hrow(ws, row_n, headers, bg=DARK, widths=None):
        for c, text in enumerate(headers, 1):
            cell = ws.cell(row_n, c, text)
            cell.font = hfont()
            cell.fill = cfill(bg)
            cell.alignment = cal("center")
            cell.border = thin_border()
        if widths:
            for c, w in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(c)].width = w

    def banner(ws, text, span_end, bg=DARK, sz=13):
        ws.merge_cells(f"A1:{get_column_letter(span_end)}1")
        c = ws["A1"]
        c.value = text
        c.font = Font(name="Calibri", bold=True, size=sz, color=WHITE)
        c.fill = cfill(bg)
        c.alignment = cal("center")
        ws.row_dimensions[1].height = 26

    def data_row(ws, row_n, values, alt=False, bold_col=None):
        bg = ALT if alt else WHITE
        for c, v in enumerate(values, 1):
            cell = ws.cell(row_n, c, v)
            cell.font = bfont(bold=(c == bold_col))
            cell.fill = cfill(bg)
            cell.border = thin_border()
            cell.alignment = cal("left")

    # ═══════════════════════════════════════════════
    # SHEET 1: Summary
    # ═══════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "Summary"
    ws1.sheet_view.showGridLines = False
    banner(ws1, "SUBSTATION DC SYSTEM — BATTERY SIZING REPORT", 6)

    # Project info
    ws1.merge_cells("A2:F2")
    ws1["A2"].value = (f"Project: {project_name}  |  Doc Ref: {doc_ref}  |  "
                       f"Engineer: {engineer_name}  |  Rev: {revision}  |  Date: {issue_date}")
    ws1["A2"].font = Font(name="Calibri", italic=True, size=9, color="555555")
    ws1["A2"].alignment = cal("center")

    ws1["A3"].value = "IEEE 485 / IEEE 1115 / IEC 62485-2 / Eskom DSP 34-1299"
    ws1["A3"].font = Font(name="Calibri", italic=True, size=8, color="888888")
    ws1.merge_cells("A3:F3")
    ws1["A3"].alignment = cal("center")

    # System parameters
    ws1["A5"].value = "SYSTEM PARAMETERS"
    ws1["A5"].font = hfont(sz=10)
    ws1["A5"].fill = cfill(ACCENT)
    ws1.merge_cells("A5:F5")
    ws1["A5"].alignment = cal("center")

    params = [
        ("Chemistry", chemistry, ""),
        ("Nominal DC Voltage (V)", nominal_voltage, ""),
        ("Number of Cells", int(cells), ""),
        ("Site Temperature (°C)", site_temperature, "Min ambient for battery room"),
        ("Required Standby Autonomy (hrs)", standby_hours, "Per Eskom DSP 34-1299 §4.2"),
        ("Calculation Voltage (V)", calc_voltage, "= V_min × cells (conservative)"),
        ("Minimum Bus Voltage (V)", round(min_bus, 1), f"{v_min_cell:.2f} V/cell × {int(cells)} cells"),
        ("Float Bus Voltage (V)", round(float_bus, 1), f"{v_float_cell:.2f} V/cell × {int(cells)} cells"),
        ("Boost/Equalise Bus Voltage (V)", round(boost_bus, 1), f"{v_boost_cell:.2f} V/cell × {int(cells)} cells"),
    ]
    for i, (p, v, note) in enumerate(params, 6):
        alt = (i % 2 == 0)
        data_row(ws1, i, [p, v, note], alt=alt, bold_col=2)

    # Derating section
    dr = len(params) + 7
    ws1.cell(dr, 1).value = "DERATING FACTORS (Multiplicative — IEEE 485 §5)"
    ws1.cell(dr, 1).font = hfont(sz=10)
    ws1.cell(dr, 1).fill = cfill(ACCENT)
    ws1.merge_cells(f"A{dr}:F{dr}")
    ws1.cell(dr, 1).alignment = cal("center")

    hrow(ws1, dr + 1, ["Factor", "Formula", "Multiplier", "Reference"], bg=ACCENT)
    derating_data = [
        ("Temperature (IEEE 485 §5.2)",
         f"1/Kt = 1/{Kt:.3f} at {site_temperature:.0f}°C",
         f"×{temp_multiplier:.4f}", "IEEE 485 §5.2"),
        ("Ageing/EOL (IEEE 485 §5.3)",
         f"1 + {age_derating:.0f}% = {age_multiplier:.4f}",
         f"×{age_multiplier:.4f}", "IEEE 485 §5.3 / Eskom DECS"),
        ("Design Margin (Eskom DSP Df)",
         f"1 + {design_margin:.0f}% = {design_multiplier:.4f}",
         f"×{design_multiplier:.4f}", "Eskom DSP 34-1299 (Df)"),
        ("COMBINED MULTIPLIER",
         "Temp × Age × Margin",
         f"×{derating_multiplier:.4f}", f"+{total_derating_pct:.1f}% on base"),
    ]
    for i, row_data in enumerate(derating_data, dr + 2):
        alt = (i % 2 == 0)
        is_total = row_data[0].startswith("COMBINED")
        bg = YELLOW if is_total else (ALT if alt else WHITE)
        for c, v in enumerate(row_data, 1):
            cell = ws1.cell(i, c, v)
            cell.font = bfont(bold=is_total)
            cell.fill = cfill(bg)
            cell.border = thin_border()
            cell.alignment = cal("left")

    # Results section
    rr = dr + len(derating_data) + 3
    ws1.cell(rr, 1).value = "SIZING RESULTS"
    ws1.cell(rr, 1).font = hfont(sz=10)
    ws1.cell(rr, 1).fill = cfill(DARK)
    ws1.merge_cells(f"A{rr}:F{rr}")
    ws1.cell(rr, 1).alignment = cal("center")

    hrow(ws1, rr + 1, ["Parameter", "Value", "Formula / Notes"], bg=DARK)
    results_data = [
        ("Base Capacity (Ah)", f"{base_capacity:.2f}",
         "Σ (I × T) for all loads — IEEE 485 §5.1 conservative duty cycle"),
        ("Derated Capacity (Ah)", f"{derated_capacity:.2f}",
         f"Base × Kt_temp × (1+age) × (1+margin) = × {derating_multiplier:.3f}"),
        ("Recommended Battery (Ah)", f"{recommended_capacity:.0f}",
         "Rounded up to nearest 50 Ah"),
        ("Continuous Load Current (A)", f"{continuous_current:.3f}",
         "Continuous loads only (charger float sizing basis)"),
        ("IEEE Charger Rating (A)", f"{charger_ieee_rounded:.0f}",
         f"I_load + (K×Q_excl_Af)/T = {continuous_current:.2f}+(({K_ieee:.2f}×{Q_excl_af:.1f})/{recharge_hours:.0f})"),
        ("Traditional Charger Rating (A)", f"{charger_trad_rounded:.0f}",
         f"I_load + I_float + 0.8×C/T = {continuous_current:.2f}+{i_float:.2f}+(0.8×{recommended_capacity:.0f}/{recharge_hours:.0f})"),
        ("Float Charging Current (A)", f"{i_float:.3f}",
         "2 mA/Ah × C_rated (Eskom DECS charger section)"),
        ("Estimated Autonomy (hrs)", f"{actual_autonomy:.1f}",
         f"Installed {installed_capacity:.0f} Ah / {continuous_current:.3f} A"),
        ("H₂ Generation Rate (m³/hr)", f"{h2_rate:.6f}",
         "IEC 62485-2 §10.3: 0.00045 × n_cells × I_overcharge"),
        ("Required Ventilation (m³/hr)", f"{airflow_req:.2f}",
         "To keep H₂ concentration < 1% (IEC 62485-2 Annex A)"),
    ]
    for i, (p, v, note) in enumerate(results_data, rr + 2):
        alt = (i % 2 == 0)
        data_row(ws1, i, [p, v, note], alt=alt, bold_col=2)

    ws1.column_dimensions["A"].width = 38
    ws1.column_dimensions["B"].width = 14
    ws1.column_dimensions["C"].width = 60
    for row in ws1.iter_rows():
        ws1.row_dimensions[row[0].row].height = 17

    # ═══════════════════════════════════════════════
    # SHEET 2: Load Schedule
    # ═══════════════════════════════════════════════
    ws2 = wb.create_sheet("Load Schedule")
    ws2.sheet_view.showGridLines = False
    banner(ws2, "LOAD DUTY CYCLE SCHEDULE — IEEE 485", 8)
    hrow(ws2, 2,
         ["Load Name", "Load Type", "Power (W)", "Current (A)",
          "Duration (hrs)", "Calc Current (A)", "Capacity (Ah)", "Source"],
         bg=ACCENT, widths=[32, 18, 12, 12, 14, 16, 14, 14])

    col_order = ["Load Name", "Load Type", "Power (W)", "Current (A)",
                 "Duration (hrs)", "Calculated Current (A)", "Capacity (Ah)"]
    loads_reset = loads.reset_index(drop=True)
    for i, r in loads_reset[col_order].iterrows():
        src = loads_reset.at[i, "Source"] if "Source" in loads_reset.columns else "Manual"
        excel_row = i + 3   # header at row 2, data starts row 3
        values = [r["Load Name"], r["Load Type"], r["Power (W)"], r["Current (A)"],
                  r["Duration (hrs)"], round(r["Calculated Current (A)"], 4),
                  round(r["Capacity (Ah)"], 4), src]
        alt = (excel_row % 2 == 0)
        ied_bg = "D6EAF8"
        bg = ied_bg if src == "IED Selector" else (ALT if alt else WHITE)
        for c, v in enumerate(values, 1):
            cell = ws2.cell(excel_row, c, v)
            cell.font = bfont()
            cell.fill = cfill(bg)
            cell.border = thin_border()
            cell.alignment = cal("center")

    tr = len(loads) + 3
    totals = ["TOTAL", "", "", "", "",
              round(continuous_current, 3), round(base_capacity, 3)]
    for c, v in enumerate(totals, 1):
        cell = ws2.cell(tr, c, v)
        cell.font = hfont(sz=10, color=WHITE if c == 1 else "000000")
        cell.fill = cfill(DARK if c == 1 else "D9E8F5")
        cell.border = thin_border()
        cell.alignment = cal("center")

    # ═══════════════════════════════════════════════
    # SHEET 3: Charger Sizing
    # ═══════════════════════════════════════════════
    ws3 = wb.create_sheet("Charger Sizing")
    ws3.sheet_view.showGridLines = False
    banner(ws3, "CHARGER SIZING — IEEE & TRADITIONAL METHODS", 4)
    hrow(ws3, 2, ["Parameter", "IEEE Method", "Traditional (Eskom)", "Units"],
         bg=ACCENT, widths=[48, 20, 20, 12])

    charger_rows = [
        ("Continuous Load Current (I_load)",
         f"{continuous_current:.3f}", f"{continuous_current:.3f}", "A"),
        ("Float Charging Current (I_float = 0.002 × C)",
         "N/A", f"{i_float:.3f}", "A"),
        ("Recharge Efficiency / Factor",
         f"K = (1−{charger_efficiency})+1 = {K_ieee:.2f}",
         "K = 0.80", "—"),
        ("Battery Capacity (Q / C_rated)",
         f"Q_excl_Af = {Q_excl_af:.1f} Ah", f"C = {recommended_capacity:.0f} Ah", "Ah"),
        ("Recharge Time (T)",
         f"{recharge_hours:.0f} hrs", f"{recharge_hours:.0f} hrs", "hrs"),
        ("Charger Formula",
         "I_ch = I_load + (K×Q)/T",
         "I_ch = I_load + I_float + (0.8×C)/T", "—"),
        ("Calculated Charger Current (raw)",
         f"{charger_ieee:.2f} A", f"{charger_trad:.2f} A", "A"),
        ("Recommended Charger Size (rounded up to 5A)",
         f"{charger_ieee_rounded:.0f} A", f"{charger_trad_rounded:.0f} A", "A"),
        ("Reference",
         "IEEE 485 §6 / GOU Model row 194",
         "Eskom DSP 34-1299 / GOU row 194 RHS", "—"),
    ]
    for i, row_data in enumerate(charger_rows, 3):
        alt = (i % 2 == 0)
        bg = ALT if alt else WHITE
        is_result = "Recommended" in row_data[0]
        for c, v in enumerate(row_data, 1):
            cell = ws3.cell(i, c, v)
            cell.font = bfont(bold=is_result)
            cell.fill = cfill(AMBER if is_result else bg)
            cell.border = thin_border()
            cell.alignment = cal("left", wrap=True)

    # ═══════════════════════════════════════════════
    # SHEET 4: Cable Volt Drop
    # ═══════════════════════════════════════════════
    ws4 = wb.create_sheet("Cable Volt Drop")
    ws4.sheet_view.showGridLines = False
    banner(ws4, "CABLE VOLTAGE DROP CALCULATOR", 7)
    ws4["A2"] = f"Formula: Vd% = (I × L × mV/A/m) / (10 × V_nom)   |   V_nom = {nominal_voltage} V   |   Max allowed: 5%"
    ws4["A2"].font = Font(name="Calibri", italic=True, size=9, color="555555")
    ws4.merge_cells("A2:G2")

    hrow(ws4, 3,
         ["Circuit", "Length (m)", "Current (A)", "Cable Size",
          "mV/A/m", "Vd (%)", "Status"],
         bg=ACCENT, widths=[30, 12, 12, 12, 10, 10, 12])

    for i, row in enumerate(cable_table.iterrows(), 4):
        _, r = row
        mv_am = CABLE_VD.get(r["Cable Size"], 9.561)
        vd_pct = (r["Current (A)"] * r["Length (m)"] * mv_am) / (10 * nominal_voltage)
        status = "OK" if vd_pct <= 5.0 else "EXCEEDS 5%"
        alt = (i % 2 == 0)
        bg = ALT if alt else WHITE
        result_bg = GREEN if vd_pct <= 5.0 else RED_BG

        values = [r["Circuit"], r["Length (m)"], round(r["Current (A)"], 2),
                  r["Cable Size"], mv_am, round(vd_pct, 3), status]
        for c, v in enumerate(values, 1):
            cell = ws4.cell(i, c, v)
            cell.font = bfont(bold=(c == 7))
            cell.fill = cfill(result_bg if c == 7 else bg)
            cell.border = thin_border()
            cell.alignment = cal("center")

    # ═══════════════════════════════════════════════
    # SHEET 5: Ventilation
    # ═══════════════════════════════════════════════
    ws5 = wb.create_sheet("Ventilation")
    ws5.sheet_view.showGridLines = False
    banner(ws5, "BATTERY ROOM VENTILATION — IEC 62485-2", 4)
    hrow(ws5, 2, ["Parameter", "Value", "Units", "Reference"], bg=ACCENT,
         widths=[44, 16, 10, 30])

    vent_data = [
        ("Installed Battery Capacity", installed_capacity, "Ah", "User input"),
        ("Number of Cells", int(cells), "—", "System configuration"),
        ("Overcharge Current (5 mA/Ah)", round(overcharge_current, 4), "A", "IEC 62485-2 §10.3"),
        ("H₂ Emission Constant", 0.00045, "m³/A·hr", "IEC 62485-2 §10.3"),
        ("H₂ Generation Rate", round(h2_rate, 6), "m³/hr", "IEC 62485-2 §10.3"),
        ("Battery Room Free Volume", room_volume, "m³", "User input"),
        ("H₂ Concentration (no ventilation)", round(concentration, 5), "%", "IEC 62485-2"),
        ("Required Airflow (H₂ < 1%)", round(airflow_req, 2), "m³/hr", "IEC 62485-2 Annex A"),
        ("Lower Explosive Limit (LEL)", 4.0, "%", "IEC 62485-2"),
        ("VENTILATION STATUS",
         "SAFE" if concentration <= 1 else ("ELEVATED" if concentration <= 4 else "DANGER"),
         "", "IEC 62485-2"),
    ]
    status_bg = GREEN if concentration <= 1 else (AMBER if concentration <= 4 else RED_BG)
    for i, (p, v, u, ref) in enumerate(vent_data, 3):
        is_status = p == "VENTILATION STATUS"
        bg = status_bg if is_status else (ALT if i % 2 == 0 else WHITE)
        for c, val in enumerate([p, v, u, ref], 1):
            cell = ws5.cell(i, c, val)
            cell.font = bfont(bold=is_status)
            cell.fill = cfill(bg)
            cell.border = thin_border()
            cell.alignment = cal("center" if c == 2 else "left")

    # ═══════════════════════════════════════════════
    # SHEET 6: IED Reference
    # ═══════════════════════════════════════════════
    ws6 = wb.create_sheet("IED Reference")
    ws6.sheet_view.showGridLines = False
    banner(ws6, "IED POWER CONSUMPTION REFERENCE — ESKOM REFERENCE SHEET", 6)
    hrow(ws6, 2, ["IED / Device", "Power (W)", "V_min (V)", "V_max (V)", "Type", "Note"],
         bg=ACCENT, widths=[34, 12, 12, 12, 16, 30])

    for i, (name, data) in enumerate(IED_REFERENCE.items(), 3):
        alt = (i % 2 == 0)
        bg = AMBER if boost_bus > data["v_max"] > 0 else (ALT if alt else WHITE)
        note = "⚠️ Check vs Boost V!" if boost_bus > data["v_max"] > 0 else ""
        for c, v in enumerate([name, data["power_w"], data["v_min"],
                                data["v_max"], data["type"], note], 1):
            cell = ws6.cell(i, c, v)
            cell.font = bfont()
            cell.fill = cfill(bg)
            cell.border = thin_border()
            cell.alignment = cal("center" if c in [2, 3, 4] else "left")

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


col_e1, col_e2 = st.columns([1, 2])

with col_e1:
    st.subheader("📥 Export Engineering Report")
    st.download_button(
        label="⬇️ Download Excel Report (.xlsx)",
        data=build_excel(),
        file_name=f"DC_Battery_Sizing_{doc_ref or 'Report'}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with col_e2:
    st.subheader("📚 Engineering Notes & Formula Summary")
    st.info("""
    **Formula corrections vs previous version:**
    * **Age derating:** changed from `1/(1-age%)` → `(1+age%)` to match Eskom DECS, GOU Model, and Battery Sizing Sheet (all three reference files use the direct multiplier)
    * **Charger:** now shows BOTH IEEE method `I_ch = I_load + K×Q_excl_Af/T` AND Traditional `I_ch = I_load + I_float + 0.8×C/T`
    * **Float current:** `I_float = 0.002 × C_Ah` added (was missing from previous version)

    **Key design values (per reference files):**
    * **Lead Acid 110 V:** 52 cells · Float 2.25 V/cell · End 1.75 V/cell
    * **NiCd 110 V:** 85 cells · Float 1.40 V/cell · End 1.05 V/cell
    * **Spring rewind:** 2.5 A/motor, 5 min (minimum Kt window per GOU model)
    * **Emergency lighting:** 0.5 A/fitting, 4 hrs min (Eskom DSP 34-1299 §4.2.2)
    * **Charger recharge time:** 10 hrs (Eskom DSP 34-1299 §4.1.4)
    * **Boost voltage:** verify against max input voltage of ALL IEDs and RTUs
    * **Cable volt drop limit:** 5% maximum (Battery Sizing Sheet note 1)
    """)