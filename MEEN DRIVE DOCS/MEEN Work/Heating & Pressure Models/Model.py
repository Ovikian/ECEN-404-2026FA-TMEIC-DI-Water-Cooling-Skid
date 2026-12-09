"""
Build System_Losses_v4.xlsx  -  cleaned rebuild of the mini cooling skid
head-loss workbook.

Changes vs v3:
  FIXES
    - DI cumulative-HL formula that summed the wrong range
    - removed the dead "P4 Globe Valve Added HL" row (broken IF into empty cells)
    - removed the dead IF() on the second T-fitting cross-flow row
  MAINTAINABILITY
    - every profile row now references the K value in the component table
      instead of hardcoding it, so editing a K updates the profile
    - Block & Bleed Valve and Visual Flow Meter added to the main table
      (they were in the profile but missing from the table)
    - DI components that were in the table but missing from the profile
      added to the profile
  ENGINEERING
    - DI throttle valve row + required-K calc, so both branches land on the
      same pump suction pressure
    - heat balance block (heaters, pump, dissipation, HX duty, steady state)
    - pump curve vs system curve chart with the operating point
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- styles
BANNER_FILL = PatternFill("solid", fgColor="FF2E75B6")
SUB_FILL    = PatternFill("solid", fgColor="FFD6E4F0")
INPUT_FILL  = PatternFill("solid", fgColor="FFD6E4F0")
TOTAL_FILL  = PatternFill("solid", fgColor="FFBDD7EE")
ALT_FILL    = PatternFill("solid", fgColor="FFF2F2F2")
WHITE       = PatternFill("solid", fgColor="FFFFFFFF")
WARN_FILL   = PatternFill("solid", fgColor="FFFFF2CC")

BANNER_FONT = Font(name="Arial", size=11, bold=True,  color="FFFFFFFF")
LABEL_FONT  = Font(name="Arial", size=10, bold=True,  color="FF1F3864")
INPUT_FONT  = Font(name="Arial", size=10, bold=False, color="FF00008B")
PLAIN_FONT  = Font(name="Arial", size=10, bold=False, color="FF000000")
TOTAL_FONT  = Font(name="Arial", size=10, bold=True,  color="FF1F3864")
NOTE_FONT   = Font(name="Arial", size=9,  italic=True, color="FF595959")

CENTER = Alignment("center", "center")
LEFT   = Alignment("left", "center", indent=1)
THIN   = Side(style="thin", color="FF808080")
BOX    = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

wb = Workbook()
ws = wb.active
ws.title = "Head Loss"
ws.sheet_properties.tabColor = "2E75B6"
ws.sheet_view.showGridLines = False

for col, w in zip("ABCDEFGHIJK",
                  [40, 14, 14, 24, 13, 2.5, 42, 11, 15, 12, 13]):
    ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- helpers
def banner(row, c0, c1, text):
    ws.merge_cells(f"{c0}{row}:{c1}{row}")
    for c in range(ord(c0) - 64, ord(c1) - 63):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.border = BANNER_FILL, BOX
    cell = ws[f"{c0}{row}"]
    cell.value, cell.font, cell.alignment = text, BANNER_FONT, CENTER
    ws.row_dimensions[row].height = 19


def header(row, cols, texts):
    for c, t in zip(cols, texts):
        cell = ws[f"{c}{row}"]
        cell.value, cell.font = t, LABEL_FONT
        cell.fill, cell.border = SUB_FILL, BOX
        cell.alignment = LEFT if c == cols[0] else CENTER


def label_value(row, lab_col, val_col, label, value, fmt="0.000",
                is_input=False, note=None):
    lc, vc = ws[f"{lab_col}{row}"], ws[f"{val_col}{row}"]
    lc.value, lc.font, lc.alignment, lc.border = label, LABEL_FONT, LEFT, BOX
    lc.fill = INPUT_FILL if is_input else SUB_FILL
    vc.value = value
    vc.font = INPUT_FONT if is_input else PLAIN_FONT
    vc.fill = INPUT_FILL if is_input else WHITE
    vc.alignment, vc.border, vc.number_format = CENTER, BOX, fmt
    if note:
        nc = ws.cell(row=row, column=ws[f"{val_col}1"].column + 1)
        nc.value, nc.font, nc.alignment = note, NOTE_FONT, LEFT


def data_row(row, cols, values, fmts, alt=False):
    fill = ALT_FILL if alt else WHITE
    for c, v, f in zip(cols, values, fmts):
        cell = ws[f"{c}{row}"]
        cell.value, cell.font, cell.fill, cell.border = v, PLAIN_FONT, fill, BOX
        cell.alignment = LEFT if c == cols[0] else CENTER
        if f:
            cell.number_format = f
    ws.row_dimensions[row].height = 15.5


def total_row(row, cols, values, fmts):
    for c, v, f in zip(cols, values, fmts):
        cell = ws[f"{c}{row}"]
        cell.value, cell.font, cell.fill, cell.border = v, TOTAL_FONT, TOTAL_FILL, BOX
        cell.alignment = LEFT if c == cols[0] else CENTER
        if f:
            cell.number_format = f


# ================================================================
# LEFT SIDE
# ================================================================

# ---- Pipe and fluid properties ---------------------------------
banner(1, "A", "E", "PIPE AND FLUID PROPERTIES")
label_value(2, "A", "B", "Inner Diameter (in)",        0.824,   "0.000", True)
label_value(3, "A", "B", "Fluid Density (lb/ft³)",      62.4,    "0.0",   True)
label_value(4, "A", "B", "Fluid Viscosity (ft²/s)",     1.1e-5,  "0.00E+00", True)
label_value(5, "A", "B", "Pipe Offset Height (ft)",     0.2,     "0.00",  True)
label_value(6, "A", "B", "Resin Tank Pipe Height (ft)", 1.2,     "0.00",  True)

# ---- Flow + heat inputs ----------------------------------------
banner(8, "A", "B", "FLOW INPUTS")
banner(8, "D", "E", "HEAT INPUTS")
label_value(9,  "A", "B", "Pump Flow (gpm)",           5.90,   "0.00", True)
label_value(10, "A", "B", "DI Loop Flow (gpm)",        0.90,   "0.00", True)
label_value(11, "A", "B", "HX Flow (%)",               100.0,  "0.0",  True)
label_value(12, "A", "B", "Main Loop Flow (gpm)",      "=B9-B10", "0.00")
label_value(13, "A", "B", "Pump Inlet Pressure (psi)", 0.0,    "0.00", True)

label_value(9,  "D", "E", "Ambient Air Temp (°C)", 25.0,   "0.0", True)
label_value(10, "D", "E", "Number of Heaters",     2,      "0",   True)
label_value(11, "D", "E", "Watts per Heater",      150.0,  "0",   True)
label_value(12, "D", "E", "HX Rated Duty (W)",     2931.0, "0",   True)
label_value(13, "D", "E", "HX Rated ΔT (°C)",      16.67,  "0.00", True)

# ---- Derived flow properties -----------------------------------
banner(15, "A", "E", "DERIVED FLOW PROPERTIES")
header(16, ["A", "B", "C", "D"], ["", "Pump Loop", "Main Loop", "DI Loop"])
data_row(17, ["A", "B", "C", "D"],
         ["Flow Rate (gpm)", "=B9", "=B12", "=B10"],
         [None, "0.000", "0.000", "0.000"])
for r, lab, expr, fmt in [
    (18, "Velocity (ft/s)",  "=(({f}/448.831)*144)/(PI()*($B$2/2)^2)", "0.000"),
    (19, "Reynolds Number",  "={v}*($B$2/12)/$B$4",                    "#,##0"),
    (20, "Friction Factor",  "=IF({R}<2300,64/{R},0.316/{R}^0.25)",    "0.000000"),
]:
    vals = [lab]
    for col in "BCD":
        if r == 18:
            vals.append(expr.format(f=f"{col}17"))
        elif r == 19:
            vals.append(expr.format(v=f"{col}18"))
        else:
            vals.append(expr.format(R=f"{col}19"))
    data_row(r, ["A", "B", "C", "D"], vals,
             [None, fmt, fmt, fmt], alt=(r % 2 == 1))
ws["A21"] = ("Velocity basis:  shared path (pump outlet → T-fitting) uses the "
             "Pump Loop column;  everything downstream of the T uses Main or DI.")
ws["A21"].font = NOTE_FONT
ws.merge_cells("A21:E21")

VP, VM, VD = "$B$18", "$C$18", "$D$18"     # velocities
FP, FM, FD = "$B$20", "$C$20", "$D$20"     # friction factors

# ---- Main loop minor losses ------------------------------------
MM0 = 24                                    # first data row
banner(22, "A", "E", "MAIN LOOP  –  MINOR LOSSES")
header(23, ["A", "B", "C", "D", "E"],
       ["Component", "K Value", "Qty", "K × Qty", "Head Loss (ft)"])

# (name, K, qty, velocity-basis formula for E)
#   "M"  -> all units at main velocity
#   "P"  -> all units at pump velocity
#   (p,m)-> p units at pump velocity, m units at main velocity
MAIN_MINOR = [
    ("P1A/P1B  –  Pump A & Pump B",        0.00, 2, "M"),
    ("P2  –  3-Way Valve (Thru-Flow)",     0.75, 1, "M"),
    ("Heat Exchanger",                    34.20, 1, "HX"),
    ("P4  –  Globe Valve (Open)",          8.50, 6, (1, 5)),
    ("P6  –  Ball Valve (Open)",           0.08, 2, "M"),
    ("P7  –  Check Valve",                 2.50, 1, "P"),
    ("P8  –  Visual Flow Meter",           3.00, 1, "M"),
    ("P10  –  Pressure Gauge",             0.00, 4, "M"),
    ("P11  –  Block & Bleed Valve",        7.00, 1, "M"),
    ("P11  –  Butterfly Valve",            0.86, 0, "M"),
    ("P14  –  Pressure Switch",            0.00, 1, "M"),
    ("P15  –  Temperature Sensor",         0.00, 3, "M"),
    ("P19A/B  –  Flexible Hose RF Flange", 0.50, 2, "M"),
    ("Heater",                             0.50, 2, "M"),
    ("P9  –  Y-Strainer",                  5.00, 1, "M"),
]
for i, (name, K, qty, basis) in enumerate(MAIN_MINOR):
    r = MM0 + i
    if basis == "M":
        e = f"=ROUND(D{r}*{VM}^2/64.348,3)"
    elif basis == "P":
        e = f"=ROUND(D{r}*{VP}^2/64.348,3)"
    elif basis == "HX":
        e = f"=ROUND(D{r}*{VM}^2*($B$11/100)^2/64.348,3)"
    else:
        p, m = basis
        e = (f"=ROUND({p}*B{r}*{VP}^2/64.348,3)"
             f"+ROUND({m}*B{r}*{VM}^2/64.348,3)")
    data_row(r, ["A", "B", "C", "D", "E"],
             [name, K, qty, f"=B{r}*C{r}", e],
             [None, "0.00", "0", "0.00", "0.000"], alt=(i % 2 == 1))
MM1 = MM0 + len(MAIN_MINOR) - 1
MM_TOT = MM1 + 1
total_row(MM_TOT, ["A", "D", "E"],
          ["Subtotal  –  Minor Losses", f"=SUM(D{MM0}:D{MM1})",
           f"=ROUND(SUM(E{MM0}:E{MM1}),3)"],
          [None, "0.00", "0.000"])

# ---- Main loop bends -------------------------------------------
MB0 = MM_TOT + 3
banner(MM_TOT + 1, "A", "E", "MAIN LOOP  –  BENDS AND FITTINGS")
header(MM_TOT + 2, ["A", "B", "C", "D", "E"],
       ["Component", "K Value", "Qty", "K × Qty", "Head Loss (ft)"])
MAIN_BENDS = [
    ("90° Elbow",               0.80, 7, "M"),
    ("45° Elbow",               0.35, 0, "M"),
    ("T Fitting (Thru-Flow)",   0.50, 4, (2, 2)),
    ("T Fitting (Thru-Branch)", 1.50, 3, (1, 2)),
    ("Pipe Offset",             0.70, 1, "M"),
]
for i, (name, K, qty, basis) in enumerate(MAIN_BENDS):
    r = MB0 + i
    if basis == "M":
        e = f"=ROUND(D{r}*{VM}^2/64.348,3)"
    else:
        p, m = basis
        e = (f"=ROUND({p}*B{r}*{VP}^2/64.348,3)"
             f"+ROUND({m}*B{r}*{VM}^2/64.348,3)")
    data_row(r, ["A", "B", "C", "D", "E"],
             [name, K, qty, f"=B{r}*C{r}", e],
             [None, "0.00", "0", "0.00", "0.000"], alt=(i % 2 == 1))
MB1 = MB0 + len(MAIN_BENDS) - 1
MB_TOT = MB1 + 1
total_row(MB_TOT, ["A", "D", "E"],
          ["Subtotal  –  Bends and Fittings", f"=SUM(D{MB0}:D{MB1})",
           f"=ROUND(SUM(E{MB0}:E{MB1}),3)"],
          [None, "0.00", "0.000"])

# ---- Main loop major losses ------------------------------------
MP0 = MB_TOT + 3
banner(MB_TOT + 1, "A", "E", "MAIN LOOP  –  MAJOR LOSSES")
header(MB_TOT + 2, ["A", "B", "C", "D", "E"],
       ["Pipe Segment", "Length (ft)", "Material", "Basis", "Head Loss (ft)"])
MAIN_PIPES = [
    ("Pump Outlet → T Fitting",       0.5, "316 SS",     "Pump", False),
    ("T Fitting → 3-Way Valve",       1.0, "316 SS",     "Main", False),
    ("Rubber Hose: 3-Way Valve → HX", 0.5, "Rubber",     "Main", True),
    ("Rubber Hose: HX → SS Pipe",     0.5, "Rubber",     "Main", False),
    ("Heat Exchanger → Heat Source",  4.5, "316 SS",     "Main", False),
    ("Heat Source → Pumps",           1.5, "316 SS",     "Main", False),
]
for i, (name, L, mat, basis, hx) in enumerate(MAIN_PIPES):
    r = MP0 + i
    v, f = (VP, FP) if basis == "Pump" else (VM, FM)
    hxs = "*($B$11/100)^2" if hx else ""
    e = f"=ROUND({f}*(B{r}/($B$2/12))*{v}^2{hxs}/64.348,3)"
    data_row(r, ["A", "B", "C", "D", "E"], [name, L, mat, basis, e],
             [None, "0.0", None, None, "0.000"], alt=(i % 2 == 1))
MP1 = MP0 + len(MAIN_PIPES) - 1
MP_TOT = MP1 + 1
total_row(MP_TOT, ["A", "E"],
          ["Subtotal  –  Major Losses", f"=ROUND(SUM(E{MP0}:E{MP1}),3)"],
          [None, "0.000"])

# ---- DI loop minor losses --------------------------------------
DM0 = MP_TOT + 3
banner(MP_TOT + 1, "A", "E", "DI LOOP  –  MINOR LOSSES")
header(MP_TOT + 2, ["A", "B", "C", "D", "E"],
       ["Component", "K Value", "Qty", "K × Qty", "Head Loss (ft)"])
DI_MINOR = [
    ("P4  –  Globe Valve",              8.50, 1),
    ("P11  –  Block & Bleed Valve",     7.00, 1),
    ("P8  –  Visual Flow Meter",        3.00, 1),
    ("P16  –  Conductivity Meter",      0.00, 1),
    ("P3  –  Resin Tank",            2620.00, 1),
    ("P3  –  Resin Tank Fittings",      0.41, 1),
    ("P17  –  Capacitive Level Switch", 0.00, 1),
    ("Reservoir Tank Inlet",            0.50, 1),
    ("P5  –  Reservoir Tank",           1.50, 1),
    ("Reservoir Tank Outlet",           1.00, 1),
]
for i, (name, K, qty) in enumerate(DI_MINOR):
    r = DM0 + i
    data_row(r, ["A", "B", "C", "D", "E"],
             [name, K, qty, f"=B{r}*C{r}", f"=ROUND(D{r}*{VD}^2/64.348,3)"],
             [None, "0.00", "0", "0.00", "0.000"], alt=(i % 2 == 1))
DM1 = DM0 + len(DI_MINOR) - 1
DM_TOT = DM1 + 1
total_row(DM_TOT, ["A", "D", "E"],
          ["Subtotal  –  Minor Losses", f"=SUM(D{DM0}:D{DM1})",
           f"=ROUND(SUM(E{DM0}:E{DM1}),3)"],
          [None, "0.00", "0.000"])

# ---- DI loop bends ---------------------------------------------
DB0 = DM_TOT + 3
banner(DM_TOT + 1, "A", "E", "DI LOOP  –  BENDS AND FITTINGS")
header(DM_TOT + 2, ["A", "B", "C", "D", "E"],
       ["Component", "K Value", "Qty", "K × Qty", "Head Loss (ft)"])
DI_BENDS = [("90° Elbow", 0.75, 2),
            ("45° Elbow", 0.35, 0),
            ("T Fitting (Thru-Branch)", 1.50, 1)]
for i, (name, K, qty) in enumerate(DI_BENDS):
    r = DB0 + i
    data_row(r, ["A", "B", "C", "D", "E"],
             [name, K, qty, f"=B{r}*C{r}", f"=ROUND(D{r}*{VD}^2/64.348,3)"],
             [None, "0.00", "0", "0.00", "0.000"], alt=(i % 2 == 1))
DB1 = DB0 + len(DI_BENDS) - 1
DB_TOT = DB1 + 1
total_row(DB_TOT, ["A", "D", "E"],
          ["Subtotal  –  Bends and Fittings", f"=SUM(D{DB0}:D{DB1})",
           f"=ROUND(SUM(E{DB0}:E{DB1}),3)"],
          [None, "0.00", "0.000"])

# ---- DI loop major losses --------------------------------------
DP0 = DB_TOT + 3
banner(DB_TOT + 1, "A", "E", "DI LOOP  –  MAJOR LOSSES")
header(DB_TOT + 2, ["A", "B", "C", "D", "E"],
       ["Pipe Segment", "Length (ft)", "Material", "Basis", "Head Loss (ft)"])
DI_PIPES = [("T Fitting → Resin Tank",      1.5),
            ("Resin Tank → Reservoir Tank", 0.5),
            ("Reservoir Tank Exit",         0.5)]
for i, (name, L) in enumerate(DI_PIPES):
    r = DP0 + i
    data_row(r, ["A", "B", "C", "D", "E"],
             [name, L, "316 SS", "DI",
              f"=ROUND({FD}*(B{r}/($B$2/12))*{VD}^2/64.348,3)"],
             [None, "0.0", None, None, "0.000"], alt=(i % 2 == 1))
DP1 = DP0 + len(DI_PIPES) - 1
DP_TOT = DP1 + 1
total_row(DP_TOT, ["A", "E"],
          ["Subtotal  –  Major Losses", f"=ROUND(SUM(E{DP0}:E{DP1}),3)"],
          [None, "0.000"])


# ---------------------------------------------------------------- K lookups
def MK(name):
    return f"$B${MM0 + [x[0] for x in MAIN_MINOR].index(name)}"


def BK(name):
    return f"$B${MB0 + [x[0] for x in MAIN_BENDS].index(name)}"


def MPE(name):
    return f"$E${MP0 + [x[0] for x in MAIN_PIPES].index(name)}"


def DE(name):
    return f"$E${DM0 + [x[0] for x in DI_MINOR].index(name)}"


def DBE(name):
    return f"$E${DB0 + [x[0] for x in DI_BENDS].index(name)}"


def DPE(name):
    return f"$E${DP0 + [x[0] for x in DI_PIPES].index(name)}"


def kp(K):    # single unit at pump velocity
    return f"=ROUND({K}*{VP}^2/64.348,3)"


def km(K, n=1):   # n units at main velocity
    mult = "" if n == 1 else f"{n}*"
    return f"=ROUND({mult}{K}*{VM}^2/64.348,3)"


# ================================================================
# RIGHT SIDE
# ================================================================

banner(1, "G", "K", "PUMP  –  Jabsco 50840 (24 Vdc, “Cyclone”)")
label_value(2, "G", "H", "Pump Head (ft)",
            "=ROUND(-0.01536*$B$9^2-0.296507*$B$9+21.2844,2)", "0.00")
label_value(3, "G", "H", "Pump Outlet Pressure (psi)",
            "=ROUND($B$13+H2*$B$3/144,2)", "0.00")
label_value(4, "G", "H", "Pump Efficiency", 0.75, "0.00", True)
label_value(5, "G", "H", "Pump Power (hp)",
            "=ROUND($B$9*H2/(H4*3960),4)", "0.0000")
label_value(6, "G", "H", "Pump Heat into Fluid (W)",
            "=ROUND(H5*745.7*(1-H4),1)", "0.0")
ws["I2"] = "H(Q) = −0.01536·Q² − 0.2965·Q + 21.284   (R² = 0.9995)"
ws["I2"].font = NOTE_FONT
ws["I5"] = "shaft power at the operating flow"
ws["I5"].font = NOTE_FONT
ws["I6"] = "motor/bearing loss, = shaft × (1 − η)"
ws["I6"].font = NOTE_FONT

# ---- Main pressure profile -------------------------------------
PF0 = 10
banner(8, "G", "K", "PRESSURE PROFILE  –  MAIN LOOP")
header(9, ["G", "H", "I", "J", "K"],
       ["Component / Segment (Flow Order)", "ΔH (ft)",
        "Cumulative HL (ft)", "Head (ft)", "Pressure (psi)"])

GLOBE, BALL, CHECK, TEE, CROSS, ELB = (MK("P4  –  Globe Valve (Open)"),
                                       MK("P6  –  Ball Valve (Open)"),
                                       MK("P7  –  Check Valve"),
                                       BK("T Fitting (Thru-Flow)"),
                                       BK("T Fitting (Thru-Branch)"),
                                       BK("90° Elbow"))
PROFILE = [
    ("Pump Outlet   [reference]",              "=0"),
    ("Pipe Offset",                            f"=$B$5+$E${MB0+4}"),
    ("P10 Gauge + T Fitting Thru-Flow",        kp(TEE)),
    ("P7  –  Check Valve",                     kp(CHECK)),
    ("P4  –  Globe Valve",                     kp(GLOBE)),
    ("T Fitting Cross-Flow (Thru-Branch)",     kp(CROSS)),
    ("Pipe: Pump Outlet → T Fitting",          f"={MPE('Pump Outlet → T Fitting')}"),
    ("T Fitting Thru-Flow   [DI split]",       kp(TEE)),
    ("90° Bend  (×2)",                         km(ELB, 2)),
    ("Pipe: T Fitting → 3-Way Valve",          f"={MPE('T Fitting → 3-Way Valve')}"),
    ("P2  –  3-Way Valve",                     km(MK("P2  –  3-Way Valve (Thru-Flow)"))),
    ("P10 Gauge + T Fitting Thru-Flow",        km(TEE)),
    ("P6  –  Ball Valve",                      km(BALL)),
    ("90° Bend",                               km(ELB)),
    ("Rubber Hose: 3-Way Valve → HX",          f"={MPE('Rubber Hose: 3-Way Valve → HX')}"),
    ("P19  –  Flexible Hose RF Flange",        km(MK("P19A/B  –  Flexible Hose RF Flange"))),
    ("Heat Exchanger",                         f"=$E${MM0+2}"),
    ("P19  –  Flexible Hose RF Flange",        km(MK("P19A/B  –  Flexible Hose RF Flange"))),
    ("Rubber Hose: HX → SS Pipe",              f"={MPE('Rubber Hose: HX → SS Pipe')}"),
    ("Pipe: HX → Heat Source",                 f"={MPE('Heat Exchanger → Heat Source')}"),
    ("90° Bend",                               km(ELB)),
    ("T Fitting Thru-Flow",                    km(TEE)),
    ("90° Bend",                               km(ELB)),
    ("P6  –  Ball Valve",                      km(BALL)),
    ("P15  –  Temperature Sensors  (×3)",      km(MK("P15  –  Temperature Sensor"), 3)),
    ("P4  –  Globe Valve",                     km(GLOBE)),
    ("P9  –  Y-Strainer",                      km(MK("P9  –  Y-Strainer"))),
    ("P4  –  Globe Valve",                     km(GLOBE)),
    ("P11  –  Block & Bleed Valve",            km(MK("P11  –  Block & Bleed Valve"))),
    ("P8  –  Visual Flow Meter",               km(MK("P8  –  Visual Flow Meter"))),
    ("P4  –  Globe Valve",                     km(GLOBE)),
    ("90° Bend",                               km(ELB)),
    ("Heaters  (×N) with T Fittings",
     f"=ROUND($E${MM0+13}+$C${MM0+13}*{CROSS}*{VM}^2/64.348,3)"),
    ("90° Bend",                               km(ELB)),
    ("Pipe: Heat Source → Pumps",              f"={MPE('Heat Source → Pumps')}"),
    ("P4  –  Globe Valve",                     km(GLOBE)),
    ("T Fitting Cross-Flow (Thru-Branch)",     km(CROSS)),
    ("T Fitting Cross-Flow (Thru-Branch)",     km(CROSS)),
    ("P4  –  Globe Valve",                     km(GLOBE)),
    ("Pump Inlet   [system total]",            "=0"),
]
for i, (name, dh) in enumerate(PROFILE):
    r = PF0 + 1 + i
    data_row(r, ["G", "H", "I", "J", "K"],
             [name, dh,
              f"=ROUND(SUM(H${PF0+1}:H{r}),3)",
              f"=ROUND($H$3*144/$B$3-I{r},3)",
              f"=ROUND(J{r}*$B$3/144,2)"],
             [None, "0.000", "0.000", "0.000", "0.00"], alt=(i % 2 == 1))
PF1 = PF0 + len(PROFILE)
DI_SPLIT_ROW = PF0 + 1 + 7          # "T Fitting Thru-Flow [DI split]"

total_row(PF1 + 1, ["G", "I", "J", "K"],
          ["Total Main Loop Head Loss", f"=I{PF1}", "",
           f"=ROUND(I{PF1}*$B$3/144,2)"],
          [None, "0.000", None, "0.00"])
total_row(PF1 + 2, ["G", "I", "J", "K"],
          ["Pressure at Pump Inlet", "", f"=J{PF1}", f"=K{PF1}"],
          [None, None, "0.000", "0.00"])
MAIN_INLET_HEAD = f"$J${PF1}"

# ---- DI pressure profile ---------------------------------------
DF_BAN = PF1 + 4
banner(DF_BAN, "G", "K", "PRESSURE PROFILE  –  DI LOOP")
label_value(DF_BAN + 1, "G", "H", "DI Branch Inlet Head (ft)",
            f"=ROUND(J{DI_SPLIT_ROW},3)", "0.000")
ws[f"J{DF_BAN+1}"] = f"=ROUND(H{DF_BAN+1}*$B$3/144,2)"
ws[f"J{DF_BAN+1}"].font, ws[f"J{DF_BAN+1}"].alignment = PLAIN_FONT, CENTER
ws[f"J{DF_BAN+1}"].number_format, ws[f"J{DF_BAN+1}"].border = "0.00", BOX
ws[f"I{DF_BAN+1}"] = "psi →"
ws[f"I{DF_BAN+1}"].font, ws[f"I{DF_BAN+1}"].alignment = NOTE_FONT, CENTER

header(DF_BAN + 2, ["G", "H", "I", "J", "K"],
       ["Component / Segment (Flow Order)", "ΔH (ft)",
        "Cumulative HL (ft)", "Head (ft)", "Pressure (psi)"])
DF0 = DF_BAN + 2

# throttle row is computed so the DI branch lands on the main suction head
THROTTLE = (f"=ROUND(H{DF_BAN+1}-{MAIN_INLET_HEAD}"
            f"-$E${DM_TOT}-$E${DB_TOT}-$E${DP_TOT},3)")

DI_PROFILE = [
    ("T Fitting (Thru-Branch) Exit   [DI start]", "=0"),
    ("DI THROTTLE VALVE   (required)",            THROTTLE),
    ("P4  –  Globe Valve",                        f"={DE('P4  –  Globe Valve')}"),
    ("P11  –  Block & Bleed Valve",               f"={DE('P11  –  Block & Bleed Valve')}"),
    ("P8  –  Visual Flow Meter",                  f"={DE('P8  –  Visual Flow Meter')}"),
    ("P16  –  Conductivity Meter",                f"={DE('P16  –  Conductivity Meter')}"),
    ("Pipe: T Fitting → Resin Tank  (+rise)",
     f"={DPE('T Fitting → Resin Tank')}+$B$6"),
    ("P3  –  Resin Tank (DI Filter)",             f"={DE('P3  –  Resin Tank')}"),
    ("P3  –  Resin Tank Fittings",                f"={DE('P3  –  Resin Tank Fittings')}"),
    ("T Fitting (Thru-Branch)",                   f"={DBE('T Fitting (Thru-Branch)')}"),
    ("Pipe: Resin Tank → Reservoir",              f"={DPE('Resin Tank → Reservoir Tank')}"),
    ("P17  –  Capacitive Level Switch",           f"={DE('P17  –  Capacitive Level Switch')}"),
    ("Reservoir Tank Inlet",                      f"={DE('Reservoir Tank Inlet')}"),
    ("P5  –  Reservoir Tank",                     f"={DE('P5  –  Reservoir Tank')}"),
    ("Reservoir Tank Outlet  (−drop)",
     f"={DE('Reservoir Tank Outlet')}-$B$6"),
    ("90° Elbow  (×2)",                           f"={DBE('90° Elbow')}"),
    ("Pipe: Reservoir Exit",                      f"={DPE('Reservoir Tank Exit')}"),
    ("Pump Inlet   [DI branch end]",              "=0"),
]
for i, (name, dh) in enumerate(DI_PROFILE):
    r = DF0 + 1 + i
    data_row(r, ["G", "H", "I", "J", "K"],
             [name, dh,
              f"=ROUND(SUM(H${DF0+1}:H{r}),3)",
              f"=ROUND($H${DF_BAN+1}-I{r},3)",
              f"=ROUND(J{r}*$B$3/144,2)"],
             [None, "0.000", "0.000", "0.000", "0.00"], alt=(i % 2 == 1))
DF1 = DF0 + len(DI_PROFILE)
THROTTLE_ROW = DF0 + 2

total_row(DF1 + 1, ["G", "I", "J", "K"],
          ["Total DI Loop Head Loss", f"=I{DF1}", "",
           f"=ROUND(I{DF1}*$B$3/144,2)"],
          [None, "0.000", None, "0.00"])
total_row(DF1 + 2, ["G", "I", "J", "K"],
          ["Pressure at Pump Inlet (DI)", "", f"=J{DF1}", f"=K{DF1}"],
          [None, None, "0.000", "0.00"])

# ---- Throttle sizing -------------------------------------------
TS = DF1 + 4
banner(TS, "G", "K", "DI THROTTLE VALVE SIZING")
label_value(TS + 1, "G", "H", "Required ΔH (ft)", f"=H{THROTTLE_ROW}", "0.000")
label_value(TS + 2, "G", "H", "Required ΔP (psi)",
            f"=ROUND(H{TS+1}*$B$3/144,3)", "0.000")
label_value(TS + 3, "G", "H", "Required K",
            f"=IF(H{TS+1}>0,ROUND(H{TS+1}*64.348/{VD}^2,1),0)", "#,##0.0")
label_value(TS + 4, "G", "H", "Branch balance check (ft)",
            f"=ROUND(J{DF1}-{MAIN_INLET_HEAD},4)", "0.0000")
ws[f"I{TS+3}"] = "K the manual valve must produce at the DI velocity"
ws[f"I{TS+3}"].font = NOTE_FONT
ws[f"I{TS+4}"] = "should be 0.000 — both branches on the same suction"
ws[f"I{TS+4}"].font = NOTE_FONT
label_value(TS + 5, "G", "H", "Lowest head in DI branch (ft)",
            f"=ROUND(MIN(J{DF0+1}:J{DF1}),3)", "0.000")
label_value(TS + 6, "G", "H", "Lowest pressure in DI branch (psi)",
            f"=ROUND(H{TS+5}*$B$3/144,3)", "0.000")
ws[f"I{TS+6}"] = ("negative = sub-atmospheric; move the DI throttle downstream "
                  "of the resin tank to avoid it")
ws[f"I{TS+6}"].font = NOTE_FONT
for _c in "GH":
    ws[f"{_c}{TS+6}"].fill = WARN_FILL

# ---- Heat balance ----------------------------------------------
HB = TS + 8
banner(HB, "G", "K", "HEAT BALANCE  (steady state)")
label_value(HB + 1, "G", "H", "Electric heaters (W)", "=$E$10*$E$11", "0.0")
label_value(HB + 2, "G", "H", "Pump inefficiency (W)", "=H6", "0.0")
label_value(HB + 3, "G", "H", "Hydraulic dissipation (W)",
            "=ROUND(0.18857*$B$9*H2,1)", "0.0")
label_value(HB + 4, "G", "H", "Total heat into water (W)",
            f"=ROUND(SUM(H{HB+1}:H{HB+3}),1)", "0.0")
label_value(HB + 5, "G", "H", "HX duty required (W)", f"=H{HB+4}", "0.0")
label_value(HB + 6, "G", "H", "HX rated duty (W)", "=$E$12", "0.0")
label_value(HB + 7, "G", "H", "HX utilisation (%)",
            f"=ROUND(100*H{HB+5}/H{HB+6},1)", "0.0")
label_value(HB + 8, "G", "H", "Steady-state water temp (°C)",
            f"=ROUND($E$9+$E$13*H{HB+5}/H{HB+6},2)", "0.00")
ws[f"I{HB+3}"] = "ρgQH, all pump head ends up as heat in the loop"
ws[f"I{HB+3}"].font = NOTE_FONT
ws[f"I{HB+8}"] = "T_amb + ΔT_rated × duty / rated  (linear HX model)"
ws[f"I{HB+8}"].font = NOTE_FONT

# ---- Pump curve / system curve data ----------------------------
PC = HB + 10
banner(PC, "G", "K", "PUMP CURVE  vs  SYSTEM CURVE")
header(PC + 1, ["G", "H", "I"],
       ["Flow (gpm)", "Pump H (ft)", "System H (ft)"])
PC0 = PC + 2
for i, q in enumerate([0, 1, 2, 3, 4, 4.5, 5, 5.5, 6, 6.5, 7, 8, 9, 10]):
    r = PC0 + i
    data_row(r, ["G", "H", "I"],
             [q,
              f"=ROUND(-0.01536*G{r}^2-0.296507*G{r}+21.2844,3)",
              f"=ROUND(I{PF1}*(G{r}/$B$9)^2,3)"],
             ["0.0", "0.000", "0.000"], alt=(i % 2 == 1))
PC1 = PC0 + 13

chart = ScatterChart()
chart.title = "Pump Curve vs System Curve"
chart.style = 13
chart.x_axis.title = "Flow (gpm)"
chart.y_axis.title = "Head (ft)"
chart.height, chart.width = 9, 16
chart.y_axis.scaling.min = 0
chart.y_axis.scaling.max = 25
chart.x_axis.scaling.min = 0
chart.x_axis.scaling.max = 10
xref = Reference(ws, min_col=7, min_row=PC0, max_row=PC1)
for col, name in [(8, "Pump curve"), (9, "System curve")]:
    s = Series(Reference(ws, min_col=col, min_row=PC1 and PC0 - 1, max_row=PC1),
               xref, title_from_data=True)
    s.marker.symbol = "circle"
    s.marker.size = 5
    chart.series.append(s)
ws.add_chart(chart, f"G{PC1 + 2}")

# ---------------------------------------------------------------- finish
from openpyxl.worksheet.properties import PageSetupProperties
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.freeze_panes = "A2"
ws.print_area = f"A1:K{PC1 + 22}"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0

wb.save("System_Losses_v4.xlsx")
print("saved System_Losses_v4.xlsx")
print(f"  main profile rows {PF0+1}-{PF1}, DI split at row {DI_SPLIT_ROW}")
print(f"  DI profile rows {DF0+1}-{DF1}, throttle at row {THROTTLE_ROW}")
print(f"  throttle sizing {TS}, heat balance {HB}, pump curve {PC0}-{PC1}")
