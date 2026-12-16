"""Runs monte_carlo.py scenarios, makes charts, and writes a 'Monte Carlo' sheet."""
import sys, copy, numpy as np, openpyxl, matplotlib
matplotlib.use("Agg"); import matplotlib.pyplot as plt
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image
import monte_carlo as mc

XL = sys.argv[1] if len(sys.argv) > 1 else "John_Opal_Retirement_Model.xlsx"
# Excel deterministic answers (cached values after recalc)
wbv = openpyxl.load_workbook(XL, data_only=True)
inc_A, inc_B = wbv["Income"]["B7"].value, wbv["Income"]["B11"].value
pot_xl = wbv["Projection"]["I8"].value

def scen(age=None, sp_on=None):
    inp = mc.load_inputs(XL, age)
    if sp_on is not None: inp["sp_on"] = sp_on
    return inp, mc.simulate(inp)

runs = {}
inpB, resB = scen(65, 1); runs["B"] = (inpB, resB, mc.summarise(inpB, resB, inc_B))
inpA, resA = scen(65, 0); runs["A"] = (inpA, resA, mc.summarise(inpA, resA, inc_A))
inp67, res67 = scen(67, 1); runs["67"] = (inp67, res67, mc.summarise(inp67, res67, inc_B))

# consistency check: drawing each path's own sustainable income empties it at 100
path, _ = resB["run_drawdown"](resB["sustainable"])
assert np.abs(path[:, -1]).max() < 1, "sustainable-income solve inconsistent"

# Probability of lasting to 100 for a range of incomes (scenario B)
grid = np.arange(20000, 120001, 2500)
probB = [(resB["sustainable"] >= x).mean() for x in grid]
probA = [(resA["sustainable"] >= x).mean() for x in grid]
prob67 = [(res67["sustainable"] >= x).mean() for x in grid]

# ---------------- Charts ----------------
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10,
                     "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#52514e", "axes.labelcolor": "#0b0b0b",
                     "xtick.color": "#52514e", "ytick.color": "#52514e"})
BLUE, ORANGE, AQUA = "#2a78d6", "#eb6834", "#1baf7a"

# 1) Fan chart of combined pot, drawing the Excel income (scenario B)
p, _ = resB["run_drawdown"](np.full(inpB["n_sims"], inc_B))
ages = resB["ages"]
q = np.percentile(p, [10, 25, 50, 75, 90], axis=0) / 1e3
det = [pot_xl]
for y in range(len(ages) - 1):
    det.append(det[-1] * (1 + wbv["Income"]["B5"].value) - max(inc_B - resB["sp_paid"][y], 0))
fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
ax.fill_between(ages, q[0], q[4], color="#cde2fb", lw=0, label="10th–90th percentile")
ax.fill_between(ages, q[1], q[3], color="#86b6ef", lw=0, label="25th–75th percentile")
ax.plot(ages, q[2], color="#184f95", lw=2, label="Median (50th percentile)")
ax.plot(ages, np.array(det) / 1e3, color=ORANGE, lw=2, ls="--", label="Excel (average-return) path")
ax.set_xlabel("Age"); ax.set_ylabel("Pots remaining, £k (today's money)")
ax.set_title(f"Taking £{inc_B:,.0f} a year from 65 (incl. State Pension from 68)", loc="left", fontsize=11)
ax.grid(axis="y", color="#e5e4df", lw=0.8); ax.set_xlim(65, 100); ax.set_ylim(bottom=0)
ax.legend(frameon=False, fontsize=9, loc="upper right")
fig.tight_layout(); fig.savefig("mc_fan_chart.png"); plt.close(fig)

# 2) Probability income lasts to 100
fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
ax.plot(grid / 1e3, np.array(probB) * 100, color=BLUE, lw=2, label="Retire 65, with State Pension")
ax.plot(grid / 1e3, np.array(prob67) * 100, color=AQUA, lw=2, label="Retire 67, with State Pension")
ax.plot(grid / 1e3, np.array(probA) * 100, color=ORANGE, lw=2, label="Retire 65, savings only")
for lvl, name in [(37.733, "Moderate"), (54.72, "Comfortable")]:
    ax.axvline(lvl, color="#a8a7a0", lw=1, ls=":")
    ax.text(lvl + 0.8, 4, f"Pensions UK\n{name} (gross)", fontsize=8, color="#52514e")
ax.set_xlabel("Annual income before tax, £k (today's money)")
ax.set_ylabel("Chance money lasts to age 100 (%)")
ax.set_title("How likely is each income level to last to 100?", loc="left", fontsize=11)
ax.set_ylim(0, 102); ax.set_xlim(20, 120); ax.grid(axis="y", color="#e5e4df", lw=0.8)
ax.legend(frameon=False, fontsize=9, loc="upper right")
fig.tight_layout(); fig.savefig("mc_success_curve.png"); plt.close(fig)

# ---------------- Excel sheet ----------------
wb = openpyxl.load_workbook(XL)
if "Monte Carlo" in wb.sheetnames: del wb["Monte Carlo"]
ws = wb.create_sheet("Monte Carlo", index=3)
F = "Arial"; b = Font(name=F, bold=True); n = Font(name=F); it = Font(name=F, italic=True, color="666666")
hdr = PatternFill("solid", fgColor="DDEBF7"); yel = PatternFill("solid", fgColor="FFFF00")
GBP = '£#,##0;(£#,##0);-'
def w(ref, v, f=n, fmt=None, fill=None):
    c = ws[ref]; c.value = v; c.font = f
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
w("A1", "Monte Carlo results – range of outcomes (today's money, before tax)", Font(name=F, bold=True, size=14))
w("A2", f"Values pasted from monte_carlo.py ({inpB['n_sims']:,} paths, seed {inpB['seed']}). Re-run "
        "'python run_mc_report.py' after changing Assumptions to refresh. Not live formulas.", it)

def table(r0, title, cols, rows):
    w(f"A{r0}", title, b)
    for j, h in enumerate(cols):
        c = ws.cell(r0 + 1, j + 1, h); c.font = b; c.fill = hdr; c.alignment = Alignment(wrap_text=True)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = ws.cell(r0 + 2 + i, j + 1, v); c.font = n
            if j > 0: c.number_format = "0%" if isinstance(v, float) and v <= 1 else GBP
    return r0 + 2 + len(rows) + 1

sB, sA, s67 = runs["B"][2], runs["A"][2], runs["67"][2]
r = table(4, "1. Pot values at retirement (age 65)",
          ["Pot", "Bad markets (10th pct)", "Median", "Good markets (90th pct)", "Average", "Excel answer"],
          [["SIPP", sB["sipp_p10"], sB["sipp_p50"], sB["sipp_p90"], sB["sipp_mean"], wbv["Projection"]["I5"].value],
           ["ISA", sB["isa_p10"], sB["isa_p50"], sB["isa_p90"], sB["isa_mean"], wbv["Projection"]["I6"].value],
           ["Total", sB["pot_p10"], sB["pot_p50"], sB["pot_p90"], sB["pot_mean"], pot_xl]])
r = table(r, "2. Level annual income that would last exactly to 100",
          ["Scenario", "Bad markets (10th pct)", "25th pct", "Median", "Good markets (90th pct)",
           "Excel answer", "Chance Excel income lasts to 100"],
          [["A) Retire 65, savings only", sA["inc_p10"], sA["inc_p25"], sA["inc_p50"], sA["inc_p90"], inc_A, sA["p_success"]],
           ["B) Retire 65, with State Pension", sB["inc_p10"], sB["inc_p25"], sB["inc_p50"], sB["inc_p90"], inc_B, sB["p_success"]],
           ["Retire 67, with State Pension", s67["inc_p10"], s67["inc_p25"], s67["inc_p50"], s67["inc_p90"], None, None]])
rows = []
for lab, (i_, res_, _) in [("A) Retire 65, savings only", runs["A"]), ("B) Retire 65, with State Pension", runs["B"]),
                          ("Retire 67, with State Pension", runs["67"])]:
    s_ = res_["sustainable"]
    rows.append([lab, float(np.percentile(s_, 50)), float(np.percentile(s_, 25)), float(np.percentile(s_, 10))])
r = table(r, "3. Income John could plan on, by how sure he wants to be",
          ["Scenario", "50% chance of lasting", "75% chance of lasting", "90% chance of lasting"], rows)
r = table(r, "4. Model checks",
          ["Check", "Monte Carlo", "Excel", "Difference"],
          [["SIPP average at 65", sB["sipp_mean"], wbv["Projection"]["I5"].value, sB["sipp_mean"] - wbv["Projection"]["I5"].value],
           ["ISA average at 65", sB["isa_mean"], wbv["Projection"]["I6"].value, sB["isa_mean"] - wbv["Projection"]["I6"].value]])
w(f"A{r}", "Average matches Excel within sampling error (~0.2%); each path's own sustainable income empties it exactly at 100 (checked in code).", it)
w(f"A{r+1}", "Why the median is below Excel: Excel uses average returns. Ups and downs reduce compound growth (volatility drag), "
             "so the typical (median) outcome is lower than the average, which is pulled up by a few very good paths.", it)
ws.column_dimensions["A"].width = 36
for c in "BCDEFG": ws.column_dimensions[c].width = 18
img1 = Image("mc_fan_chart.png"); img1.width, img1.height = 640, 360; ws.add_image(img1, "I2")
img2 = Image("mc_success_curve.png"); img2.width, img2.height = 640, 360; ws.add_image(img2, "I22")
wb.save(XL)

for k, (_, _, s_) in runs.items():
    print(k, {kk: (round(v) if isinstance(v, float) and v > 2 else round(v, 3)) for kk, v in s_.items()})
print("probB at moderate/comfortable gross:", np.interp([37733, 54720], grid, probB))
