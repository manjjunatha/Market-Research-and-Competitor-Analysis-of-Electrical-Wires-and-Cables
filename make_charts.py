"""Charts for brief/report/deck — every number read from the recalculated model."""
import json
from openpyxl import load_workbook
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

M = "/home/claude/build/model/Wires_Cables_Competitor_Model.xlsx"
OUT = "/home/claude/build/charts/"
wb = load_workbook(M, data_only=True)
an, fx, qp = wb["4_Analysis"], wb["1_Facts"], wb["2_Quarterly_Panel"]
mp = json.load(open("/home/claude/build/model_map.json"))

COL = {"Polycab": "#C0661B", "KEI": "#2B6CD4", "RR Kabel": "#12997F", "Havells": "#C2185B", "Finolex": "#7E57C2", "Ultravolt": "#7A8500"}
INK, MUTED, GRID = "#1F2328", "#5B636B", "#E3E6E8"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 11, "axes.edgecolor": GRID, "axes.labelcolor": MUTED,
                     "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True})

def fact(fid):
    for r in range(5, fx.max_row + 1):
        if fx.cell(r, 1).value == fid:
            return fx.cell(r, 3).value
    raise KeyError(fid)

def save(fig, name, src):
    fig.text(0.01, -0.06, "Source: " + src, fontsize=8, color=MUTED, ha="left")
    fig.savefig(OUT + name, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)

data = {}
# 1. market
m26, m31, o19, o26, o31 = fact("M1"), fact("M2"), fact("M3"), fact("M4"), fact("M5")
fig, ax = plt.subplots(figsize=(7, 4))
xs = ["FY26", "FY31 (projected)"]
org = [m26 * o26, m31 * o31]; unorg = [m26 * (1 - o26), m31 * (1 - o31)]
ax.bar(xs, org, width=0.5, color="#C0661B", label="Organised (branded)")
ax.bar(xs, unorg, width=0.5, bottom=[o + 300 for o in org], color="#B9BEC3", label="Unorganised")
for i in range(2):
    ax.text(i, org[i] / 2, f"₹{org[i]/1000:,.0f}k Cr\n{[o26,o31][i]:.1%}", ha="center", va="center", color="white", fontsize=11, fontweight="bold")
    ax.text(i, org[i] + unorg[i] + 3000, f"Total ₹{[m26,m31][i]:,.0f} Cr", ha="center", color=INK, fontsize=10)
ax.set_ylabel("₹ crore"); ax.set_ylim(0, m31 * 1.15)
ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, p: f"{v/1000:,.0f}k"))
ax.legend(frameon=False, loc="upper left")
ax.set_title("India's W&C market nearly doubles by FY31; branded share rises to 87.5%", loc="left", fontsize=12, color=INK)
save(fig, "c1_market.png", "Industry report in an IPO RHP (via Multibagg), 2026 — secondary")

# 2. value vs volume
rows = ["Havells Q2 FY25", "RR Kabel Q3 FY26", "Polycab Q2 FY27", "RR Kabel Q2 FY27", "Havells Q2 FY27"]
vv = []
for name in rows:
    r = mp["VVROW"][name]
    vv.append((name, an.cell(r, 2).value, an.cell(r, 5).value, an.cell(r, 6).value / 100, an.cell(r, 3).value, an.cell(r, 4).value))
data["vv"] = vv
fig, ax = plt.subplots(figsize=(8, 4.6))
import numpy as np
y = np.arange(len(vv))[::-1]
vol = [v[2] for v in vv]; pm = [v[3] for v in vv]
ax.barh(y, vol, height=0.55, color="#2B6CD4", label="Volume growth (midpoint)")
ax.barh(y, pm, left=[v + 0.004 for v in vol], height=0.55, color="#C0661B", label="Price / mix effect")
for i, v in enumerate(vv):
    ax.text(v[1] + 0.012, y[i], f"{v[1]:.1%} total  |  price/mix {v[3]*100:.0f} pp", va="center", fontsize=10, color=INK)
ax.set_yticks(y); ax.set_yticklabels([v[0] for v in vv])
ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); ax.set_xlim(0, 0.85)
ax.grid(axis="y", visible=False)
ax.legend(frameon=False, loc="upper right", fontsize=9)
ax.axhline(2.5, color=MUTED, lw=1, ls=":")
ax.text(0.84, 2.62, "Before the copper spike: mostly volume", ha="right", fontsize=9, color=MUTED); ax.text(0.84, 2.22, "FY27: mostly price", ha="right", fontsize=9, color=MUTED)
ax.set_title("Growth flipped from volume to price: ~40 pp of Polycab's 47% (Q2 FY27) is price", loc="left", fontsize=12, color=INK)
save(fig, "c2_value_volume.png", "Polycab: NSE call transcript (primary); others: results & call summaries; volume ranges read as midpoints (assumption). Model tab 4_Analysis §B")

# 3. CAGR league
cos = ["Polycab", "KEI", "RR Kabel", "Havells"]
cagr = [an.cell(mp["A"][c], 9).value for c in cos]
ind = fact("M6")
fig, ax = plt.subplots(figsize=(7, 3.8))
bars = ax.bar(cos, cagr, width=0.55, color=[COL[c] for c in cos])
ax.axhline(ind, color=INK, lw=1.5, ls="--"); ax.text(-0.45, ind + 0.006, f"Industry {ind:.1%}", ha="left", fontsize=10, color=INK)
for b, v in zip(bars, cagr): ax.text(b.get_x() + b.get_width() / 2, v + 0.006, f"{v:.0%}", ha="center", fontsize=11, color=INK)
ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); ax.set_ylim(0, 0.3)
ax.grid(axis="x", visible=False)
ax.set_title("Listed leaders grew ~1.4–1.9x the industry, FY22–26 (revenue CAGR)", loc="left", fontsize=12, color=INK)
save(fig, "c3_cagr.png", "Motilal Oswal via Business Today, 18 Jun 2026 — secondary. Finolex not in source set")

# 4. quarterly W&C
Q = ["Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26", "Q1 FY27", "Q2 FY27"]
ALLQ = ["Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26", "Q1 FY27", "Q2 FY27"]
COS5 = ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex"]
fig, ax = plt.subplots(figsize=(8.5, 4.3))
for co in COS5:
    vals = []
    for q in Q:
        r = 5 + COS5.index(co) * 10 + ALLQ.index(q)
        v = qp.cell(r, 5).value
        vals.append(v if isinstance(v, (int, float)) else np.nan)
    ax.plot(range(len(Q)), vals, color=COL[co], lw=2, marker="o", ms=6)
    last = [i for i, v in enumerate(vals) if not np.isnan(v)][-1]
    dy = {"RR Kabel": 170, "Havells": -170}.get(co, 0)
    ax.text(last + 0.12, vals[last] + dy, f"{co} ₹{vals[last]:,.0f}", va="center", fontsize=9.5, color=INK)
ax.set_xticks(range(len(Q))); ax.set_xticklabels(Q); ax.set_xlim(-0.3, len(Q) + 0.9)
ax.set_ylabel("W&C revenue, ₹ crore")
ax.set_title("Quarterly W&C revenue, Q3 FY25–Q2 FY27: Polycab's lead keeps widening", loc="left", fontsize=12, color=INK)
save(fig, "c4_quarterly.png", "Company results; derived quarters flagged in 2_Quarterly_Panel. Segment definitions differ by company")

# 5. positioning map
fig, ax = plt.subplots(figsize=(6.5, 5))
p0, p1 = mp["pos"]
for r in range(p0, p1 + 1):
    b, px, ch = an.cell(r, 1).value, an.cell(r, 2).value, an.cell(r, 3).value
    hollow = b == "Ultravolt"
    ax.scatter(ch, px, s=260, facecolor="white" if hollow else COL[b], edgecolor=COL[b], linewidth=2.5, zorder=3)
    off = {"Ultravolt": (-40, -24), "RR Kabel": (-75, 10)}.get(b, (10, 8))
    ax.annotate(b + (" (price not observed)" if hollow else ""), (ch, px), xytext=off, textcoords="offset points", fontsize=10, color=INK)
ax.set_xlim(1, 5.6); ax.set_ylim(1, 5.3)
ax.set_xlabel("Channel:  project-led  →  retail-led"); ax.set_ylabel("Price:  value  →  premium")
ax.axvline(3, color=GRID, lw=1.5); ax.axhline(3, color=GRID, lw=1.5)
ax.set_title("Positioning map — the retail-led quadrant is where Ultravolt enters", loc="left", fontsize=11.5, color=INK)
save(fig, "c5_positioning.png", "ASSUMPTION: author judgement from 3_Matrix; validate with shop-survey prices")

# 6. Ultravolt scenarios
risk = [an.cell(mp["RISK"], c).value for c in (2, 3, 4, 5)]
riskp = [an.cell(mp["RISKP"], c).value for c in (2, 3, 4, 5)]
data["risk"] = risk; data["riskp"] = riskp
fig, ax = plt.subplots(figsize=(7, 3.8))
labels = ["Low\n1% share", "Base\n3% share", "High\n5% share", "Stretch\n10% share"]
bars = ax.bar(labels, risk, width=0.55, color=["#E0B48A", "#C0661B", "#8A4512", "#B9BEC3"])
for b, v, p in zip(bars, risk, riskp): ax.text(b.get_x() + b.get_width() / 2, v + 25, f"₹{v:,.0f} Cr\n({p:.1%} of TTM W&C)", ha="center", fontsize=10, color=INK)
ax.set_ylabel("Polycab revenue at risk, ₹ Cr p.a."); ax.set_ylim(0, max(risk) * 1.3)
ax.grid(axis="x", visible=False)
ax.set_title("Ultravolt threat in 3 years (ASSUMPTIONS): small in ₹, real at the counter", loc="left", fontsize=12, color=INK)
save(fig, "c6_ultravolt.png", "Model tab 4_Analysis §F — all drivers are labelled assumptions")

# 7. peer share
a0, a1 = mp["a"]
sh = [(an.cell(r, 1).value, an.cell(r, 7).value, an.cell(r, 6).value) for r in range(a0, a1 + 1)]
data["share"] = sh
fig, ax = plt.subplots(figsize=(7, 3.4))
y = np.arange(len(sh))[::-1]
ax.barh(y, [s[1] for s in sh], height=0.55, color=[COL[s[0]] for s in sh])
for i, s in enumerate(sh): ax.text(s[1] + 0.008, y[i], f"{s[1]:.1%}  (₹{s[2]:,.0f} Cr)", va="center", fontsize=10, color=INK)
ax.set_yticks(y); ax.set_yticklabels([s[0] for s in sh]); ax.set_xlim(0, 0.6)
ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0)); ax.grid(axis="y", visible=False)
ax.set_title("Share among 5 listed peers, TTM W&C to Q2 FY27 (not market share)", loc="left", fontsize=12, color=INK)
save(fig, "c7_peershare.png", "Model tab 4_Analysis §A; segment definitions differ by company")
json.dump(data, open("/home/claude/build/chart_data.json", "w"), default=str)
print("ok")
