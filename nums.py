"""Single source of numbers for all outputs — read from the recalculated model."""
import json
from openpyxl import load_workbook
M = "/home/claude/build/model/Wires_Cables_Competitor_Model.xlsx"
wb = load_workbook(M, data_only=True)
an, fx = wb["4_Analysis"], wb["1_Facts"]
mp = json.load(open("/home/claude/build/model_map.json"))

def fact(fid):
    for r in range(5, fx.max_row + 1):
        if fx.cell(r, 1).value == fid:
            return fx.cell(r, 3).value

A = mp["A"]; vv = mp["VVROW"]
def a(co, col): return an.cell(A[co], col).value
pr = vv["Polycab Q2 FY27"]
N = {
 "mkt26": fact("M1"), "mkt31": fact("M2"), "org19": fact("M3"), "org26": fact("M4"), "org31": fact("M5"),
 "orgmkt26": fact("M1") * fact("M4"), "ind_cagr": fact("M6"),
 "mkt_cagr": an[mp["M"]["Total market CAGR FY26–31P (₹ Cr)".replace(" (₹ Cr)", "")] if False else mp["M"]["Total market CAGR FY26–31P"]].value,
 "pc_g": an.cell(pr, 2).value, "pc_pm": an.cell(pr, 6).value, "pc_pm_lo": an.cell(pr, 7).value, "pc_pm_hi": an.cell(pr, 8).value,
 "pc_pm_share": an.cell(pr, 9).value, "pc_vlo": fact("P21"), "pc_vhi": fact("P22"),
 "pc_h1_27": fact("P19"), "pc_h1_26": fact("P20"),
 "pc_share_peer": a("Polycab", 7), "pc_ttm": a("Polycab", 6), "pc_x": an.cell(mp["A"]["Polycab"], 6).value / an.cell(mp["A"]["KEI"], 6).value,
 "risk": [an.cell(mp["RISK"], c).value for c in (2, 3, 4, 5)], "riskp": [an.cell(mp["RISKP"], c).value for c in (2, 3, 4, 5)],
 "uvrev": [an.cell(mp["UVREV"], c).value for c in (2, 3, 4, 5)],
 "scores": {an.cell(mp["WROW"] - 7, c).value: an.cell(mp["WROW"], c).value for c in range(3, 9)},
 "ranks_same": an.cell(mp["EQRANK"] + 1, 3).value == 0,
 "sens": [(an.cell(r, 1).value, an.cell(r, 4).value) for r in range(mp["sens"][0], mp["sens"][1] + 1)],
 "rr_g": an.cell(vv["RR Kabel Q2 FY27"], 2).value, "rr_pm": an.cell(vv["RR Kabel Q2 FY27"], 6).value,
 "pre": [(k, an.cell(vv[k], 2).value, an.cell(vv[k], 5).value, an.cell(vv[k], 9).value) for k in ["Havells Q2 FY25", "RR Kabel Q3 FY26", "Finolex Q3 FY26 (basis mismatch)"]],
 "post": [(k, an.cell(vv[k], 2).value, an.cell(vv[k], 5).value, an.cell(vv[k], 9).value) for k in ["Polycab Q2 FY27", "RR Kabel Q2 FY27", "Havells Q2 FY27"]],
 "pc_q1_g": an.cell(vv["Polycab Q1 FY27"], 2).value, "pc_q1_pm": an.cell(vv["Polycab Q1 FY27"], 6).value,
 "rrq2_g": an.cell(vv["RR Kabel Q2 FY27"], 2).value, "rrq2_pm": an.cell(vv["RR Kabel Q2 FY27"], 6).value,
 "hv_g": an.cell(vv["Havells Q2 FY27"], 2).value, "hv_pm": an.cell(vv["Havells Q2 FY27"], 6).value,
 "hvq4_g": an.cell(vv["Havells Q4 FY26"], 2).value,
 "fn_g": an.cell(vv["Finolex Q1 FY27 (basis mismatch)"], 2).value, "fn_q3_g": an.cell(vv["Finolex Q3 FY26 (basis mismatch)"], 2).value,
 "peer": [(an.cell(r, 1).value, an.cell(r, 6).value, an.cell(r, 7).value, an.cell(r, 4).value, an.cell(r, 5).value) for r in range(mp["a"][0], mp["a"][1] + 1)],
 "kei_d27": fact("K3"), "kei_d26": fact("K4"), "kei_dealers": fact("K5"),
 "pc_dealers": fact("P13"), "pc_outlets": fact("P14"), "pc_dealers25": fact("P15"), "pc_outlets25": fact("P16"),
 "pc_experts": fact("P17"), "pc_utkarsh": fact("P18"), "pc_os_lo": fact("P4"), "pc_os_hi": fact("P5"),
 "pc_vol26": fact("P8"), "ind_vol26": fact("P9"),
 "uv_inv": fact("V2"), "uv_ret": fact("V3"), "uv_ubs": fact("V4"),
 "fy26": {"Polycab": fact("P1"), "KEI": fact("K1"), "RR Kabel": fact("R1"), "Havells": fact("H1"), "Finolex": fact("N1")},
 "q2gain": None,
 "allchecks": an.cell(mp["ALLCHK"], 2).value,
}
def inr(x, d=0):
    """Indian digit grouping."""
    s = f"{x:,.{d}f}"
    neg = x < 0
    x = abs(x)
    whole = f"{int(round(x)) if d == 0 else int(x)}"
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:]); head = head[:-2]
        if head: parts.insert(0, head)
        whole = ",".join(parts) + "," + tail
    frac = f"{x:.{d}f}".split(".")[1] if d else ""
    return ("-" if neg else "") + whole + ("." + frac if d else "")
_qp = wb["2_Quarterly_Panel"]
N["q2gain"] = _qp.cell(5 + 9, 5).value - _qp.cell(5 + 5, 5).value
if __name__ == "__main__":
    import pprint; pprint.pprint(N)
