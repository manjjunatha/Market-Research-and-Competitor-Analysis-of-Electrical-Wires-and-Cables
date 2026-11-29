import json
from nums import N
from openpyxl import load_workbook
wb = load_workbook('model/Wires_Cables_Competitor_Model.xlsx', data_only=True); qp = wb['2_Quarterly_Panel']; an = wb['4_Analysis']
COS = ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex"]
ALLQ = ["Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26", "Q1 FY27", "Q2 FY27"]
Q = ALLQ[2:]
N["quarterly"] = {co: [round(qp.cell(5 + COS.index(co) * 10 + ALLQ.index(q), 5).value) for q in Q] for co in COS}
N["qlabels"] = Q
mp = json.load(open('model_map.json'))
N["vvrows"] = []
for name in ["Havells Q2 FY25", "RR Kabel Q3 FY26", "Polycab Q2 FY27", "RR Kabel Q2 FY27", "Havells Q2 FY27"]:
    r = mp["VVROW"][name]; N["vvrows"].append([name, an.cell(r, 2).value, an.cell(r, 5).value, an.cell(r, 6).value / 100])
json.dump(N, open('deck_data.json', 'w'), default=float, indent=1)
print(N["quarterly"], N["q2gain"])
