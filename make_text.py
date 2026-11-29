"""README, LinkedIn post, resume bullet, interview prep, video script, source exports — numbers from the model."""
import json, csv
from nums import N, inr
from openpyxl import load_workbook
R = "/home/claude/build/repo/"
import os
for d in ["model", "outputs", "sources", "docs", "scripts"]:
    os.makedirs(R + d, exist_ok=True)
p = lambda x, d=1: f"{x*100:.{d}f}%"
cr = lambda x: f"₹{inr(x)} Cr"
pm, g, vlo, vhi = N["pc_pm"], N["pc_g"], N["pc_vlo"], N["pc_vhi"]

# ---------------- source exports
wb = load_workbook("/home/claude/build/model/Wires_Cables_Competitor_Model.xlsx", data_only=True)
fx = wb["1_Facts"]
lines = ["# Facts table (export of model tab 1_Facts)\n", "| ID | Input | Value | Unit | Basis | Source | URL | Page | As-of | Type | Note |", "|" + "---|" * 11]
for r in range(5, fx.max_row + 1):
    row = [fx.cell(r, c).value for c in range(1, 12)]
    if row[0] and row[1] and row[0] != "CHECK":
        v = row[2]
        if isinstance(v, float) and row[3] == "%": v = f"{v:.2%}"
        row[2] = v
        lines.append("| " + " | ".join(str(x or "").replace("|", "/").replace("\n", " ") for x in row) + " |")
    elif row[0] and not row[1]:
        lines.append(f"| **{row[0]}** |" + " |" * 10)
open(R + "sources/facts_table.md", "w").write("\n".join(lines) + "\n")
qp = wb["2_Quarterly_Panel"]
with open(R + "sources/quarterly_panel.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow([qp.cell(4, c).value for c in range(1, 14)])
    for r in range(5, 55):
        w.writerow([qp.cell(r, c).value for c in range(1, 14)])

# ---------------- README
peer_tbl = "\n".join(f"| {co} | {cr(fy)} | {p(gr)} | {p(sh)} |" for co, ttm, sh, gr, fy in N["peer"])
SRC = [
 ("Polycab Integrated Annual Report 2025-26", "https://polycab.com/ar2026/"),
 ("Polycab Q2 FY27 results — Free Press Journal", "https://www.freepressjournal.in/business/polycab-india-q2-net-profit-jumps-43-to-990-crore-revenue-up-53"),
 ("Polycab Q2 FY27 earnings call — Cofacto summary", "https://compoundingai.in/market-news/polycab-q2-fy27-earnings-call"),
 ("Polycab Q2 FY27 transcript — NSE (to verify volume wording)", "https://nsearchives.nseindia.com/corporate/POLYCAB_19102026163912_Intimation_of_Earnings_Call_Transcript.pdf"),
 ("KEI Q1 FY27 earnings-call transcript", "https://www.kei-ind.com/wp-content/uploads/2026/08/Transcript.pdf"),
 ("KEI Q2 FY27 results — Kotak Neo", "https://www.kotakneo.com/news/stocks/kei-industries-share-price-and-q2-fy-27-results/"),
 ("RR Kabel Q1 FY27 earnings-call transcript", "https://www.rrkabel.com/wp-content/uploads/2026/08/Earnings-Call-Transcript-Q1_FY_26_27.pdf"),
 ("RR Kabel Q2 FY27 earnings call — Cofacto summary", "https://compoundingai.in/market-news/rrkabel-q2-fy27-earnings-call"),
 ("RR Kabel FY26 directors' report — IndiaInfoline", "https://www.indiainfoline.com/company/r-r-kabel-ltd/reports/directors-report"),
 ("Havells Q4 FY26 Information Update", "https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-4/Havells_Information_Update_Q4_FY26.pdf"),
 ("Havells Q4 FY26 earnings-call transcript — NSE", "https://nsearchives.nseindia.com/corporate/HAVELLS1_26042026203710_Transcript_Q4_24042026_signed.pdf"),
 ("Havells Q2 FY27 results — Cofacto", "https://compoundingai.in/market-news/havells-q2-fy27-results-analysis"),
 ("Finolex Q1 FY27 results — JM Financial", "https://www.jmfinancialservices.in/market-news-and-insights/1721191"),
 ("Finolex Q2 FY27 results — Multibagg", "https://www.multibagg.ai/market-pulse/articles/finolex-cables-q2-revenue-growth-cmweomzz3004o2npi9ku999ts"),
 ("Aditya Birla Group — Ultravolt", "https://www.adityabirla.com/businesses/sectors/wires-and-cables/"),
 ("Aditya Birla Group — Ultravolt launch press release", "https://www.adityabirla.com/media/press-releases/aditya-birla-group-launches-wires-and-cables-business-ultravolt-marks-the-groups-fourth-new-business-foray-in-three-years/"),
 ("Market size & organised share — RHP via Multibagg", "https://www.multibagg.ai/market-pulse/articles/ipo/organised-segment-share-fy31-projection-rhp-cmue6py5n000zdgqtqil9jelz"),
 ("Industry & company CAGR FY22–26 — Motilal Oswal via Business Today", "https://www.businesstoday.in/amp/markets/stocks/story/polycab-rr-kabel-kei-industries-share-price-targets-as-industry-reaps-infra-benefits-537714-2026-06-18"),
 ("Adani entry (Praneetha Ecocables) — Business Standard", "https://www.business-standard.com/markets/news/after-ultratech-adani-enters-wire-cable-market-polycab-kei-drop-upto-8-125032000206_1.html"),
]
readme = f"""# Market Research and Competitor Analysis of Electrical Wires and Cables

**Can Polycab hold its lead as UltraTech's Ultravolt enters?** · Sales & Business Development portfolio project · Manjunatha P · data checked 29 Nov 2026

## The question
India's wires & cables (W&C) market is {cr(N['mkt26'])} (FY26) and moving to branded players. Polycab leads, its sales are jumping
40–50%, and on 3 Sep 2026 UltraTech (Aditya Birla Group) launched **Ultravolt** with {cr(N['uv_inv'])}. Where is Polycab's lead safe, where is it
exposed, and what should a sales officer in Karnataka do next quarter?

## The answer
- **Growth flipped from volume to price.** Polycab's W&C revenue grew **{p(g,0)}** in Q2 FY27 (Jul–Sep 2026), but volume grew only
  **{vlo:.0%}–{vhi:.0%}** — both from the company's own call transcript. About **{pm:.0f} pp** (range {N['pc_pm_lo']:.0f}–{N['pc_pm_hi']:.0f} pp) — {p(N['pc_pm_share'],0)} of the growth — came from price and mix.
  RR Kabel ({N['rr_pm']:.0f} pp of {p(N['rr_g'])}) and Havells ({N['hv_pm']:.0f} pp of {p(N['hv_g'])}) show the same copper effect in Q2 FY27. A year
  earlier it was the reverse: in Havells Q2 FY25 and RR Kabel Q3 FY26 only about a third of growth was price.
- **Safe:** scale and breadth — {p(N['pc_share_peer'])} of the five listed peers' trailing-12-month W&C revenue, {N['pc_x']:.1f}x KEI, and
  {N['pc_os_lo']:.0%}–{N['pc_os_hi']:.0%} of the organised market.
- **Exposed:** the retail house-wire counter — Polycab's volume engine (wires early double digits vs cables mid single digits) and Ultravolt's
  first target ({inr(N['uv_ret'])}+ retailers, {inr(N['uv_ubs'])}+ UltraTech Building Solutions outlets).
- **Single biggest risk:** reading copper inflation as share gain. If copper falls, reported growth falls with it, leaving retail volume — where
  Ultravolt competes — as the only engine.
- **Ultravolt threat (assumptions):** Polycab revenue at risk in 3 years ≈ {cr(N['risk'][0])} / **{cr(N['risk'][1])}** / {cr(N['risk'][2])} a year
  (Low / Base / High) = {p(N['riskp'][1])} of TTM W&C in the base case. Small in rupees; the real threat is price schemes at the counter.
- **Weighted competitive score (1–5):** Polycab {N['scores']['Polycab']:.2f}, RR Kabel {N['scores']['RR Kabel']:.2f}, Havells {N['scores']['Havells']:.2f},
  KEI {N['scores']['KEI']:.2f}, Finolex {N['scores']['Finolex']:.2f}, Ultravolt {N['scores']['Ultravolt']:.2f}. Ranking {'does not change' if N['ranks_same'] else 'changes'} with equal weights.

**Three actions for a Karnataka sales officer:** (1) track coils sold per dealer, not just rupees; (2) defend counters near cement / UBS outlets
first — weekly visits, stocking norms, channel finance, log Ultravolt prices; (3) enrol every active electrician on Polycab Experts and request a
Utkarsh batch for Mangalore–Udupi.

| Brand | FY26 W&C | H1 FY27 W&C growth | Share of 5 listed peers (TTM, not market share) |
|---|---|---|---|
{peer_tbl}
| Ultravolt | — (launched 3 Sep 2026) | — | — |

## Method
1. **1_Facts** — every input with source URL, page, date, basis and Primary/Secondary flag. Missing = NOT FOUND, never guessed.
2. **2_Quarterly_Panel** — company × quarter, Q1 FY25–Q2 FY27, reported vs derived flagged; YoY by formula.
3. **4_Analysis** — TTM W&C, share among 5 listed peers, price/mix = value growth − volume growth (midpoint of disclosed ranges), market CAGR,
   weighted scores with editable weights, positioning coordinates, Ultravolt Low/Base/High scenarios + driver sensitivity, check rows.
4. **3_Matrix** — 6 brands × 10 dimensions, with a source note for every cell.
5. **5_Survey** — ready sheet for a 10-shop ground check (not done yet; no claim relies on it).

## Files
| Path | What it is |
|---|---|
| `model/Wires_Cables_Competitor_Model.xlsx` | 5-tab model, 369 live formulas, 0 errors, all checks TRUE |
| `outputs/Wires_Cables_Competitor_Brief.pdf` | 2-page brief for a sales head |
| `outputs/Wires_Cables_Report_Simple.pdf` | 4-page plain-English report |
| `outputs/Wires_Cables_Deck.pptx` | 12-slide deck |
| `outputs/Wires_Cables_Explainer_3min.mp4` | 3-minute captioned explainer (What / Why / How / Where) |
| `outputs/Video_Script_and_Storyboard.md` | Word-for-word voice-over, storyboard, recording steps |
| `sources/facts_table.md`, `sources/quarterly_panel.csv` | Exports of the source log and the panel |
| `docs/` | PRD, prompts, steps, data-source log, LinkedIn post, resume bullet, interview prep |
| `scripts/` | Python / Node scripts that rebuild every output from the model |

## How to use the model
Open `4_Analysis`. Yellow cells are editable assumptions (scoring weights, volume ranges, Ultravolt drivers). Change one and the scores, scenarios
and headline outputs update. Blue = hard-coded input, green = link to another tab. The CHECKS block at the bottom should read TRUE.

## Assumptions (all labelled in the model)
- Disclosed volume ranges read as numbers: "mid-to-high single digits" = 5–9%, "high single digit" = 7–9%, "low teens" = 11–13%, "close to double digits" = 8–10%, "flat" = 0%.
- Ultravolt: 1% / 3% / 5% (stretch 10%) of the organised house-wire market in 3 years; 20/30/40% taken from Polycab; organised market growth 10/13/15% a year; house wires = 30% of organised revenue.
- Positioning-map coordinates and four of six scoring dimensions are judgement.
- TTM W&C = FY26 − H1 FY26 + H1 FY27 (same as the last four quarters; keeps Polycab on the presentation basis with reported figures only).

## Limitations
Public data only; no company sales data. Segment definitions differ (Havells "Cables", Finolex "Electrical cables", KEI total W&C sales incl. exports).
Several figures are Secondary (press/aggregator) and should be re-checked in the primary filing — see the Type column in `1_Facts`. Some quarters are
derived (flagged); RR Kabel Q1–Q2 FY25 W&C is NOT FOUND. Polycab's quarterly panel uses the results-filing basis (FY26 ₹25,534 Cr); its annual report and
presentation use ₹25,179 Cr — both labelled, never mixed. All five companies' FY26 quarters reconcile to the annual figure within 1%. Polycab's market share (30–31%)
is of the organised market; the 22–23% figure is of the total market — never compared directly. No shop survey has been done. Not investment advice.

## Full source log
{chr(10).join(f"- [{t}]({u})" for t, u in SRC)}

Every number with its page and flag: `sources/facts_table.md`.
"""
open(R + "README.md", "w").write(readme)

# ---------------- LinkedIn, resume, interview
bullet = (f"Compared 6 wire and cable brands (Polycab, KEI, RR Kabel, Havells, Finolex, Ultravolt) on 10 dimensions using FY26–Q2 FY27 company filings; "
          f"showed that ~{pm:.0f} pp of Polycab's {p(g,0)} Q2 FY27 W&C growth came from price rather than volume, and recommended 3 field actions to defend "
          f"retail share against UltraTech's Ultravolt.")
linkedin = f"""Polycab's wire & cable sales grew {p(g,0)} last quarter. Most of it wasn't more wire.

I built a competitor analysis of India's wires & cables market from company filings — Polycab, KEI, RR Kabel, Havells, Finolex and the new entrant Ultravolt. Three findings:

1️⃣ About {pm:.0f} of those {g*100:.0f} percentage points came from price and mix; volume grew only {vlo:.0%}–{vhi:.0%}. A year earlier, most growth was volume. It's copper now — and RR Kabel and Havells show the same flip.

2️⃣ Polycab's scale is real: {p(N['pc_share_peer'],0)} of the five listed players' W&C sales, {N['pc_x']:.1f}x the next one.

3️⃣ UltraTech's {cr(N['uv_inv'])} Ultravolt costs Polycab little in rupees (~{cr(N['risk'][1])} a year in my base case — an assumption), but it attacks the retail house-wire counter, which is exactly where Polycab's volume growth comes from.

For anyone in wires & cables sales: are dealers in your territory already being offered Ultravolt, and at what price?

Model, brief and deck on GitHub: https://github.com/manjjunatha

#Sales #BusinessDevelopment #WiresAndCables #MarketResearch"""
assert len(linkedin.split()) < 200, len(linkedin.split())

qa = [
("Polycab says 30–31% market share; another source says 22–23%. Which is right?",
 f"Both, because they use different bases. 30–31% is Polycab's share of the organised (branded) market, from its FY26 annual report. 22–23% is its share of the total market including unbranded wire. Since branded players are about {p(N['org26'],0)} of the market, 30.5% × {N['org26']:.3f} ≈ 24%, close to the second figure. My model records the basis of every share figure so the two are never compared directly."),
("Polycab's W&C revenue grew 47% in Q2 FY27. Is demand booming?",
 f"No — most of it is price. In Q2 FY27 W&C revenue grew {p(g,0)}, but on the call management said volume grew only mid-to-high single digits, which I read as {vlo:.0%}–{vhi:.0%}. That leaves about {pm:.0f} pp from price and mix, mainly copper. RR Kabel and Havells show the same gap, while a year earlier most of the industry's growth was volume. Demand is healthy, not booming."),
("Why does Ultravolt worry incumbents more in wires than in power cables?",
 "House wires are a retail, brand-and-electrician business sold through shops, and Ultravolt already has a retail network — 5,000+ UltraTech Building Solutions outlets that serve builders and contractors. Power cables are sold through tenders and project approvals where track record and vendor registration take years. Ultravolt also launched as the No. 2 wire maker by capacity, so its first push will be wires. That is also where Polycab's volume growth is coming from."),
("Who decides the wire brand in a new house, and how does that change your sales plan?",
 "Usually the electrician or contractor recommends the brand and the retailer influences the final pick; the homeowner mainly approves the budget. So my plan targets the people who specify, not just the buyer: electrician enrolment on the loyalty app, training meets, and stock availability at the counters they buy from. I would measure electrician activity and counter stocking, not only dealer billing."),
("KEI's dealer-channel share went from 54% to 59%. What does that tell you?",
 f"KEI, traditionally an institutional and EHV cable company, is pushing into retail — dealer sales were {p(N['kei_d27'])} of sales in Q2 FY27 versus {p(N['kei_d26'])} a year earlier. Retail usually means better margins and faster cash, and JM Financial credits the higher dealer share for KEI's margin expansion. For Polycab it means one more serious competitor on the retail counter, not only Ultravolt."),
("Why did Havells' domestic wires dip in Q4 FY26 while its cables grew?",
 f"Management said overall C&W volume grew about 6% but domestic wires saw slight degrowth because of destocking by channel partners in the first half of Q4, while industrial and power cables grew faster on infrastructure demand. Value growth was {p(N['hvq4_g'],0)}, helped by copper and inventory gains. It shows that reported cable growth can hide weakness in the retail wire business."),
("Your Ultravolt base case is 3% share in 3 years. Why not 10%?",
 f"3% of the organised house-wire market is about {cr(N['uvrev'][1])} of sales a year by year 3 — already a big start for a new brand. 10% would mean about {cr(N['uvrev'][3])} a year in three years, more than double its ₹1,800 Cr capex, a scale that established brands such as Finolex took decades to build. I show 10% as a stretch case anyway: even then Polycab's revenue at risk is about {cr(N['risk'][3])}, or {p(N['riskp'][3])} of its W&C sales. The model also shows capture share is the driver that moves the answer most, so it is the one to track."),
("Your positioning map is your judgement. How would you prove it?",
 "With observed prices and channel data. The 5_Survey tab is ready: ten shops in Mangalore and Udupi, the price of a 90 m coil of 1.5 sq mm FR wire for five brands, which brand electricians ask for, and credit terms. Average price relative to Polycab replaces my price axis; the dealer share of sales from filings anchors the channel axis. Until then the map is labelled an assumption."),
("If copper fell 15% next year, what happens to reported growth and to dealers?",
 "Reported revenue growth would fall sharply, possibly to low single digits or negative, even with steady volume, because prices are passed through with a lag. Dealers holding stock bought at higher prices would face inventory losses and may delay orders — a destocking cycle like Havells' Q4 FY26. A sales officer should expect that, explain it to dealers early, and judge the territory on coils sold rather than rupees."),
("You join as a sales officer in Mangalore tomorrow. What do you do in week 1?",
 "Meet my area manager and get the dealer list with last year's volume and value by dealer. Visit the top dealers and 10–15 retail counters, checking stock of fast-moving wire sizes, credit terms, and whether Ultravolt or anyone else is offering new schemes. Meet a few active electricians and check if they are on the Experts app. Then write a one-page plan: counters to defend, gaps in availability, and electricians to enrol."),
]
follow = ["What would make you change your 'biggest risk'?", "How would you estimate Ultravolt's price without a survey?",
          "Which number in your model are you least confident in, and why?", "How would you sell to a dealer who already stocks four brands?",
          "What KPI would you put on a sales officer's monthly scorecard?"]
prep = "# Interview prep — model answers\n\n" + "\n\n".join(f"**{i+1}. {q}**\n\n{a}" for i, (q, a) in enumerate(qa))
prep += "\n\n## Five follow-up questions to practise out loud\n\n" + "\n".join(f"{i+1}. {q}" for i, q in enumerate(follow))
prep += "\n\nTip: answer each in under a minute, lead with the number, end with what a sales team should do."
open(R + "docs/Interview_Prep.md", "w").write(prep)
open(R + "docs/LinkedIn_Post_and_Resume_Bullet.md", "w").write(
    "# LinkedIn post (under 200 words)\n\n" + linkedin + f"\n\n_Word count: {len(linkedin.split())}. Attach slide 7 (value vs volume) as the image._\n\n"
    "# Resume bullet\n\n" + bullet + "\n\n_Survey clause dropped because the shop survey has not been done. If you do it, append: "
    "'; validated with a [N]-shop survey in Mangalore and Udupi'._\n")

# ---------------- video script
seg = json.load(open("/home/claude/build/video_segments.json"))
t = 0; vs = ["# 3-minute explainer — script, storyboard and recording steps\n",
             "The rendered video (`Wires_Cables_Explainer_3min.mp4`) is silent with the voice-over burned in as captions. To add your voice, record over it using the script below.\n",
             "| Time | Section | On screen | Voice-over (word for word) |", "|---|---|---|---|"]
names = {"slide-01.png": "Slide 1 — title & verdict", "slide-02.png": "Slide 2 — executive summary", "slide-03.png": "Slide 3 — market chart",
         "slide-04.png": "Slide 4 — six players table", "slide-05.png": "Slide 5 — CAGR league", "slide-06.png": "Slide 6 — quarterly W&C",
         "slide-07.png": "Slide 7 — value vs volume", "slide-08.png": "Slide 8 — channel strength", "slide-09.png": "Slide 9 — positioning map",
         "slide-10.png": "Slide 10 — Ultravolt scenarios", "slide-12.png": "Slide 12 — recommendations & sources",
         "flow.png": "Process flow: filings → Facts → Panel → value vs volume → Matrix → map → scenarios",
         "facts.png": "Model screen: 1_Facts (source per number)", "vv.png": "Model screen: 4_Analysis value vs volume"}
for img, sec, tag, cap in seg:
    vs.append(f"| {t//60}:{t%60:02d}–{(t+sec)//60}:{(t+sec)%60:02d} | {tag} | {names[img]} | {cap} |"); t += sec
vs.append(f"\nTotal: {t} seconds (~{sum(len(s[3].split()) for s in seg)} words at a calm pace). Label 'assumption' on screen whenever the map or scenarios are shown — the slides already carry it.\n")
vs.append("""## Record it with your voice (PowerPoint)
1. Open `Wires_Cables_Deck.pptx` → **Slide Show → Record → From Beginning**.
2. Read the voice-over above; move slides at the timestamps (slide 4 holds for two lines; insert screenshots of the model tabs `1_Facts` and `4_Analysis` as two extra slides after slide 5 if you want real Excel screens).
3. **File → Export → Create a Video → Full HD (1080p) → Use recorded timings and narrations**.

## Or in Canva
Upload the slide PNGs (export from PowerPoint: **File → Export → PNG**), set each page's duration to the times above, record the voice-over with **Record yourself**, and download as MP4.
""")
open(R + "outputs/Video_Script_and_Storyboard.md", "w").write("\n".join(vs))
print("text done; LinkedIn words:", len(linkedin.split()))
print(bullet)
