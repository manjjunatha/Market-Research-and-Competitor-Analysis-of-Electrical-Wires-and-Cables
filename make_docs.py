"""Brief (2 pages) and simple report (4–5 pages) as HTML -> PDF via headless Chrome."""
import subprocess, os
from nums import N, inr
C = "file:///home/claude/build/charts/"
OUT = "/home/claude/build/outputs/"
p = lambda x, d=1: f"{x*100:.{d}f}%"
pp = lambda x: f"{x:.0f} pp"
cr = lambda x: f"₹{inr(x)} Cr"

SOURCES = [
 ("Polycab Integrated Annual Report 2025-26", "https://polycab.com/ar2026/"),
 ("Polycab Q2 FY27 results (Free Press Journal)", "https://www.freepressjournal.in/business/polycab-india-q2-net-profit-jumps-43-to-990-crore-revenue-up-53"),
 ("Polycab Q2 FY27 earnings-call summary (Cofacto)", "https://compoundingai.in/market-news/polycab-q2-fy27-earnings-call"),
 ("KEI Q2 FY27 results (Kotak Neo)", "https://www.kotakneo.com/news/stocks/kei-industries-share-price-and-q2-fy-27-results/"),
 ("KEI Q1 FY27 earnings-call transcript", "https://www.kei-ind.com/wp-content/uploads/2026/08/Transcript.pdf"),
 ("RR Kabel Q1 FY27 earnings-call transcript", "https://www.rrkabel.com/wp-content/uploads/2026/08/Earnings-Call-Transcript-Q1_FY_26_27.pdf"),
 ("RR Kabel Q2 FY27 call summary (Cofacto)", "https://compoundingai.in/market-news/rrkabel-q2-fy27-earnings-call"),
 ("Havells Q4 FY26 Information Update", "https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-4/Havells_Information_Update_Q4_FY26.pdf"),
 ("Havells Q4 FY26 earnings-call transcript (NSE)", "https://nsearchives.nseindia.com/corporate/HAVELLS1_26042026203710_Transcript_Q4_24042026_signed.pdf"),
 ("Havells Q2 FY27 results analysis (Cofacto)", "https://compoundingai.in/market-news/havells-q2-fy27-results-analysis"),
 ("Finolex Q2 FY27 results (Multibagg)", "https://www.multibagg.ai/market-pulse/articles/finolex-cables-q2-revenue-growth-cmweomzz3004o2npi9ku999ts"),
 ("Aditya Birla Group — Ultravolt", "https://www.adityabirla.com/businesses/sectors/wires-and-cables/"),
 ("Market size & organised share (RHP via Multibagg)", "https://www.multibagg.ai/market-pulse/articles/ipo/organised-segment-share-fy31-projection-rhp-cmue6py5n000zdgqtqil9jelz"),
 ("Industry & company CAGR FY22–26 (Motilal Oswal via Business Today)", "https://www.businesstoday.in/amp/markets/stocks/story/polycab-rr-kabel-kei-industries-share-price-targets-as-industry-reaps-infra-benefits-537714-2026-06-18"),
]

CSS = """
@page { size: A4; margin: 14mm 15mm 14mm 15mm; }
body { font-family: Arial, Helvetica, sans-serif; font-size: 10.6pt; color: #1F2328; line-height: 1.38; }
h1 { font-size: 17pt; margin: 0 0 2px 0; color: #2F3B45; }
h2 { font-size: 12.5pt; color: #B5651D; margin: 12px 0 4px 0; border-bottom: 1.5px solid #E3E6E8; padding-bottom: 2px; }
.sub { color: #5B636B; font-size: 9.5pt; margin-bottom: 8px; }
.verdict { border: 2px solid #2F3B45; border-left: 8px solid #B5651D; padding: 8px 12px; background: #FAF6F2; }
.verdict b { color: #2F3B45; }
table { border-collapse: collapse; width: 100%; font-size: 9.3pt; margin: 4px 0; }
th { background: #2F3B45; color: #fff; text-align: left; padding: 4px 5px; }
td { border-bottom: 1px solid #E3E6E8; padding: 3px 5px; vertical-align: top; }
td.n { text-align: right; white-space: nowrap; }
img { width: 100%; }
.two { display: flex; gap: 14px; } .two > div { flex: 1; }
.note { font-size: 8.6pt; color: #5B636B; }
.assume { background: #FFF4C2; padding: 0 3px; }
ol, ul { margin: 3px 0 3px 18px; padding: 0; } li { margin-bottom: 3px; }
.src { font-size: 8.2pt; } .src a { color: #2B6CD4; text-decoration: none; }
.pb { page-break-before: always; } h2 { break-after: avoid; } img, table, .kpi { break-inside: avoid; }
.kpi { display: flex; gap: 8px; margin: 6px 0; } .kpi div { flex: 1; border: 1px solid #E3E6E8; padding: 5px 7px; }
.kpi .v { font-size: 15pt; font-weight: bold; color: #B5651D; } .kpi .l { font-size: 8.6pt; color: #5B636B; }
"""

VERDICT = f"""
<div class="verdict">
<b>Safe:</b> scale and breadth. Polycab holds {p(N['pc_share_peer'])} of the five listed peers' trailing-12-month W&amp;C revenue
({N['pc_x']:.1f}x KEI, the next largest) and {N['pc_os_lo']:.0%}–{N['pc_os_hi']:.0%} of the organised market. Cables, institutional
and export business is not where Ultravolt is attacking.<br>
<b>Exposed:</b> the retail house-wire counter. Wires are where Polycab's volume is still growing (early double digits vs mid single digits
in cables), and Ultravolt is a wires-first entrant with the No. 2 wire capacity at launch and {inr(N['uv_ubs'])}+ UltraTech Building Solutions outlets.<br>
<b>Single biggest risk:</b> mistaking copper-driven growth for share gain. Of Polycab's {p(N['pc_g'],0)} W&amp;C growth in Q2 FY27 (Jul–Sep 2026), about
{pp(N['pc_pm'])} ({pp(N['pc_pm_lo'])}–{pp(N['pc_pm_hi'])}) came from price and mix; real volume grew only {N['pc_vlo']:.0%}–{N['pc_vhi']:.0%}, in management's own words on the call.
If copper falls, the headline shrinks fast and retail volume is the only engine left — exactly where the new rival competes.
</div>"""

ACTIONS = f"""
<ol>
<li><b>Track volume, not rupees.</b> Report coils / km sold per dealer every month next to ₹ sales. Any counter where ₹ is up but coils are
flat is losing share that copper prices are hiding.</li>
<li><b>Defend the counters Ultravolt reaches first.</b> List the retailers in the territory who also sell cement or sit near an UltraTech
Building Solutions outlet. Visit them weekly, agree stocking norms for 1.5 and 2.5 sq mm FR wire, offer Polycab's day-one channel-finance
facility to new counters, and log any Ultravolt price or scheme seen.</li>
<li><b>Lock in the electrician.</b> The electrician usually decides the brand in a new house. Enrol every active electrician on the Polycab
Experts app ({inr(N['pc_experts'])}+ members nationally) and ask for a Utkarsh training batch ({inr(N['pc_utkarsh'])}+ trained in FY26) for
Mangalore and Udupi, prioritising contractor-electricians who buy through cement dealers.</li>
</ol>"""

LIMITS = """Public data only; no company sales data. Segment definitions differ (Havells reports 'Cables', Finolex 'Electrical cables',
KEI mostly one cables business). Volume growth is often disclosed only as a range — midpoints are assumptions. Several numbers are from
press or aggregator summaries (Secondary in the model) and should be re-checked in the primary filing before quoting. Some quarters are
derived or NOT FOUND. Positioning and Ultravolt scenarios are judgement. No shop survey was done, so no claim here rests on one.
Not investment advice."""

def src_html():
    return "<div class='src'>" + " · ".join(f"<a href='{u}'>{t}</a>" for t, u in SOURCES) + "</div>"

peer_rows = "".join(
    f"<tr><td>{co}</td><td class='n'>{cr(N['fy26'][co])}</td><td class='n'>{cr(fy)}</td><td class='n'>{p(g)}</td><td class='n'>{p(sh)}</td><td>{x}</td></tr>"
    for (co, ttm, sh, g, fy), x in zip(N["peer"], [
        f"{inr(N['pc_dealers'])}+ dealers, {inr(N['pc_outlets'])}+ outlets",
        f"Dealer share of sales {p(N['kei_d27'])} (was {p(N['kei_d26'])})",
        "Largest electrician programme (5.8 lakh+, secondary)",
        "Premium brand; Q1 FY27 C&amp;W volume flat",
        "House-wire brand; building-wire volume low single digit"]))
peer_rows += f"<tr><td>Ultravolt</td><td class='n'>—</td><td class='n'>—</td><td class='n'>—</td><td class='n'>—</td><td>Launched 3 Sep 2026; {cr(N['uv_inv'])}; target {inr(N['uv_ret'])}+ retailers</td></tr>"

brief = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>Competitor Brief</title><style>{CSS}</style></head><body>
<h1>Can Polycab hold its lead as UltraTech's Ultravolt enters?</h1>
<div class="sub">Competitor brief for a Polycab regional sales head · Manjunatha P · data checked 29 Nov 2026 · all numbers from Wires_Cables_Competitor_Model.xlsx</div>
{VERDICT}
<h2>1. Market snapshot</h2>
<div class="two"><div>
<ul>
<li>India's W&amp;C market: <b>{cr(N['mkt26'])}</b> in FY26, projected <b>{cr(N['mkt31'])}</b> by FY31 ({p(N['mkt_cagr'])} a year).</li>
<li>Branded (organised) share: {p(N['org19'])} in FY19 → {p(N['org26'])} in FY26 → {p(N['org31'])} projected for FY31.</li>
<li>Industry revenue grew {p(N['ind_cagr'])} a year FY22–26; Polycab 24%, KEI and RR Kabel 21%, Havells 17%.</li>
<li>FY26: Polycab volume +{N['pc_vol26']:.0%} vs industry +{N['ind_vol26']:.0%}. Q2 FY27: Polycab volume only {N['pc_vlo']:.0%}–{N['pc_vhi']:.0%}.</li>
</ul></div><div><img src="{C}c1_market.png"></div></div>
<h2>2. The six brands</h2>
<table><tr><th>Brand</th><th>FY26 revenue</th><th>FY26 W&amp;C</th><th>H1 FY27 W&amp;C growth</th><th>Share of 5 listed peers*</th><th>Channel note</th></tr>{peer_rows}</table>
<div class="note">*Share of trailing-12-month W&amp;C revenue among the five listed companies — not market share. W&amp;C = each company's own segment.
KEI FY26 W&amp;C derived (revenue × 95.88% segment share).</div>
<div class="pb"></div>
<h2>3. Growth is mostly price</h2>
<div class="two"><div style="flex:1.35"><img src="{C}c2_value_volume.png"></div><div>
<p>Price/mix effect = value growth − volume growth. For Polycab, <b>{p(N['pc_pm_share'],0)}</b> of Q2 FY27 growth is price and mix; RR Kabel
({pp(N['rr_pm'])} of {p(N['rr_g'])}) and Havells ({pp(N['hv_pm'])} of {p(N['hv_g'])}) look the same. Before copper spiked it was the reverse: in Havells Q2 FY25
and RR Kabel Q3 FY26 only about a third of growth was price. KEI does not disclose volume.</p>
<p class="note">Volume ranges such as "mid-to-high single digits" are read as 5–9% (assumption).</p></div></div>
<h2>4. Ultravolt threat <span class="assume">(assumptions)</span></h2>
<div class="two"><div><table>
<tr><th>Scenario (3 years)</th><th>Low</th><th>Base</th><th>High</th></tr>
<tr><td>Ultravolt share of organised house-wire market</td><td class='n'>1%</td><td class='n'>3%</td><td class='n'>5%</td></tr>
<tr><td>Share of its sales taken from Polycab</td><td class='n'>20%</td><td class='n'>30%</td><td class='n'>40%</td></tr>
<tr><td>Organised market growth a year</td><td class='n'>10%</td><td class='n'>13%</td><td class='n'>15%</td></tr>
<tr><td><b>Polycab revenue at risk a year</b></td><td class='n'><b>{cr(N['risk'][0])}</b></td><td class='n'><b>{cr(N['risk'][1])}</b></td><td class='n'><b>{cr(N['risk'][2])}</b></td></tr>
<tr><td>…as % of Polycab TTM W&amp;C</td><td class='n'>{p(N['riskp'][0])}</td><td class='n'>{p(N['riskp'][1])}</td><td class='n'>{p(N['riskp'][2])}</td></tr>
</table></div><div>
<p>Even a 10% stretch share puts only {cr(N['risk'][3])} ({p(N['riskp'][3])}) at risk. The danger is not the rupees; it is price pressure on the
retail counter and the loss of electrician habit. Capture share moves the result most ({cr(N['sens'][0][1])} swing), ahead of how much comes from Polycab.</p></div></div>
<h2>5. Three actions for a Karnataka sales officer next quarter</h2>
{ACTIONS}
<h2>6. Limitations and sources</h2>
<p class="note">{LIMITS}</p>
{src_html()}
</body></html>"""

# ---------------- simple report
report = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><title>Simple Report</title><style>{CSS}
body {{ font-size: 11.2pt; line-height: 1.5; }} h2 {{ margin-top: 16px; }}</style></head><body>
<h1>Wires and cables in India: is Polycab's lead safe?</h1>
<div class="sub">A plain-English report · Manjunatha P · data checked 29 Nov 2026</div>

<h2>1. The question</h2>
<p>Polycab is India's biggest maker of electrical wires and cables. Its sales jumped by more than 40% this year. In September 2026, UltraTech
(part of the Aditya Birla Group) launched a new wire brand, Ultravolt, with {cr(N['uv_inv'])} of investment. I wanted to answer one question a
sales manager would ask: <b>is Polycab really selling much more wire, and where could the new rival hurt it?</b></p>

<h2>2. The market in five numbers</h2>
<div class="kpi">
<div><div class="v">{cr(N['mkt26'])}</div><div class="l">Market size, FY26 (Apr 2025–Mar 2026)</div></div>
<div><div class="v">{cr(N['mkt31'])}</div><div class="l">Projected size, FY31</div></div>
<div><div class="v">{p(N['org26'])}</div><div class="l">Share sold by branded companies, FY26</div></div>
</div><div class="kpi">
<div><div class="v">{p(N['org31'])}</div><div class="l">Branded share projected for FY31</div></div>
<div><div class="v">{N['pc_os_lo']:.0%}–{N['pc_os_hi']:.0%}</div><div class="l">Polycab's share of the branded market, FY26</div></div>
<div><div class="v">{p(N['ind_cagr'])}</div><div class="l">Industry growth a year, FY22–26</div></div>
</div>
<p><b>Terms used:</b> <i>W&amp;C</i> = wires and cables. <i>Organised market</i> = products sold by branded, registered companies; the rest is
unbranded local wire. <i>Volume growth</i> = how much more wire was sold, in length or weight, ignoring price. <i>Dealer</i> = a business that
buys from the company and sells to shops or contractors.</p>
<img src="{C}c1_market.png" style="width:78%">

<h2>3. The six brands, one line each</h2>
<ul>
<li><b>Polycab</b> — the leader: {cr(N['fy26']['Polycab'])} revenue in FY26, from heavy power cables to house wires; {inr(N['pc_dealers'])}+ dealers and {inr(N['pc_outlets'])}+ shops.</li>
<li><b>KEI</b> — strong in high-voltage cables for power projects, now selling more through dealers ({p(N['kei_d27'])} of sales).</li>
<li><b>RR Kabel</b> — house-wire focused, India's largest wire exporter, with the biggest electrician loyalty programme.</li>
<li><b>Havells</b> — a premium consumer-electricals brand; cables are now its largest business.</li>
<li><b>Finolex</b> — a well-known house-wire name, also big in communication cables.</li>
<li><b>Ultravolt</b> — the new entrant (3 Sep 2026), aiming at {inr(N['uv_ret'])}+ shops and {inr(N['uv_ubs'])}+ UltraTech cement-and-building outlets.</li>
</ul>
<img src="{C}c7_peershare.png" style="width:78%">
<p class="note">This is each company's share of the five listed companies' wire-and-cable sales over the last 12 months — not its share of the whole market.</p>

<h2>4. Is the growth real?</h2>
<p>Mostly not in volume. Polycab's W&amp;C sales grew <b>{p(N['pc_g'],0)}</b> in July–September 2026 compared with a year earlier (and
{p(N['peer'][0][3])} for April–September: {cr(N['pc_h1_27'])} vs {cr(N['pc_h1_26'])}). But on its results call the company said it sold only about
{N['pc_vlo']:.0%}–{N['pc_vhi']:.0%} more wire. The rest — about <b>{pp(N['pc_pm'])}</b> — came from higher prices, mainly because copper got more
expensive, and from selling a richer mix. The same is true for RR Kabel and Havells. A year earlier it was the other way round: most growth
was extra wire sold.</p>
<img src="{C}c2_value_volume.png" style="width:88%">
<p>Why it matters: if copper prices fall, reported sales growth will drop sharply even if nothing changes in the market. A sales team should
judge itself on coils sold, not only on rupees.</p>

<h2>5. The new rival</h2>
<p>Ultravolt starts with a large factory in Gujarat (the second-largest wire capacity in India at launch, per the company) and a ready shop
network through UltraTech's building-material outlets, which already serve builders and contractors. It wants to be in the top two within five
years. I modelled what it could take from Polycab in three years. These are my <span class="assume">assumptions</span>, not facts:</p>
<img src="{C}c6_ultravolt.png" style="width:78%">
<p>In the middle case, Polycab would lose about <b>{cr(N['risk'][1])}</b> a year — about {p(N['riskp'][1])} of its W&amp;C sales. That is small.
The real risk is at the shop counter: a cash-rich rival can cut prices or offer schemes to shopkeepers and electricians, which squeezes margins for
everyone.</p>

<h2>6. What I would do as a sales officer in Karnataka</h2>
{ACTIONS}

<h2>7. What I could not know</h2>
<p>{LIMITS} I could not find Ultravolt's prices, so I did not guess them. A visit to 10 electrical shops in Mangalore and Udupi is the planned next
step, and the model has a ready sheet for it.</p>

<h2>8. Sources</h2>
<ul class="src">{''.join(f"<li><a href='{u}'>{t}</a></li>" for t, u in SOURCES)}</ul>
<p class="note">Full source log with every number, page and Primary/Secondary flag: tab 1_Facts of Wires_Cables_Competitor_Model.xlsx.</p>
</body></html>"""

for name, html in (("Wires_Cables_Competitor_Brief", brief), ("Wires_Cables_Report_Simple", report)):
    hp = f"/home/claude/build/{name}.html"
    open(hp, "w").write(html)
    subprocess.run(["google-chrome", "--headless=new", "--no-sandbox", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={OUT}{name}.pdf", "file://" + hp], check=True, capture_output=True)
    print(name, "done")
