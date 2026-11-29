# Market Research and Competitor Analysis of Electrical Wires and Cables

**Can Polycab hold its lead as UltraTech's Ultravolt enters?** · Sales & Business Development portfolio project · Manjunatha P · data checked 29 Nov 2026

## The question
India's wires & cables (W&C) market is ₹1,12,210 Cr (FY26) and is moving to branded players. Polycab leads, its sales are jumping 40–50%, and on 3 Sep 2026 UltraTech (Aditya Birla Group) launched **Ultravolt** with ₹1,800 Cr. Where is Polycab's lead safe, where is it exposed, and what should a sales officer in Karnataka do next quarter?

## The answer
- **Growth flipped from volume to price.** Polycab's W&C revenue grew **47%** in Q2 FY27 (Jul–Sep 2026), but volume grew only **5–9%**, both from the company's own earnings-call transcript (NSE, pp. 5 and 9). About **40 pp** (range 38–42 pp), or 85% of the growth, came from price and mix. RR Kabel (45 pp of 52.7%) and Havells (39 pp of 47.9%) show the same copper effect. A year earlier it was the reverse: in Havells Q2 FY25 and RR Kabel Q3 FY26 only about a third of growth was price.
- **Safe:** scale and breadth. Polycab has 42.3% of the five listed peers' trailing-12-month W&C revenue, 2.3x KEI (the next largest), and 30–31% of the organised market.
- **Exposed:** the retail house-wire counter. Wires are Polycab's volume engine (early double digits vs mid single digits in cables) and Ultravolt's first target (1 lakh+ retailers, 5,000+ UltraTech Building Solutions outlets).
- **Single biggest risk:** reading copper inflation as share gain. If copper falls, reported growth falls with it, leaving retail volume, where Ultravolt competes, as the only engine.
- **Ultravolt threat (assumptions):** Polycab revenue at risk in 3 years is about ₹71 Cr / **₹348 Cr** / ₹814 Cr a year (Low / Base / High), or 1.2% of TTM W&C in the base case. Small in rupees; the real threat is price schemes at the counter.
- **Weighted competitive score (1–5):** Polycab 4.80, RR Kabel 3.27, Havells 3.11, KEI 3.01, Finolex 2.50, Ultravolt 1.55. The ranking does not change with equal weights.

**Three actions for a Karnataka sales officer:** (1) track coils sold per dealer, not just rupees; (2) defend counters near cement / UBS outlets first: weekly visits, stocking norms, channel finance, log Ultravolt prices; (3) enrol every active electrician on Polycab Experts and request a Utkarsh training batch for Mangalore–Udupi.

| Brand | FY26 W&C (₹ Cr) | H1 FY27 W&C growth | Share of 5 listed peers (TTM, not market share) |
|---|---|---|---|
| Polycab | 25,179 | 43.6% | 42.3% |
| KEI | 11,264 | 32.1% | 18.3% |
| RR Kabel | 8,764 | 54.8% | 15.4% |
| Havells | 8,677 | 37.7% | 14.4% |
| Finolex | 5,490 | 55.7% | 9.7% |
| Ultravolt | — (launched 3 Sep 2026) | — | — |

## Files in this repo
| File | What it is |
|---|---|
| Wires_Cables_Competitor_Model.xlsx | 5-tab Excel model: 1_Facts (every input with source, page, date, Primary/Secondary flag), 2_Quarterly_Panel, 3_Matrix, 4_Analysis, 5_Survey. 369 live formulas, 0 errors, all checks TRUE |
| Wires_Cables_Competitor_Brief.pdf | 2-page brief for a sales head |
| Wires_Cables_Report_Simple.pdf | 4-page plain-English report |
| Wires_Cables_Deck.pptx | 12-slide deck |
| Wires_Cables_Explainer_3min.mp4 | 3-minute captioned explainer (What / Why / How / Where) |
| Video_Script_and_Storyboard.md | Word-for-word voice-over script and storyboard |
| facts_table.md, quarterly_panel.csv | Exports of the source log and the quarterly panel |
| 04_Data_Sources.csv | Original data-source log from the project plan |
| make_*.py, nums.py, make_deck.js | Scripts that rebuild every output from the model |

## Method
1. **Facts:** every input logged with source URL, page, date, basis and a Primary/Secondary flag. Missing = NOT FOUND, never guessed.
2. **Quarterly panel:** 5 companies × 10 quarters (Q1 FY25–Q2 FY27); reported vs derived values flagged; YoY by formula. All five companies' FY26 quarters reconcile to the annual figure within 1%. Only RR Kabel Q1–Q2 FY25 W&C is NOT FOUND.
3. **Analysis:** TTM W&C, share among 5 listed peers, price/mix = value growth − volume growth, market CAGR, weighted scores with editable weights, positioning map, Ultravolt Low/Base/High scenarios with driver sensitivity, and check rows.
4. **Matrix:** 6 brands × 10 dimensions, with a source note for every cell.
5. **Survey:** a ready sheet for a 10-shop ground check in Mangalore and Udupi (not done yet; no claim relies on it).

## How to use the model
Open 4_Analysis. Yellow cells are editable assumptions (scoring weights, volume ranges, Ultravolt drivers); change one and the scores, scenarios and headline outputs update. Blue = hard-coded input, green = link to another tab. The CHECKS block at the bottom should read TRUE.

## Assumptions (all labelled in the model)
- Management wording read as ranges: "mid-to-high single digits" = 5–9%, "high single digit" = 7–9%, "low-to-mid single digits" = 2–5%, "close to double digits" = 8–10%, "flat" = 0%.
- Ultravolt: 1% / 3% / 5% (stretch 10%) of the organised house-wire market in 3 years; 20/30/40% taken from Polycab; organised market growth 10/13/15% a year; house wires = 30% of organised revenue.
- Positioning-map coordinates and four of six scoring dimensions are judgement.

## Limitations
Public data only; no company sales data. Segment definitions differ (Havells "Cables", Finolex "Electrical cables", KEI W&C sales incl. exports). Polycab's quarterly panel uses the results-filing basis (FY26 W&C ₹25,534 Cr); its annual report and presentation use ₹25,179 Cr. Both are labelled and never mixed. Several figures are Secondary (press or aggregator) and should be re-checked in the primary filing; see the Type column in 1_Facts. Polycab's 30–31% share is of the organised market; the 22–23% figure is of the total market, and the two are never compared directly. No shop survey has been done. Not investment advice.

## Key sources
- [Polycab Integrated Annual Report 2025-26](https://polycab.com/ar2026/)
- [Polycab Q2 FY27 earnings-call transcript (NSE)](https://nsearchives.nseindia.com/corporate/POLYCAB_19102026163912_Intimation_of_Earnings_Call_Transcript.pdf)
- [Polycab Q2 FY27 results (Free Press Journal)](https://www.freepressjournal.in/business/polycab-india-q2-net-profit-jumps-43-to-990-crore-revenue-up-53)
- [KEI Q1 FY27 earnings-call transcript](https://www.kei-ind.com/wp-content/uploads/2026/08/Transcript.pdf)
- [KEI Q3 FY25 results (KEI)](https://kei-ind.com/wp-content/uploads/2025/01/financial-quarterly-results-24-25-3qtr.pdf)
- [RR Kabel Q1 FY27 earnings-call transcript](https://www.rrkabel.com/wp-content/uploads/2026/08/Earnings-Call-Transcript-Q1_FY_26_27.pdf)
- [Havells Q4 FY26 Information Update](https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-4/Havells_Information_Update_Q4_FY26.pdf)
- [Havells Q3 FY26 Information Update](https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-3/Havells_Information_Update_Q3_FY26.pdf)
- [Havells Q4 FY26 earnings-call transcript (NSE)](https://nsearchives.nseindia.com/corporate/HAVELLS1_26042026203710_Transcript_Q4_24042026_signed.pdf)
- [Finolex Q3 FY26 integrated filing (NSE)](https://nsearchives.nseindia.com/corporate/ixbrl/INTEGRATED_FILING_INDAS_141590_10022026172906_iXBRL_WEB.html)
- [Aditya Birla Group: Ultravolt](https://www.adityabirla.com/businesses/sectors/wires-and-cables/)
- [Market size and organised share (IPO RHP via Multibagg)](https://www.multibagg.ai/market-pulse/articles/ipo/organised-segment-share-fy31-projection-rhp-cmue6py5n000zdgqtqil9jelz)
- [Industry and company CAGR FY22–26 (Motilal Oswal via Business Today)](https://www.businesstoday.in/amp/markets/stocks/story/polycab-rr-kabel-kei-industries-share-price-targets-as-industry-reaps-infra-benefits-537714-2026-06-18)

Every number with its page and flag is in facts_table.md and tab 1_Facts of the model.
