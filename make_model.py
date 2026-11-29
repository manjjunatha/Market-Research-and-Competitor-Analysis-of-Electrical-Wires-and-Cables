"""Build Wires_Cables_Competitor_Model.xlsx (5 tabs, live formulas)."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

OUT = "/home/claude/build/model/Wires_Cables_Competitor_Model.xlsx"
F = "Arial"
BLUE = Font(name=F, color="0000FF", size=10)
BLK = Font(name=F, color="000000", size=10)
GRN = Font(name=F, color="008000", size=10)
BOLD = Font(name=F, bold=True, size=10)
HDR = Font(name=F, bold=True, color="FFFFFF", size=10)
TITLE = Font(name=F, bold=True, size=14)
SUB = Font(name=F, italic=True, size=9, color="555555")
HFILL = PatternFill("solid", fgColor="2F3B45")      # charcoal
SFILL = PatternFill("solid", fgColor="B87333")      # copper
YEL = PatternFill("solid", fgColor="FFFF00")
GREY = PatternFill("solid", fgColor="D9D9D9")
LIGHT = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
PCT = '0.0%;(0.0%);"-"'
PP = '0.0" pp";(0.0" pp");"-"'
CR = '#,##0;(#,##0);"-"'
CR1 = '#,##0.0;(#,##0.0);"-"'

wb = Workbook()

def hdr(ws, row, cols, fill=HFILL):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = HDR; cell.fill = fill; cell.alignment = WRAP; cell.border = BOX

def widths(ws, ws_w):
    for i, w in enumerate(ws_w, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

# ---------------------------------------------------------------- 1_Facts
fx = wb.active; fx.title = "1_Facts"
fx["A1"] = "1_Facts — every input, with source, basis, date and Primary/Secondary flag"; fx["A1"].font = TITLE
fx["A2"] = ("Blue = hard-coded input. Primary = company filing / annual report / exchange document. Secondary = press or "
            "aggregator: re-check in the primary document before quoting. NOT FOUND = searched, not located; never guessed. "
            "Data checked 29 Nov 2026. ₹ Cr = ₹ crore.")
fx["A2"].font = SUB; fx.merge_cells("A2:K2"); fx["A2"].alignment = WRAP; fx.row_dimensions[2].height = 30
cols = ["ID", "Input", "Value", "Unit", "Basis", "Source", "URL", "Page / section", "As-of", "Type", "Note"]
hdr(fx, 4, cols)

U = {
 "pc_q2": "https://www.freepressjournal.in/business/polycab-india-q2-net-profit-jumps-43-to-990-crore-revenue-up-53",
 "pc_call": "https://compoundingai.in/market-news/polycab-q2-fy27-earnings-call",
 "pc_q4r": "https://www.exchange4media.com/advertising-news/polycab-indias-ad-spends-up-81-yoy-154444.html",
 "pc_q3": "https://scanx.trade/stock-market-news/earnings/polycab-india-q3fy26-results-revenue-surges-46-to-76-361-crores-net-profit-up-36/30104173",
 "pc_q2fy26": "https://alphastreet.com/india/polycab-q2-fy26-earnings-results",
 "pc_q2fy26r": "https://upstox.com/news/market-news/earnings/polycab-india-q2-result-net-profit-soars-56-yo-y-to-693-crore-revenue-rises-18/article-183287",
 "pc_q1fy25": "https://www.business-standard.com/companies/results/polycab-india-q1-results-net-profit-falls-marginally-to-rs-401-62-cr-124071800679_1.html",
 "pc_q1vol": "https://www.sovrenn.com/concall-summary/polycab-india",
 "pc_fy25q": "https://scanx.trade/stock-market-news/earnings/polycab-india-q3fy26-results-revenue-surges-46-to-76-361-crores-net-profit-up-36/30104173",
 "kei_fy25q3": "https://kei-ind.com/wp-content/uploads/2025/01/financial-quarterly-results-24-25-3qtr.pdf",
 "kei_q4": "https://www.geojit.com/equity-detail/kei-industries-ltd/517569/4679",
 "kei_q4fy25": "https://quartr.com/events/kei-industries-limited-517569-q4-24-25_FYCXdukI",
 "kei_q3r": "https://www.bajajbroking.in/blog/kei-industries-q3-results-fy-25-26",
 "rr_q3fy25": "https://www.alphaspread.com/security/nse/rrkabel/investor-relations/earnings-call/q3-2025",
 "rr_q3fy25r": "https://cablecommunity.com/?p=18940",
 "rr_q3fy26": "https://www.whalesbook.com/news/English/industrial-goodsservices/R-R-Kabel-Surges-with-Record-Q3-Results-Wires-and-Cables-Drive-Stellar-Growth/6987717bb81b2b81dcfcc9f0",
 "hv_q2fy25": "https://www.business-standard.com/companies/results/havells-q2-results-net-profit-rises-7-5-to-rs-268-cr-on-high-demand-124101700873_1.html",
 "hv_q2fy25v": "https://quartr.com/events/havells-india-limited-havells-q2-24-25_F6cI6jUw",
 "hv_q3fy26": "https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-3/Havells_Information_Update_Q3_FY26.pdf",
 "fn_q3": "https://nsearchives.nseindia.com/corporate/ixbrl/INTEGRATED_FILING_INDAS_141590_10022026172906_iXBRL_WEB.html",
 "fn_q3v": "https://www.investywise.com/?p=51898",
 "fn_q4": "https://trendlyne.com/posts/5667921/q4fy26-fy26-result-announced-for-finolex-cables-ltd",
 "fn_q3fy25": "https://scanx.trade/stock-market-news/earnings/finolex-cables-q3-fy26-revenue-jumps-35-to-1-599-crores-net-profit-up-10/32281290",
 "pc_nse": "https://nsearchives.nseindia.com/corporate/POLYCAB_19102026163912_Intimation_of_Earnings_Call_Transcript.pdf",
 "pc_ar": "https://polycab.com/ar2026/",
 "pc_ar_cw": "https://polycab.com/ar2026/cables-and-wires",
 "pc_ar_cust": "https://polycab.com/ar2026/customers",
 "pc_ar_vc": "https://polycab.com/ar2026/value-chain-partners",
 "pc_board": "https://polycab.com/external/annual-reports/ar2026/pdf/Boards-Report.pdf",
 "pc_ar25": "https://polycab.com/ar2025/",
 "pc_fy26": "https://www.constructionworld.in/policy-updates-and-economic-news/polycab-reports-record-fy26-revenue-and-profit-growth/91255",
 "pc_q4": "https://quartr.com/events/polycab-india-limited-polycab-q4-25-26_3gxIg1zd",
 "pc_bt": "https://www.businesstoday.in/markets/stocks/story/polycab-clocks-its-sharpest-single-year-market-share-gain-what-powered-the-performance-537426-2026-06-17",
 "pc_q1": "https://trendlyne.com/posts/5733015/q1fy27-quarterly-result-announced-for-polycab-india-ltd",
 "pc_q1b": "https://www.sahi.com/news/polycab-india-q1-fy27-net-profit-jumps-33-yoy-to-796-65-cr-as-revenue-surges-39-3551-PE1_COR",
 "pc_q2rev": "https://compoundingai.in/market-news/polycab-q2-fy27-results-analysis",
 "tnd": "https://www.tndindia.com/?p=39052",
 "bsnote": "https://bsmedia.business-standard.com/_media/bs/data/market-reports/equity-brokertips/2026-05/17781275410.90724300.pdf",
 "mkt": "https://www.multibagg.ai/market-pulse/articles/ipo/organised-segment-share-fy31-projection-rhp-cmue6py5n000zdgqtqil9jelz",
 "mo": "https://www.businesstoday.in/amp/markets/stocks/story/polycab-rr-kabel-kei-industries-share-price-targets-as-industry-reaps-infra-benefits-537714-2026-06-18",
 "hw_share": "https://www.kotakneo.com/investing-guide/articles/india-wires-cables-market-opportunity/",
 "kei_fy26": "https://www.whalesbook.com/corporate-news/English/industrial-goodsservices/KEI-Industries-FY26-Revenue-Surges-21percent-to-indian-rupee11748-Cr-Profit-Jumps-31percent/69f8907d9d1c90664822c86d",
 "kei_seg": "https://www.fundsindia.com/blog/equities/alpha-kei-industries-ltd-equity-research-desk-3/35373",
 "kei_q2": "https://www.kotakneo.com/news/stocks/kei-industries-share-price-and-q2-fy-27-results/",
 "kei_q2b": "https://www.sovrenn.com/concall-summary/kei-industries",
 "kei_q1": "https://www.inkl.com/news/kei-industries-shares-surge-7-after-q1fy27-profit-jumps-40-revenue-rises-23",
 "kei_q1call": "https://www.kei-ind.com/wp-content/uploads/2026/08/Transcript.pdf",
 "kei_q1fy26": "https://www.multibagg.ai/market-pulse/articles/kei-q1-fy27-97071",
 "kei_q2fy26": "https://www.investywise.com/?p=12546",
 "kei_q2fy26r": "https://filingreader.com/news-wire/mumbai/2025-10-15/kei-industries-reports-strong-h1-fy26-financials-advances-project",
 "kei_q3": "https://alphastreet.com/india/kei-industries-q3-fy26-earnings-results",
 "kei_q1fy26r": "https://quartr.com/events/kei-industries-limited-517569-q1-25-26_FYCXd7kS",
 "rr_fy26": "https://scanx.trade/stock-market-news/companies/rr-kabel-limited-reports-strong-fy26-financial-results-with-57-profit-growth-and-final-dividend-of-5-5-per-share/39092906",
 "rr_dr": "https://www.indiainfoline.com/company/r-r-kabel-ltd/reports/directors-report",
 "rr_q4": "https://www.multibagg.ai/market-pulse/articles/rr-kabel-q4-fy26-results-cmoncw815ab4wp50jaw60qax2",
 "rr_q1": "https://www.rrkabel.com/wp-content/uploads/2026/08/Earnings-Call-Transcript-Q1_FY_26_27.pdf",
 "rr_q1b": "https://www.multibagg.ai/market-pulse/articles/rr-kabel-q1fy27-results-margins-cmsk86rt200dj0zn3f7u0i88q",
 "rr_q1r": "https://www.sahi.com/news/rr-kabel-sets-10-5-ebitda-margin-target-for-fy28-anticipating-16-18-volume-growth-3762-PE1_COR",
 "rr_q2": "https://compoundingai.in/market-news/rrkabel-q2-fy27-results-analysis",
 "rr_q2call": "https://compoundingai.in/market-news/rrkabel-q2-fy27-earnings-call",
 "rr_outlook": "https://www.multibagg.ai/market-pulse/articles/r-r-kabel-trims-outlook-concall-cmw3ewcwx00aa2mphvd030yk9",
 "rr_q2fy26": "https://www.arthneeti.com/insights/r-r-kabel-ltd-q2-fy27-earnings",
 "rr_q3": "https://www.sovrenn.com/financial-results/r-r-kabel",
 "rr_q3r": "https://www.easternfin.com/assets/pdf/equity-research/RR_Kabel_Ltd.pdf",
 "rr_q2vol": "https://www.plindia.com/?p=20204",
 "rr_loy": "https://www.easternfin.com/assets/pdf/equity-research/RR_Kabel_Ltd.pdf",
 "rr_conn": "https://www.rrkabel.com/rr-connect/",
 "hv_q4": "https://havells.com/media/wysiwyg/PDF/Financial/Quarterly-Results/2025-2026/Quarter-4/Havells_Information_Update_Q4_FY26.pdf",
 "hv_q4b": "https://www.jmfinancialservices.in/blogs-and-articles/havells-india-q4-fy26-results",
 "hv_q4call": "https://nsearchives.nseindia.com/corporate/HAVELLS1_26042026203710_Transcript_Q4_24042026_signed.pdf",
 "hv_q1": "https://www.jmfinancialservices.in/market-news-and-insights/1711018",
 "hv_q1r": "https://www.freepressjournal.in/amp/business/havells-india-q1-profit-declines-17-to-298-crore-revenue-up-19",
 "hv_q1call": "https://www.investywise.com/?p=97430",
 "hv_q1fy26": "https://www.business-standard.com/amp/markets/news/havells-india-gains-despite-q1-profit-drop-is-long-term-bet-worth-it-125072200222_1.html",
 "hv_q1fy26v": "https://quartr.com/events/havells-india-limited-havells-q1-25-26_F6cI6jBw",
 "hv_q2": "https://compoundingai.in/market-news/havells-q2-fy27-results-analysis",
 "hv_q2r": "https://www.investywise.com/?p=121876",
 "hv_q2call": "https://www.sovrenn.com/financial-results/havells-india",
 "hv_price": "https://compoundingai.in/market-news/havells-q2-fy27-earnings-call",
 "hv_q3": "https://www.freepressjournal.in/business/havells-india-profit-surges-41-to-734-crore-in-q4-fy26-revenue-rises-to-6688-crore",
 "hv_dealers": "https://havells.com/havells-international-overview",
 "fn_fy26": "https://www.valueresearchonline.com/stories/229875/finolex-cables-vs-rr-kabel-comparison/",
 "fn_fy26r": "https://trendlyne.com/posts/5667921/whatsapp:/send",
 "fn_q1": "https://www.jmfinancialservices.in/market-news-and-insights/1721191",
 "fn_q1r": "https://insights.dsij.in/dsijarticledetail/30-returns-in-3-days-low-debt-multibagger-cables-stock-jumps-11-after-q1-fy27-pat-surges-53-yoy-to-rs-249-crore-check-details-58939",
 "fn_q1v": "https://www.kotakneo.com/news/stocks/finolex-q1-fy27-results-profit-rises-53-percent/",
 "fn_q2": "https://www.multibagg.ai/market-pulse/articles/finolex-cables-q2-revenue-growth-cmweomzz3004o2npi9ku999ts",
 "fn_q2call": "https://compoundingai.in/market-news/fincables-q2-fy27-earnings-call",
 "fn_q2fy26": "https://cablecommunity.com/?p=23827",
 "fn_q2fy26v": "https://quartr.com/events/finolex-cables-ltd-fincables-q2-25-26_FVCzZ4xt",
 "fn_net": "https://finolex.com/Team/AboutUs",
 "uv": "https://www.adityabirla.com/businesses/sectors/wires-and-cables/",
 "uv_pr": "https://www.adityabirla.com/media/press-releases/aditya-birla-group-launches-wires-and-cables-business-ultravolt-marks-the-groups-fourth-new-business-foray-in-three-years/",
 "uv_fpj": "https://www.freepressjournal.in/business/aditya-birla-group-launches-ultravolt-makes-1800-crore-wires-cables-push",
 "uv_mkt": "https://www.adityabirla.com/media/stories/wiring-indias-growth-with-ultravolt-aditya-birla-group-enters-a-new-building-opportunity",
 "adani": "https://www.business-standard.com/markets/news/after-ultratech-adani-enters-wire-cable-market-polycab-kei-drop-upto-8-125032000206_1.html",
}

# (id, input, value, unit, basis, source, urlkey, page, date, type, note)
FACTS = [
 ("SECTION", "Market"),
 ("M1", "India W&C market size FY26", 112210, "₹ Cr", "Total market (organised + unorganised), value", "Industry report in an IPO RHP, via Multibagg", "mkt", "Industry overview", "2026", "Secondary", "Verify in the RHP industry section. Aditya Birla Group cites a different base (₹1,24,085 Cr) — different report; not mixed."),
 ("M2", "India W&C market size FY31P", 210380, "₹ Cr", "Total market, value, projection", "Same", "mkt", "", "2026", "Secondary", "Projection, not a fact."),
 ("M3", "Organised share FY19", 0.672, "%", "Share of total market value", "Same", "mkt", "", "2026", "Secondary", ""),
 ("M4", "Organised share FY26", 0.795, "%", "Share of total market value", "Same", "mkt", "", "2026", "Secondary", "Polycab AR 2025-26 quotes 76.0% for FY25 from a different industry source."),
 ("M5", "Organised share FY31P", 0.875, "%", "Share of total market value, projection", "Same", "mkt", "", "2026", "Secondary", ""),
 ("M6", "Industry revenue CAGR FY22–26", 0.125, "%", "Domestic C&W industry, value", "Motilal Oswal via Business Today", "mo", "", "2026-06-18", "Secondary", ""),
 ("M7", "Housing wires share of organised revenue", 0.30, "%", "Organised market revenue, FY24", "Kotak Neo explainer", "hw_share", "", "2026", "Secondary", "Used only as the base for Ultravolt scenarios (house-wire market)."),
 ("SECTION", "Polycab"),
 ("P1", "Polycab FY26 revenue", 28884, "₹ Cr", "Consolidated", "Polycab FY26 results (Construction World)", "pc_fy26", "", "2026-03-31", "Secondary", "₹288.838 bn."),
 ("P2", "Polycab FY26 PAT", 2708, "₹ Cr", "Consolidated", "Polycab Q4 FY26 summary (Quartr)", "pc_q4", "", "2026-03-31", "Secondary", "₹27,084 Mn."),
 ("P3", "Polycab FY26 W&C revenue", 25179, "₹ Cr", "W&C segment", "Polycab Annual Report 2025-26, Board's Report", "pc_board", "p.209–210", "2026-03-31", "Primary", "AR states ₹252 bn (+33%), 87% of sales; ₹25,179 Cr is the presentation figure."),
 ("P4", "Polycab organised W&C market share FY26 (low)", 0.30, "%", "Share of ORGANISED market, value", "Polycab AR 2025-26, C&W section", "pc_ar_cw", "C&W page", "2026-03-31", "Primary", "Stated as 30–31%."),
 ("P5", "Polycab organised W&C market share FY26 (high)", 0.31, "%", "Share of ORGANISED market, value", "Same", "pc_ar_cw", "C&W page", "2026-03-31", "Primary", ""),
 ("P6", "Polycab organised share FY25 (low)", 0.26, "%", "Share of ORGANISED market", "Business Today", "pc_bt", "", "2026-06-17", "Secondary", "Stated as 26–27%."),
 ("P7", "Polycab organised share FY25 (high)", 0.27, "%", "Share of ORGANISED market", "Business Today", "pc_bt", "", "2026-06-17", "Secondary", ""),
 ("P8", "Polycab FY26 domestic volume growth", 0.18, "%", "Volume", "Business Today", "pc_bt", "", "2026-06-17", "Secondary", ""),
 ("P9", "Industry FY26 volume growth", 0.11, "%", "Volume", "Business Today", "pc_bt", "", "2026-06-17", "Secondary", ""),
 ("P10", "Polycab share of TOTAL market (low)", 0.22, "%", "Share of TOTAL market incl. unorganised", "T&D India", "tnd", "", "2026-05-06", "Secondary", "Different base from P4 — never compare directly."),
 ("P11", "Polycab share of TOTAL market (high)", 0.23, "%", "Share of TOTAL market incl. unorganised", "T&D India", "tnd", "", "2026-05-06", "Secondary", ""),
 ("P12", "Polycab cumulative C&W price hikes, Q4 FY26", 0.185, "%", "Price", "Broker note (Business Standard)", "bsnote", "", "2026-05-07", "Secondary", "Stated ~18–19%; midpoint shown."),
 ("P13", "Polycab dealers & distributors FY26", 3900, "count", "Authorised dealers & distributors (all products)", "Polycab AR 2025-26", "pc_ar", "Home / BRSR", "2026-03-31", "Primary", "3,900+."),
 ("P14", "Polycab retail outlets FY26", 190000, "count", "Retail touchpoints", "Polycab AR 2025-26", "pc_ar", "Home / BRSR", "2026-03-31", "Primary", "1,90,000+."),
 ("P15", "Polycab dealers & distributors FY25", 4300, "count", "Same label", "Polycab AR 2024-25", "pc_ar25", "Home", "2025-03-31", "Primary", "4,300+. Fall vs FY26 may be a definition change — check before quoting."),
 ("P16", "Polycab retail outlets FY25", 200000, "count", "Same label", "Polycab AR 2024-25", "pc_ar25", "Home", "2025-03-31", "Primary", "2,00,000."),
 ("P17", "Polycab Experts app members", 250000, "count", "Electricians + retailers", "Polycab AR 2025-26, Value Chain Partners", "pc_ar_vc", "Value chain", "2026-03-31", "Primary", "2.5 lakh+."),
 ("P18", "Polycab Utkarsh electricians trained", 16000, "count", "Electricians", "Polycab AR 2025-26, Customers", "pc_ar_cust", "Customers", "2026-03-31", "Primary", "16,000+; 8 states, 20 cities."),
 ("P19", "Polycab H1 FY27 W&C revenue", 15455.7, "₹ Cr", "W&C segment", "Polycab Q2 FY27 results (Free Press Journal)", "pc_q2", "", "2026-09-30", "Secondary", "Verify in results PDF."),
 ("P20", "Polycab H1 FY26 W&C revenue", 10764.1, "₹ Cr", "W&C segment", "Same", "pc_q2", "", "2025-09-30", "Secondary", ""),
 ("P21", "Polycab Q2 FY27 W&C volume growth (low)", 0.05, "%", "Volume", "Polycab Q2 FY27 earnings-call transcript (NSE)", "pc_nse", "p.5, p.9", "2026-10-15", "Primary", "Management: 'volume growth of mid-to high single-digit range on top of a strong base'; wires early double digits, cables mid single digits (p.9). ASSUMPTION: read as 5–9%. Said of Q2 FY27; no H1 split given (p.16)."),
 ("P22", "Polycab Q2 FY27 W&C volume growth (high)", 0.09, "%", "Volume", "Same", "pc_nse", "p.5, p.9", "2026-10-15", "Primary", "See P21."),
 ("P23", "Polycab FY26 W&C revenue — results basis", 25534.42, "₹ Cr", "W&C segment revenue as in quarterly results (incl. inter-segment)", "Polycab Q4 FY26 results (exchange4media)", "pc_q4r", "", "2026-03-31", "Secondary", "Used only to reconcile the quarterly panel. Presentation / AR basis is P3 (₹25,178.9 Cr). Never compare the two bases."),
 ("P24", "Polycab Q2 FY27 W&C revenue growth (reported)", 0.47, "%", "Value, YoY", "Polycab Q2 FY27 earnings-call transcript (NSE)", "pc_nse", "p.5", "2026-10-15", "Primary", "Domestic W&C +50%."),
 ("P25", "Polycab Q1 FY27 W&C volume growth (low)", 0.02, "%", "Volume", "Q1 FY27 call summary (Sovrenn)", "pc_q1vol", "", "2026-07-16", "Secondary", "Stated 'low-to-mid single digits on a very high base (prior-year Q1 volumes grew ~26%)'. ASSUMPTION: read as 2–5%."),
 ("P26", "Polycab Q1 FY27 W&C volume growth (high)", 0.05, "%", "Volume", "Same", "pc_q1vol", "", "2026-07-16", "Secondary", "See P25."),
 ("P27", "Polycab FY25 W&C revenue — results basis", 19236.63, "₹ Cr", "W&C segment revenue as in quarterly results", "Polycab Q4 FY26 results (exchange4media)", "pc_q4r", "", "2025-03-31", "Secondary", "Used to derive Q2 FY25 as a residual."),
 ("SECTION", "KEI Industries"),
 ("K1", "KEI FY26 revenue", 11748, "₹ Cr", "Consolidated", "KEI FY26 results (Whalesbook)", "kei_fy26", "", "2026-03-31", "Secondary", "₹117,477.65 Mn (+21%)."),
 ("K2", "KEI Cables & Wires share of FY26 revenue", 0.9588, "%", "Segment share", "FundsIndia research desk", "kei_seg", "", "2026-09-21", "Secondary", "Used to derive FY26 C&W revenue; verify in annual report segment note."),
 ("K3", "KEI dealer/distributor share of sales Q2 FY27", 0.5879, "%", "Share of total sales", "KEI Q2 FY27 results (Kotak Neo)", "kei_q2", "", "2026-09-30", "Secondary", ""),
 ("K4", "KEI dealer/distributor share of sales Q2 FY26", 0.5412, "%", "Share of total sales", "KEI Q2 FY26 investor update (via Investywise / BSE)", "kei_q2fy26", "", "2025-09-30", "Secondary", ""),
 ("K5", "KEI active dealers (30 Sep 2026)", 2146, "count", "Active working dealers", "KEI Q2 FY27 results (Angel One, per PRD)", "kei_q2", "", "2026-09-30", "Secondary", "2,128 at 30 Jun 2026 (Q1 call, primary)."),
 ("K6", "KEI dealer/distributor share of sales Q1 FY27", 0.5909, "%", "Share of total sales", "KEI Q1 FY27 earnings call transcript", "kei_q1call", "p.2", "2026-06-30", "Primary", "51.18% a year earlier."),
 ("K7", "KEI W&C volume growth", "NOT FOUND", "", "", "KEI does not disclose W&C volume in results releases", "kei_q2", "", "", "", "Price/mix split not possible for KEI."),
 ("SECTION", "RR Kabel"),
 ("R1", "RR Kabel FY26 revenue", 9722.4, "₹ Cr", "Consolidated", "RR Kabel FY26 results (ScanX)", "rr_fy26", "", "2026-03-31", "Secondary", "+27.6%."),
 ("R2", "RR Kabel FY26 W&C revenue", 8763.7, "₹ Cr", "W&C segment", "RR Kabel Directors' Report FY26 (IndiaInfoline)", "rr_dr", "Segment review", "2026-03-31", "Secondary", "INR 8,76,374 lakh (+31%); 90% of revenue."),
 ("R3", "RR Kabel FY27 W&C volume outlook (low)", 0.14, "%", "Volume guidance", "Multibagg (Q2 FY27 concall)", "rr_outlook", "", "2026-10-28", "Secondary", "Cut from 16–18% to ~14–15%."),
 ("R4", "RR Kabel FY27 W&C volume outlook (high)", 0.15, "%", "Volume guidance", "Same", "rr_outlook", "", "2026-10-28", "Secondary", ""),
 ("R5", "RR Kabel electrician loyalty programme size", 580000, "count", "Electricians enrolled", "Eastern Financiers research note", "rr_loy", "", "2026", "Secondary", "'India's largest electrician loyalty programme', 5.8 lakh+; programme name RR Connect (company site). Verify in AR."),
 ("SECTION", "Havells"),
 ("H1", "Havells FY26 revenue", 22528, "₹ Cr", "Consolidated", "Havells Q4 FY26 Information Update", "hv_q4", "P&L summary", "2026-03-31", "Primary", "Standalone ₹22,465.6 Cr."),
 ("H2", "Havells FY26 Cables revenue", 8677, "₹ Cr", "Cables segment (cables + wires)", "Havells Q4 FY26 Information Update", "hv_q4", "Segment table", "2026-03-31", "Primary", "+20.8%."),
 ("H3", "Havells C&W price rise, trailing 12 months to Q2 FY27", 0.30, "%", "Price", "Q2 FY27 call summary (Cofacto)", "hv_price", "", "2026-10-22", "Secondary", "Stated 'more than 30%'."),
 ("H4", "Havells dealer network", 18000, "count", "All products, company-wide", "Havells website", "hv_dealers", "", "2026", "Primary", "Not wires-specific; undated. Do not compare 1:1 with Polycab."),
 ("SECTION", "Finolex Cables"),
 ("N1", "Finolex FY26 revenue", 6321, "₹ Cr", "Standalone", "Finolex FY26 results (Trendlyne)", "fn_fy26r", "", "2026-03-31", "Secondary", "+18.84% YoY."),
 ("N2", "Finolex FY26 electrical cables revenue", 5490.23, "₹ Cr", "Electrical cables segment", "Finolex Q4 FY26 results (Trendlyne)", "fn_q4", "", "2026-03-31", "Secondary", "~87% of revenue. Equals the sum of the four quarters; Q3 FY26 confirmed in the NSE filing (primary)."),
 ("N3", "Finolex distributors", 600, "count", "Distributors", "Finolex website (About Us)", "fn_net", "", "undated", "Primary", "Also 5,000 channel partners and 2,00,000+ retailers; undated."),
 ("N4", "Finolex retailers", 200000, "count", "Retailers", "Finolex website (About Us)", "fn_net", "", "undated", "Primary", ""),
 ("N5", "Finolex FY22–26 revenue CAGR", "NOT FOUND", "", "", "Not in the Motilal Oswal set (D3)", "mo", "", "", "", "Growth score set by judgement (see 4_Analysis)."),
 ("SECTION", "Ultravolt (UltraTech / Aditya Birla Group) and Adani"),
 ("V1", "Ultravolt launch date", "3 Sep 2026", "date", "", "Aditya Birla Group press release", "uv_pr", "", "2026-09-03", "Primary", ""),
 ("V2", "Ultravolt investment", 1800, "₹ Cr", "Capex", "Aditya Birla Group press release", "uv_pr", "", "2026-09-03", "Primary", "'Second largest player in the wires segment by capacity' at launch."),
 ("V3", "Ultravolt retailer target", 100000, "count", "Retailers", "Aditya Birla Group, W&C page", "uv", "", "2026-09-03", "Primary", "1 lakh+."),
 ("V4", "UltraTech Building Solutions outlets", 5000, "count", "UBS outlets", "Aditya Birla Group, W&C page", "uv", "", "2026-09-03", "Primary", "5,000+; initial rollout 500+ districts, 6,000 PIN codes."),
 ("V5", "Ultravolt ambition: top-two within (years)", 5, "years", "Ambition", "Aditya Birla Group, W&C page", "uv", "", "2026-09-03", "Primary", "Press quotes '3–5 years' for No. 2 (FPJ): " + U["uv_fpj"]),
 ("V6", "Ultravolt prices", "NOT FOUND", "", "", "Not observed; no printed price found", "uv", "", "", "", "Never estimated. Fill from the shop survey (5_Survey)."),
 ("V7", "Adani entry", "Praneetha Ecocables (50:50 JV of Kutch Copper)", "text", "", "Business Standard", "adani", "", "2025-03-19", "Secondary", "Ahmedabad plant announced; no revenue yet."),
]

FR = {}  # id -> absolute cell ref of value
r = 5
for f in FACTS:
    if f[0] == "SECTION":
        c = fx.cell(row=r, column=1, value=f[1]); c.font = HDR
        for col in range(1, 12): fx.cell(row=r, column=col).fill = SFILL
        r += 1; continue
    fid, name, val, unit, basis, src, uk, page, date, typ, note = f
    vals = [fid, name, val, unit, basis, src, U[uk], page, date, typ, note]
    for col, v in enumerate(vals, 1):
        c = fx.cell(row=r, column=col, value=v); c.font = BLK; c.alignment = WRAP; c.border = BOX
    vc = fx.cell(row=r, column=3)
    if isinstance(val, (int, float)):
        vc.font = BLUE
        vc.number_format = PCT if unit == "%" else ('#,##0.0' if isinstance(val, float) and unit == "₹ Cr" else '#,##0')
    else:
        vc.font = Font(name=F, color="C00000", bold=(val == "NOT FOUND"), size=10)
    FR[fid] = f"'1_Facts'!$C${r}"
    r += 1
last_fact = r - 1
r += 1
fx.cell(row=r, column=1, value="CHECK").font = BOLD
fx.cell(row=r, column=2, value="Every numeric input has a URL and a Primary/Secondary flag (count of missing → should be 0)")
fx.cell(row=r, column=3, value=f'=SUMPRODUCT(ISNUMBER(C5:C{last_fact})*((G5:G{last_fact}="")+(J5:J{last_fact}="")))')
fx.cell(row=r, column=3).font = BLK
FACT_CHECK = f"'1_Facts'!$C${r}"
widths(fx, [7, 38, 14, 8, 26, 30, 40, 13, 11, 10, 48])
fx.freeze_panes = "C5"

# ------------------------------------------------------- 2_Quarterly_Panel
qp = wb.create_sheet("2_Quarterly_Panel")
qp["A1"] = "2_Quarterly_Panel — one row per company-quarter, Q1 FY25 – Q2 FY27 (₹ Cr)"; qp["A1"].font = TITLE
qp["A2"] = ("W&C = each company's own segment: Polycab 'Wires & Cables'; KEI total W&C sales incl. exports; RR Kabel 'Wires & Cables'; "
            "Havells 'Cables'; Finolex 'Electrical cables'. Blue = reported input. Purple = derived from reported figures (method in Note). "
            "NOT FOUND = not located in this pass — never estimated. Revenue basis (consolidated/standalone) in column L.")
qp["A2"].font = SUB; qp.merge_cells("A2:O2"); qp["A2"].alignment = WRAP; qp.row_dimensions[2].height = 42
pcols = ["Company", "Quarter", "Period (months)", "Revenue (₹ Cr)", "W&C revenue (₹ Cr)", "Prior-year quarter",
         "W&C YoY (formula)", "Volume comment (exact words)", "Vol. growth low", "Vol. growth high", "Source URL", "Revenue basis / Note", "Data flag", "Seq", "Key"]
hdr(qp, 4, pcols)
QUARTERS = ["Q1 FY25", "Q2 FY25", "Q3 FY25", "Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26", "Q1 FY27", "Q2 FY27"]
PERIOD = {"Q1": "Apr–Jun", "Q2": "Jul–Sep", "Q3": "Oct–Dec", "Q4": "Jan–Mar"}
NF = "NOT FOUND"
# company -> quarter -> (rev, wc, volcomment, vlo, vhi, url, note, flag)   flag: R reported, D derived
P = {
 "Polycab": {
  "Q1 FY25": (4698.03, 3942.12, "", None, None, U["pc_q1fy25"], "Consolidated. W&C segment (results basis).", "R"),
  "Q2 FY25": (5498.42, 4825.49, "", None, None, U["pc_q2fy26r"], "W&C derived: FY25 results-basis ₹19,236.63 − Q1 − Q3 − Q4 (residual). Implied Q2 FY26 YoY 17.9% vs reported 21% — the residual absorbs basis differences; quote the reported 21%.", "D"),
  "Q3 FY25": (5226.07, 4449.95, "", None, None, U["pc_fy25q"], "Revenue derived: 9M FY25 ₹15,422.5 − Q1 − Q2. W&C ₹44,499.45 Mn (results).", "R"),
  "Q4 FY25": (6985.80, 6019.07, "", None, None, U["pc_q4r"], "Consolidated.", "R"),
  "Q1 FY26": (5905.98, 5228.65, "", None, None, U["pc_q1"], "Consolidated. W&C ₹52,286.49 Mn.", "R"),
  "Q2 FY26": (6477.21, 5691.0, "High-teens volume growth", 0.16, 0.19, U["pc_q2fy26"], "Consolidated. Volume range = ASSUMPTION for 'high teens' (Business Standard, Nuvama).", "R"),
  "Q3 FY26": (7636.13, 6852.63, "", None, None, U["pc_q3"], "Consolidated. W&C ₹68,526.29 Mn (+54%).", "R"),
  "Q4 FY26": (8864.48, 7762.01, "", None, None, U["pc_q4r"], "Consolidated. W&C +29%.", "R"),
  "Q1 FY27": (8209.73, 7201.79, "Low-to-mid single digits on a very high base", 0.02, 0.05, U["pc_q1b"], "Consolidated. Volume range = ASSUMPTION (Sovrenn call summary).", "R"),
  "Q2 FY27": (9898.90, 8365.77, "Mid-to-high single digits; wires early double digits, cables mid single digits", 0.05, 0.09, U["pc_nse"], "W&C derived: Q2 FY26 ₹5,691 × 1.47 (reported growth, NSE transcript p.5 — primary). Absolute Q2 FY27 W&C not in the sources checked.", "D"),
 },
 "KEI": {
  "Q1 FY25": (2065.02, 1875.65, "Not disclosed", None, None, U["kei_fy25q3"], "W&C derived: 9M FY25 C&W segment ₹6,367.64 − Q2 − Q3 (KEI results PDF, primary). Segment basis; Q1 FY26 is sales basis, so Q1 FY26 YoY is indicative.", "D"),
  "Q2 FY25": (2279.65, 2140.23, "Not disclosed", None, None, U["kei_fy25q3"], "C&W segment ₹21,402.32 Mn (KEI results PDF, primary).", "R"),
  "Q3 FY25": (2467.27, 2351.75, "Not disclosed", None, None, U["kei_fy25q3"], "C&W segment ₹23,517.47 Mn (KEI results PDF, primary).", "R"),
  "Q4 FY25": (2914.79, 2796.69, "Not disclosed", None, None, U["kei_q4fy25"], "C&W derived: Q4 FY26 ₹3,297.03 ÷ 1.1789 (reported +17.89%).", "D"),
  "Q1 FY26": (2590.32, 2485.0, "Not disclosed", None, None, U["kei_q1fy26"], "W&C sales = domestic ₹2,153 + export ₹332 (sales basis).", "R"),
  "Q2 FY26": (2726.35, 2608.6, "Not disclosed", None, None, U["kei_q2fy26r"], "W&C derived: Q2 FY27 ₹3,639 ÷ 1.395 (reported total W&C growth ~39.5%).", "D"),
  "Q3 FY26": (2954.70, 2821.0, "Not disclosed", None, None, U["kei_q3"], "C&W segment.", "R"),
  "Q4 FY26": (3476.40, 3297.03, "Not disclosed", None, None, U["kei_q4"], "C&W segment (+17.89%). Dealer share 55.7%.", "R"),
  "Q1 FY27": (3185.34, 3092.0, "Not disclosed", None, None, U["kei_q1"], "Total W&C sales incl. exports, 97.08% of revenue.", "R"),
  "Q2 FY27": (3776.42, 3639.0, "Not disclosed", None, None, U["kei_q2"], "Total W&C sales incl. exports, 96.35% of revenue.", "R"),
 },
 "RR Kabel": {
  "Q2 FY25": (1810.14, NF, "", None, None, U["rr_q3fy25r"], "Consolidated.", "R"),
  "Q3 FY25": (1782.15, 1543.0, "Moderate volume growth", None, None, U["rr_q3fy25"], "W&C from Q3 FY25 earnings call.", "R"),
  "Q4 FY25": (2217.8, 1956.2, "", None, None, U["rr_q4"], "Consolidated.", "R"),
  "Q1 FY26": (2058.6, 1833.5, "", None, None, U["rr_q1b"], "Consolidated.", "R"),
  "Q2 FY26": (2163.8, 1971.3, "16% volume growth", 0.16, 0.16, U["rr_q2vol"], "W&C derived: Q2 FY27 ₹3,010.3 ÷ 1.5271 (reported +52.71%).", "D"),
  "Q3 FY26": (2536.0, 2293.0, "Overall volume ~30%", 0.30, 0.30, U["rr_q3"], "W&C ₹2,293 Cr (+48.6%, Whalesbook). Volume from Sovrenn summary (secondary).", "R"),
  "Q4 FY26": (2964.1, 2666.4, "8.7% volume growth (cables high teens)", 0.087, 0.087, U["rr_q4"], "Directors' report gives 8.7%; a press summary says 10%.", "R"),
  "Q1 FY27": (3168.2, 2880.0, "W&C volume +17% (cables >25%, wires ~12%)", 0.17, 0.17, U["rr_q1"], "Company earnings-call transcript (primary).", "R"),
  "Q2 FY27": (3284.0, 3010.3, "High single digit overall; wires double digit, cables single digit", 0.07, 0.09, U["rr_q2call"], "Volume range = ASSUMPTION for 'high single digit'.", "R"),
 },
 "Havells": {
  "Q1 FY25": (NF, 1522.2, "", None, None, U["hv_q1fy26"], "Cables derived: Q1 FY26 ₹1,933.22 ÷ 1.27 (reported +27%); equals FY25 ₹7,184 minus other quarters.", "D"),
  "Q2 FY25": (4533.0, 1805.15, "C&W volume +15%, value +22%", 0.15, 0.15, U["hv_q2fy25"], "Volume from Q2 FY25 call summary (Quartr).", "R"),
  "Q3 FY25": (4882.50, 1687.5, "", None, None, U["hv_q3fy26"], "Cables derived: Q3 FY26 ₹2,241 ÷ 1.328 (reported +32.8%).", "D"),
  "Q4 FY25": (6532.21, 2169.0, "", None, None, U["hv_q4b"], "Standalone revenue.", "R"),
  "Q1 FY26": (5437.81, 1933.22, "C&W volume +20–21%", 0.20, 0.21, U["hv_q1fy26v"], "Standalone revenue.", "R"),
  "Q2 FY26": (4767.0, 2028.2, "", None, None, U["hv_q2r"], "Cables derived: Q2 FY27 ₹2,998.9 ÷ 1.4786; matches Q2 FY25 ₹1,805 × 1.124 (reported +12.4%).", "D"),
  "Q3 FY26": (5573.44, 2241.0, "Growth from volume and commodity inflation (no number)", None, None, U["hv_q3fy26"], "Havells Q3 FY26 Information Update (primary).", "R"),
  "Q4 FY26": (6687.68, 2474.13, "Overall C&W volume +6%; domestic wires slight degrowth", 0.06, 0.06, U["hv_q4call"], "Standalone. Volume from NSE call transcript (primary).", "R"),
  "Q1 FY27": (6509.97, 2455.62, "C&W volume flat", 0.0, 0.0, U["hv_q1call"], "Standalone. 'Flat' read as 0%.", "R"),
  "Q2 FY27": (6416.62, 2998.90, "C&W volume close to double digits", 0.08, 0.10, U["hv_q2call"], "Volume range = ASSUMPTION for 'close to double digits'.", "R"),
 },
 "Finolex": {
  "Q1 FY25": (1230.48, 1031.99, "", None, None, U["fn_q4"], "Both derived as residuals: FY25 revenue ₹5,318.89 and FY25 electrical cables ₹4,499.01 minus Q2–Q4.", "D"),
  "Q2 FY25": (1311.72, 1103.83, "", None, None, U["fn_q2fy26"], "Electrical cables derived: Q2 FY26 ₹1,187.72 ÷ 1.076 (reported +7.6%).", "D"),
  "Q3 FY25": (1182.11, 972.19, "", None, None, U["fn_q3fy25"], "Electrical cables derived: Q3 FY26 ₹1,400.44 ÷ 1.4405 (reported +44.05%).", "D"),
  "Q4 FY25": (1594.58, 1391.01, "", None, None, U["fn_q4"], "Standalone.", "R"),
  "Q1 FY26": (1395.52, 1205.71, "", None, None, U["fn_q1r"], "Consolidated.", "R"),
  "Q2 FY26": (1375.79, 1187.72, "Electrical wires volume stable; power cables ~+40%", None, None, U["fn_q2fy26"], "Consolidated.", "R"),
  "Q3 FY26": (1598.62, 1400.44, "Electrical WIRES volume +28%", 0.28, 0.28, U["fn_q3"], "NSE integrated filing (primary). Wires volume +28% per company release; one press report says 15%.", "R"),
  "Q4 FY26": (1951.08, 1696.36, "", None, None, U["fn_q4"], "Standalone.", "R"),
  "Q1 FY27": (2013.15, 1767.45, "Electrical WIRES volume +7%", 0.07, 0.07, U["fn_q1v"], "Volume is for wires only, value is all electrical cables — basis mismatch flagged in 4_Analysis.", "R"),
  "Q2 FY27": (2269.33, 1960.0, "Building wires volume low single digits; agri & solar volumes more than doubled", None, None, U["fn_q2call"], "Consolidated. No single volume figure for the segment.", "R"),
 },
}
COMPANIES = ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex"]
def pv(co, q, col="E"):
    row = 5 + COMPANIES.index(co) * 10 + QUARTERS.index(q)
    return f"'2_Quarterly_Panel'!${col}${row}"
PURPLE = Font(name=F, color="7030A0", size=10)
r = 5
for co in COMPANIES:
    for i, q in enumerate(QUARTERS):
        rec = P[co].get(q)
        prior = QUARTERS[i - 4] if i >= 4 else ""
        if rec is None:
            rec = (NF, NF, "", None, None, "", "Not collected / not found in this pass", "")
        rev, wc, vc, vlo, vhi, url, note, flag = rec
        row = [co, q, PERIOD[q[:2]] + (" 20" + str(int(q[-2:]) - 1) if q[:2] != "Q4" else " 20" + q[-2:]),
               rev, wc, prior, None, vc, vlo, vhi, url, note,
               {"R": "Reported", "D": "Derived", "": "NOT FOUND"}[flag], i + 1, f"{co}|{q}"]
        for col, v in enumerate(row, 1):
            c = qp.cell(row=r, column=col, value=v); c.font = BLK; c.border = BOX
            if col in (8, 12): c.alignment = WRAP
        for col in (4, 5):
            c = qp.cell(row=r, column=col)
            if isinstance(c.value, (int, float)):
                c.font = PURPLE if flag == "D" and (col == 5 or "Revenue derived" in note) else BLUE
                c.number_format = CR1
            else:
                c.font = Font(name=F, color="C00000", size=10)
        for col in (9, 10):
            c = qp.cell(row=r, column=col)
            c.number_format = PCT; c.font = BLUE
        # YoY formula
        g = qp.cell(row=r, column=7)
        g.value = (f'=IF(F{r}="","n/a",IFERROR(E{r}/INDEX($E$5:$E$54,MATCH(A{r}&"|"&F{r},$O$5:$O$54,0))-1,"n/a"))')
        g.number_format = PCT
        r += 1
panel_last = r - 1
r += 1
qp.cell(row=r, column=1, value="FY26 reconciliation (four quarters vs FY26 annual, W&C, tolerance ±1%)").font = BOLD
r += 1
hdr(qp, r, ["Company", "Sum Q1–Q4 FY26", "FY26 annual (1_Facts)", "Difference %", "Within ±1%?", "Note"], fill=SFILL)
r += 1
FY26REF = {"Polycab": "P23", "KEI": None, "RR Kabel": "R2", "Havells": "H2", "Finolex": "N2"}
rec_rows = []
for co in COMPANIES:
    qp.cell(row=r, column=1, value=co).font = BLK
    qp.cell(row=r, column=2, value=f'=IF(SUMPRODUCT(($A$5:$A${panel_last}="{co}")*(LEFT($B$5:$B${panel_last},2)<>"")*(RIGHT($B$5:$B${panel_last},4)="FY26")*ISNUMBER($E$5:$E${panel_last}))=4,SUMIFS($E$5:$E${panel_last},$A$5:$A${panel_last},"{co}",$B$5:$B${panel_last},"*FY26"),"incomplete")').number_format = CR1
    if co == "KEI":
        qp.cell(row=r, column=3, value=f"={FR['K1']}*{FR['K2']}").number_format = CR1
    else:
        qp.cell(row=r, column=3, value=f"={FR[FY26REF[co]]}").number_format = CR1
    qp.cell(row=r, column=3).font = GRN
    qp.cell(row=r, column=4, value=f'=IFERROR(B{r}/C{r}-1,"n/a")').number_format = PCT
    qp.cell(row=r, column=5, value=f'=IF(ISNUMBER(D{r}),ABS(D{r})<=0.01,"n/a – quarter(s) NOT FOUND")')
    qp.cell(row=r, column=6, value={"RR Kabel": "Q2 FY26 is derived; Q1, Q3, Q4 reported.",
                                     "Polycab": "Results basis (P23). TTM uses presentation basis (P3).",
                                     "KEI": "Mix of sales and segment basis; Q2 derived.", "Havells": "Q2 FY26 derived; others reported.",
                                     "Finolex": "All four quarters reported."}[co])
    rec_rows.append(r); r += 1
r += 1
qp.cell(row=r, column=1, value="CHECKS").font = BOLD; r += 1
qp.cell(row=r, column=1, value="Duplicate company-quarter keys (should be 0)")
qp.cell(row=r, column=7, value=f"=SUMPRODUCT((COUNTIF($O$5:$O${panel_last},$O$5:$O${panel_last})>1)*1)")
DUP_CHECK = f"'2_Quarterly_Panel'!$G${r}"; r += 1
qp.cell(row=r, column=1, value="Rows per company = 10 for all 5 companies (TRUE)")
qp.cell(row=r, column=7, value=f'=AND(COUNTIF($A$5:$A${panel_last},"Polycab")=10,COUNTIF($A$5:$A${panel_last},"KEI")=10,COUNTIF($A$5:$A${panel_last},"RR Kabel")=10,COUNTIF($A$5:$A${panel_last},"Havells")=10,COUNTIF($A$5:$A${panel_last},"Finolex")=10)')
ROW_CHECK = f"'2_Quarterly_Panel'!$G${r}"; r += 1
qp.cell(row=r, column=1, value="Reconciliations that are testable and fail (should be 0)")
qp.cell(row=r, column=7, value=f'=COUNTIF(E{rec_rows[0]}:E{rec_rows[-1]},FALSE)')
REC_CHECK = f"'2_Quarterly_Panel'!$G${r}"; r += 1
qp.cell(row=r, column=1, value="Polycab H1 FY27 W&C: panel (results basis) vs press release (presentation basis), % difference — basis gap, not an error")
qp.cell(row=r, column=7, value=f"=({pv('Polycab','Q1 FY27')}+{pv('Polycab','Q2 FY27')})/{FR['P19']}-1").number_format = PCT
r += 1
widths(qp, [11, 10, 14, 13, 14, 11, 11, 40, 10, 10, 34, 48, 11, 5, 18])
qp.freeze_panes = "C5"
qp.column_dimensions["N"].hidden = True; qp.column_dimensions["O"].hidden = True


# ---------------------------------------------------------------- 4_Analysis (built before matrix refs)
an = wb.create_sheet("4_Analysis")
mx = wb.create_sheet("3_Matrix", 2)  # place before analysis
an["A1"] = "4_Analysis — growth, peer share, price vs volume, scores, Ultravolt scenarios"; an["A1"].font = TITLE
an["A2"] = "All cells are formulas off 1_Facts / 2_Quarterly_Panel, except yellow cells (editable assumptions, blue text). Green = link to another tab."
an["A2"].font = SUB
r = 4
an.cell(row=r, column=1, value="A. Scale and growth (₹ Cr) — 'share among 5 listed peers', NOT market share").font = BOLD
r += 1
hdr(an, r, ["Company", "H1 FY26 W&C", "H1 FY27 W&C", "H1 FY27 W&C YoY", "FY26 W&C", "TTM W&C to Q2 FY27",
            "Share among 5 listed peers (not market share)", "Scale vs Polycab", "FY22–26 revenue CAGR", "W&C % of FY26 revenue"])
r += 1
A = {}
fy26rev = {"Polycab": "P1", "KEI": "K1", "RR Kabel": "R1", "Havells": "H1", "Finolex": "N1"}
cagr = {"Polycab": 0.24, "KEI": 0.21, "RR Kabel": 0.21, "Havells": 0.17, "Finolex": None}
a_first = r
for co in COMPANIES:
    A[co] = r
    an.cell(row=r, column=1, value=co).font = BLK
    if co == "Polycab":
        an.cell(row=r, column=2, value=f"={FR['P20']}"); an.cell(row=r, column=3, value=f"={FR['P19']}")
    else:
        an.cell(row=r, column=2, value=f"={pv(co,'Q1 FY26')}+{pv(co,'Q2 FY26')}")
        an.cell(row=r, column=3, value=f"={pv(co,'Q1 FY27')}+{pv(co,'Q2 FY27')}")
    an.cell(row=r, column=4, value=f"=C{r}/B{r}-1").number_format = PCT
    an.cell(row=r, column=5, value=(f"={FR['K1']}*{FR['K2']}" if co == "KEI" else f"={FR[{'Polycab':'P3','RR Kabel':'R2','Havells':'H2','Finolex':'N2'}[co]]}"))
    an.cell(row=r, column=6, value=f"=E{r}-B{r}+C{r}")
    an.cell(row=r, column=8, value=f"=F{r}/$F${a_first}").number_format = '0.00"x"'
    c = an.cell(row=r, column=9, value=cagr[co] if cagr[co] is not None else "NOT FOUND")
    if cagr[co] is not None:
        c.font = BLUE; c.number_format = PCT
        c.comment = Comment("Motilal Oswal via Business Today, 18 Jun 2026 (Secondary). See 1_Facts M6 / PRD D3.", "Model")
    else:
        c.font = Font(name=F, color="C00000", size=10)
    an.cell(row=r, column=10, value=f"=E{r}/{FR[fy26rev[co]]}").number_format = PCT
    for col in (2, 3, 5, 6): an.cell(row=r, column=col).number_format = CR
    for col in (2, 3, 5): an.cell(row=r, column=col).font = GRN
    r += 1
a_last = r - 1
for rr in range(a_first, a_last + 1):
    an.cell(row=rr, column=7, value=f"=F{rr}/SUM($F${a_first}:$F${a_last})").number_format = PCT
an.cell(row=r, column=1, value="Total / check").font = BOLD
an.cell(row=r, column=6, value=f"=SUM(F{a_first}:F{a_last})").number_format = CR
an.cell(row=r, column=7, value=f"=ROUND(SUM(G{a_first}:G{a_last}),6)=1")
SHARE_CHECK = f"$G${r}"
r += 1
an.cell(row=r, column=1, value="TTM identity used: TTM to Q2 FY27 = FY26 − H1 FY26 + H1 FY27 (equals the sum of the last 4 quarters). For Polycab this keeps every input on the presentation basis (P3, P19, P20), all reported. KEI FY26 W&C = FY26 revenue × 95.88% segment share.").font = SUB
r += 2

# B. value vs volume
an.cell(row=r, column=1, value="B. Value growth vs volume growth — price/mix effect (pp) = value growth − volume growth").font = BOLD
r += 1
hdr(an, r, ["Company / period", "W&C value growth", "Volume low", "Volume high", "Volume used (midpoint)",
            "Price/mix effect (midpoint)", "Price/mix range: from", "Price/mix range: to", "Share of growth from price/mix", "Note"])
r += 1
VV = [
 ("Polycab Q2 FY27", f"={FR['P24']}", f"={FR['P21']}", f"={FR['P22']}", "Headline. Value and volume both from the NSE call transcript (primary). 'Mid-to-high single digits' = 5–9% (assumption)."),
 ("Polycab Q1 FY27", f"={pv('Polycab','Q1 FY27','G')}", f"={FR['P25']}", f"={FR['P26']}", "'Low-to-mid single digits' = 2–5% (assumption, secondary)."),
 ("RR Kabel Q3 FY26", f"={pv('RR Kabel','Q3 FY26','G')}", f"={pv('RR Kabel','Q3 FY26','I')}", f"={pv('RR Kabel','Q3 FY26','J')}", "Volume ~30% (secondary). Before the copper spike: mostly volume."),
 ("RR Kabel Q1 FY27", f"={pv('RR Kabel','Q1 FY27','G')}", f"={pv('RR Kabel','Q1 FY27','I')}", f"={pv('RR Kabel','Q1 FY27','J')}", "Volume +17% (primary transcript)."),
 ("RR Kabel Q2 FY27", f"={pv('RR Kabel','Q2 FY27','G')}", f"={pv('RR Kabel','Q2 FY27','I')}", f"={pv('RR Kabel','Q2 FY27','J')}", "'High single digit' = 7–9% (assumption)."),
 ("Havells Q2 FY25", "=0.228", f"={pv('Havells','Q2 FY25','I')}", f"={pv('Havells','Q2 FY25','J')}", "Value +22.8% reported (₹1,805 vs ₹1,470 Cr; Business Standard); volume +15% (Quartr). Before the copper spike: mostly volume."),
 ("Havells Q4 FY26", f"={pv('Havells','Q4 FY26','G')}", f"={pv('Havells','Q4 FY26','I')}", f"={pv('Havells','Q4 FY26','J')}", "Volume +6% (primary transcript)."),
 ("Havells Q1 FY27", f"={pv('Havells','Q1 FY27','G')}", f"={pv('Havells','Q1 FY27','I')}", f"={pv('Havells','Q1 FY27','J')}", "'Flat' = 0%."),
 ("Havells Q2 FY27", f"={pv('Havells','Q2 FY27','G')}", f"={pv('Havells','Q2 FY27','I')}", f"={pv('Havells','Q2 FY27','J')}", "'Close to double digits' = 8–10% (assumption)."),
 ("Finolex Q3 FY26 (basis mismatch)", f"={pv('Finolex','Q3 FY26','G')}", f"={pv('Finolex','Q3 FY26','I')}", f"={pv('Finolex','Q3 FY26','J')}", "Value = all electrical cables; volume = wires only. Indicative."),
 ("Finolex Q1 FY27 (basis mismatch)", f"={pv('Finolex','Q1 FY27','G')}", f"={pv('Finolex','Q1 FY27','I')}", f"={pv('Finolex','Q1 FY27','J')}", "Value = all electrical cables; volume = wires only. Indicative."),
 ("KEI (any period)", "NOT FOUND", None, None, "KEI does not disclose W&C volume."),
]
vv_first = r
VVROW = {}
for name, val, lo, hi, note in VV:
    VVROW[name] = r
    an.cell(row=r, column=1, value=name).font = BLK
    if val == "NOT FOUND":
        an.cell(row=r, column=2, value="NOT FOUND").font = Font(name=F, color="C00000", size=10)
        an.cell(row=r, column=10, value=note)
        r += 1; continue
    an.cell(row=r, column=2, value=val).number_format = PCT
    for col, v in ((3, lo), (4, hi)):
        c = an.cell(row=r, column=col, value=v); c.number_format = PCT
        c.font = BLUE if v.startswith("=0") else GRN
        if v.startswith("=0"): c.fill = YEL
    an.cell(row=r, column=5, value=f"=AVERAGE(C{r}:D{r})").number_format = PCT
    an.cell(row=r, column=6, value=f"=(B{r}-E{r})*100").number_format = PP
    an.cell(row=r, column=7, value=f"=(B{r}-D{r})*100").number_format = PP
    an.cell(row=r, column=8, value=f"=(B{r}-C{r})*100").number_format = PP
    an.cell(row=r, column=9, value=f"=IFERROR(F{r}/(B{r}*100),0)").number_format = PCT
    an.cell(row=r, column=10, value=note)
    r += 1
vv_last = r - 1
an.cell(row=r, column=1, value="Note: approximation (value − volume) ignores the small cross term; it is the method the PRD specifies.").font = SUB
r += 2

# C. Market
an.cell(row=r, column=1, value="C. Market and organised shift").font = BOLD; r += 1
mrows = [
 ("Organised market FY26 (₹ Cr)", f"={FR['M1']}*{FR['M4']}", CR),
 ("Organised market FY31P (₹ Cr)", f"={FR['M2']}*{FR['M5']}", CR),
 ("Total market CAGR FY26–31P", f"=({FR['M2']}/{FR['M1']})^(1/5)-1", PCT),
 ("Organised market CAGR FY26–31P", f"=(({FR['M2']}*{FR['M5']})/({FR['M1']}*{FR['M4']}))^(1/5)-1", PCT),
 ("Organised share gain FY19→FY26 (pp)", f"=({FR['M4']}-{FR['M3']})*100", '0.0" pp"'),
 ("Polycab implied organised W&C share FY26 (midpoint, cross-check)", f"=AVERAGE({FR['P4']},{FR['P5']})", PCT),
 ("Polycab FY26 W&C ÷ organised market (different sources — indicative only)", f"={FR['P3']}/({FR['M1']}*{FR['M4']})", PCT),
]
M = {}
for name, fml, fmt in mrows:
    an.cell(row=r, column=1, value=name)
    c = an.cell(row=r, column=2, value=fml); c.number_format = fmt
    M[name] = f"$B${r}"; r += 1
an.cell(row=r, column=1, value="Polycab's W&C includes exports and institutional sales; the market base is domestic. The ~28% ratio vs the stated 30–31% shows the bases differ — never mix them.").font = SUB
r += 2

# D. Scoring
an.cell(row=r, column=1, value="D. Weighted competitive score (1–5 per dimension). Yellow = editable judgement/weights (ASSUMPTION).").font = BOLD
r += 1
dims = ["Scale (W&C revenue)", "Growth (3-yr CAGR)", "Retail / channel strength", "Product breadth", "Brand / price power", "Influencer (electrician) programme"]
weights = [0.25, 0.20, 0.20, 0.15, 0.10, 0.10]
hdr(an, r, ["Dimension", "Weight"] + ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex", "Ultravolt"] + ["Basis of score"])
r += 1
BRANDS = ["Polycab", "KEI", "RR Kabel", "Havells", "Finolex", "Ultravolt"]
judg = {  # retail, breadth, brand, influencer
 "Retail / channel strength": ([5, 3, 4, 4, 4, 2], "Distribution reach & dealer-channel share in 1_Facts; Ultravolt network is a plan, not yet built."),
 "Product breadth": ([5, 4, 3, 4, 3, 2], "Polycab EHV-to-house-wire + FMEG; KEI EHV; Ultravolt wires/cables/conduits at launch."),
 "Brand / price power": ([4, 3, 3, 5, 4, 3], "Judgement; Havells premium consumer brand. Replace with shop-survey prices."),
 "Influencer (electrician) programme": ([4, 2, 5, 3, 2, 1], "Polycab Experts 2.5 lakh; RR Kabel 5.8 lakh (secondary); KEI/Finolex not disclosed; Ultravolt none found."),
}
sc_first = r
W = {}
for d, w in zip(dims, weights):
    an.cell(row=r, column=1, value=d)
    c = an.cell(row=r, column=2, value=w); c.font = BLUE; c.fill = YEL; c.number_format = '0%'
    W[d] = r
    for j, b in enumerate(BRANDS):
        col = 3 + j
        cell = an.cell(row=r, column=col)
        if d.startswith("Scale"):
            if b == "Ultravolt":
                cell.value = 1; cell.font = BLUE; cell.fill = YEL
            else:
                ar_ = A[b]
                cell.value = f"=1+4*(F{ar_}-MIN($F${a_first}:$F${a_last}))/(MAX($F${a_first}:$F${a_last})-MIN($F${a_first}:$F${a_last}))"
        elif d.startswith("Growth"):
            if b in ("Finolex", "Ultravolt"):
                cell.value = 2 if b == "Finolex" else 1; cell.font = BLUE; cell.fill = YEL
            else:
                ar_ = A[b]
                cell.value = f"=1+4*(I{ar_}-0.125)/(MAX($I${a_first}:$I${a_first+3})-0.125)"
        else:
            cell.value = judg[d][0][j]; cell.font = BLUE; cell.fill = YEL
        cell.number_format = '0.0'
    an.cell(row=r, column=9, value={
        "Scale (W&C revenue)": "Formula: linear 1–5 on TTM W&C (section A). Ultravolt = 1 (no revenue yet).",
        "Growth (3-yr CAGR)": "Formula: 1 = industry CAGR 12.5%, 5 = best peer. Finolex CAGR NOT FOUND → 2 (judgement: FY26 growth 18.8%); Ultravolt 1.",
    }.get(d, judg.get(d, ("", ""))[1])).alignment = WRAP
    r += 1
sc_last = r - 1
an.cell(row=r, column=1, value="Weighted score").font = BOLD
an.cell(row=r, column=2, value=f"=SUM(B{sc_first}:B{sc_last})").number_format = '0%'
WSUM = f"$B${r}"
for j in range(6):
    col = get_column_letter(3 + j)
    an.cell(row=r, column=3 + j, value=f"=SUMPRODUCT($B${sc_first}:$B${sc_last},{col}{sc_first}:{col}{sc_last})").number_format = '0.00'
WROW = r; r += 1
an.cell(row=r, column=1, value="Rank (weighted)").font = BOLD
for j in range(6):
    col = get_column_letter(3 + j)
    an.cell(row=r, column=3 + j, value=f"=RANK({col}{WROW},$C${WROW}:$H${WROW})")
RANKROW = r; r += 1
an.cell(row=r, column=1, value="Equal-weight score (audit)")
for j in range(6):
    col = get_column_letter(3 + j)
    an.cell(row=r, column=3 + j, value=f"=AVERAGE({col}{sc_first}:{col}{sc_last})").number_format = '0.00'
EQROW = r; r += 1
an.cell(row=r, column=1, value="Rank (equal weights)")
for j in range(6):
    col = get_column_letter(3 + j)
    an.cell(row=r, column=3 + j, value=f"=RANK({col}{EQROW},$C${EQROW}:$H${EQROW})")
EQRANK = r; r += 1
an.cell(row=r, column=1, value="Ranking changes with equal weights? (count of brands whose rank moves)")
an.cell(row=r, column=3, value=f"=SUMPRODUCT((C{RANKROW}:H{RANKROW}<>C{EQRANK}:H{EQRANK})*1)")
RANKMOVE = f"$C${r}"; r += 2

# Positioning map coordinates
an.cell(row=r, column=1, value="E. Positioning map coordinates (ASSUMPTION — judgement from 3_Matrix; replace price axis with shop-survey prices)").font = BOLD
r += 1
hdr(an, r, ["Brand", "Price position (1 value → 5 premium)", "Channel (1 project-led → 5 retail-led)", "Basis"])
r += 1
POS = [("Polycab", 3.5, 3.5, "Leader in both channels; channel sales growing faster than institutional (Q2 FY27)."),
       ("KEI", 3.0, 2.5, "Institutional/EHV heritage; dealer share up to 58.8%."),
       ("RR Kabel", 3.0, 4.0, "House-wire & consumer focus; largest electrician programme."),
       ("Havells", 4.5, 4.5, "Premium consumer electrical brand."),
       ("Finolex", 4.0, 4.5, "House-wire legacy; 2 lakh retailers."),
       ("Ultravolt", 3.0, 4.5, "Price NOT FOUND — plotted at midpoint as a hollow marker. Retail-led via UBS outlets.")]
pos_first = r
for b, p, ch, basis in POS:
    an.cell(row=r, column=1, value=b)
    for col, v in ((2, p), (3, ch)):
        c = an.cell(row=r, column=col, value=v); c.font = BLUE; c.fill = YEL
    an.cell(row=r, column=4, value=basis)
    r += 1
pos_last = r - 1
r += 1

# F. Ultravolt scenarios
an.cell(row=r, column=1, value="F. Ultravolt threat scenarios — ALL DRIVERS ARE ASSUMPTIONS (yellow)").font = BOLD
r += 1
hdr(an, r, ["Driver / output", "Low", "Base", "High", "Stretch (Q7 test)", "Basis"])
r += 1
U1 = r
rows = [
 ("Ultravolt share of organised house-wire market in 3 yrs", [0.01, 0.03, 0.05, 0.10], PCT, "Ambition 'top-two in 5 yrs' vs current No.2s; Stretch tests interview Q7."),
 ("Share of Ultravolt's sales taken from Polycab", [0.20, 0.30, 0.40, 0.40], PCT, "Polycab ~30–31% of organised market; higher if Ultravolt targets the same counters."),
 ("Organised market growth p.a.", [0.10, 0.13, 0.15, 0.13], PCT, "Section C: organised CAGR FY26–31P ≈ 15%; industry FY22–26 12.5%."),
]
for name, vals, fmt, basis in rows:
    an.cell(row=r, column=1, value=name)
    for j, v in enumerate(vals):
        c = an.cell(row=r, column=2 + j, value=v); c.font = BLUE; c.fill = YEL; c.number_format = fmt
    an.cell(row=r, column=6, value=basis); r += 1
an.cell(row=r, column=1, value="Years")
for j in range(4):
    c = an.cell(row=r, column=2 + j, value=3); c.font = BLUE; c.fill = YEL
YRS = r; r += 1
an.cell(row=r, column=1, value="House-wire share of organised revenue")
for j in range(4):
    an.cell(row=r, column=2 + j, value=f"={FR['M7']}").number_format = PCT
    an.cell(row=r, column=2 + j).font = GRN
HWS = r; r += 1
an.cell(row=r, column=1, value="Organised market in 3 yrs (₹ Cr)")
for j in range(4):
    col = get_column_letter(2 + j)
    an.cell(row=r, column=2 + j, value=f"={M['Organised market FY26 (₹ Cr)']}*(1+{col}{U1+2})^{col}{YRS}").number_format = CR
ORG3 = r; r += 1
an.cell(row=r, column=1, value="Organised house-wire market in 3 yrs (₹ Cr)")
for j in range(4):
    col = get_column_letter(2 + j)
    an.cell(row=r, column=2 + j, value=f"={col}{ORG3}*{col}{HWS}").number_format = CR
HW3 = r; r += 1
an.cell(row=r, column=1, value="Ultravolt house-wire revenue in 3 yrs (₹ Cr)")
for j in range(4):
    col = get_column_letter(2 + j)
    an.cell(row=r, column=2 + j, value=f"={col}{HW3}*{col}{U1}").number_format = CR
UVREV = r; r += 1
an.cell(row=r, column=1, value="Polycab revenue at risk (₹ Cr p.a.)").font = BOLD
for j in range(4):
    col = get_column_letter(2 + j)
    c = an.cell(row=r, column=2 + j, value=f"={col}{UVREV}*{col}{U1+1}"); c.number_format = CR; c.font = BOLD
RISK = r; r += 1
an.cell(row=r, column=1, value="…as % of Polycab TTM W&C revenue")
for j in range(4):
    col = get_column_letter(2 + j)
    an.cell(row=r, column=2 + j, value=f"={col}{RISK}/$F${A['Polycab']}").number_format = PCT
RISKP = r; r += 1
an.cell(row=r, column=1, value="Ultravolt capex payback check: revenue ÷ ₹1,800 Cr investment")
for j in range(4):
    col = get_column_letter(2 + j)
    an.cell(row=r, column=2 + j, value=f"={col}{UVREV}/{FR['V2']}").number_format = '0.0"x"'
r += 2
an.cell(row=r, column=1, value="Driver sensitivity (Base case, swing one driver Low→High; effect on Polycab revenue at risk, ₹ Cr)").font = BOLD
r += 1
hdr(an, r, ["Driver", "At Low", "At High", "Swing (₹ Cr)", "Rank"])
r += 1
base = "$C"
sens_first = r
def risk_expr(share, take, g):
    return f"={M['Organised market FY26 (₹ Cr)']}*(1+{g})^$C${YRS}*$C${HWS}*{share}*{take}"
sens = [("Capture share", ("$B$%d" % U1, "$D$%d" % U1), ("$C$%d" % (U1 + 1),), ("$C$%d" % (U1 + 2),)),
        ("Share taken from Polycab", None, None, None),
        ("Organised market growth", None, None, None)]
an.cell(row=r, column=1, value="Capture share")
an.cell(row=r, column=2, value=risk_expr(f"$B${U1}", f"$C${U1+1}", f"$C${U1+2}"))
an.cell(row=r, column=3, value=risk_expr(f"$D${U1}", f"$C${U1+1}", f"$C${U1+2}")); r += 1
an.cell(row=r, column=1, value="Share taken from Polycab")
an.cell(row=r, column=2, value=risk_expr(f"$C${U1}", f"$B${U1+1}", f"$C${U1+2}"))
an.cell(row=r, column=3, value=risk_expr(f"$C${U1}", f"$D${U1+1}", f"$C${U1+2}")); r += 1
an.cell(row=r, column=1, value="Organised market growth")
an.cell(row=r, column=2, value=risk_expr(f"$C${U1}", f"$C${U1+1}", f"$B${U1+2}"))
an.cell(row=r, column=3, value=risk_expr(f"$C${U1}", f"$C${U1+1}", f"$D${U1+2}")); r += 1
sens_last = r - 1
for rr in range(sens_first, sens_last + 1):
    an.cell(row=rr, column=4, value=f"=C{rr}-B{rr}")
    an.cell(row=rr, column=5, value=f"=RANK(D{rr},$D${sens_first}:$D${sens_last})")
    for col in (2, 3, 4): an.cell(row=rr, column=col).number_format = CR
r += 1

# G. Headline outputs + checks
an.cell(row=r, column=1, value="G. Headline outputs (used in brief, report, deck, video)").font = BOLD; r += 1
pr = VVROW["Polycab Q2 FY27"]
HEAD = [
 ("Polycab Q2 FY27 W&C growth (reported)", f"=B{pr}", PCT),
 ("Polycab Q2 FY27 price/mix effect (midpoint, pp)", f"=F{pr}", PP),
 ("…range from (pp)", f"=G{pr}", PP),
 ("…range to (pp)", f"=H{pr}", PP),
 ("Polycab share among 5 listed peers (TTM W&C)", f"=G{A['Polycab']}", PCT),
 ("Polycab scale vs next-largest peer (x)", f"=F{A['Polycab']}/LARGE($F${a_first}:$F${a_last},2)", '0.0"x"'),
 ("Ultravolt revenue at risk — Low (₹ Cr)", f"=B{RISK}", CR),
 ("Ultravolt revenue at risk — Base (₹ Cr)", f"=C{RISK}", CR),
 ("Ultravolt revenue at risk — High (₹ Cr)", f"=D{RISK}", CR),
 ("Ultravolt revenue at risk — Base, % of Polycab TTM W&C", f"=C{RISKP}", PCT),
 ("Top weighted score (brand)", f"=INDEX($C${sc_first-1}:$H${sc_first-1},MATCH(1,$C${RANKROW}:$H${RANKROW},0))", "@"),
 ("Second", f"=INDEX($C${sc_first-1}:$H${sc_first-1},MATCH(2,$C${RANKROW}:$H${RANKROW},0))", "@"),
 ("Third", f"=INDEX($C${sc_first-1}:$H${sc_first-1},MATCH(3,$C${RANKROW}:$H${RANKROW},0))", "@"),
]
for name, fml, fmt in HEAD:
    an.cell(row=r, column=1, value=name)
    c = an.cell(row=r, column=2, value=fml); c.number_format = fmt; c.font = BOLD
    r += 1
r += 1
an.cell(row=r, column=1, value="CHECKS (all should be TRUE / 0)").font = BOLD; r += 1
CHECKS = [
 ("Peer shares sum to 100%", f"={SHARE_CHECK}"),
 ("Scoring weights sum to 100%", f"=ROUND({WSUM},6)=1"),
 ("All scores between 1 and 5", f"=AND(MIN(C{sc_first}:H{sc_last})>=1,MAX(C{sc_first}:H{sc_last})<=5)"),
 ("Scenario risk ordered Low < Base < High", f"=AND(B{RISK}<C{RISK},C{RISK}<D{RISK})"),
 ("1_Facts missing source/flag count = 0", f"={FACT_CHECK}=0"),
 ("Panel: no duplicate keys", f"={DUP_CHECK}=0"),
 ("Panel: 10 rows per company", f"={ROW_CHECK}"),
 ("Panel: testable FY26 reconciliations pass", f"={REC_CHECK}=0"),
]
ck_first = r
for name, fml in CHECKS:
    an.cell(row=r, column=1, value=name); an.cell(row=r, column=2, value=fml); r += 1
an.cell(row=r, column=1, value="ALL CHECKS PASS").font = BOLD
an.cell(row=r, column=2, value=f"=AND(B{ck_first}:B{r-1})").font = BOLD
ALLCHK = r
widths(an, [52, 14, 14, 14, 14, 14, 14, 14, 30, 40])
an.freeze_panes = "B4"

# ---------------------------------------------------------------- 3_Matrix
mx["A1"] = "3_Matrix — 6 brands × 10 dimensions (numbers link to 1_Facts / 4_Analysis; NOT FOUND where missing)"; mx["A1"].font = TITLE
mx["A2"] = "Block 1 = values. Block 2 (below) = source note per cell. Ultravolt launched 3 Sep 2026, so it has no reported revenue."; mx["A2"].font = SUB
dims10 = ["FY26 revenue (₹ Cr)", "FY26 W&C revenue (₹ Cr)", "Growth: H1 FY27 W&C YoY", "Product focus", "Retail vs institutional mix",
          "Distribution reach", "Loyalty programme", "Price position", "Key strength", "Key weakness"]
hdr(mx, 4, ["Dimension"] + BRANDS)
MAT = {
 "Polycab": [f"={FR['P1']}", f"={FR['P3']}", f"='4_Analysis'!D{A['Polycab']}",
   "Full range: EHV/LV/MV power cables to house & flexible wires; FMEG", "Channel > institutional; channel grew faster in Q2 FY27",
   f'=TEXT({FR["P13"]},"#,##0")&"+ dealers & distributors; "&TEXT({FR["P14"]},"#,##0")&"+ retail outlets"',
   f'="Polycab Experts app ("&TEXT({FR["P17"]},"#,##0")&"+); Utkarsh trained "&TEXT({FR["P18"]},"#,##0")&"+"',
   "Mid-premium (judgement; 18–19% price hikes passed in Q4 FY26)", f'="Scale: "&TEXT(\'4_Analysis\'!F{A["Polycab"]}/LARGE(\'4_Analysis\'!F{a_first}:F{a_last},2),"0.0")&"x next listed peer (TTM W&C); 30–31% of organised market"',
   "Q2 FY27 volume only mid-to-high single digits (company call); reported dealer/outlet counts fell vs FY25"],
 "KEI": [f"={FR['K1']}", f"={FR['K1']}*{FR['K2']}", f"='4_Analysis'!D{A['KEI']}",
   "EHV (up to 400 kV), HT/LT power cables, house wires (Homecab)", f'="Dealer/distributor "&TEXT({FR["K3"]},"0.0%")&" of sales (Q2 FY27) vs "&TEXT({FR["K4"]},"0.0%")&" a year ago"',
   f'=TEXT({FR["K5"]},"#,##0")&" active dealers"', "NOT FOUND", "Mid (judgement)", "EHV capability; fast retail shift",
   "Exports volatile (Q1 FY27 exports −7%); no volume disclosure"],
 "RR Kabel": [f"={FR['R1']}", f"={FR['R2']}", f"='4_Analysis'!D{A['RR Kabel']}",
   "House & industrial wires, power cables; FMEG; India's largest W&C exporter", "Mostly retail/channel (house wires) + exports",
   "NOT FOUND (retailer count not in sources checked)", f'="RR Connect; "&TEXT({FR["R5"]},"#,##0")&"+ electricians (secondary)"',
   "Mid (judgement)", "Among the fastest W&C value growth (H1 FY27 +55%); largest electrician programme", "Volume outlook cut to 14–15%; FMEG back in loss (Q2 FY27)"],
 "Havells": [f"={FR['H1']}", f"={FR['H2']}", f"='4_Analysis'!D{A['Havells']}",
   "Diversified FMEG; Cables segment (power cables + domestic wires)", "Retail-led consumer brand; cables growth led by industrial/power cables",
   f'="~"&TEXT({FR["H4"]},"#,##0")&" dealers (all products)"', "NOT FOUND (scheme-level programmes only)", "Premium (judgement)",
   "Brand trust; cables now largest segment", "Domestic wires slight degrowth Q4 FY26; flat C&W volume Q1 FY27"],
 "Finolex": [f"={FR['N1']}", f"={FR['N2']}", f"='4_Analysis'!D{A['Finolex']}",
   "Electrical wires (house, agri, auto, solar), communication cables/OFC", "Retail/distributor-led",
   f'=TEXT({FR["N3"]},"#,##0")&" distributors; "&TEXT({FR["N4"]},"#,##0")&"+ retailers (undated)"', "NOT FOUND", "Premium-mid (judgement)",
   "House-wire brand recall; strong margins", "Building-wire volume only low single digits (Q2 FY27)"],
 "Ultravolt": ["NOT FOUND (launched 3 Sep 2026)", "NOT FOUND", "NOT FOUND", "Home wires, flexible wires, cables, conduits; Jhagadia (Gujarat) plant",
   "Retail-led plan", f'="Target "&TEXT({FR["V3"]},"#,##0")&"+ retailers + "&TEXT({FR["V4"]},"#,##0")&"+ UBS outlets"', "NOT FOUND",
   "NOT FOUND (not observed)", f'="₹"&TEXT({FR["V2"]},"#,##0")&" Cr backing; No.2 wires capacity at launch; cement-dealer access"',
   "No brand history or electrician base in wires"],
}
NOTE = {
 "Polycab": ["1_Facts P1", "1_Facts P3 (AR, primary)", "4_Analysis A (H1 reported)", "Polycab AR 2025-26 C&W page", "T&D India, Q2 FY27", "1_Facts P13–P14 (AR)", "1_Facts P17–P18 (AR)", "Judgement + 1_Facts P12", "4_Analysis A/C", "1_Facts P15–P16, P21 (NSE transcript)"],
 "KEI": ["1_Facts K1", "1_Facts K1×K2 (derived)", "4_Analysis A", "FundsIndia desk", "1_Facts K3–K4", "1_Facts K5", "Not found", "Judgement", "Q1 FY27 call (EHV ₹186 Cr)", "FundsIndia desk / K7"],
 "RR Kabel": ["1_Facts R1", "1_Facts R2", "4_Analysis A", "Company site / results", "Results releases", "Not found", "1_Facts R5", "Judgement", "4_Analysis A", "1_Facts R3; Cofacto Q2 call"],
 "Havells": ["1_Facts H1 (primary)", "1_Facts H2 (primary)", "4_Analysis A", "Havells Information Update", "Q4 FY26 call (primary)", "1_Facts H4", "Not found", "Judgement", "Q4 FY26 update", "Q4 FY26 & Q1 FY27 calls"],
 "Finolex": ["1_Facts N1", "1_Facts N2", "4_Analysis A", "Company site", "Company site", "1_Facts N3–N4", "Not found", "Judgement", "Q2 FY27 results", "Cofacto Q2 FY27 call"],
 "Ultravolt": ["—", "—", "—", "ABG / Energetica", "ABG press release", "1_Facts V3–V4 (primary)", "Not found", "1_Facts V6", "1_Facts V2", "Judgement"],
}
for i, d in enumerate(dims10):
    rr = 5 + i
    mx.cell(row=rr, column=1, value=d).font = BOLD
    mx.cell(row=rr + 13, column=1, value=d).font = BOLD
    for j, b in enumerate(BRANDS):
        v = MAT[b][i]
        c = mx.cell(row=rr, column=2 + j, value=v); c.alignment = WRAP; c.border = BOX
        if isinstance(v, str) and v.startswith("="):
            c.font = GRN
            c.number_format = PCT if i == 2 else CR
        elif isinstance(v, str) and v.startswith("NOT FOUND"):
            c.font = Font(name=F, color="C00000", size=10)
        else:
            c.font = BLK
        n = mx.cell(row=rr + 13, column=2 + j, value=NOTE[b][i]); n.font = SUB; n.alignment = WRAP; n.border = BOX
hdr(mx, 17, ["Source note"] + BRANDS, fill=SFILL)
mx.cell(row=29, column=1, value="CHECK: cells filled or NOT FOUND (empty cells → should be 0)").font = BOLD
mx.cell(row=29, column=2, value="=COUNTBLANK(B5:G14)")
MATCHK = "'3_Matrix'!$B$29"
widths(mx, [26, 30, 28, 28, 28, 28, 30])
for rr in range(5, 15): mx.row_dimensions[rr].height = 48
mx.freeze_panes = "B5"
# add matrix check to analysis checks
an.insert_rows(ALLCHK)
an.cell(row=ALLCHK, column=1, value="3_Matrix: no blank cells")
an.cell(row=ALLCHK, column=2, value=f"={MATCHK}=0")
an.cell(row=ALLCHK + 1, column=2, value=f"=AND(B{ck_first}:B{ALLCHK})").font = BOLD

# ---------------------------------------------------------------- 5_Survey
sv = wb.create_sheet("5_Survey")
sv["A1"] = "5_Survey (optional) — 10 electrical shops, Mangalore / Udupi"; sv["A1"].font = TITLE
sv["A2"] = ("Legend: fill ONLY the yellow cells, one shop per row. Grey row 5 is an EXAMPLE and is excluded from every summary. "
            "Leave a cell empty if the shop did not answer — never fill answers yourself. Prices in ₹ per 90 m coil of 1.5 sq mm FR house wire.")
sv["A2"].font = SUB; sv.merge_cells("A2:R2"); sv["A2"].alignment = WRAP; sv.row_dimensions[2].height = 30
scols = ["Shop #", "Shop name", "Town", "Date", "Q1 Top brand", "Q1 Second brand", "Q2 Brand electricians ask for", "Q2 Why",
         "Q3 Price Polycab (₹)", "Q3 Price Havells (₹)", "Q3 Price Finolex (₹)", "Q3 Price RR Kabel (₹)", "Q3 Price KEI (₹)",
         "Q4 Credit days", "Q4 Credit from which brand", "Q5 Offered Ultravolt? (Y/N)", "Q5 Ultravolt price (₹)", "Notes"]
hdr(sv, 4, scols)
example = ["EX", "Example Electricals (EXAMPLE – not real data)", "Mangalore", "2026-12-02", "Polycab", "Finolex", "Finolex",
           "Electrician trusts it for FR wire", 1850, 2100, 2000, 1750, 1800, 30, "Polycab", "Y", 1600, "EXAMPLE ROW — excluded"]
for col, v in enumerate(example, 1):
    c = sv.cell(row=5, column=col, value=v); c.fill = GREY; c.font = Font(name=F, italic=True, size=10, color="595959"); c.border = BOX
brands_list = '"Polycab,Havells,Finolex,RR Kabel,KEI,Ultravolt,Anchor,V-Guard,Other"'
towns = '"Mangalore,Udupi,Other"'
dv_b = DataValidation(type="list", formula1=brands_list, allow_blank=True)
dv_t = DataValidation(type="list", formula1=towns, allow_blank=True)
dv_y = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
for dv in (dv_b, dv_t, dv_y): sv.add_data_validation(dv)
for rr in range(6, 16):
    sv.cell(row=rr, column=1, value=rr - 5).font = BLK
    for col in range(2, 19):
        c = sv.cell(row=rr, column=col); c.fill = YEL; c.font = BLUE; c.border = BOX
        if 9 <= col <= 13 or col == 17: c.number_format = '#,##0'
    dv_t.add(f"C{rr}")
    for col in "EFGO": dv_b.add(f"{col}{rr}")
    dv_y.add(f"P{rr}")
r = 18
sv.cell(row=r, column=1, value="Summary (rows 6–15 only)").font = BOLD; r += 1
hdr(sv, r, ["Brand", "Times named top brand (Q1)", "Times electricians ask for (Q2)", "Average price (₹)", "Price gap vs Polycab", "Responses with price"], fill=SFILL)
r += 1
price_col = {"Polycab": "I", "Havells": "J", "Finolex": "K", "RR Kabel": "L", "KEI": "M", "Ultravolt": "Q"}
s_first = r
for b in ["Polycab", "Havells", "Finolex", "RR Kabel", "KEI", "Ultravolt"]:
    pc = price_col[b]
    sv.cell(row=r, column=1, value=b)
    sv.cell(row=r, column=2, value=f'=COUNTIF($E$6:$E$15,"{b}")')
    sv.cell(row=r, column=3, value=f'=COUNTIF($G$6:$G$15,"{b}")')
    sv.cell(row=r, column=4, value=f'=IF(COUNT({pc}6:{pc}15)=0,"no data",AVERAGE({pc}6:{pc}15))').number_format = '#,##0'
    sv.cell(row=r, column=5, value=f'=IF(OR(ISTEXT(D{r}),ISTEXT($D${s_first})),"no data",D{r}/$D${s_first}-1)').number_format = PCT
    sv.cell(row=r, column=6, value=f"=COUNT({pc}6:{pc}15)")
    r += 1
r += 1
sv.cell(row=r, column=1, value="Shops surveyed"); sv.cell(row=r, column=2, value='=COUNTA(B6:B15)'); r += 1
sv.cell(row=r, column=1, value="Shops offered Ultravolt"); sv.cell(row=r, column=2, value='=COUNTIF(P6:P15,"Y")'); r += 1
sv.cell(row=r, column=1, value="Average credit days"); sv.cell(row=r, column=2, value='=IF(COUNT(N6:N15)=0,"no data",AVERAGE(N6:N15))'); r += 1
sv.cell(row=r, column=1, value="CHECK: survey status").font = BOLD
sv.cell(row=r, column=2, value='=IF(COUNTA(B6:B15)=0,"Survey not done — remove all survey claims",IF(COUNTA(B6:B15)<10,"Incomplete: "&COUNTA(B6:B15)&" of 10","Complete"))')
widths(sv, [7, 28, 11, 11, 12, 12, 14, 24, 11, 11, 11, 11, 11, 9, 13, 12, 12, 26])
sv.freeze_panes = "B5"

# fonts everywhere default Arial
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and (c.font is None or c.font.name != F):
                c.font = Font(name=F, size=10, bold=c.font.bold if c.font else False, color=c.font.color if c.font else None)

wb.move_sheet("3_Matrix", offset=0)
order = ["1_Facts", "2_Quarterly_Panel", "3_Matrix", "4_Analysis", "5_Survey"]
wb._sheets = [wb[n] for n in order]
wb.save(OUT)
print("saved", OUT)
import json
json.dump({"A": A, "VVROW": VVROW, "RISK": RISK, "RISKP": RISKP, "WROW": WROW, "RANKROW": RANKROW, "EQROW": EQROW,
           "EQRANK": EQRANK, "pos": [pos_first, pos_last], "sens": [sens_first, sens_last], "UVREV": UVREV, "ALLCHK": ALLCHK + 1,
           "ORG3": ORG3, "HW3": HW3, "M": M, "a": [a_first, a_last]}, open("/home/claude/build/model_map.json", "w"))
