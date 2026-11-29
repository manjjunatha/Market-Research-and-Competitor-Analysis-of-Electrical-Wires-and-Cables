"""3-minute captioned explainer (What / Why / How / Where) — silent, voice-over script burned in as captions."""
import subprocess, textwrap, json, os
from PIL import Image, ImageDraw, ImageFont
from nums import N, inr
from openpyxl import load_workbook

V = "/tmp/vid/"; OUT = "/home/claude/build/outputs/Wires_Cables_Explainer_3min.mp4"
W, H = 1920, 1080
FB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"; FR = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
cap_font = ImageFont.truetype(FR, 38); tag_font = ImageFont.truetype(FB, 30)
p = lambda x, d=1: f"{x*100:.{d}f}%"
cr = lambda x: f"₹{inr(x)} crore"

# ---- extra frames: process flow + model screens
def flow():
    im = Image.new("RGB", (W, H), "#2F3B45"); d = ImageDraw.Draw(im)
    d.text((110, 110), "How I built it", font=ImageFont.truetype(FB, 64), fill="white")
    steps = ["Company\nfilings", "1_Facts\nsourced inputs", "2_Quarterly\nPanel", "Value vs\nvolume", "3_Matrix\n6 × 10", "Positioning\nmap", "Ultravolt\nscenarios"]
    x = 80; y = 420; bw = 200
    f = ImageFont.truetype(FB, 25)
    for i, s in enumerate(steps):
        col = "#C0661B" if i in (3, 6) else "#3F4E5A"
        d.rounded_rectangle([x, y, x + bw, y + 200], 22, fill=col)
        d.multiline_text((x + bw / 2, y + 100), s, font=f, fill="white", anchor="mm", align="center")
        if i < len(steps) - 1:
            d.polygon([(x + bw + 12, y + 85), (x + bw + 38, y + 100), (x + bw + 12, y + 115)], fill="#F3D9C2")
        x += bw + 40
    d.text((110, 700), "Public, free sources only · every assumption labelled · NOT FOUND instead of guesses", font=ImageFont.truetype(FR, 34), fill="#F3D9C2")
    im.save(V + "flow.png")

def table_frame(title, sub, header, rows, name, widths):
    im = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(im)
    d.text((90, 70), title, font=ImageFont.truetype(FB, 50), fill="#2F3B45")
    d.text((90, 140), sub, font=ImageFont.truetype(FR, 30), fill="#5B636B")
    f = ImageFont.truetype(FR, 28); fb = ImageFont.truetype(FB, 28)
    y = 220; x0 = 90
    d.rectangle([x0, y, x0 + sum(widths), y + 60], fill="#2F3B45")
    x = x0
    for h, w in zip(header, widths):
        d.text((x + 12, y + 30), h, font=fb, fill="white", anchor="lm"); x += w
    y += 60
    for k, r in enumerate(rows):
        if k % 2: d.rectangle([x0, y, x0 + sum(widths), y + 62], fill="#F3F4F5")
        x = x0
        for j, (v, w) in enumerate(zip(r, widths)):
            col = "#0000FF" if (j == 2 and name == "facts") else ("#C0661B" if j in (5,) and name == "vv" else "#1F2328")
            d.text((x + 12, y + 31), str(v), font=f, fill=col, anchor="lm"); x += w
        y += 62
    im.save(V + name + ".png")

flow()
wb = load_workbook("/home/claude/build/model/Wires_Cables_Competitor_Model.xlsx", data_only=True)
fx = wb["1_Facts"]
want = ["M1", "M4", "P3", "P4", "P24", "P21", "K3", "V2", "V6"]
rows = []
for r in range(5, fx.max_row + 1):
    if fx.cell(r, 1).value in want:
        v = fx.cell(r, 3).value; u = fx.cell(r, 4).value
        vs = (f"{v:.1%}" if u == "%" else f"{inr(v, 1 if isinstance(v, float) and v % 1 else 0)}") if isinstance(v, (int, float)) else v
        rows.append([fx.cell(r, 1).value, fx.cell(r, 2).value.replace(" (low)","")[:40], vs, u or "", fx.cell(r, 10).value or "", (fx.cell(r, 6).value or "")[:30]])
table_frame("Model tab 1_Facts", "Every number has a source URL, date and a Primary / Secondary flag", ["ID", "Input", "Value", "Unit", "Type", "Source"], rows, "facts", [90, 660, 190, 100, 170, 500])
an = wb["4_Analysis"]; mp = json.load(open("/home/claude/build/model_map.json"))
vrows = []
for name, r in [(k, mp["VVROW"][k]) for k in ["Havells Q2 FY25", "RR Kabel Q3 FY26", "Finolex Q3 FY26 (basis mismatch)", "Polycab Q1 FY27", "Polycab Q2 FY27", "RR Kabel Q2 FY27", "Havells Q2 FY27", "KEI (any period)"]]:
    if an.cell(r, 2).value == "NOT FOUND":
        vrows.append([name, "NOT FOUND", "", "", "", "—"]); continue
    vrows.append([name, p(an.cell(r, 2).value), p(an.cell(r, 3).value, 0), p(an.cell(r, 4).value, 0), p(an.cell(r, 5).value, 0), f"{an.cell(r, 6).value:.1f} pp"])
table_frame("Model tab 4_Analysis — value vs volume", "Price/mix effect = value growth − volume growth (live formulas)", ["Company / period", "Value growth", "Vol. low", "Vol. high", "Vol. used", "Price / mix"], vrows, "vv", [620, 250, 200, 200, 200, 260])

# ---- segments: (image, seconds, section tag, caption)
S = lambda n: V + f"slide-{n:02d}.png"
seg = [
 (S(1), 15, "HOOK", f"Polycab's wire sales grew 47% last quarter. But did it actually sell much more wire? And a ₹1,800 crore rival just arrived."),
 (S(4), 15, "WHAT", "This project compares six wire and cable brands — Polycab, KEI, RR Kabel, Havells, Finolex and the new entrant Ultravolt — on the same ten dimensions."),
 (S(4), 15, "WHAT", "The question a sales head would ask: where is Polycab's lead safe, where is it exposed, and what should the field team do next quarter?"),
 (S(3), 12, "WHY", f"The market is {cr(N['mkt26'])} and could reach {cr(N['mkt31'])} by FY31. Branded players already sell {p(N['org26'])} of it."),
 (S(5), 11, "WHY", f"Polycab leads with {N['pc_os_lo']:.0%}–{N['pc_os_hi']:.0%} of the branded market, growing 24% a year since FY22 — almost double the industry."),
 (S(8), 12, "WHY", f"Now UltraTech's Ultravolt is targeting {inr(N['uv_ret'])}+ retailers through {inr(N['uv_ubs'])}+ building-material outlets. That is a sales-team problem."),
 (V + "flow.png", 8, "HOW", "I took every number from company filings and results, logged its source, and built a five-tab Excel model with live formulas."),
 (V + "facts.png", 8, "HOW", "Each input has a source, a date and a Primary or Secondary flag. Anything I could not find is marked NOT FOUND — never guessed."),
 (S(6), 10, "HOW", f"A quarterly panel shows the revenue jump: Polycab's wire and cable sales rose by about ₹{inr(N['q2gain'])} crore in one year."),
 (V + "vv.png", 6, "HOW", "Then the key step: split value growth into volume growth and price."),
 (S(7), 14, "HOW", f"Of Polycab's {p(N['pc_g'],0)} growth in Q2 FY27, about {N['pc_pm']:.0f} percentage points is price and mix. Real volume grew only {N['pc_vlo']:.0%}–{N['pc_vhi']:.0%}. It is copper, not demand."),
 (S(9), 12, "HOW", "A positioning map — my judgement, labelled as an assumption — puts Ultravolt in the crowded retail-led corner."),
 (S(10), 12, "HOW", f"Assumed scenarios: in the base case, about {cr(N['risk'][1])} a year of Polycab sales is at risk — small in rupees, real at the shop counter."),
 (S(12), 15, "WHERE", "Data: company filings, annual reports and exchange documents. Use: sales planning and channel strategy. Find it on my GitHub and LinkedIn."),
 (S(2), 15, "WHERE", "Biggest risk: mistaking copper for share gain. My 3 actions: track coils not rupees, defend counters near cement outlets, lock in electricians."),
]
assert sum(s[1] for s in seg) == 180, sum(s[1] for s in seg)

frames = []
for i, (img, sec, tag, cap) in enumerate(seg):
    base = Image.open(img).convert("RGB").resize((W, H))
    band = Image.new("RGBA", (W, 200), (20, 24, 28, 225))
    base.paste(band, (0, H - 200), band)
    d = ImageDraw.Draw(base)
    d.rounded_rectangle([60, H - 182, 60 + 24 + d.textlength(tag, font=tag_font), H - 138], 10, fill="#C0661B")
    d.text((72, H - 160), tag, font=tag_font, fill="white", anchor="lm")
    lines = textwrap.wrap(cap, 88)
    for k, ln in enumerate(lines[:3]):
        d.text((60, H - 122 + k * 46), ln, font=cap_font, fill="white")
    fn = V + f"f{i:02d}.png"; base.save(fn); frames.append((fn, sec))

with open(V + "list.txt", "w") as f:
    for fn, sec in frames:
        f.write(f"file '{fn}'\nduration {sec}\n")
    f.write(f"file '{frames[-1][0]}'\n")
subprocess.run(["ffmpeg", "-y", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", V + "list.txt", "-vf", "fps=25,format=yuv420p",
                "-c:v", "libx264", "-preset", "veryfast", "-crf", "23", "-movflags", "+faststart", OUT], check=True)
print("video written")
json.dump([[os.path.basename(s[0]), s[1], s[2], s[3]] for s in seg], open("/home/claude/build/video_segments.json", "w"), ensure_ascii=False, indent=1)
