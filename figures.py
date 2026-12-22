"""Figures for the full paper.

Usage: python3 figures.py ../results/numbers.json ../data/trial_data.xlsx ../results

Main figures. JAMA Network redraws these in house style; they are submitted as vector PDF with no title inside the
figure (titles and legends are in the manuscript), and also written as 600-dpi PNG for viewing.
Figure 1  characteristics reported, analyzed, and examined for a difference in effect: 3 ordered steps on one blue
          ramp, light to dark, each at least 3:1 against white and distinct in grayscale (CIE L* 60, 39, 17)
Figure 2  discussion of equity and analyses by sociodemographic characteristic, all trials and live clinical care

Supplement figures. Online-only figures are published as supplied, so they are drawn at the 6.5-in text width of
Supplement 1 with all text at 10 pt (JAMA Network supplement format) and run over 2 pages each. Each page is written
as PDF (vector) and as 600-dpi PNG; Supplement_1.docx embeds the PNG at 6.5 in.
eFigure 1 flow of records and reports
eFigure 2 trial-by-trial map of what each report gave, in 2 parts (trials 1-45 and 46-86 of the sorted list)

Font: Arial where installed, else Liberation Sans (metric-compatible with Arial), else DejaVu Sans.
"""
import json
import sys
import unicodedata

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from matplotlib import font_manager
from matplotlib.patches import Rectangle
from PIL import Image

R = json.load(open(sys.argv[1]))
WORKBOOK, OUT = sys.argv[2], sys.argv[3]
N = R["n"]
INK, INK2, MUTED = "#0b0b0b", "#52514e", "#77756f"
BLUE_L, BLUE_M, BLUE_D = "#5592da", "#1d5aa8", "#0b2a52"
_have = {f.name for f in font_manager.fontManager.ttflist}
fam = next(f for f in ("Arial", "Liberation Sans", "DejaVu Sans") if f in _have)
plt.rcParams.update({"font.family": fam, "font.size": 8, "pdf.fonttype": 42, "ps.fonttype": 42,
                     "axes.linewidth": 0.6, "savefig.facecolor": "white"})
FS, FS_S = 8, 7          # main figures: labels 8 pt; ticks, counts and legend 7 pt (figures 6.9 in wide)
EF_W, EF_FS = 6.5, 10    # supplement figures: 6.5 in wide, all text 10 pt

ATTRS = ["Sex or gender", "Age", "Education", "Race or ethnicity", "Socioeconomic status", "Place of residence",
         "Health or digital literacy", "Language", "Disability"]

_MEAS = plt.figure(figsize=(1, 1))
_REND = _MEAS.canvas.get_renderer()


def akey(name):
    """Alphabetical sort key that ignores diacritics."""
    s = str(name).replace("\u0131", "i").replace("\u0130", "I")
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c)).lower()


def text_w(s, size=EF_FS, weight="normal"):
    """Width of one line of text, in inches."""
    t = _MEAS.text(0, 0, s, fontsize=size, fontweight=weight)
    w = t.get_window_extent(_REND).width / _MEAS.dpi
    t.remove()
    return w


def wrap(s, width, size=EF_FS):
    """Greedy word wrap to a width in inches."""
    lines, cur = [], ""
    for w in s.split(" "):
        cand = f"{cur} {w}" if cur else w
        if cur and text_w(cand, size) > width:
            lines.append(cur)
            cur = w
        else:
            cur = cand
    lines.append(cur)
    return lines


def style_axis(ax, label):
    ax.set_xlim(0, 100)
    ax.set_xticks([0, 20, 40, 60, 80, 100])
    ax.set_xticklabels(["0", "20", "40", "60", "80", "100"], fontsize=FS_S, color=INK)
    ax.set_xlabel(label, fontsize=FS, color=INK, labelpad=4)
    ax.tick_params(axis="y", length=0, pad=5)
    ax.tick_params(axis="x", length=3, width=0.6, color=INK2, pad=2)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("left", "bottom"):
        ax.spines[s].set_color(INK2)
        ax.spines[s].set_linewidth(0.6)


def save(fig, name, dpi=600):
    fig.savefig(f"{OUT}/{name}.pdf")
    fig.savefig(f"{OUT}/{name}.png", dpi=dpi)
    plt.close(fig)
    with Image.open(f"{OUT}/{name}.png") as im:            # RGB, as JAMA asks, without the alpha channel
        rgb = im.convert("RGB")
    rgb.save(f"{OUT}/{name}.png", dpi=(dpi, dpi))
    print("wrote", name)


# ------------------------------------------------------------------------------------------------------------ Figure 1
def figure1():
    stages = [("rep_", "Distribution of participants reported", BLUE_L),
              ("an_", "Any outcome analyzed by the characteristic", BLUE_M),
              ("em_", "Difference in intervention effect examined", BLUE_D)]
    attrs = sorted(ATTRS, key=lambda a: (-R[f"rep_{a}|all"]["k"], ATTRS.index(a)))
    fig = plt.figure(figsize=(6.9, 3.9))
    ax = fig.add_axes([0.235, 0.135, 0.725, 0.84])
    ax.set_ylim(len(attrs) - 0.5, -0.5)
    style_axis(ax, f"Trials, % (N = {N})")
    thick, gap = 0.22, 0.055
    offs = [-(thick + gap), 0.0, thick + gap]
    for i, a in enumerate(attrs):
        for (pre, _, color), off in zip(stages, offs):
            v = R[f"{pre}{a}|all"]
            x = 100.0 * v["k"] / N
            if x > 0:
                ax.barh(i + off, x, height=thick, color=color, edgecolor="none", linewidth=0, zorder=3)
            ax.text(x + 1.0, i + off, f'{v["k"]}', va="center", ha="left", fontsize=FS_S, color=INK2, zorder=5)
    ax.set_yticks(range(len(attrs)))
    ax.set_yticklabels(attrs, fontsize=FS, color=INK)
    keys = [Rectangle((0, 0), 1, 1, facecolor=c, edgecolor="none") for _, _, c in stages]
    ax.legend(keys, [lab for _, lab, _ in stages], loc="lower right", frameon=False, fontsize=FS_S,
              handlelength=1.3, handleheight=0.9, handletextpad=0.6, labelspacing=0.45, borderaxespad=0.3)
    save(fig, "Figure_1")
    return [(a, *[R[f"{pre}{a}|all"]["k"] for pre, _, _ in stages]) for a in attrs]


# ------------------------------------------------------------------------------------------------------------ Figure 2
F2 = [("eq", "Equity, bias, or\nrepresentativeness discussed"),
      ("sd", "Any outcome analyzed by a\nsociodemographic characteristic"),
      ("em", "Difference in intervention\neffect examined"),
      ("it", "Test of interaction reported"),
      ("emdiff", "Difference in effect described"),
      ("presp", "Analysis prespecified")]


def figure2():
    fig = plt.figure(figsize=(6.9, 2.95))
    panels = [("all", "A", f"All trials (N = {N})", [0.285, 0.185, 0.31, 0.70]),
              ("live", "B", f"Live clinical care (n = {R['n_live']})", [0.655, 0.185, 0.31, 0.70])]
    out = []
    for sub, letter, title, box in panels:
        ax = fig.add_axes(box)
        ax.set_ylim(len(F2) - 0.5, -0.5)
        style_axis(ax, "Trials, %")
        for i, (key, _) in enumerate(F2):
            v = R[f"{key}|{sub}"]
            x = 100.0 * v["k"] / v["n"]
            if x > 0:
                ax.barh(i, x, height=0.5, color=BLUE_M, edgecolor="none", linewidth=0, zorder=3)
            ax.text(x + 1.5, i, f'{v["k"]}', va="center", ha="left", fontsize=FS_S, color=INK2, zorder=5)
            out.append((sub, key, v["k"], v["n"]))
        ax.set_yticks(range(len(F2)))
        ax.set_yticklabels([lab for _, lab in F2] if sub == "all" else [""] * len(F2), fontsize=FS, color=INK,
                           linespacing=1.05)
        # panel letter bold, title regular, left-aligned on the panel
        ax.annotate(letter, xy=(0, 1), xycoords="axes fraction", xytext=(0, 7), textcoords="offset points",
                    fontsize=FS + 1, fontweight="bold", color=INK, ha="left", va="baseline")
        ax.annotate(title, xy=(0, 1), xycoords="axes fraction", xytext=(11, 7), textcoords="offset points",
                    fontsize=FS, color=INK, ha="left", va="baseline")
    save(fig, "Figure_2")
    return out


# ----------------------------------------------------------------------------------------------------------- eFigure 1
FLOW = {"identified": 11740, "pubmed": 7208, "embase": 3001, "central": 1426, "other": 105, "duplicates": 1961,
        "screened": 9779, "excluded_screen": 9409, "sought": 370, "not_retrieved": 25, "assessed": 345, "excluded": 212,
        "met_other": 133,
        "reasons": [("Not identified as a generative language model", 110), ("Preprint", 29),
                    ("Model in all arms or no arm without the model", 16), ("Not a randomized comparison", 14),
                    ("Not care delivery", 14), ("Conference abstract", 11), ("No participant allocated to the model", 6),
                    ("Comparison does not isolate the model", 5), ("Protocol without results", 4),
                    ("Outside clinical medicine", 2), ("Further report of an included trial", 1)]}
assert FLOW["pubmed"] + FLOW["embase"] + FLOW["central"] + FLOW["other"] == FLOW["identified"]
assert FLOW["identified"] - FLOW["duplicates"] == FLOW["screened"]
assert FLOW["screened"] - FLOW["excluded_screen"] == FLOW["sought"]
assert FLOW["sought"] - FLOW["not_retrieved"] == FLOW["assessed"]
assert FLOW["assessed"] - FLOW["excluded"] == FLOW["met_other"]
assert sum(n for _, n in FLOW["reasons"]) == FLOW["excluded"]
# Restriction to clinical medicine, applied to the trials that met the other criteria
_wb = openpyxl.load_workbook(WORKBOOK, read_only=True)
_inc = [r[0] for r in _wb["Included"].iter_rows(min_row=2, values_only=True) if r[0]]
_exc = [r[0] for r in _wb["Outside_clinical_medicine"].iter_rows(min_row=2, values_only=True) if r[0]]
assert len(_inc) == N and len(_inc) + len(_exc) == FLOW["met_other"]

LH = EF_FS * 1.25 / 72          # line pitch in flow boxes, in
PADX, PADV, SUBIND = 0.09, 0.07, 0.12


def box_lines(rows, w):
    """rows: (kind, number, text), kind main | sub | note. Returns lines, each a list of (x offset, text, ha)."""
    inner = w - 2 * PADX
    nums = [str(n) for k, n, _ in rows if k == "sub"]
    numw = max((text_w(s) for s in nums), default=0.0)
    tx = SUBIND + numw + 0.07 if nums else 0.0
    lines = []
    for kind, num, text in rows:
        if kind == "main":
            lines += [[(0.0, ln, "left")] for ln in wrap(f"{num} {text}", inner)]
        else:
            for j, ln in enumerate(wrap(text, inner - tx)):
                seg = [(tx, ln, "left")]
                if j == 0 and kind == "sub":
                    seg.insert(0, (SUBIND + numw, str(num), "right"))
                lines.append(seg)
    return lines


def flow_layout(steps, TOP=0.03):
    """steps: (left rows, right rows or None), top to bottom. Returns drawing operations and height (in, from top)."""
    LX, LW, RX, RW = 0.03, 2.78, 3.22, 3.25
    VGAP = 0.27
    ops, prev_bottom, right_bottom = [], None, TOP - 0.14
    for left_rows, right_rows in steps:
        L = box_lines(left_rows, LW)
        lh = len(L) * LH + 2 * PADV
        top = TOP if prev_bottom is None else prev_bottom + VGAP
        if right_rows:
            Rl = box_lines(right_rows, RW)
            rh = len(Rl) * LH + 2 * PADV
            rtop = max(top + (lh - rh) / 2 if rh < lh else top, right_bottom + 0.14)
            if rtop > top + lh - 0.18:          # keep room for a horizontal arrow: move the left box down
                top = rtop - max(0.0, (lh - rh) / 2)
            ya = (max(top, rtop) + min(top + lh, rtop + rh)) / 2
            ops += [("box", RX, rtop, RW, rh, Rl), ("arrow", LX + LW, ya, RX, ya)]
            right_bottom = rtop + rh
        if prev_bottom is not None:
            ops.append(("arrow", LX + LW / 2, prev_bottom, LX + LW / 2, top))
        ops.append(("box", LX, top, LW, lh, L))
        prev_bottom = top + lh
    return ops, max(prev_bottom, right_bottom) + 0.04


def flow_draw(name, steps):
    ops, H = flow_layout(steps)
    fig = plt.figure(figsize=(EF_W, H))
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, EF_W)
    ax.set_ylim(H, 0)
    ax.axis("off")
    for op in ops:
        if op[0] == "box":
            _, x, y, w, h, lines = op
            ax.add_patch(Rectangle((x, y), w, h, facecolor="white", edgecolor=INK2, lw=0.8, zorder=2))
            for i, segs in enumerate(lines):
                for dx, txt, ha in segs:
                    ax.text(x + PADX + dx, y + PADV + (i + 0.5) * LH, txt, ha=ha, va="center", fontsize=EF_FS,
                            color=INK, zorder=3)
        else:
            _, x0, y0, x1, y1 = op
            ax.annotate("", xy=(x1, y1), xytext=(x0, y0),
                        arrowprops=dict(arrowstyle="-|>", color=INK2, lw=0.8, shrinkA=0, shrinkB=0,
                                        mutation_scale=10), zorder=1)
    save(fig, name)
    return H


def efigure1():
    f = lambda v: f"{v:,}".replace(",", " ") if v >= 10000 else str(v)
    main = lambda n, t: ("main", f(n), t)
    sub = lambda n, t: ("sub", f(n), t)
    steps = [
        ([main(FLOW["identified"], "Records identified"), sub(FLOW["pubmed"], "PubMed"), sub(FLOW["embase"], "Embase"),
          sub(FLOW["central"], "CENTRAL"), sub(FLOW["other"], "Other sources")],
         [main(FLOW["duplicates"], "Duplicate records removed")]),
        ([main(FLOW["screened"], "Records screened")], [main(FLOW["excluded_screen"], "Records excluded")]),
        ([main(FLOW["sought"], "Reports sought for retrieval")], [main(FLOW["not_retrieved"], "Reports not retrieved")]),
        ([main(FLOW["assessed"], "Reports assessed for eligibility")],
         [main(FLOW["excluded"], "Reports excluded")] + [sub(n, r) for r, n in FLOW["reasons"]]),
        ([main(FLOW["met_other"], "Trials that met the other eligibility criteria")],
         [main(len(_exc), "Trials outside clinical medicine excluded")]),
        ([main(N, "Trials in clinical medicine included")], None)]
    return [flow_draw("eFigure_1", steps)]


# ----------------------------------------------------------------------------------------------------------- eFigure 2
def efigure2():
    ws = openpyxl.load_workbook(WORKBOOK)["Included"]
    hdr = [c.value for c in ws[1]]
    T = [dict(zip(hdr, [c.value for c in r])) for r in ws.iter_rows(min_row=2) if r[0].value]
    Y = lambda t, k: str(t.get(k)).strip() == "Yes"
    col = lambda a: "Reported_" + a.replace(" ", "_").replace("-", "_")
    order = ["Age", "Sex or gender", "Race or ethnicity", "Education", "Socioeconomic status", "Place of residence",
             "Language", "Health or digital literacy", "Disability"]
    cols = [(a, (lambda a: lambda t: Y(t, col(a)))(a)) for a in order] + [
        ("Any outcome analyzed", lambda t: Y(t, "SD_analysis")),
        ("Difference in effect examined", lambda t: Y(t, "SD_effect_modification")),
        ("Test of interaction", lambda t: Y(t, "SD_effect_modification") and Y(t, "SD_interaction_test")),
        ("Prespecified", lambda t: Y(t, "SD_effect_modification") and Y(t, "SD_prespecified")),
        ("Equity discussed", lambda t: Y(t, "Equity_discussed"))]
    pub = lambda t: t["Participant_population"] in ("Patients or public", "Both")
    T.sort(key=lambda t: (not pub(t), akey(t["First_author"]), int(t["Year"])))
    assert sum(map(pub, T)) == R["n_pub"] and len(T) - R["n_pub"] == R["n_hp"]
    labels = [f'{t["First_author"]} {t["Year"]}' for t in T]
    short = {"Nature Medicine": "Nat Med", "iScience": "iScience", "JAMA Network Open": "JAMA Netw Open",
             "JMIR Formative Research": "JMIR Form Res", "Journal of Translational Medicine": "J Transl Med",
             "npj Digital Medicine": "NPJ Digit Med", "Obesity Surgery": "Obes Surg"}
    name = lambda t: (f'{t["First_author"]} {t["Year"]}' if labels.count(f'{t["First_author"]} {t["Year"]}') == 1
                      else f'{t["First_author"]} {t["Year"]} ({short.get(t["Journal"], t["Journal"])})')
    lab = {id(t): name(t) + ("" if pub(t) else "*") for t in T}
    P, RP, CS, GG = 0.30, 0.142, 0.112, 0.14    # column pitch, row pitch, square side, gap between groups (in)
    x0 = 0.03 + max(text_w(s) for s in lab.values()) + 0.12
    cx = lambda j: x0 + (j + 0.5) * P + (GG if j >= len(order) else 0.0)
    assert cx(len(cols) - 1) + P / 2 <= EF_W - 0.03, "eFigure 2 too wide"

    def wrap2(s, limit=1.42):
        """One line, or 2 balanced lines when wider than the limit (in)."""
        if text_w(s) <= limit:
            return [s]
        w = s.split(" ")
        return min(([" ".join(w[:k]), " ".join(w[k:])] for k in range(1, len(w))),
                   key=lambda p: max(text_w(p[0]), text_w(p[1])))
    heads = [wrap2(c) for c, _ in cols]
    for a, b in zip(heads, heads[1:]):
        assert len(a) + len(b) < 4, "adjacent 2-line column labels"
    hdr_h = max(text_w(ln) for h in heads for ln in h) + 0.06
    groups = [(0, len(order) - 1, "Distribution of participants reported"),
              (len(order), len(cols) - 1, "Analysis and discussion")]
    GH, TM, BM, SEP = 0.28, 0.02, 0.03, 0.10   # group-header band, top and bottom margins, gap before the * trials
    cut = 45                                    # rows on the first page; the second also has the gap
    heights = []
    for k, part in enumerate((T[:cut], T[cut:])):
        gap_at = next((i for i, t in enumerate(part) if not pub(t)), None) or None   # gap only within a page
        H = TM + GH + hdr_h + len(part) * RP + (SEP if gap_at else 0.0) + BM
        fig = plt.figure(figsize=(EF_W, H))
        ax = fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(0, EF_W)
        ax.set_ylim(0, H)
        ax.axis("off")
        ytop = H - TM - GH - hdr_h                 # top of the first row
        for j0, j1, txt in groups:
            xa, xb = cx(j0) - P / 2 + 0.03, cx(j1) + P / 2 - 0.03
            ax.text((xa + xb) / 2, H - TM - 0.10, txt, ha="center", va="center", fontsize=EF_FS, color=INK)
            ax.plot([xa, xb], [H - TM - 0.22] * 2, color=INK2, lw=0.6, solid_capstyle="butt")
        for j, h in enumerate(heads):
            ax.text(cx(j), ytop + 0.05, "\n".join(h), rotation=90, ha="center", va="bottom", fontsize=EF_FS,
                    color=INK, multialignment="left", linespacing=1.0)
        for i, t in enumerate(part):
            yc = ytop - (i + 0.5) * RP - (SEP if gap_at is not None and i >= gap_at else 0.0)
            ax.text(0.03, yc, lab[id(t)], ha="left", va="center", fontsize=EF_FS, color=INK)
            for j, (_, fn) in enumerate(cols):
                on = fn(t)
                ax.add_patch(Rectangle((cx(j) - CS / 2, yc - CS / 2), CS, CS, facecolor=BLUE_D if on else "white",
                                       edgecolor=BLUE_D if on else MUTED, lw=0.5))
        save(fig, f"eFigure_2{'AB'[k]}")
        heights.append(round(float(H), 2))
    return len(T), heights


if __name__ == "__main__":
    for row in figure1():
        print("  F1", row)
    for row in figure2():
        print("  F2", row)
    print("  eF1 heights (in)", [round(h, 2) for h in efigure1()])
    n_ef2, h2 = efigure2()
    print("  eF2 trials", n_ef2, "heights (in)", h2)
    plt.close(_MEAS)
