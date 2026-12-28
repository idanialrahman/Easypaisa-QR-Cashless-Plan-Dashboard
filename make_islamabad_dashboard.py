"""
Islamabad Attack Plan - Dashboard image generator.

"Data" sheet ko padh kar 4 dashboard images banata hai:
    1_Overall_Summary.png
    2_Team_Lead_Performance.png
    3_BDO_Performance_Ranking.png
    4_Area_Wise_Deployment.png

Kaise chalana hai (cmd):
    pip install pandas openpyxl matplotlib
    cd /d "D:\\Islamabad Attack Plan DB"
    python make_islamabad_dashboard.py "Islamabad Plan Data.xlsx"

Images "Dashboard Images" naam ke folder mein (Excel file ke saath) save hongi.
Har baar chalane par purani images naye data se replace ho jayengi.

Zaroori: Receiving Date khali = Pending, Receiving Date bhari = Completed (QR Received).
"""

import argparse
import os
import sys
import textwrap
from datetime import datetime

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.patches import FancyBboxPatch, Rectangle, Wedge

# ----------------------------------------------------------------------------
# SETTINGS (yahan se tabdeeli kar sakte hain)
# ----------------------------------------------------------------------------
DEFAULT_FILE = "Islamabad Plan Data.xlsx"
RAW_SHEET = "Data"
DASHBOARD_SHEET = "Dashboard"          # Empty Vinyl yahan se uthaya jata hai
BRAND = "CASHLESS NORTH"
PLAN_NAME = "ISLAMABAD ATTACK PLAN"
PERIOD_START = None                    # jaise "2026-11-10". None = Data sheet ki sab se purani Date
EMPTY_VINYLS = None                    # None = Dashboard sheet se parho, warna yahan number likhen
TOP_N = 15                             # BDO / Area charts mein kitni rows dikhani hain
OUT_FOLDER_NAME = "Dashboard Images"

# ----------------------------------------------------------------------------
# Look & feel
# ----------------------------------------------------------------------------
NAVY = "#1b4272"
GREEN = "#3aab6f"
ORANGE = "#f5a843"
SLATE = "#475569"                      # kam percentage ke liye neutral rang (koi alert colour nahi)
TXT = "#111827"
MUTED = "#4b5563"
BORDER = "#d9e0e8"
BG = "#f2f5f9"
LIGHT = "#d6e4f5"
W, H = 1344, 756
DPI = 150

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Segoe UI", "Arial", "Liberation Sans", "DejaVu Sans"]


# ----------------------------------------------------------------------------
# Data
# ----------------------------------------------------------------------------
def load_data(path):
    df = pd.read_excel(path, sheet_name=RAW_SHEET)
    df.columns = [str(c).strip() for c in df.columns]
    need = ["Seller code", "BDOCode", "Receiving Date", "Area", "Team Lead"]
    missing = [c for c in need if c not in df.columns]
    if missing:
        sys.exit(f"ERROR: Data sheet mein yeh columns nahi mile: {missing}")

    df = df[df["Seller code"].notna()].copy()
    for c in ["Seller code", "BDOCode", "Area", "Team Lead"]:
        df[c] = df[c].astype(str).str.strip()
    df["BDOCode"] = df["BDOCode"].str.upper().replace({"": "N/A", "NAN": "N/A"})
    df["Area"] = df["Area"].replace({"": "Unassigned", "nan": "Unassigned"})
    df["Team Lead"] = df["Team Lead"].replace({"": "Vacant", "nan": "Vacant"})

    rd = df["Receiving Date"]
    df["Received"] = rd.notna() & (rd.astype(str).str.strip() != "")
    df["RecvDate"] = pd.to_datetime(rd, errors="coerce")
    df["RegDate"] = pd.to_datetime(df["Date"], errors="coerce") if "Date" in df.columns else pd.NaT
    return df


def read_vinyls(path):
    """Dashboard sheet mein 'Vinyl/Venyl' wale header ke neeche ka number."""
    if EMPTY_VINYLS is not None:
        return EMPTY_VINYLS
    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, data_only=True, read_only=False)
        ws = wb[DASHBOARD_SHEET]
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and ("venyl" in c.value.lower() or "vinyl" in c.value.lower()):
                    below = ws.cell(row=c.row + 1, column=c.column).value
                    if isinstance(below, (int, float)):
                        return int(below)
    except Exception:
        pass
    return None


def agg(df, col):
    g = df.groupby(col).agg(total=("Seller code", "size"), provided=("Received", "sum"))
    g["provided"] = g["provided"].astype(int)
    g["pending"] = g["total"] - g["provided"]
    g["pct"] = g["provided"] / g["total"] * 100
    return g


def rows_from(g, label_fn=None):
    out = []
    for name, r in g.iterrows():
        out.append(
            dict(label=str(name), total=int(r.total), provided=int(r.provided),
                 pending=int(r.pending), pct=float(r.pct))
        )
    return out


def fmt_date(d):
    return f"{d.strftime('%b')} {d.day}"


def build_meta(df, path):
    total = len(df)
    provided = int(df["Received"].sum())
    pending = total - provided
    pct = provided / total * 100 if total else 0

    start = pd.to_datetime(PERIOD_START) if PERIOD_START else df["RegDate"].min()
    end = df["RecvDate"].max()
    if pd.isna(end):
        end = df["RegDate"].max()
    if pd.notna(start) and pd.notna(end):
        period = f"{fmt_date(start)} \u2013 {fmt_date(end)}, {end.year}"
    else:
        period = ""

    latest = None
    if df["RecvDate"].notna().any():
        ld = df["RecvDate"].max()
        latest = (ld, int((df["RecvDate"] == ld).sum()))

    types = df["Type"].dropna().astype(str).str.strip() if "Type" in df.columns else pd.Series(dtype=str)
    kit = types.mode().iloc[0] if len(types) else ""

    return dict(
        total=total, provided=provided, pending=pending, pct=pct, period=period,
        latest=latest, kit=kit, vinyls=read_vinyls(path),
        dups=int(df["Seller code"].duplicated().sum()),
        n_areas=df["Area"].nunique(), n_bdos=df["BDOCode"].nunique(),
        updated=datetime.now().strftime("%b %d, %Y  %I:%M %p"),
    )


# ----------------------------------------------------------------------------
# Drawing helpers (pixel-like coordinates: 0..1344 x 0..756, y neeche ki taraf)
# ----------------------------------------------------------------------------
def new_canvas():
    fig = plt.figure(figsize=(W / 100, H / 100), dpi=DPI)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(H, 0)
    ax.axis("off")
    fig.patch.set_facecolor(BG)
    return fig, ax


def T(ax, x, y, s, size=14, color=TXT, weight="normal", ha="left", va="center", **kw):
    return ax.text(x, y, s, fontsize=size * 0.72, color=color, fontweight=weight, ha=ha, va=va, **kw)


def tw(ax, t):
    r = ax.figure.canvas.get_renderer()
    return t.get_window_extent(r).width * (W / ax.figure.bbox.width)


def TF(ax, x, y, s, max_w, size=14, **kw):
    """Text jo max_w se bara ho to chhota ho jata hai."""
    t = T(ax, x, y, s, size, **kw)
    while tw(ax, t) > max_w and size > 8:
        size -= 1
        t.set_fontsize(size * 0.72)
    return t


def rbox(ax, x, y, w, h, fc="white", ec=BORDER, r=10, lw=1.0, shadow=False, z=1):
    if shadow:
        ax.add_patch(FancyBboxPatch((x + 1, y + 3), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
                                    fc="#000000", ec="none", alpha=0.06, zorder=z - 0.5))
    p = FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
                       fc=fc, ec=ec, lw=lw, zorder=z)
    ax.add_patch(p)
    return p


def header(ax, subtitle, right, full=False, h=100):
    m = 0 if full else 26
    y = 0 if full else 26
    if full:
        ax.add_patch(Rectangle((0, 0), W, h, fc=NAVY, ec="none", zorder=1))
    else:
        rbox(ax, m, y, W - 2 * m, h, fc=NAVY, ec="none", r=14, shadow=True)
    px = m + 26 if not full else 26
    T(ax, px, y + h * 0.36, f"{BRAND}  |  {PLAN_NAME}", 31, "white", "bold", zorder=3)
    TF(ax, px, y + h * 0.74, subtitle, W - 2 * px - 330, 16, color="#d5e3f5", zorder=3)
    T(ax, W - px, y + h * 0.36, right, 21, "white", "bold", ha="right", zorder=3)


def kpi_card(ax, x, y, w, h, title, value, sub=None, accent=NAVY, vsize=42, vcolor=TXT,
             badge=None, badge_color=GREEN, sub2=None):
    rbox(ax, x, y, w, h, fc=accent, ec="none", r=9, shadow=True)
    rbox(ax, x, y + 5, w, h - 5, fc="white", ec=BORDER, r=9, z=2)
    T(ax, x + 22, y + h * 0.24, title, 15, TXT, "bold", zorder=3)
    TF(ax, x + 22, y + h * 0.52, value, w - 40, vsize, color=vcolor, weight="bold", zorder=3)
    ysub = y + h * 0.74
    xs = x + 22
    if badge:
        b = T(ax, xs + 4, ysub, badge, 12.5, "white", "bold", zorder=3,
              bbox=dict(boxstyle="round,pad=0.3", fc=badge_color, ec="none"))
        xs += tw(ax, b) + 22
    if sub:
        TF(ax, xs, ysub, sub, x + w - xs - 12, 13.5, color=TXT, zorder=3)
    if sub2:
        TF(ax, x + 22, ysub + 21, sub2, w - 40, 13.5, color=MUTED, zorder=3)


def pct_color(p):
    return GREEN if p >= 80 else (ORANGE if p >= 50 else SLATE)


def pct_text_color(p):
    return "#1f7a4d" if p >= 80 else ("#c07a14" if p >= 50 else SLATE)


def draw_bars(ax, x, y, w, h, rows, label_w, right_w, right_fn, pitch=None, rank=True, bar_ratio=0.62):
    n = len(rows)
    if n == 0:
        return
    pitch = pitch or h / n
    vmax = max(r["total"] for r in rows) or 1
    bx = x + label_w + 14
    bw = w - label_w - right_w - 28
    bh = pitch * bar_ratio
    sc = bw / vmax
    for i, r in enumerate(rows):
        yc = y + pitch * (i + 0.5)
        lab = f"{i + 1}. {r['label']}" if rank else r["label"]
        TF(ax, x + label_w, yc, lab, label_w - 4, 14, weight="bold", ha="right", zorder=4)
        pw, qw = r["provided"] * sc, r["pending"] * sc
        if pw > 0:
            ax.add_patch(Rectangle((bx, yc - bh / 2), pw, bh, fc=GREEN, ec="none", zorder=3))
            if pw >= 26:
                T(ax, bx + pw / 2, yc, f"{r['provided']:,}", 12.5, "white", ha="center", zorder=4)
        if qw > 0:
            ax.add_patch(Rectangle((bx + pw, yc - bh / 2), qw, bh, fc=ORANGE, ec="none", zorder=3))
            if qw >= 22:
                T(ax, bx + pw + qw / 2, yc, f"{r['pending']:,}", 12.5, TXT, ha="center", zorder=4)
        right_fn(ax, bx + pw + qw + 12, yc, r)


def legend(ax, x, y):
    ax.add_patch(Rectangle((x, y - 7), 14, 14, fc=GREEN, ec="none", zorder=4))
    T(ax, x + 22, y, "Received", 14, TXT, zorder=4)
    ax.add_patch(Rectangle((x + 112, y - 7), 14, 14, fc=ORANGE, ec="none", zorder=4))
    T(ax, x + 134, y, "Pending", 14, TXT, zorder=4)


def bullets(ax, x, y, items, max_w, size=14, gap=8, dot=True):
    """items: text. Wrap karke bullets likhta hai, aakhri y wapas karta hai."""
    chars = max(12, int(max_w / (size * 0.52)))
    for it in items:
        lines = textwrap.wrap(it, chars) or [""]
        if dot:
            T(ax, x, y, "\u2022", size, TXT, zorder=4)
        for ln in lines:
            T(ax, x + 16, y, ln, size, TXT, zorder=4)
            y += size * 1.45
        y += gap
    return y


def check_icon(ax, cx, cy, color=GREEN, warn=False):
    """warn=True par bhi alert nahi: neutral 'i' (info) icon."""
    ax.add_patch(plt.Circle((cx, cy), 10, fc=color, ec="none", zorder=4))
    if warn:
        T(ax, cx, cy + 0.5, "i", 14, "white", "bold", ha="center", zorder=5)
    else:
        ax.plot([cx - 4.5, cx - 1, cx + 5], [cy + 0.5, cy + 4, cy - 3.5], color="white", lw=2.0,
                solid_capstyle="round", zorder=5)


def save(fig, folder, name):
    p = os.path.join(folder, name)
    fig.savefig(p, dpi=DPI, facecolor=BG)
    plt.close(fig)
    print("  saved:", p)


# ----------------------------------------------------------------------------
# Dashboard 1: Overall summary
# ----------------------------------------------------------------------------
def dash_overall(df, m, areas, folder):
    fig, ax = new_canvas()
    sub = "Merchant QR Kit Deployment" + (f" ({m['kit']})" if m["kit"] else "")
    if m["period"]:
        sub += f"  \u2022  {m['period']}"
    header(ax, sub, "OVERALL SUMMARY", h=132)
    T(ax, W - 52, 26 + 132 * 0.74, f"Updated: {m['updated']}", 12.5, "#d5e3f5", ha="right", zorder=3)

    cw, gap, y0, ch = 292, 22, 196, 178
    xs = [54 + i * (cw + gap) for i in range(4)]
    kpi_card(ax, xs[0], y0, cw, ch, "TOTAL TARGET MERCHANTS", f"{m['total']:,}",
             f"{m['n_areas']} Areas \u2022 {m['n_bdos']} Active BDOs", accent=NAVY, vsize=44)
    kpi_card(ax, xs[1], y0, cw, ch, "QR KITS RECEIVED", f"{m['provided']:,}", "Completed",
             accent=GREEN, vsize=44, badge=f"{m['pct']:.1f}%", badge_color=GREEN,
             sub2=m["kit"] or None)
    kpi_card(ax, xs[2], y0, cw, ch, "QR KITS PENDING", f"{m['pending']:,}", "Awaiting Deployment",
             accent=ORANGE, vsize=44, badge=f"{100 - m['pct']:.1f}%", badge_color=ORANGE)
    v = m["vinyls"]
    kpi_card(ax, xs[3], y0, cw, ch, "EMPTY VINYLS", f"{v:,}" if v is not None else "N/A",
             "Empty Vinyl Provided", accent="#9aa5b1", vsize=44)

    # donut panel
    px, py, pw, ph = 55, 410, 605, 305
    rbox(ax, px, py, pw, ph, shadow=True)
    cx, cy, R, ring = px + pw / 2, py + ph / 2, 122, 52
    frac = m["provided"] / m["total"] if m["total"] else 0
    a0 = -90
    a1 = a0 + 360 * frac
    if frac > 0:
        ax.add_patch(Wedge((cx, cy), R, a0, a1, width=ring, fc=GREEN, ec="white", lw=2, zorder=3))
    if frac < 1:
        ax.add_patch(Wedge((cx, cy), R, a1, a0 + 360, width=ring, fc=ORANGE, ec="white", lw=2, zorder=3))
    T(ax, cx, cy - 8, f"{m['pct']:.1f}%", 40, TXT, "bold", ha="center", zorder=4)
    T(ax, cx, cy + 28, "Received", 16, MUTED, ha="center", zorder=4)

    import math

    def lbl(angle, name, val, color_txt=TXT):
        ar = math.radians(angle)
        x1, y1 = cx + (R - 8) * math.cos(ar), cy + (R - 8) * math.sin(ar)
        x2, y2 = cx + (R + 28) * math.cos(ar), cy + (R + 28) * math.sin(ar)
        right = math.cos(ar) >= 0
        x3 = x2 + (34 if right else -34)
        ax.plot([x1, x2, x3], [y1, y2, y2], color="#6b7280", lw=0.9, zorder=4)
        ha = "left" if right else "right"
        T(ax, x3 + (6 if right else -6), y2 - 10, name, 16, TXT, "bold", ha=ha, zorder=4)
        T(ax, x3 + (6 if right else -6), y2 + 10, f"{val:,}", 16, color_txt, ha=ha, zorder=4)

    if frac > 0:
        lbl((a0 + a1) / 2, "Received", m["provided"])
    if frac < 1:
        lbl((a1 + a0 + 360) / 2, "Pending", m["pending"])

    # executive summary panel
    ex, ey, ew, eh = 684, 410, 605, 305
    rbox(ax, ex, ey, ew, eh, shadow=True)
    T(ax, ex + 26, ey + 40, "Executive Summary", 21, TXT, "bold", zorder=4)
    T(ax, ex + 26, ey + 82, f"{m['pct']:.1f}%", 20, TXT, "bold", zorder=4)
    T(ax, ex + 26 + 66, ey + 82, "overall fulfillment rate", 17, TXT, zorder=4)
    bw = ew - 52
    rbox(ax, ex + 26, ey + 102, bw, 15, fc="#e5e7eb", ec="none", r=7, z=3)
    if m["pct"] > 0:
        rbox(ax, ex + 26, ey + 102, max(14, bw * m["pct"] / 100), 15, fc=GREEN, ec="none", r=7, z=4)
    if m["latest"]:
        d, n = m["latest"]
        T(ax, ex + 26, ey + 142, f"Latest batch: {n:,} QR kits received {fmt_date(d)}", 15, MUTED, zorder=4)
    ax.plot([ex + 26, ex + ew - 26], [ey + 165, ey + 165], color=BORDER, lw=1, zorder=4)

    items = []
    if m["dups"] == 0:
        items.append((True, "Data validated: no duplicate Seller codes"))
    else:
        items.append((False, f"{m['dups']:,} Seller codes appear in more than one row"))
    if len(areas):
        worst = areas.sort_values("pending", ascending=False).iloc[0]
        items.append((True, f"Highest pending: {worst.name} ({int(worst.pending):,} kits)"))
        best = areas[areas.total >= 20].sort_values("pct", ascending=False)
        if len(best):
            items.append((True, f"Best area: {best.index[0]} ({best.iloc[0].pct:.1f}% received)"))
    yy = ey + 195
    for ok, txt in items:
        check_icon(ax, ex + 38, yy, GREEN if ok else "#6b8bb0", warn=not ok)
        TF(ax, ex + 58, yy, txt, ew - 90, 16, zorder=4)
        yy += 36
    save(fig, folder, "1_Overall_Summary.png")


# ----------------------------------------------------------------------------
# Dashboard 2: Team lead performance
# ----------------------------------------------------------------------------
def dash_team_lead(df, m, folder):
    fig, ax = new_canvas()
    g = agg(df, "Team Lead").sort_values("total", ascending=False)
    bdos = df.groupby("Team Lead")["BDOCode"].nunique()
    rows = rows_from(g)
    for r in rows:
        r["bdos"] = int(bdos[r["label"]])

    sub = "Deployment & QR Fulfillment Breakdown across Supervising Team Leads"
    if m["period"]:
        sub += f"  \u2022  Period: {m['period']}"
    header(ax, sub, "TEAM LEAD PERFORMANCE", h=100)

    # summary strip
    rbox(ax, 25, 152, W - 50, 108, shadow=True)
    cells = [
        ("Total Supervisory Team Leads", f"{len(rows)}", NAVY),
        ("Total Assigned Merchants", f"{m['total']:,}", NAVY),
        ("Total Received", f"{m['provided']:,}  ({m['pct']:.1f}%)", "#1f7a4d"),
        ("Total Pending", f"{m['pending']:,}  ({100 - m['pct']:.1f}%)", "#c07a14"),
    ]
    cwid = (W - 50) / 4
    for i, (lab, val, col) in enumerate(cells):
        x = 25 + cwid * i + 28
        if i:
            ax.plot([25 + cwid * i] * 2, [172, 240], color=BORDER, lw=1, zorder=3)
        T(ax, x, 185, lab, 16, TXT, zorder=4)
        TF(ax, x, 222, val, cwid - 40, 34, color=col, weight="bold", zorder=4)

    # chart panel
    cx0, cy0, cw, chh = 25, 282, W - 50, 455
    rbox(ax, cx0, cy0, cw, chh, shadow=True)
    ax.plot([cx0 + 205] * 2, [cy0 + 40, cy0 + chh - 52], color="#9ca3af", lw=1.2, zorder=3)

    def right(ax_, x, yc, r):
        T(ax_, x, yc - 17, f"{r['total']:,}", 25, TXT, "bold", zorder=4)
        T(ax_, x, yc + 6, f"{r['pending']:,} Pending  \u2022  {r['pct']:.1f}% completion", 14.5, TXT, zorder=4)
        T(ax_, x, yc + 25, f"{r['bdos']} BDOs", 12.5, MUTED, zorder=4)

    n = len(rows)
    pitch = min(108, (chh - 95) / max(n, 1))
    draw_bars(ax, cx0 + 10, cy0 + 28, cw - 20, pitch * n, rows, 190, 300, right, pitch=pitch,
              rank=False, bar_ratio=0.5)
    legend(ax, cx0 + 35, cy0 + chh - 28)

    # highlights
    hx, hy, hw, hh = 850, 498, 450, 226
    vmax = max((r["total"] for r in rows), default=1) or 1
    bx0, bw0 = cx0 + 10 + 190 + 14, (cw - 20) - 190 - 300 - 28
    # box tabhi dikhao jab neeche wali rows ka text box se na takraye
    fits = all(bx0 + r["total"] / vmax * bw0 + 12 + 235 < hx - 5 for r in rows[2:])
    if 0 < n <= 6 and fits:
        rbox(ax, hx, hy, hw, hh, fc="#f4f8fd", ec=BORDER, r=12, z=5)
        T(ax, hx + 22, hy + 32, "Team Lead Performance Highlights", 18, TXT, "bold", zorder=6)
        top_vol = rows[0]
        best = max(rows, key=lambda r: r["pct"])
        worst_p = max(rows, key=lambda r: r["pending"])
        lowest = min(rows, key=lambda r: r["pct"])
        items = [
            f"{top_vol['label']} leads in total volume ({top_vol['total']:,}); "
            f"highest completion is {best['label']} ({best['pct']:.1f}%).",
            f"{worst_p['label']} has the highest pending count ({worst_p['pending']:,} kits).",
        ]
        if lowest["label"] not in (best["label"], worst_p["label"]):
            items.append(f"{lowest['label']} has the lowest completion rate ({lowest['pct']:.1f}%).")
        yy = hy + 66
        for it in items:
            for k, ln in enumerate(textwrap.wrap(it, 50)):
                if k == 0:
                    T(ax, hx + 22, yy, "\u2022", 14, TXT, zorder=6)
                T(ax, hx + 38, yy, ln, 14, TXT, zorder=6)
                yy += 20
            yy += 12
    save(fig, folder, "2_Team_Lead_Performance.png")


# ----------------------------------------------------------------------------
# Dashboard 3: BDO ranking
# ----------------------------------------------------------------------------
def dash_bdo(df, m, folder):
    fig, ax = new_canvas()
    g = agg(df, "BDOCode").sort_values(["total", "provided"], ascending=False)
    allrows = rows_from(g)
    rows = allrows[:TOP_N]

    sub = f"Individual BDO QR Kit Deployment & Fulfillment Ranking  \u2022  {len(allrows)} Active BDOs"
    if m["period"]:
        sub += f"  \u2022  {m['period']}"
    header(ax, sub, "BDO PERFORMANCE RANKING", full=True, h=108)
    T(ax, W - 26, 80, f"Updated: {m['updated']}", 12.5, "#d5e3f5", ha="right", zorder=3)

    cw, gap, y0, ch = 308, 20, 132, 116
    xs = [26 + i * (cw + gap) for i in range(4)]
    top = max(allrows, key=lambda r: r["total"])
    best = max(allrows, key=lambda r: (r["pct"], r["total"]))
    for i, (t, v, s) in enumerate([
        ("Active Field BDOs", f"{len(allrows)}", None),
        ("Top BDO (Volume)", top["label"], f"({top['total']:,} Shops)"),
        ("Highest Completion Rate", best["label"],
         f"({best['pct']:.1f}% - {best['provided']:,}/{best['total']:,})"),
        ("Overall BDO Progress", f"{m['provided']:,} / {m['total']:,} Received", f"({m['pct']:.1f}%)"),
    ]):
        rbox(ax, xs[i], y0, cw, ch, shadow=True)
        T(ax, xs[i] + 18, y0 + 26, t, 15, TXT, zorder=4)
        TF(ax, xs[i] + 18, y0 + 62, v, cw - 30, 30 if i < 3 else 24, weight="bold", zorder=4)
        if s:
            T(ax, xs[i] + 18, y0 + 94, s, 15, TXT, zorder=4)

    px, py, pw, ph = 26, 268, 964, 466
    rbox(ax, px, py, pw, ph, shadow=True)

    def right(ax_, x, yc, r):
        T(ax_, x, yc, f"{r['total']:,}", 15, TXT, "bold", zorder=4)
        off = 8 + 9.5 * len(f"{r['total']:,}")
        T(ax_, x + off, yc, f"\u2022 {r['pct']:.1f}%", 13.5, pct_text_color(r["pct"]), zorder=4)

    draw_bars(ax, px + 8, py + 12, pw - 16, ph - 50, rows, 120, 125, right)
    legend(ax, px + 30, py + ph - 20)
    if len(allrows) > TOP_N:
        T(ax, px + pw - 20, py + ph - 20, f"Top {TOP_N} of {len(allrows)} BDOs shown", 12.5, MUTED,
          ha="right", zorder=4)

    # insights
    ix, iy, iw, ih = 1008, 268, 310, 466
    rbox(ax, ix, iy, iw, ih, shadow=True)
    T(ax, ix + 20, iy + 30, "Key BDO Performance Insights", 17, TXT, "bold", zorder=4)
    yy = iy + 66
    hi = sorted([r for r in allrows if r["pct"] >= 90], key=lambda r: -r["pct"])[:4]
    T(ax, ix + 20, yy, "90%+ Received:", 14.5, TXT, "bold", zorder=4)
    yy += 26
    if hi:
        for r in hi:
            T(ax, ix + 24, yy, f"\u2022  {r['label']} ({r['pct']:.1f}%)", 14, TXT, zorder=4)
            yy += 24
    else:
        T(ax, ix + 24, yy, "\u2022  No BDO at 90%+ yet", 14, MUTED, zorder=4)
        yy += 24
    yy += 16
    lo = sorted([r for r in allrows if r["pct"] < 60], key=lambda r: r["pct"])[:5]
    T(ax, ix + 20, yy, "Below 60% Received:", 14.5, TXT, "bold", zorder=4)
    yy += 26
    if lo:
        for r in lo:
            T(ax, ix + 24, yy, f"\u2022  {r['label']} ({r['pct']:.1f}% \u2022 {r['pending']:,} pending)",
              13.5, TXT, zorder=4)
            yy += 24
    else:
        T(ax, ix + 24, yy, "\u2022  All BDOs at 60%+", 14, MUTED, zorder=4)
        yy += 24
    yy += 16
    hot = max(allrows, key=lambda r: r["pending"])
    T(ax, ix + 20, yy, "Highest Pending:", 14.5, TXT, "bold", zorder=4)
    T(ax, ix + 24, yy + 26, f"\u2022  {hot['label']} ({hot['pending']:,} kits)", 14, TXT, zorder=4)
    save(fig, folder, "3_BDO_Performance_Ranking.png")


# ----------------------------------------------------------------------------
# Dashboard 4: Area wise
# ----------------------------------------------------------------------------
def dash_area(df, m, areas, folder):
    fig, ax = new_canvas()
    allrows = rows_from(areas.sort_values(["total", "provided"], ascending=False))
    rows = allrows[:TOP_N]

    sub = f"QR Kit Received vs Pending Across {len(allrows)} Islamabad Areas"
    if m["period"]:
        sub += f"  \u2022  Period: {m['period']}"
    header(ax, sub, "AREA-WISE DEPLOYMENT ANALYSIS", h=95)
    T(ax, W - 52, 26 + 95 * 0.74, f"Updated: {m['updated']}", 12.5, "#d5e3f5", ha="right", zorder=3)

    cw, gap, y0, ch = 308, 20, 140, 110
    xs = [26 + i * (cw + gap) for i in range(4)]
    top = max(allrows, key=lambda r: r["total"])
    unserved = max(allrows, key=lambda r: r["pending"])
    for i, (t, v, s) in enumerate([
        ("Total Areas Covered", f"{len(allrows)} Areas", None),
        ("Highest Volume Area", top["label"], f"({top['total']:,} Shops)"),
        ("Full-Fulfillment Rate", f"{m['pct']:.1f}%", f"({m['provided']:,} / {m['total']:,} Received)"),
        ("Highest Pending Area", unserved["label"], f"({unserved['pending']:,} Pending)"),
    ]):
        rbox(ax, xs[i], y0, cw, ch, shadow=True)
        T(ax, xs[i] + 18, y0 + 26, t, 15, TXT, zorder=4)
        TF(ax, xs[i] + 18, y0 + 62, v, cw - 30, 30, weight="bold", zorder=4)
        if s:
            T(ax, xs[i] + 18, y0 + 92, s, 15, TXT, zorder=4)

    px, py, pw, ph = 26, 268, W - 52, 466
    rbox(ax, px, py, pw, ph, shadow=True)
    ax.plot([px + 218] * 2, [py + 12, py + ph - 14], color="#9ca3af", lw=1.2, zorder=3)

    def right(ax_, x, yc, r):
        T(ax_, x, yc, f"{r['total']:,}", 15.5, TXT, "bold", zorder=4)
        off = 8 + 10 * len(f"{r['total']:,}")
        T(ax_, x + off, yc, f"\u2022 {r['pct']:.1f}%", 14, pct_text_color(r["pct"]), "bold", zorder=4)

    draw_bars(ax, px + 8, py + 10, pw - 16, ph - 24, rows, 208, 140, right)
    # legend box (bottom right)
    lx, ly = px + pw - 190, py + ph - 70
    rbox(ax, lx, ly, 170, 58, fc="white", ec=BORDER, r=6, z=5)
    ax.add_patch(Rectangle((lx + 16, ly + 12), 14, 14, fc=GREEN, ec="none", zorder=6))
    T(ax, lx + 40, ly + 19, "Received", 14, TXT, zorder=6)
    ax.add_patch(Rectangle((lx + 16, ly + 35), 14, 14, fc=ORANGE, ec="none", zorder=6))
    T(ax, lx + 40, ly + 42, "Pending", 14, TXT, zorder=6)
    if len(allrows) > TOP_N:
        T(ax, px + pw - 20, py + 4, f"Top {TOP_N} of {len(allrows)}", 12, MUTED, ha="right", zorder=6)
    save(fig, folder, "4_Area_Wise_Deployment.png")


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Dashboard images generator")
    ap.add_argument("file", nargs="?", default=DEFAULT_FILE, help="Excel file ka path")
    ap.add_argument("--out", default=None, help="Images ka output folder")
    args = ap.parse_args()

    if not os.path.isfile(args.file):
        sys.exit(f"ERROR: File nahi mili: {args.file}")

    folder = args.out or os.path.join(os.path.dirname(os.path.abspath(args.file)), OUT_FOLDER_NAME)
    os.makedirs(folder, exist_ok=True)

    print("Data parh raha hoon ...")
    df = load_data(args.file)
    if df.empty:
        sys.exit("ERROR: Data sheet mein koi data nahi mila.")
    m = build_meta(df, args.file)
    areas = agg(df, "Area")

    print(f"Total: {m['total']:,} | Received: {m['provided']:,} ({m['pct']:.1f}%) | Pending: {m['pending']:,}")
    if m["dups"]:
        print(f"Note: Data sheet mein {m['dups']:,} Seller codes dobara aaye hain (count mein shamil hain).")
    print("Images bana raha hoon ...")
    dash_overall(df, m, areas, folder)
    dash_team_lead(df, m, folder)
    dash_bdo(df, m, folder)
    dash_area(df, m, areas, folder)
    print(f"\nDone. Images yahan hain: {folder}")


if __name__ == "__main__":
    main()
