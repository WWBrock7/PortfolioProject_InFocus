#!/usr/bin/env python3
"""
portfolio_report.py  —  YFA Client Portfolio Report Generator
Reads data directly from client_holdings_master_V8.xlsm (PY_Data sheet)
Produces a professional multi-page PDF report.

Usage:  python3 portfolio_report.py
        (or click Run Report in the YFA Client Manager GUI)
"""

import os, math, textwrap, json
from datetime import datetime
from pathlib import Path
from dateutil.relativedelta import relativedelta

import pandas as pd
from openpyxl import load_workbook
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.pdfgen import canvas

# ── Config ─────────────────────────────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).parent
CONFIG     = json.loads((SCRIPT_DIR / "config.json").read_text())
WB_PATH    = Path(CONFIG["workbook_path"])
OUTPUT_PDF = SCRIPT_DIR / "client_report.pdf"
LOGO_FILE  = SCRIPT_DIR / "YFA_Logo.png"
SHIFT_X    = -22

# ── Benchmark models (12 asset classes) ───────────────────────────────────────
BENCHMARK_MODELS = {
    "Conservative":            {"Large Cap Stocks":0.10,"Mid Cap Stocks":0.00,"Small Cap Stocks":0.00,"Developed International":0.05,"Emerging Market International":0.00,"Real Estate":0.00,"Natural Resources":0.00,"Commodities":0.00,"US Corporate Bonds":0.35,"Foreign Bonds":0.10,"Government Bonds":0.30,"Money Market":0.10},
    "Moderately Conservative": {"Large Cap Stocks":0.18,"Mid Cap Stocks":0.05,"Small Cap Stocks":0.00,"Developed International":0.07,"Emerging Market International":0.00,"Real Estate":0.05,"Natural Resources":0.00,"Commodities":0.00,"US Corporate Bonds":0.25,"Foreign Bonds":0.10,"Government Bonds":0.20,"Money Market":0.10},
    "Moderate":                {"Large Cap Stocks":0.25,"Mid Cap Stocks":0.08,"Small Cap Stocks":0.05,"Developed International":0.10,"Emerging Market International":0.04,"Real Estate":0.06,"Natural Resources":0.03,"Commodities":0.00,"US Corporate Bonds":0.15,"Foreign Bonds":0.08,"Government Bonds":0.10,"Money Market":0.06},
    "Moderately Aggressive":   {"Large Cap Stocks":0.30,"Mid Cap Stocks":0.10,"Small Cap Stocks":0.08,"Developed International":0.12,"Emerging Market International":0.06,"Real Estate":0.08,"Natural Resources":0.05,"Commodities":0.02,"US Corporate Bonds":0.08,"Foreign Bonds":0.05,"Government Bonds":0.04,"Money Market":0.02},
    "Aggressive":              {"Large Cap Stocks":0.35,"Mid Cap Stocks":0.12,"Small Cap Stocks":0.10,"Developed International":0.15,"Emerging Market International":0.08,"Real Estate":0.10,"Natural Resources":0.05,"Commodities":0.03,"US Corporate Bonds":0.02,"Foreign Bonds":0.00,"Government Bonds":0.00,"Money Market":0.00},
}

PROFILE_TO_SCORE = {
    "Conservative":1,"Moderately Conservative":2,
    "Moderate":3,"Moderately Aggressive":4,"Aggressive":5
}

# ── Load workbook data ─────────────────────────────────────────────────────────
def load_workbook_data():
    if not WB_PATH.exists():
        raise FileNotFoundError(f"Workbook not found: {WB_PATH}\nUpdate config.json")

    wb = load_workbook(str(WB_PATH), data_only=True)

    # ── Client info from ClientHoldings ──
    ws = wb['ClientHoldings']
    client_name   = str(ws['B1'].value or '').strip()
    age           = ws['B2'].value or 0
    risk_score    = ws['B3'].value or 0
    risk_profile  = str(ws['B4'].value or ws['B5'].value or 'Moderate').strip()
    portfolio_sel = str(ws['B6'].value or '').strip()

    if risk_profile not in BENCHMARK_MODELS:
        risk_profile = 'Moderate'

    # ── Holdings from PY_Data ──
    ws_ch = wb['ClientHoldings']  # Define early — used throughout
    ws_py = wb['PY_Data']
    # Read holdings directly from ClientHoldings rows 11-40
    holdings = []
    for r in range(11, 41):
        name   = ws_ch.cell(row=r, column=1).value
        symbol = ws_ch.cell(row=r, column=2).value
        if not name or not symbol:
            continue
        # Skip comparison rows (YieldSample, BenchmarkEqualWeighted etc)
        skip_names = ['yieldsa','benchma','clientp','portfolio']
        if any(str(name).lower().startswith(s) for s in skip_names):
            continue
        weight  = _num(ws_ch.cell(row=r, column=5).value)   # E weight
        mv      = _num(ws_ch.cell(row=r, column=6).value)   # F market value
        ret_3mo = _num(ws_ch.cell(row=r, column=7).value)   # G 3-mo return
        ret_1yr = _num(ws_ch.cell(row=r, column=9).value)   # I 1-yr return
        std_dev = _num(ws_ch.cell(row=r, column=10).value)  # J std dev
        shares  = _num(ws_ch.cell(row=r, column=3).value)   # C shares
        price   = _num(ws_ch.cell(row=r, column=4).value)   # D price
        ac      = str(ws_ch.cell(row=r, column=11).value or '').strip()  # K asset class
        if mv > 0 or shares > 0:
            holdings.append({
                'name':name,'symbol':symbol,'shares':shares,'price':price,
                'weight':weight,'mv':mv,'ret_3mo':ret_3mo,
                'ret_1yr':ret_1yr,'std_dev':std_dev,'asset_class':ac
            })

    df = pd.DataFrame(holdings)

    # ── Benchmark/allocation from PY_Data rows 10-22 ──
    allocation = {}
    # Read allocation directly from ClientHoldings
    # Row 2=Benchmark, Row 3=Current Portfolio (SUMIF by asset class)
    # Asset class cols I=9 through T=20
    ACS_ORDER = [
        'Large Cap Stocks','Mid Cap Stocks','Small Cap Stocks',
        'Developed Intl','Emerging Market',
        'Real Estate','Natural Resources','Commodities',
        'US Corp Bonds','Foreign Bonds',"Gov't Bonds",'Money Market'
    ]
    for i, ac_name in enumerate(ACS_ORDER):
        ch_col = 9 + i  # I=9 through T=20
        current = _num(ws_ch.cell(row=3, column=ch_col).value)
        allocation[ac_name] = current

    # ── Rolling quarterly returns from AnnualVolatility ──
    ws_av = wb['AnnualVolatility']
    # Row 21 = ClientPortfolio WAV, cols G,J,M,P,S,V,Y,AB
    from openpyxl.utils import column_index_from_string as col_idx
    av_cols = ['G','J','M','P','S','V','Y','AB']
    # Find WeightedAverageVolatility rows dynamically by scanning col A
    client_q = [0.0] * 8
    bench_q  = [0.0] * 8
    yield_q  = [0.0] * 8
    
    for r in range(1, 300):
        a = str(ws_av.cell(row=r, column=1).value or '').strip()
        # Check what section this WAV row belongs to by looking backwards for section header
        if a == 'WeightedAverageVolatility':
            # Look back for section label
            section = ''
            for rb in range(r-1, max(1,r-30), -1):
                ab = str(ws_av.cell(row=rb, column=1).value or '').strip()
                if ab and ab != 'WeightedAverageVolatility' and ab != 'CODE':
                    section = ab.lower()
                    break
            vals = [_num(ws_av.cell(row=r, column=col_idx(c)).value) for c in av_cols]
            if 'client' in section or 'portfolio' in section:
                client_q = vals
            elif 'benchmark' in section or 'equal' in section or 'baseline' in section:
                bench_q = vals
            elif any(x in section for x in ['swan','ysdp','yield','y50','ybb','y12','msg']):
                yield_q = vals

    # Deposits / Withdrawals — read directly from ClientHoldings
    # Layout: D3="Last 3 Months", D4=dep_3mo value, E3="Last Year", E4=dep_1yr value
    #         D6="Last 3 Months", D7=wdraw_3mo value, E6="Last Year", E7=wdraw_1yr value
    dep_3mo      = _num(ws_ch.cell(row=4, column=4).value)   # D4
    dep_1yr      = _num(ws_ch.cell(row=4, column=5).value)   # E4
    wdraw_3mo    = _num(ws_ch.cell(row=7, column=4).value)   # D7
    wdraw_1yr    = _num(ws_ch.cell(row=7, column=5).value)   # E7
    port_balance = _num(ws_ch.cell(row=41, column=6).value)  # F41 total value

    # Asset class data for Risk vs Return chart
    ws_bl = wb['BenchmarkLookup']
    ac_names = []
    for r in range(6, 22):
        ac_name = ws_bl.cell(row=r, column=1).value
        if ac_name and ac_name.startswith(' '):
            ac_names.append(ac_name.strip())

    # Read asset class returns from Sample Portfolios col I (3-mo return)
    # and use std dev approximations
    ws_sp = wb['SamplePortfolios']
    ac_data = {}
    for r in range(7, 154):
        sym = ws_sp.cell(row=r, column=3).value
        ret = ws_sp.cell(row=r, column=9).value
        ac  = ws_sp.cell(row=r, column=5).value  # asset class col
        if sym and ret and ac:
            try:
                ret_val = float(ret)
                ac_str  = str(ac).strip()
                if ac_str not in ac_data:
                    ac_data[ac_str] = []
                ac_data[ac_str].append(ret_val)
            except: pass

    wb.close()

    return {
        'client_name':   client_name,
        'age':           age,
        'risk_score':    risk_score,
        'risk_profile':  risk_profile,
        'portfolio_sel': portfolio_sel,
        'df':            df,
        'allocation':    allocation,
        'client_q':      client_q,
        'bench_q':       bench_q,
        'yield_q':       yield_q,
        'ac_data':       ac_data,
        'port_balance':  port_balance,
        'dep_3mo':       dep_3mo,
        'dep_1yr':       dep_1yr,
        'wdraw_3mo':     wdraw_3mo,
        'wdraw_1yr':     wdraw_1yr,
    }

def _num(v):
    """Safe numeric conversion."""
    try:
        f = float(v)
        return f if not math.isnan(f) else 0.0
    except:
        return 0.0

def _annualize_4q(quarterly):
    """Compound 4 quarters into annual return."""
    qs = [q for q in quarterly[:4] if q != 0]
    if len(qs) < 2:
        return 0.0
    cum = 1.0
    for q in qs:
        cum *= (1.0 + q)
    return cum - 1.0

def _annualized_std(quarterly):
    """Annualized std dev from quarterly returns."""
    vals = [q for q in quarterly if q != 0]
    if len(vals) < 2:
        return 0.0
    n = len(vals)
    m = sum(vals) / n
    var = sum((r - m)**2 for r in vals) / (n - 1)
    return math.sqrt(var) * math.sqrt(4)

def format_pct(x):
    try: return f"{float(x)*100:.1f}%"
    except: return "0.0%"

def format_curr(x):
    try: return f"${float(x):,.2f}"
    except: return "$0.00"

def clean_sym(s):
    return str(s).strip().replace("M:", "")

# ── Diversification score ──────────────────────────────────────────────────────
def div_score(bench_model, port_alloc):
    acs = list(bench_model.keys())
    bench = {ac: bench_model.get(ac, 0.0) for ac in acs}
    port  = {ac: port_alloc.get(ac, 0.0)  for ac in acs}

    total_diff = sum(abs(port[ac] - bench[ac]) for ac in acs)
    hhi = sum(port[ac]**2 for ac in acs)
    effective = 1/hhi if hhi > 0 else 0

    alignment    = max(0, 100*(1 - total_diff))
    concentration = min(100, (effective/len(acs))*100)
    score = round(0.7*alignment + 0.3*concentration)

    if   score >= 85: grade, label = "A", "Excellent Diversification"
    elif score >= 70: grade, label = "B", "Good Diversification"
    elif score >= 55: grade, label = "C", "Adequate Diversification"
    elif score >= 40: grade, label = "D", "Needs Improvement"
    else:             grade, label = "F", "Poor Diversification"

    diffs = {ac: port[ac]-bench[ac] for ac in acs}
    over  = max(diffs, key=diffs.get)
    under = min(diffs, key=diffs.get)

    return {'score':score,'grade':grade,'label':label,
            'effective':round(effective,1),
            'over_ac':over,'over_val':diffs[over],
            'under_ac':under,'under_val':diffs[under]}

# ── Numbered canvas with footer ────────────────────────────────────────────────
class NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, footer_text="", **kwargs):
        super().__init__(*args, **kwargs)
        self._pages = []
        self.footer_text = footer_text

    def showPage(self):
        self._pages.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._pages)
        for state in self._pages:
            self.__dict__.update(state)
            self._draw_footer(total)
            super().showPage()
        super().save()

    def _draw_footer(self, total):
        self.saveState()
        self.translate(SHIFT_X, 0)
        self.setFont("Helvetica", 9)
        self.setStrokeColorRGB(0.80, 0.80, 0.80)
        self.setLineWidth(0.4)
        self.line(60, 38, 540, 38)
        self.setFillColorRGB(0,0,0)
        self.drawString(72, 24, self.footer_text)
        self.drawRightString(540, 24, f"{self._pageNumber} of {total}")
        self.restoreState()

# ── Draw expectations vs reality widget ───────────────────────────────────────
def draw_expectations(c, x, y, width=170, rt_score=3, pr_score=3):
    dot_colors = ["#25C414","#63C414","#90C414","#B0C414","#ffe033"]
    c.setFillColorRGB(0,0,0); c.setFont("Helvetica-Bold", 16)
    title = "Expectations vs. Reality"
    c.drawString(x, y, title)
    tw = c.stringWidth(title, "Helvetica-Bold", 16)
    c.setStrokeColor(colors.HexColor("#25C414")); c.setLineWidth(2)
    c.line(x, y-6, x+tw, y-6)

    def draw_row(label, top_y, score):
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica-Bold", 12)
        c.drawString(x, top_y, label)
        ly = top_y - 18
        sx, ex = x+18, x+width-18
        c.setStrokeColor(colors.black); c.setLineWidth(1.8)
        c.line(sx, ly, ex, ly)
        step = (ex-sx)/4
        xs = [sx + i*step for i in range(5)]
        for i, dx in enumerate(xs):
            c.setFillColor(colors.HexColor(dot_colors[i]))
            c.setStrokeColor(colors.HexColor(dot_colors[i]))
            c.circle(dx, ly, 6.5, stroke=1, fill=1)
        score = max(1, min(5, int(score)))
        mx = xs[score-1]
        p = c.beginPath()
        p.moveTo(mx-6, ly+18); p.lineTo(mx+6, ly+18); p.lineTo(mx, ly+6); p.close()
        c.setFillColor(colors.HexColor("#2437f5"))
        c.setStrokeColor(colors.HexColor("#2437f5"))
        c.drawPath(p, stroke=0, fill=1)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica-Bold", 10)
        c.drawString(sx-10, ly-20, "Low")
        c.drawRightString(ex+10, ly-20, "High")

    draw_row("Risk Tolerance", y-38,  rt_score)
    draw_row("Portfolio Risk",  y-108, pr_score)

# ── Risk vs Return chart ───────────────────────────────────────────────────────
def draw_risk_return(c, x, y, w, h, port_ret, port_risk,
                     bench_ret, bench_risk, yield_ret, yield_risk,
                     risk_profile, asset_classes=None):
    LEGEND_W = 70
    left   = x + 40
    bottom = y + 20
    pw     = w - 25 - LEGEND_W
    ph     = h - 30

    specials = [
        ("You",         port_ret,  port_risk,  (0.80,0.10,0.10), "circle"),
        ("YieldSample", yield_ret, yield_risk, (0.145, 0.769, 0.078), "circle"),
        ("BenchmarkEW", bench_ret, bench_risk, (0.95,0.85,0.10), "circle"),
    ]

    max_x = max(0.30, round(max([port_risk,bench_risk,yield_risk]+[0.05])*1.2/0.05)*0.05)
    min_y = min(-0.10, round(min([port_ret,bench_ret,yield_ret]+[0])*1.2/0.05)*0.05)
    max_y = max(0.30,  round(max([port_ret,bench_ret,yield_ret]+[0.05])*1.2/0.05)*0.05)

    def to_px(risk, ret):
        if risk is None or ret is None: return None
        return (left + (risk/max_x)*pw, bottom + ((ret-min_y)/(max_y-min_y))*ph)

    # Title
    c.setFont("Helvetica-Bold", 16); c.setFillColorRGB(0,0,0)
    c.drawString(x, y+h+28, "Risk vs. Return")
    c.setFont("Helvetica", 10)
    c.drawString(x, y+h+14, "How does your portfolio compare?")
    c.setStrokeColor(colors.HexColor("#25C414")); c.setLineWidth(1.5)
    c.line(x, y+h+11, x+pw+40, y+h+11)

    # Grid
    for i in range(int(round(max_x/0.05))+1):
        xv = i*0.05; xp = left+(xv/max_x)*pw
        c.setStrokeColorRGB(0.88,0.88,0.88); c.line(xp, bottom, xp, bottom+ph)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",8)
        c.drawCentredString(xp, bottom-10, f"{int(round(xv*100))}%")

    yv = min_y
    while yv <= max_y+1e-9:
        yp = bottom+((yv-min_y)/(max_y-min_y))*ph
        c.setStrokeColorRGB(0.88,0.88,0.88); c.line(left, yp, left+pw, yp)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",8)
        c.drawRightString(left-4, yp-3, f"{int(round(yv*100))}%")
        yv = round(yv+0.05, 4)

    c.setStrokeColorRGB(0,0,0); c.setLineWidth(0.8)
    c.line(left, bottom, left, bottom+ph)
    c.line(left, bottom, left+pw, bottom)

    c.setFont("Helvetica",10); c.setFillColorRGB(0,0,0)
    c.drawCentredString(left+pw/2, bottom-20, "Volatility (Std Dev %)")
    c.saveState(); c.translate(left-28, bottom+ph/2); c.rotate(90)
    c.drawCentredString(0,0,"Return (%)"); c.restoreState()

    # Asset class dots (teal numbered)
    TEAL = colors.HexColor("#25C414")
    drawn_ac = []
    if asset_classes:
        for num, name, ret, risk in asset_classes:
            coords = to_px(risk, ret)
            if not coords: continue
            dpx, dpy = coords
            c.setFillColor(TEAL); c.setStrokeColor(colors.white); c.setLineWidth(0.5)
            c.circle(dpx, dpy, 7, stroke=1, fill=1)
            c.setFillColor(colors.white); c.setFont("Helvetica-Bold", 6)
            c.drawCentredString(dpx, dpy-2.5, str(num))
            drawn_ac.append((num, name))

    # Special dots
    leg_x = x+w-LEGEND_W+5; leg_y = y+h-10
    for i, (label, ret, risk, rgb, style) in enumerate(specials):
        coords = to_px(risk, ret)
        if coords:
            dpx, dpy = coords
            c.setFillColorRGB(*rgb); c.setStrokeColor(colors.white); c.setLineWidth(0.5)
            c.circle(dpx, dpy, 6, stroke=1, fill=1)
        iy = leg_y - i*13; ix = leg_x+8
        c.setFillColorRGB(*rgb); c.circle(ix, iy+2, 5, stroke=0, fill=1)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",8)
        c.drawString(ix+8, iy, label)

    # Asset class legend
    if drawn_ac:
        leg_y2 = leg_y - len(specials)*13 - 8
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica-Bold",7)
        c.drawString(leg_x, leg_y2, "Asset Classes:")
        leg_y2 -= 10
        for num, name in drawn_ac:
            iy = leg_y2; ix = leg_x+8
            c.setFillColor(TEAL); c.circle(ix, iy+2, 4, stroke=0, fill=1)
            c.setFillColor(colors.white); c.setFont("Helvetica-Bold",5)
            c.drawCentredString(ix, iy, str(num))
            c.setFillColorRGB(0,0,0); c.setFont("Helvetica",7)
            c.drawString(ix+7, iy, name[:14])
            leg_y2 -= 10

# ── Rolling quarterly returns chart ───────────────────────────────────────────
def draw_rolling_returns(c, x, y, w, h, client_q, bench_q, yield_q):
    n = 8
    all_vals = [v for v in client_q+bench_q+yield_q if v != 0]
    if not all_vals:
        c.setFont("Helvetica",10); c.drawString(x, y+h/2, "No quarterly return data available yet.")
        return

    y_step = 0.05
    min_y = math.floor(min(all_vals+[0])/y_step)*y_step
    max_y = math.ceil( max(all_vals+[0])/y_step)*y_step
    if min_y == max_y: max_y = min_y + y_step

    left = x+40; bottom = y+20; pw = w-50; ph = h-30
    x_step = pw/(n-1) if n > 1 else pw

    def px(i): return left + i*x_step
    def py(v): return bottom + ((v-min_y)/(max_y-min_y))*ph

    # Title
    c.setFont("Helvetica-Bold",16); c.setFillColorRGB(0,0,0)
    c.drawString(x, y+h+40, "Rolling Quarterly Returns")
    c.setFont("Helvetica",10)
    subtitle = "Monitoring your quarterly returns against your benchmark and selected portfolio."
    c.drawString(x, y+h+25, subtitle)
    sw = c.stringWidth(subtitle,"Helvetica",10)
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(2)
    c.line(x, y+h+20, x+sw, y+h+20)

    # Grid
    yv = min_y
    while yv <= max_y+1e-9:
        yp = py(yv)
        c.setStrokeColorRGB(0.88,0.88,0.88); c.setLineWidth(0.4)
        c.line(left, yp, left+pw, yp)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",8)
        c.drawRightString(left-4, yp-3, f"{yv*100:.0f}%")
        yv = round(yv+y_step,4)

    # Zero line
    if min_y < 0 < max_y:
        c.setStrokeColorRGB(0.5,0.5,0.5); c.setLineWidth(0.7)
        c.line(left, py(0), left+pw, py(0))

    # Axes
    c.setStrokeColorRGB(0,0,0); c.setLineWidth(1)
    c.line(left, bottom, left, bottom+ph)
    c.line(left, bottom, left+pw, bottom)

    # X labels (Q1..Q8)
    for i in range(n):
        c.setFont("Helvetica",8); c.setFillColorRGB(0,0,0)
        c.drawCentredString(px(i), bottom-12, f"Q{i+1}")

    # Series
    def draw_series(vals, rgb):
        pts = [(i, v) for i, v in enumerate(vals[:n]) if v != 0]
        if len(pts) < 2: return
        c.setStrokeColorRGB(*rgb); c.setLineWidth(1.5)
        path = c.beginPath()
        path.moveTo(px(pts[0][0]), py(pts[0][1]))
        for i, v in pts[1:]:
            path.lineTo(px(i), py(v))
        c.drawPath(path, stroke=1, fill=0)

    draw_series(bench_q,  (0.00,0.20,0.80))
    draw_series(yield_q,  (0.145, 0.769, 0.078))
    draw_series(client_q, (0.80,0.10,0.10))

    # Legend
    leg_y = bottom+ph-5
    leg_x = left+10
    for label, rgb in [("You",(0.80,0.10,0.10)),
                        ("YieldSample",(0.145, 0.769, 0.078)),
                        ("BenchmarkEW",(0.00,0.20,0.80))]:
        c.setFillColorRGB(*rgb); c.circle(leg_x, leg_y, 4, stroke=0, fill=1)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",8)
        c.drawString(leg_x+8, leg_y-3, label)
        leg_x += 8 + c.stringWidth(label,"Helvetica",8) + 18

# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
def main():
    print("Loading workbook data...")
    data = load_workbook_data()

    df           = data['df']
    client_name  = data['client_name']
    risk_profile = data['risk_profile']
    allocation   = data['allocation']
    client_q     = data['client_q']
    bench_q      = data['bench_q']
    yield_q      = data['yield_q']

    port_balance = data.get('port_balance', 0)
    dep_3mo      = data.get('dep_3mo', 0)
    dep_1yr      = data.get('dep_1yr', 0)
    wdraw_3mo    = data.get('wdraw_3mo', 0)
    wdraw_1yr    = data.get('wdraw_1yr', 0)

    if df.empty:
        print("ERROR: No holdings found in PY_Data sheet.")
        return

    # ── Portfolio stats ──
    total_value   = df['mv'].sum()
    three_mo_ret  = float((df['weight'] * df['ret_3mo']).sum())
    one_yr_ret    = float((df['weight'] * df['ret_1yr']).sum())
    std_dev_port  = float((df['weight'] * df['std_dev']).sum())
    risk_free     = 0.0425
    sharpe        = (one_yr_ret - risk_free) / std_dev_port if std_dev_port else 0.0

    # ── Asset classes for chart ──
    ac_data = data.get('ac_data', {})
    AC_DISPLAY = [
        "Large Cap Stocks", "Mid Cap Stocks", "Small Cap Stocks",
        "Developed International", "Emerging Market International",
        "Real Estate", "Natural Resources", "Commodities",
        "US Corporate Bonds", "Foreign Bonds", "Government Bonds", "Money Market"
    ]
    AC_SHORT = [
        "LargeCap", "MidCap", "SmallCap", "Dev Intl", "Em Mkt",
        "Real Est", "Nat Res", "Commod", "Corp Bd", "For Bd", "Gov Bd", "MnyMkt"
    ]
    # Use proxy std devs since we don't have them in workbook yet
    AC_STD_PROXY = [0.18, 0.22, 0.25, 0.20, 0.28, 0.20, 0.25, 0.22, 0.08, 0.10, 0.06, 0.01]
    AC_RET_PROXY = [0.12, 0.10, 0.09, 0.08, 0.07, 0.08, 0.06, 0.04, 0.05, 0.04, 0.03, 0.02]
    asset_classes = []
    for i, (ac, short, std, ret) in enumerate(zip(AC_DISPLAY, AC_SHORT, AC_STD_PROXY, AC_RET_PROXY), 1):
        asset_classes.append((i, short, ret, std))

    # ── Rolling return stats ──
    port_ret_ann  = _annualize_4q(client_q)
    port_risk_ann = _annualized_std(client_q)
    bench_ret_ann = _annualize_4q(bench_q)
    bench_risk_ann= _annualized_std(bench_q)
    yield_ret_ann = _annualize_4q(yield_q)
    yield_risk_ann= _annualized_std(yield_q)

    # ── Diversification ──
    bench_model = BENCHMARK_MODELS[risk_profile]
    div = div_score(bench_model, allocation)

    # ── Risk scores ──
    rt_score = PROFILE_TO_SCORE.get(risk_profile, 3)
    pr_score = max(1, min(5, round(std_dev_port / 0.08)))

    # ── Top 5 holdings ──
    top5 = df.nlargest(5, 'weight')

    # ── PDF setup ──
    footer = f"InFocus — Personal Investment Summary  |  Yield Financial Advisors, Inc.  |  {datetime.now().strftime('%Y-%m-%d')}"
    c = NumberedCanvas(str(OUTPUT_PDF), pagesize=letter, footer_text=footer)
    W, H = letter

    # ════════════════════ PAGE 1 ════════════════════
    c.saveState()
    c.translate(SHIFT_X, 0)

    # Logo
    if LOGO_FILE.exists():
        try:
            c.drawImage(str(LOGO_FILE), W-120-72, H-91-40,
                        width=120, height=91, preserveAspectRatio=True, mask="auto")
        except: pass

    # Header
    # InFocus branding
    c.setFont("Helvetica-Bold", 28); c.setFillColorRGB(0.102, 0.306, 0.475)
    c.drawString(72, H-65, "InFocus")
    iw = c.stringWidth("InFocus", "Helvetica-Bold", 28)
    c.setFont("Helvetica-Oblique", 12); c.setFillColorRGB(0.145, 0.769, 0.078)
    c.drawString(72, H-82, "Personal Investment Summary")
    c.setStrokeColorRGB(0.102, 0.306, 0.475); c.setLineWidth(2)
    c.line(72, H-88, 72+iw+80, H-88)
    c.setFont("Helvetica-Bold", 16); c.setFillColorRGB(0,0,0)
    c.drawString(72, H-105, client_name)
    c.setFont("Helvetica",12)
    c.drawString(72, H-120, f"Risk Profile: {risk_profile}  |  Age: {data['age']}  |  Risk Score: {data['risk_score']}")

    # ── Return boxes ──
    y = H-155
    bw, bh = 160, 60
    c.setStrokeColorRGB(0.145, 0.769, 0.078)
    c.rect(72, y-bh, bw, bh, stroke=1, fill=0)
    c.setFont("Helvetica-Bold",12); c.drawString(82, y-20, "Annualized Return")
    c.setFont("Helvetica",14)
    c.drawString(82, y-36, f"3-Month: {format_pct(three_mo_ret)}")
    c.drawString(82, y-52, f"1-Year:  {format_pct(one_yr_ret)}")

    c.rect(72+bw+15, y-bh, bw, bh, stroke=1, fill=0)
    c.setFont("Helvetica-Bold",12); c.drawString(82+bw+15, y-20, "Portfolio Risk")
    c.setFont("Helvetica",14)
    c.drawString(82+bw+15, y-36, f"Std Dev: {format_pct(std_dev_port)}")
    c.drawString(82+bw+15, y-52, f"Sharpe:  {sharpe:.2f}")

    # ── Right panel ──
    px_r = 420
    py_r = H-160
    c.setFont("Helvetica-Bold",14); c.drawString(px_r, py_r, "Portfolio Return Overview")
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(2)
    c.line(px_r, py_r-3, px_r+172, py_r-3)

    c.setFont("Helvetica",14);  c.drawString(px_r, py_r-18, "3-Month Return")
    c.setFont("Helvetica-Bold",24); c.drawString(px_r, py_r-50, format_pct(three_mo_ret))
    c.setFont("Helvetica",10)
    c.drawString(px_r, py_r-65, f"({format_curr(total_value*three_mo_ret)})")

    # Top 3 bar chart
    chart_y = py_r-90
    c.setFont("Helvetica-Bold",13); c.drawString(px_r, chart_y, "Top Return Contributors")
    chart_y -= 15
    top3 = df.nlargest(3,'ret_1yr')
    max_r = top3['ret_1yr'].max() or 1e-6
    bar_w, bar_sp, max_bh = 28, 44, 55
    bx_off = (172 - (2*bar_sp+bar_w))/2
    for i, (_, row) in enumerate(top3.iterrows()):
        bx = px_r + bx_off + i*bar_sp
        bh2 = (row['ret_1yr']/max_r)*max_bh
        c.setFillColorRGB(0.6,0.7,0.9)
        c.rect(bx, chart_y-70, bar_w, bh2, stroke=0, fill=1)
        c.setFillColorRGB(0,0,0); c.setFont("Helvetica",9)
        c.drawCentredString(bx+bar_w/2, chart_y-80, clean_sym(row['symbol'])[:8])
        c.drawCentredString(bx+bar_w/2, chart_y-90, format_pct(row['ret_1yr']))

    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(1)
    c.line(px_r, py_r-200, px_r+172, py_r-200)

    # Diversification
    div_y = py_r-220
    c.setFont("Helvetica-Bold",13); c.drawString(px_r, div_y, "Diversification Factors")
    c.setFont("Helvetica-Bold",20); c.drawString(px_r, div_y-20, div['grade'])
    c.setFont("Helvetica-Bold",10); c.drawString(px_r, div_y-35, div['label'])
    c.setFont("Helvetica",9)
    txt = c.beginText(px_r, div_y-52); txt.setLeading(13)
    for line in [
        f"Effective asset classes: {div['effective']:.1f}",
        f"Overweight: {div['over_ac']}",
        f"  ({div['over_val']*100:+.1f}%)",
        f"Underweight: {div['under_ac']}",
        f"  ({div['under_val']*100:+.1f}%)",
    ]:
        txt.textLine(line)
    c.drawText(txt)

    draw_expectations(c, x=420, y=235, width=165, rt_score=rt_score, pr_score=pr_score)

    # ── Top 5 Holdings table ──
    y = H-255
    c.setFont("Helvetica-Bold",16); c.setFillColorRGB(0,0,0)
    c.drawString(72, y, "Top 5 Holdings")
    # Green underline
    title_w = c.stringWidth("Top 5 Holdings","Helvetica-Bold",16)
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(2)
    c.line(72, y-4, 72+title_w, y-4)
    y -= 18
    c.setFont("Helvetica-Bold",10); c.setFillColorRGB(0,0,0)
    c.drawString(72,y,"Holding"); c.drawString(250,y,"Symbol")
    c.drawRightString(330,y,"Weight"); c.drawRightString(410,y,"Value")
    y -= 14; c.setFont("Helvetica",10)
    # Filter out comparison rows from top 5
    skip = ['yieldsa','benchma','clientp','portfolio','q1','q2','q3','q4']
    top5_clean = df[~df['name'].str.lower().str[:8].isin(skip)].nlargest(5,'weight')
    for _,row in top5_clean.iterrows():
        c.drawString(72,y,str(row['name'])[:30])
        c.drawString(250,y,clean_sym(row['symbol'])[:8])
        c.drawRightString(330,y,format_pct(row['weight']))
        c.drawRightString(410,y,format_curr(row['mv']))
        y -= 14

    # ── Risk vs Return chart ──
    draw_risk_return(c, x=70, y=90, w=320, h=260,
        port_ret=one_yr_ret,      port_risk=std_dev_port,
        bench_ret=bench_ret_ann,  bench_risk=bench_risk_ann,
        yield_ret=yield_ret_ann,  yield_risk=yield_risk_ann,
        asset_classes=asset_classes,
        risk_profile=risk_profile)

    c.restoreState()

    # ════════════════════ PAGE 2 ════════════════════
    c.showPage()
    c.translate(SHIFT_X, 0)

    # ── Deposits / Withdrawals panel (top right page 2) ──────────────────────
    px2 = 430; py2 = H - 72  # Aligned with rolling returns chart top
    c.setFont("Helvetica-Bold", 14); c.setFillColorRGB(0,0,0)
    c.drawString(px2, py2, "Account Activity")
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(2)
    tw = c.stringWidth("Account Activity","Helvetica-Bold",14)
    c.line(px2, py2-4, px2+tw, py2-4)

    net_3mo = dep_3mo - wdraw_3mo
    net_1yr = dep_1yr - wdraw_1yr

    rows = [
        ("Portfolio Balance",       port_balance, False),
        ("Deposits (3 Month)",      dep_3mo,      False),
        ("Deposits (1 Year)",       dep_1yr,      False),
        ("Withdrawals (3 Month)",   wdraw_3mo,    False),
        ("Withdrawals (1 Year)",    wdraw_1yr,    False),
        (None, None, None),  # divider
        ("Net Contributions (3 Mo)", net_3mo,     True),
        ("Net Contributions (1 Yr)", net_1yr,     True),
    ]
    ry = py2 - 24
    c.setFont("Helvetica", 10)
    for item in rows:
        label, val, is_net = item
        if label is None:
            # Draw divider line
            c.setStrokeColorRGB(0.8,0.8,0.8); c.setLineWidth(0.5)
            c.line(px2, ry+6, px2+170, ry+6)
            ry -= 8
            continue
        c.setFillColorRGB(0.3,0.3,0.3)
        c.setFont("Helvetica-Bold" if is_net else "Helvetica", 10)
        c.drawString(px2, ry, label)
        # Color net positive green, negative red
        if is_net:
            if val >= 0: c.setFillColorRGB(0.0, 0.5, 0.0)
            else:        c.setFillColorRGB(0.8, 0.1, 0.1)
        else:
            c.setFillColorRGB(0,0,0)
        c.setFont("Helvetica-Bold", 10)
        c.drawRightString(px2+170, ry, format_curr(val))
        c.setFont("Helvetica", 10)
        ry -= 17

    # Rolling returns chart
    draw_rolling_returns(c, x=70, y=H-310, w=360, h=210,
        client_q=client_q, bench_q=bench_q, yield_q=yield_q)

    # ── All Holdings table ──
    y = H-360
    c.setFillColorRGB(0,0,0)
    c.setFont("Helvetica-Bold",16); c.drawString(72, y, "All Holdings")
    y -= 14
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(2)
    c.line(72, y+8, 540, y+8)
    c.setFont("Helvetica-Bold",10)
    c.drawString(72,y,"Holding"); c.drawString(255,y,"Symbol")
    c.drawRightString(345,y,"Weight"); c.drawRightString(420,y,"Value")
    c.drawRightString(490,y,"3-Mo Ret"); c.drawRightString(545,y,"1-Yr Ret")
    y -= 14; c.setFont("Helvetica",9)

    # Filter out comparison rows from All Holdings
    skip_pfx = ['yieldsa','benchma','clientp','portfolio']
    df_clean = df[~df['name'].str.lower().str[:8].isin(skip_pfx)]
    for _,row in df_clean.iterrows():
        if y < 60:
            c.showPage(); c.translate(SHIFT_X, 0)
            y = H-72
            c.setFont("Helvetica-Bold",14); c.drawString(72,y,"All Holdings (continued)")
            y -= 20; c.setFont("Helvetica",9)
        c.drawString(72,y,str(row['name'])[:32])
        c.drawString(255,y,clean_sym(row['symbol'])[:10])
        c.drawRightString(345,y,format_pct(row['weight']))
        c.drawRightString(420,y,format_curr(row['mv']))
        c.drawRightString(490,y,format_pct(row['ret_3mo']))
        c.drawRightString(545,y,format_pct(row['ret_1yr']))
        y -= 13

    # ════════════════════ DISCLOSURE ════════════════════
    c.showPage(); c.translate(SHIFT_X, 0)
    disclosure = (
        "©2026 Yield Financial Advisors, Inc. All Rights Reserved. InFocus is a personal investment summary report produced by Yield Financial Advisors. "
        "The information, data, analysis and opinions contained in this report "
        "include the confidential and proprietary information of Yield Financial Advisors; "
        "may include or be derived from account information provided by your financial "
        "representative which cannot be verified by Yield Financial Advisors; "
        "may not be copied or redistributed; does not constitute investment advice; "
        "are provided solely for informational purposes and do not constitute an offer "
        "to buy or sell a security; and are not warranted to be correct, complete or accurate. "
        "Yield Financial Advisors shall not be responsible for any trading decisions, damages "
        "or other losses resulting from the use of this information, data, analysis or opinion."
    )
    c.setFillColorRGB(0,0,0); c.setFont("Helvetica-Bold",16)
    c.drawString(90, 200, "Disclosure")
    c.setStrokeColorRGB(0.145, 0.769, 0.078); c.setLineWidth(1)
    c.line(89,192,520,192)
    c.setFont("Helvetica",10)
    txt = c.beginText(90,178); txt.setLeading(13)
    for line in textwrap.wrap(disclosure, width=105):
        txt.textLine(line)
    c.drawText(txt)

    c.showPage()
    c.save()
    print(f"✓ Report saved to: {OUTPUT_PDF}")

    # Open the PDF
    import sys, subprocess
    if sys.platform == "darwin":
        subprocess.Popen(["open", str(OUTPUT_PDF)])
    elif sys.platform == "win32":
        os.startfile(str(OUTPUT_PDF))
    else:
        subprocess.Popen(["xdg-open", str(OUTPUT_PDF)])

if __name__ == "__main__":
    main()
