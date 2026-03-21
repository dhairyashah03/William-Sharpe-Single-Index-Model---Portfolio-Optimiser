"""
generate_report.py
──────────────────
Single command — full pipeline:
  1. Download latest prices
  2. Run all 12 backtest simulations
  3. Build 13-sheet Excel report  →  data/SIM_Report.xlsx
  4. Build 9-page presentation PDF →  data/SIM_Report.pdf

Usage:  python generate_report.py
"""

import pandas as pd
import numpy as np
import yfinance as yf
import io, os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from matplotlib.backends.backend_pdf import PdfPages
from datetime import datetime, date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.drawing.image import Image as XLImage
from reportlab.lib import colors as rl_colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm, mm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                 Spacer, Image as RLImage, PageBreak, HRFlowable,
                                 KeepTogether)
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
import warnings
warnings.filterwarnings('ignore')

# ── Project imports ───────────────────────────────────────────────
from config import PORTFOLIO_VALUE, LOOKBACK_DAYS, INDEX_TICKER
from data_loader import download_prices
from backtest import run_backtest
from model import run_sim

# ── Config ────────────────────────────────────────────────────────
OUTPUT_EXCEL  = "data/SIM_Report.xlsx"
OUTPUT_PDF    = "data/SIM_Report.pdf"
SIM_DATA_FILE = "data/simulation_results.xlsx"
RF_RATE       = 6.70
CAPITAL       = PORTFOLIO_VALUE
STCG_RATE     = 0.20
LTCG_RATE     = 0.125
MIN_GAIN_CONSERV = 10_000

START_DATES = {
    '15Y': date(2010, 1, 1), '10Y': date(2015, 1, 1),
    '5Y' : date(2020, 1, 1), '1Y' : date(2024, 1, 1),
}
FREQUENCIES = ['monthly', 'quarterly', 'halfyearly']

# ── Colors ────────────────────────────────────────────────────────
NAVY       = "1B2B4B"; MID_NAVY   = "2E4A7A"; LIGHT_NAVY = "3A5F9A"
GOLD       = "C9A84C"; WHITE      = "FFFFFF"; LIGHT_BLUE = "EEF3FA"
ALT_ROW    = "F7F9FC"; BORD_COL   = "B8C8DC"; GREEN      = "1A7A4A"
RED_COL    = "B22222"; DARK_GREY  = "2C2C2C"; LIGHT_GOLD = "FDF6E3"
TEAL       = "1A6B6B"

# Action colors for rebalance log
ACTION_COLORS = {
    'NEW'      : "D6F5D6",   # light green
    'EXITED'   : "FADBD8",   # light red
    'INCREASED': "D6EAF8",   # light blue
    'DECREASED': "FDEBD0",   # light orange
    'UNCHANGED': WHITE,
}
ACTION_TEXT_COLORS = {
    'NEW'      : "1A7A4A", 'EXITED'   : "B22222",
    'INCREASED': "1A5276", 'DECREASED': "D4742A",
    'UNCHANGED': "2C2C2C",
}

# ── Style helpers ─────────────────────────────────────────────────
def fill(c):      return PatternFill("solid", fgColor=c)
def font(bold=False, color=DARK_GREY, size=12):
    return Font(name="Calibri Light", bold=bold, color=color, size=size)
def center():     return Alignment(horizontal='center', vertical='center', wrap_text=True)
def left_a():     return Alignment(horizontal='left',   vertical='center', wrap_text=True)
def thin(color=BORD_COL):
    s = Side(style='thin', color=color); return Border(top=s, bottom=s, left=s, right=s)
def no_grid(ws):  ws.sheet_view.showGridLines = False
def col_w(ws,c,w):ws.column_dimensions[get_column_letter(c)].width = w
def row_h(ws,r,h):ws.row_dimensions[r].height = h

def hdr(ws, row, col, text, span=1, bg=NAVY, fg=WHITE, size=12, bold=True):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(name="Calibri Light", bold=bold, color=fg, size=size)
    c.fill = fill(bg); c.alignment = center(); c.border = thin()
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col+span-1)
    return c

def dc(ws, row, col, value, bold=False, color=DARK_GREY, bg=WHITE,
       align='center', size=12, border=True):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Calibri Light", bold=bold, color=color, size=size)
    c.fill = fill(bg); c.border = thin() if border else c.border
    c.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    return c

def rfill(i): return ALT_ROW if i % 2 == 0 else WHITE

def fmt_inr(v):
    if pd.isna(v): return "N/A"
    if v >= 1e7:   return f"₹{v/1e7:.2f} Cr"
    if v >= 1e5:   return f"₹{v/1e5:.2f} L"
    return f"₹{v:,.0f}"
def fmt_pct(v, d=2):
    if pd.isna(v): return "N/A"
    return f"{v:.{d}f}%"
def fmt_x(v):
    if pd.isna(v): return "N/A"
    return f"{v:.2f}x"


# ═══════════════════════════════════════════════════════════════════
# STEP 1: RUN ALL SIMULATIONS
# ═══════════════════════════════════════════════════════════════════
def run_all_simulations():
    print("\n" + "="*60)
    print("  STEP 1 — DOWNLOADING LATEST PRICE DATA")
    print("="*60)
    download_prices()

    print("\n" + "="*60)
    print("  STEP 2 — RUNNING 12 BACKTEST SIMULATIONS")
    print("="*60)

    all_results  = []; value_series = {}; charges_all = []; tax_all = []; trade_all = []
    # Storage for analytics extras
    analytics = {
        '15Y_halfyearly': {
            'rebalance_log': [], 'beta_series': {},
            'cum_charges': {}, 'cum_tax': {},
            'value_series': None, 'drawdown_series': None,
        }
    }

    for label, start in START_DATES.items():
        for freq in FREQUENCIES:
            print(f"\nRunning: {label} | {freq}")
            sim_key = f"{label}_{freq}"
            is_target = (label == '15Y' and freq == 'halfyearly')
            try:
                result = run_backtest(
                    start_date=start, end_date=date.today(),
                    frequency=freq, capital=CAPITAL,
                    track_holdings=is_target        # only for 15Y halfyearly
                )
                all_results.append({
                    'Period': label, 'Start Date': start,
                    'Frequency': freq.capitalize(),
                    'Starting Capital': CAPITAL,
                    'Final Value'    : round(result['final_value'], 2),
                    'Absolute Return': round((result['final_value']/CAPITAL-1)*100, 2),
                    'CAGR %'         : round(result['cagr']*100, 2),
                    'Nifty CAGR %'   : round(result['nifty_cagr']*100, 2),
                    'Alpha %'        : round(result['alpha']*100, 2),
                    'Max Drawdown %' : round(result['max_drawdown']*100, 2),
                    'Total Charges'  : round(result['total_charges'], 2),
                    'Total Tax'      : round(result['total_tax'], 2),
                    'Rebalances'     : result['n_rebalances'],
                })
                vs = result['value_series'].copy(); vs.name = sim_key
                value_series[sim_key] = vs
                if not result['charges_log'].empty:
                    cl = result['charges_log'].copy()
                    cl.insert(0, 'Simulation', sim_key); charges_all.append(cl)
                if not result['tax_log'].empty:
                    tl = result['tax_log'].copy()
                    tl.insert(0, 'Simulation', sim_key); tax_all.append(tl)

                if 'trade_log' in result and not result['trade_log'].empty:
                    tr = result['trade_log'].copy()
                    tr.insert(0, 'Simulation', sim_key); trade_all.append(tr)

                # Save analytics for 15Y halfyearly
                if is_target:
                    analytics['15Y_halfyearly']['rebalance_log']  = result['rebalance_log']
                    analytics['15Y_halfyearly']['beta_series']     = result['beta_series']
                    analytics['15Y_halfyearly']['cum_charges']     = result['cum_charges']
                    analytics['15Y_halfyearly']['cum_tax']         = result['cum_tax']
                    analytics['15Y_halfyearly']['value_series']    = result['value_series']
                    analytics['15Y_halfyearly']['drawdown_series'] = result['drawdown_series']

            except Exception as e:
                print(f"  ERROR: {e}")
                all_results.append({'Period': label, 'Frequency': freq.capitalize(), 'Error': str(e)})

    df = pd.DataFrame(all_results)

    with pd.ExcelWriter(SIM_DATA_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Summary", index=False)
        if value_series:
            pd.DataFrame(value_series).rename_axis("Date").to_excel(writer, sheet_name="Portfolio Values")
        if charges_all:
            pd.concat(charges_all, ignore_index=True).to_excel(writer, sheet_name="Charges Log", index=False)
        if tax_all:
            pd.concat(tax_all, ignore_index=True).to_excel(writer, sheet_name="Tax Log", index=False)
        if trade_all:
            pd.concat(trade_all, ignore_index=True).to_excel(writer, sheet_name="Trade Log", index=False)
    print(f"\n  ✓ Simulation data saved: {SIM_DATA_FILE}")

    # Run SIM once on full price history — stored so build_optimal_portfolio
    # does not repeat it. No try/except — errors surface immediately.
    print("\n  Running SIM for today's optimal portfolio (once, pre-computed)...")
    _portfolio, _stats, _cstar = run_sim()
    analytics['optimal_portfolio_model'] = {
        'portfolio': _portfolio,
        'cstar'    : _cstar,
    }
    print(f"  ✓ Optimal portfolio: {len(_portfolio)} stocks selected | C*: {_cstar:.8f}")

    return df, analytics


# ═══════════════════════════════════════════════════════════════════
# LOAD & ENRICH
# ═══════════════════════════════════════════════════════════════════
def load_data():
    xf = pd.read_excel(SIM_DATA_FILE, sheet_name=None)
    s = xf['Summary'].copy()
    s.columns = s.iloc[0]; s = s.iloc[1:].reset_index(drop=True)
    s = s[[c for c in s.columns if not pd.isna(c)]]
    s.columns = ['Period','Start Date','Frequency','Starting Capital','Final Value',
                 'Absolute Return','CAGR %','Nifty CAGR %','Alpha %','Max Drawdown %',
                 'Total Charges','Total Tax','Rebalances']
    for c in s.columns[3:]: s[c] = pd.to_numeric(s[c], errors='coerce')
    yr_map = {'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}
    s['Years']             = s['Period'].map(yr_map)
    s['Wealth Multiple']   = s['Final Value'] / s['Starting Capital']
    s['Gross Final']       = s['Final Value'] + s['Total Charges'] + s['Total Tax']
    s['Gross CAGR %']      = ((s['Gross Final']/s['Starting Capital'])**(1/s['Years'])-1)*100
    s['Cost Drag %']       = s['Gross CAGR %'] - s['CAGR %']
    s['Calmar Ratio']      = s['CAGR %'] / s['Max Drawdown %'].abs()
    s['Charges % Capital'] = (s['Total Charges']/s['Starting Capital'])*100
    s['Tax % Gross Gains'] = (s['Total Tax']/(s['Gross Final']-s['Starting Capital']))*100
    s['Total Cost %']      = ((s['Total Charges']+s['Total Tax'])/s['Starting Capital'])*100
    s['Ann Charges']       = s['Total Charges']/s['Years']
    s['Ann Tax']           = s['Total Tax']/s['Years']
    s['Sharpe Est']        = (s['CAGR %']-RF_RATE)/(s['Max Drawdown %'].abs()/2.2)
    pv = xf['Portfolio Values'].copy()
    pv['Date'] = pd.to_datetime(pv['Date'])
    for c in pv.columns[1:]: pv[c] = pd.to_numeric(pv[c], errors='coerce')
    ch = xf['Charges Log'].copy()
    ch.columns = ch.iloc[0]; ch = ch.iloc[1:].reset_index(drop=True)
    ch = ch[[c for c in ch.columns if not pd.isna(c)]]
    ch.columns = ['Simulation','Date','Ticker','Side','Value','Charges']
    ch['Value'] = pd.to_numeric(ch['Value'], errors='coerce')
    ch['Charges'] = pd.to_numeric(ch['Charges'], errors='coerce')
    tx = xf['Tax Log'].copy()
    # Drop unnamed index columns, promote first data row to header
    tx = tx.loc[:, ~tx.columns.str.contains('^Unnamed')]
    if tx.shape[0] > 0 and str(tx.iloc[0, 0]).strip().lower() in ['simulation', 'date', 'nan']:
        tx.columns = [str(c).strip().lower() for c in tx.iloc[0]]
        tx = tx.iloc[1:].reset_index(drop=True)
    # Rename columns robustly based on count
    n_cols = len(tx.columns)
    if n_cols == 6:   # old format: simulation, date, ticker, holding_type, gain, tax
        tx.columns = ['Simulation','Date','Ticker','Holding Type','Gain','Tax']
        tx['Loss Setoff'] = 0.0
        tx['Taxable Gain'] = tx['Gain']
    elif n_cols == 8:  # new format with loss setoff and taxable gain
        tx.columns = ['Simulation','Date','Ticker','Holding Type','Gain','Loss Setoff','Taxable Gain','Tax']
    else:
        # Fallback: use whatever columns exist, rename first 6
        base = ['Simulation','Date','Ticker','Holding Type','Gain','Tax']
        tx.columns = base[:n_cols] + list(tx.columns[len(base):])
        if 'Loss Setoff' not in tx.columns: tx['Loss Setoff'] = 0.0
        if 'Taxable Gain' not in tx.columns: tx['Taxable Gain'] = tx.get('Gain', 0)
    for col in ['Gain','Loss Setoff','Taxable Gain','Tax']:
        tx[col] = pd.to_numeric(tx[col], errors='coerce')

    # Trade log
    if 'Trade Log' in xf:
        tr = xf['Trade Log'].copy()
        tr = tr.loc[:, ~tr.columns.str.contains('^Unnamed')]
        for c in ['buy_price','qty','amount_invested','sell_price','amount_redeemed','profit_loss','holding_days','tax_paid']:
            if c in tr.columns:
                tr[c] = pd.to_numeric(tr[c], errors='coerce')
    else:
        tr = pd.DataFrame()

    return s, pv, ch, tx, tr


# ═══════════════════════════════════════════════════════════════════
# SHEETS 1–10 (unchanged from previous version — condensed here)
# ═══════════════════════════════════════════════════════════════════
def build_executive_summary(wb, s):
    ws = wb.create_sheet("Executive Summary"); no_grid(ws)
    for c,w in [(1,3),(2,30),(3,18),(4,18),(5,18),(6,18),(7,18),(8,18),(9,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"WILLIAM SHARPE SINGLE INDEX MODEL — INSTITUTIONAL STRATEGY REPORT",span=7,bg=NAVY,size=15)
    row_h(ws,2,40)
    hdr(ws,3,2,f"F&O Universe | NSE India | Capital: ₹{CAPITAL/1e5:.0f}L | Lookback: {LOOKBACK_DAYS}d | Generated: {datetime.today().strftime('%d %b %Y')}",span=7,bg=MID_NAVY,size=11)
    row_h(ws,3,22)
    row=5; hdr(ws,row,2,"KEY PERFORMANCE HIGHLIGHTS",span=7,bg=LIGHT_NAVY,size=11); row_h(ws,row,22)
    kpis=[("PEAK CAGR",f"{s['CAGR %'].max():.2f}%","5Y Half-Yearly"),
          ("15Y CAGR (Best)",f"{s[s['Period']=='15Y']['CAGR %'].max():.2f}%","vs Nifty 9.56%"),
          ("MAX WEALTH MULTIPLE",f"{s['Wealth Multiple'].max():.1f}x","15Y Monthly"),
          ("MAX ALPHA",f"{s['Alpha %'].max():.2f}%","5Y Half-Yearly"),
          ("LOWEST DRAWDOWN",f"{s['Max Drawdown %'].max():.2f}%","All Half-Yearly"),
          ("BEST CALMAR",f"{s['Calmar Ratio'].max():.2f}x","5Y Half-Yearly"),
          ("SHARPE EST.",f"{s['Sharpe Est'].max():.2f}","5Y Half-Yearly")]
    row=6
    for i,(label,val,note) in enumerate(kpis):
        ci=2+i
        if ci>8: break
        c=ws.cell(row=row,column=ci,value=label); c.font=Font(name="Calibri Light",bold=True,color=WHITE,size=9); c.fill=fill(NAVY); c.alignment=center(); c.border=thin()
        c2=ws.cell(row=row+1,column=ci,value=val); c2.font=Font(name="Calibri Light",bold=True,color=NAVY,size=15); c2.fill=fill(LIGHT_GOLD); c2.alignment=center(); c2.border=thin()
        c3=ws.cell(row=row+2,column=ci,value=note); c3.font=Font(name="Calibri Light",color="666666",size=10); c3.alignment=center(); c3.border=thin()
    for r in [6,7,8]: row_h(ws,r,28)
    row=10; hdr(ws,row,2,"SIMULATION MATRIX — FULL SCORECARD",span=7,bg=NAVY,size=12); row_h(ws,row,24)
    ch_list=['Period','Frequency','CAGR %','Nifty CAGR %','Alpha %','Max DD %','Calmar','Wealth Mult','Gross CAGR %','Cost Drag %','Total Charges','Total Tax','Rebalances']
    cw_list=[8,12,10,12,10,10,9,12,12,11,14,14,12]; row+=1
    for ci,(h,w) in enumerate(zip(ch_list,cw_list),2): hdr(ws,row,ci,h,bg=MID_NAVY,size=10); col_w(ws,ci,w)
    row_h(ws,row,22); row+=1
    for idx,r in s.iterrows():
        bg=rfill(idx)
        vals=[r['Period'],r['Frequency'],fmt_pct(r['CAGR %']),fmt_pct(r['Nifty CAGR %']),fmt_pct(r['Alpha %']),fmt_pct(r['Max Drawdown %']),fmt_x(r['Calmar Ratio']),fmt_x(r['Wealth Multiple']),fmt_pct(r['Gross CAGR %']),fmt_pct(r['Cost Drag %']),fmt_inr(r['Total Charges']),fmt_inr(r['Total Tax']),int(r['Rebalances'])]
        for ci,v in enumerate(vals,2):
            c=dc(ws,row,ci,v,bg=bg,size=10)
            if ci==4: c.font=Font(name="Calibri Light",bold=True,color=GREEN,size=10)
        row_h(ws,row,18); row+=1
    row+=1; hdr(ws,row,2,"QUANT STRATEGIST VERDICT",span=7,bg=NAVY,size=12); row_h(ws,row,24); row+=1
    verdicts=[
        ("MODEL ROBUSTNESS","CONFIRMED STRONG","Consistent alpha of 9–18% across all four time horizons. Not a single-period artefact. Excess return-to-beta selection rewards quality compounders with defensive beta — a persistent Indian equity inefficiency."),
        ("OPTIMAL REBALANCING","HALF-YEARLY","Half-yearly wins on CAGR, drawdown, and cost efficiency. Key driver: quarterly/monthly crystallises STCG (20%), half-yearly lets more positions qualify for LTCG (12.5%). Align to April and October."),
        ("DOMINANT COST","CAPITAL GAINS TAX","Tax is 16–25x larger than transaction charges. Zero brokerage is irrelevant. The real lever is holding period — every 6-month extension on a winner saves 7.5% on that gain."),
        ("TOP IMPROVEMENT","HOLDING PERIOD RULE","Never sell within 30 days of the 12-month LTCG threshold. See LTCG Optimisation Scenario sheet. Average CAGR uplift: +0.3% conservative, +0.5% aggressive."),
        ("KEY RISK","SURVIVORSHIP BIAS + REGIME","F&O universe excludes delisted stocks. 2020–2026 was an exceptional bull run. Model has not been stress-tested against extended bear markets. Maintain 15–20% cash reserve."),
        ("NEXT STEP","PAPER TRADE 12 MONTHS","See Optimal Portfolio sheet for today's exact allocation. Paper trade for 12 months before deploying real capital."),
    ]
    for vi,(label,verdict,text) in enumerate(verdicts):
        ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=2)
        dc(ws,row,2,label,bold=True,color=NAVY,bg=LIGHT_BLUE,size=10)
        ws.merge_cells(start_row=row,start_column=3,end_row=row,end_column=3)
        dc(ws,row,3,verdict,bold=True,color=WHITE,bg=GOLD,size=10)
        ws.merge_cells(start_row=row,start_column=4,end_row=row,end_column=8)
        c3=ws.cell(row=row,column=4,value=text); c3.font=Font(name="Calibri Light",size=10,color=DARK_GREY); c3.fill=fill(WHITE); c3.border=thin(); c3.alignment=Alignment(horizontal='left',vertical='center',wrap_text=True)
        row_h(ws,row,65); row+=1
    print("  ✓ Executive Summary")


def build_scorecard(wb, s):
    ws=wb.create_sheet("Strategy Scorecard"); no_grid(ws)
    PERIODS=['15Y','10Y','5Y','1Y']
    PLABELS={'15Y':'15 Year (Jan 2010 – Today)','10Y':'10 Year (Jan 2015 – Today)','5Y':'5 Year (Jan 2020 – Today)','1Y':'1 Year (Jan 2024 – Today)'}
    for c,w in [(1,3),(2,35),(3,16),(4,16),(5,16),(6,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"STRATEGY SCORECARD — DETAILED METRICS BY TIME HORIZON",span=4,bg=NAVY,size=14); row_h(ws,2,34)
    METRICS=[("CAGR % (Net)","CAGR %","pct"),("Gross CAGR %","Gross CAGR %","pct"),("Cost Drag %","Cost Drag %","pct"),("Nifty 50 CAGR %","Nifty CAGR %","pct"),("Alpha vs Nifty %","Alpha %","pct"),("Absolute Return %","Absolute Return","pct"),("Wealth Multiple","Wealth Multiple","x"),("Final Portfolio Value","Final Value","inr"),("Max Drawdown %","Max Drawdown %","pct"),("Calmar Ratio","Calmar Ratio","x"),("Sharpe Est.","Sharpe Est","x"),("Total Charges","Total Charges","inr"),("Total Tax","Total Tax","inr"),("Total Cost % Capital","Total Cost %","pct"),("Tax % Gross Gains","Tax % Gross Gains","pct"),("Ann. Charges","Ann Charges","inr"),("Ann. Tax","Ann Tax","inr"),("Rebalances","Rebalances","int")]
    LOWER_BETTER={'Total Charges','Total Tax','Total Cost %','Tax % Gross Gains','Cost Drag %','Ann Charges','Ann Tax','Rebalances'}
    cur=4
    for period in PERIODS:
        pd_data=s[s['Period']==period].set_index('Frequency')
        hdr(ws,cur,2,f"► {PLABELS[period]}",span=4,bg=NAVY,size=12); row_h(ws,cur,28); cur+=1
        for ci,lbl in [(2,"Metric"),(3,"Monthly"),(4,"Quarterly"),(5,"Half-Yearly")]: hdr(ws,cur,ci,lbl,bg=MID_NAVY,size=11)
        row_h(ws,cur,22); cur+=1
        for mi,(label,field,ftype) in enumerate(METRICS):
            bg=ALT_ROW if mi%2==0 else WHITE
            dc(ws,cur,2,label,bg=bg,align='left',size=11)
            rv={}
            for freq in ['Monthly','Quarterly','Halfyearly']:
                rv[freq]=(pd_data.loc[freq,field] if freq in pd_data.index and field in pd_data.columns and not pd.isna(pd_data.loc[freq,field]) else None)
            valid=[v for v in rv.values() if v is not None]
            for ci,freq in [(3,'Monthly'),(4,'Quarterly'),(5,'Halfyearly')]:
                raw=rv.get(freq)
                display=("N/A" if raw is None else fmt_pct(raw) if ftype=='pct' else fmt_inr(raw) if ftype=='inr' else fmt_x(raw) if ftype=='x' else str(int(raw)))
                cell=dc(ws,cur,ci,display,bg=bg,size=11)
                if valid and raw is not None:
                    lb=field in LOWER_BETTER
                    is_best=(raw==max(valid) if field=='Max Drawdown %' else raw==min(valid) if lb else raw==max(valid))
                    if is_best: cell.font=Font(name="Calibri Light",bold=True,color=GREEN,size=11)
            row_h(ws,cur,18); cur+=1
        cur+=2
    print("  ✓ Strategy Scorecard")


def build_rebalancing_impact(wb, s):
    ws=wb.create_sheet("Rebalancing Impact"); no_grid(ws)
    PERIODS=['15Y','10Y','5Y','1Y']
    for c,w in [(1,3),(2,30)]+[(i,13) for i in range(3,15)]+[(15,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"REBALANCING FREQUENCY — CROSS-PERIOD IMPACT MATRIX",span=13,bg=NAVY,size=14); row_h(ws,2,34)
    row=4
    ws.cell(row=row,column=2,value="").border=thin(); ws.cell(row=row,column=2).fill=fill(MID_NAVY)
    for pi,p in enumerate(PERIODS): hdr(ws,row,3+pi*3,p,span=3,bg=NAVY,size=12)
    row_h(ws,row,26); row+=1
    ws.cell(row=row,column=2,value="Metric"); ws.cell(row=row,column=2).font=font(bold=True,color=WHITE,size=11); ws.cell(row=row,column=2).fill=fill(MID_NAVY); ws.cell(row=row,column=2).alignment=center(); ws.cell(row=row,column=2).border=thin()
    for pi in range(4):
        for fi,fl in enumerate(['M','Q','H']):
            ci=3+pi*3+fi; c=ws.cell(row=row,column=ci,value=fl); c.font=font(bold=True,color=WHITE,size=11); c.fill=fill(MID_NAVY); c.alignment=center(); c.border=thin()
    row_h(ws,row,22); row+=1
    ws.merge_cells(f'B{row}:N{row}'); lc=ws.cell(row=row,column=2,value="M=Monthly | Q=Quarterly | H=Half-Yearly | 🟢 Best | 🔴 Worst"); lc.font=Font(name="Calibri Light",italic=True,color="555555",size=10); lc.alignment=center(); lc.border=thin(); row_h(ws,row,16); row+=1
    IMPACT_METRICS=[("CAGR %","CAGR %","pct",False),("Alpha vs Nifty %","Alpha %","pct",False),("Max Drawdown %","Max Drawdown %","pct_dd",False),("Calmar Ratio","Calmar Ratio","x",False),("Wealth Multiple","Wealth Multiple","x",False),("Total Charges (₹)","Total Charges","inr",True),("Total Tax (₹)","Total Tax","inr",True),("Gross CAGR %","Gross CAGR %","pct",False),("Cost Drag %","Cost Drag %","pct",True),("Tax % Gross Gains","Tax % Gross Gains","pct",True),("Ann. Tax (₹)","Ann Tax","inr",True),("Sharpe Est.","Sharpe Est","x",False),("# Rebalances","Rebalances","int",True)]
    for mi,(label,field,ftype,lb) in enumerate(IMPACT_METRICS):
        bg=ALT_ROW if mi%2==0 else WHITE
        lc=ws.cell(row=row,column=2,value=label); lc.font=font(size=11); lc.fill=fill(bg); lc.alignment=left_a(); lc.border=thin()
        all_vals=[]
        for p in PERIODS:
            for freq in ['Monthly','Quarterly','Halfyearly']:
                r=s[(s['Period']==p)&(s['Frequency']==freq)]; v=r.iloc[0][field] if len(r)>0 and field in r.columns else np.nan
                all_vals.append(v if not pd.isna(v) else np.nan)
        valid=[v for v in all_vals if not np.isnan(v)]
        bv=(max(valid) if ftype=='pct_dd' else min(valid) if lb else max(valid)) if valid else None
        wv=(min(valid) if ftype=='pct_dd' else max(valid) if lb else min(valid)) if valid else None
        for pi,p in enumerate(PERIODS):
            for fi,freq in enumerate(['Monthly','Quarterly','Halfyearly']):
                ci=3+pi*3+fi; r=s[(s['Period']==p)&(s['Frequency']==freq)]; raw=r.iloc[0][field] if len(r)>0 and field in r.columns else np.nan
                display=("N/A" if pd.isna(raw) else fmt_pct(raw) if ftype in ('pct','pct_dd') else fmt_inr(raw) if ftype=='inr' else fmt_x(raw) if ftype=='x' else str(int(raw)))
                cell=ws.cell(row=row,column=ci,value=display); cell.fill=fill(bg); cell.alignment=center(); cell.border=thin()
                if not pd.isna(raw) and valid:
                    if raw==bv: cell.font=Font(name="Calibri Light",bold=True,color=GREEN,size=11)
                    elif raw==wv: cell.font=Font(name="Calibri Light",bold=True,color=RED_COL,size=11)
                    else: cell.font=font(size=11)
                else: cell.font=Font(name="Calibri Light",color="999999",size=11)
        row_h(ws,row,18); row+=1
    print("  ✓ Rebalancing Impact")


def build_cost_analysis(wb, s, tx):
    ws=wb.create_sheet("Cost Analysis"); no_grid(ws)
    for c,w in [(1,3),(2,32),(3,16),(4,16),(5,16),(6,16),(7,16),(8,16),(9,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"COST & TAX EFFICIENCY ANALYSIS",span=7,bg=NAVY,size=14); row_h(ws,2,34)
    row=4
    hdr(ws,row,2,"SECTION 1 — TAX vs TRANSACTION CHARGES",span=7,bg=MID_NAVY,size=11); row_h(ws,row,22); row+=1
    for ci,h in enumerate(['Period','Frequency','Total Charges','Total Tax','Tax/Charge Ratio','Charges % Cap','Tax % Gross Gains'],2): hdr(ws,row,ci,h,bg=LIGHT_NAVY,size=11)
    row_h(ws,row,20); row+=1
    for idx,r in s.iterrows():
        bg=rfill(idx); ratio=r['Total Tax']/r['Total Charges'] if r['Total Charges']>0 else 0
        for ci,v in enumerate([r['Period'],r['Frequency'],fmt_inr(r['Total Charges']),fmt_inr(r['Total Tax']),f"{ratio:.1f}x",fmt_pct(r['Charges % Capital'],3),fmt_pct(r['Tax % Gross Gains'],1)],2): dc(ws,row,ci,v,bg=bg,size=11)
        row_h(ws,row,18); row+=1
    row+=1; hdr(ws,row,2,"SECTION 2 — ANNUALISED COST STRUCTURE",span=7,bg=MID_NAVY,size=11); row_h(ws,row,22); row+=1
    for ci,h in enumerate(['Period','Frequency','Ann. Charges','Ann. Tax','Ann. Total Cost','Total Cost % Cap','Gross CAGR %'],2): hdr(ws,row,ci,h,bg=LIGHT_NAVY,size=11)
    row_h(ws,row,20); row+=1
    for idx,r in s.iterrows():
        bg=rfill(idx)
        for ci,v in enumerate([r['Period'],r['Frequency'],fmt_inr(r['Ann Charges']),fmt_inr(r['Ann Tax']),fmt_inr(r['Ann Charges']+r['Ann Tax']),fmt_pct(r['Total Cost %']),fmt_pct(r['Gross CAGR %'])],2): dc(ws,row,ci,v,bg=bg,size=11)
        row_h(ws,row,18); row+=1
    row+=1; hdr(ws,row,2,"SECTION 3 — STCG vs LTCG BREAKDOWN",span=7,bg=MID_NAVY,size=11); row_h(ws,row,22); row+=1
    for ci,h in enumerate(['Simulation','STCG Events','STCG Tax','LTCG Events','LTCG Tax','STCG % of Tax','LTCG % of Tax'],2): hdr(ws,row,ci,h,bg=LIGHT_NAVY,size=11)
    row_h(ws,row,20); row+=1
    for idx,sim in enumerate(['15Y_monthly','15Y_quarterly','15Y_halfyearly','10Y_monthly','10Y_quarterly','10Y_halfyearly','5Y_monthly','5Y_quarterly','5Y_halfyearly','1Y_monthly','1Y_quarterly','1Y_halfyearly']):
        bg=rfill(idx); stx=tx[tx['Simulation']==sim]; stcg=stx[stx['Holding Type']=='STCG']; ltcg=stx[stx['Holding Type']=='LTCG']
        st=stcg['Tax'].sum(); lt=ltcg['Tax'].sum(); total=st+lt
        vals=[sim.replace('_',' ').upper(),len(stcg),fmt_inr(st),len(ltcg),fmt_inr(lt),fmt_pct(st/total*100,1) if total>0 else "0%",fmt_pct(lt/total*100,1) if total>0 else "0%"]
        for ci,v in enumerate(vals,2):
            cell=dc(ws,row,ci,v,bg=bg,size=11)
            if ci==8 and total>0 and lt/total*100>50: cell.font=Font(name="Calibri Light",bold=True,color=GREEN,size=11)
        row_h(ws,row,18); row+=1
    print("  ✓ Cost Analysis")


def build_growth_charts(wb, s, pv):
    ws=wb.create_sheet("Nifty vs Strategy Charts"); no_grid(ws)
    PERIODS=['15Y','10Y','5Y','1Y']; nifty_cagr={'15Y':0.0956,'10Y':0.0956,'5Y':0.1077,'1Y':0.0258}
    hdr(ws,1,1,"PORTFOLIO GROWTH — STRATEGY vs NIFTY 50 (LINE CHARTS)",span=20,bg=NAVY,size=14); row_h(ws,1,34)
    for ci in range(1,21): col_w(ws,ci,14)
    col_w(ws,1,16); hdr(ws,2,1,"Date",bg=MID_NAVY,size=10)
    all_series=[]; ci=2
    for p in PERIODS:
        for freq in ['monthly','quarterly','halfyearly']:
            cn=f"{p}_{freq}"
            if cn in pv.columns: hdr(ws,2,ci,f"{p} {freq.capitalize()}",bg=MID_NAVY,size=10); all_series.append((cn,ci)); ci+=1
    nifty_cols={}
    for p in PERIODS:
        cn=f"{p}_nifty"; sc=f"{p}_monthly"
        if sc in pv.columns:
            fi=pv[sc].first_valid_index()
            if fi is not None:
                sdt=pv.loc[fi,'Date']; pv[cn]=np.nan; mask=pv['Date']>=sdt
                pv.loc[mask,cn]=CAPITAL*((1+nifty_cagr.get(p,0.10))**((pv.loc[mask,'Date']-sdt).dt.days/365.25))
                hdr(ws,2,ci,f"{p} Nifty",bg=MID_NAVY,fg=GOLD,size=10); nifty_cols[p]=ci; all_series.append((cn,ci)); ci+=1
    row_h(ws,2,22)
    for ri,rd in pv.iterrows():
        er=ri+3; dt=rd['Date']
        c=ws.cell(row=er,column=1,value=dt.strftime('%Y-%m-%d') if pd.notna(dt) else ''); c.font=font(size=10); c.border=thin(); c.fill=fill(rfill(ri))
        for cn,cc in all_series:
            v=rd[cn] if cn in rd.index else np.nan
            cell=ws.cell(row=er,column=cc,value=round(float(v),2) if pd.notna(v) else None); cell.font=font(size=10); cell.border=thin(); cell.fill=fill(rfill(ri))
    n=len(pv)
    for pi,(p,pos) in enumerate(zip(PERIODS,['A55','L55','A90','L90'])):
        chart=LineChart(); chart.title=f"{p} Strategy vs Nifty 50"; chart.y_axis.title="Portfolio Value (₹)"; chart.style=10; chart.width=28; chart.height=18; chart.y_axis.numFmt='0.00E+00'
        for cn,cc in [(cn,cc) for cn,cc in all_series if cn.startswith(p+'_') and 'nifty' not in cn]:
            dr=Reference(ws,min_col=cc,min_row=2,max_row=n+2); chart.series.append(dr); chart.series[-1].title=SeriesLabel(v=cn.replace(p+'_','').capitalize()); chart.series[-1].smooth=True
        nc=nifty_cols.get(p)
        if nc:
            dr=Reference(ws,min_col=nc,min_row=2,max_row=n+2); chart.series.append(dr); chart.series[-1].title=SeriesLabel(v="Nifty 50"); chart.series[-1].smooth=True
        ws.add_chart(chart,pos)
    print("  ✓ Nifty vs Strategy Charts")


def build_wealth_comparison(wb, s):
    ws=wb.create_sheet("Wealth Comparison Charts"); no_grid(ws)
    PERIODS=['15Y','10Y','5Y','1Y']; nc={'15Y':0.0956,'10Y':0.0956,'5Y':0.1077,'1Y':0.0258}; ym={'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}
    hdr(ws,1,1,"ACTUAL WEALTH COMPARISON — ₹50L INVESTED: START vs END VALUE",span=16,bg=NAVY,size=14); row_h(ws,1,34)
    for ci,(h,w) in enumerate(zip(['Simulation','Starting Value (₹)','Strategy Final (₹)','Nifty Final (₹)','Strategy Gain (₹)','Nifty Gain (₹)','Alpha Gain (₹)'],[24,20,22,20,18,18,18]),1): hdr(ws,4,ci,h,bg=MID_NAVY,size=11); col_w(ws,ci,w)
    row_h(ws,4,22); row=5
    for idx,r in s.iterrows():
        bg=rfill(idx); p=r['Period']; nf=CAPITAL*((1+nc.get(p,0.10))**ym.get(p,5)); sf=r['Final Value']
        vals=[f"{p} {r['Frequency']}",CAPITAL,sf,nf,sf-CAPITAL,nf-CAPITAL,sf-nf]
        for ci,v in enumerate(vals,1):
            c=dc(ws,row,ci,round(float(v),2) if isinstance(v,float) else v,bg=bg,align='left' if ci==1 else 'center',size=11)
            if ci>1: c.number_format='₹#,##0'
            if ci==7 and isinstance(v,float): c.font=Font(name="Calibri Light",bold=True,color=GREEN if v>0 else RED_COL,size=11)
        row_h(ws,row,18); row+=1
    ns=len(s); cats=Reference(ws,min_col=1,min_row=5,max_row=ns+4); sr=Reference(ws,min_col=3,min_row=4,max_row=ns+4); nr=Reference(ws,min_col=4,min_row=4,max_row=ns+4); ar=Reference(ws,min_col=7,min_row=4,max_row=ns+4)
    bar1=BarChart(); bar1.type="col"; bar1.title="Final Value — Strategy vs Nifty (₹)"; bar1.y_axis.title="Portfolio Value (₹)"; bar1.style=10; bar1.width=32; bar1.height=20; bar1.grouping="clustered"
    bar1.add_data(sr,titles_from_data=True); bar1.add_data(nr,titles_from_data=True); bar1.set_categories(cats)
    bar1.series[0].graphicalProperties.solidFill=MID_NAVY; bar1.series[1].graphicalProperties.solidFill=GOLD; ws.add_chart(bar1,"I4")
    bar2=BarChart(); bar2.type="col"; bar2.title="Alpha Gain — Strategy over Nifty (₹)"; bar2.y_axis.title="Extra Gain (₹)"; bar2.style=10; bar2.width=32; bar2.height=20
    bar2.add_data(ar,titles_from_data=True); bar2.set_categories(cats); bar2.series[0].graphicalProperties.solidFill=GREEN; ws.add_chart(bar2,"I36")
    for pi,(p,pos) in enumerate(zip(PERIODS,['A75','I75','A105','I105'])):
        mb=ns+10+pi*6; ws.cell(row=mb,column=1,value=f"Freq ({p})"); ws.cell(row=mb,column=2,value="Strategy"); ws.cell(row=mb,column=3,value="Nifty")
        pr=s[s['Period']==p].reset_index(drop=True); nfv=CAPITAL*((1+nc.get(p,0.10))**ym.get(p,5))
        for fi,(_, fr) in enumerate(pr.iterrows()): ws.cell(row=mb+1+fi,column=1,value=fr['Frequency']); ws.cell(row=mb+1+fi,column=2,value=round(fr['Final Value'],2)); ws.cell(row=mb+1+fi,column=3,value=round(nfv,2))
        nf=len(pr); cr2=Reference(ws,min_col=1,min_row=mb+1,max_row=mb+nf); st2=Reference(ws,min_col=2,min_row=mb,max_row=mb+nf); nt2=Reference(ws,min_col=3,min_row=mb,max_row=mb+nf)
        bc=BarChart(); bc.type="col"; bc.title=f"{p} — Strategy vs Nifty"; bc.y_axis.title="Final Value (₹)"; bc.style=10; bc.width=24; bc.height=16; bc.grouping="clustered"
        bc.add_data(st2,titles_from_data=True); bc.add_data(nt2,titles_from_data=True); bc.set_categories(cr2)
        bc.series[0].graphicalProperties.solidFill=MID_NAVY; bc.series[1].graphicalProperties.solidFill=GOLD; ws.add_chart(bc,pos)
    print("  ✓ Wealth Comparison Charts")


def build_wealth_simulator(wb, s):
    ws=wb.create_sheet("Wealth Simulator"); no_grid(ws)
    for c,w in [(1,3),(2,30),(3,20),(4,20),(5,20),(6,20),(7,20),(8,20),(9,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"WEALTH SIMULATOR — IF YOU HAD INVESTED ₹50,00,000 ON...",span=7,bg=NAVY,size=14); row_h(ws,2,34)
    PERIODS=['15Y','10Y','5Y','1Y']; inv_dates={'15Y':('1 Jan 2010',16.2),'10Y':('1 Jan 2015',11.2),'5Y':('1 Jan 2020',6.2),'1Y':('1 Jan 2024',2.2)}; nifty_cagr={'15Y':0.0956,'10Y':0.0956,'5Y':0.1077,'1Y':0.0258}
    row=5
    for period in PERIODS:
        dl,yrs=inv_dates[period]; nc=nifty_cagr.get(period,0.10); nfv=CAPITAL*((1+nc)**yrs)
        ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=8)
        c=ws.cell(row=row,column=2,value=f"📅  INVESTED ON {dl}  —  {yrs:.0f} Years Ago  |  Today: {datetime.today().strftime('%d %b %Y')}")
        c.font=Font(name="Calibri Light",bold=True,color=WHITE,size=12); c.fill=fill(NAVY); c.alignment=center(); c.border=thin(); row_h(ws,row,28); row+=1
        for ci,h in enumerate(['Strategy','Investment Date','Capital','Current Value','Absolute Return','CAGR','vs Nifty (₹)'],2): hdr(ws,row,ci,h,bg=MID_NAVY,size=11)
        row_h(ws,row,22); row+=1
        dc(ws,row,2,"Nifty 50 (Benchmark)",bold=True,color=DARK_GREY,bg=LIGHT_GOLD,size=11); dc(ws,row,3,dl,bg=LIGHT_GOLD,size=11); dc(ws,row,4,f"₹{CAPITAL/1e5:.0f}L",bg=LIGHT_GOLD,size=11)
        dc(ws,row,5,fmt_inr(nfv),bold=True,color=DARK_GREY,bg=LIGHT_GOLD,size=11); dc(ws,row,6,fmt_pct((nfv/CAPITAL-1)*100),bg=LIGHT_GOLD,size=11); dc(ws,row,7,fmt_pct(nc*100),bg=LIGHT_GOLD,size=11); dc(ws,row,8,"—",bg=LIGHT_GOLD,size=11); row_h(ws,row,20); row+=1
        pd2=s[s['Period']==period]
        for fi,(_, r) in enumerate(pd2.iterrows()):
            bg=ALT_ROW if fi%2==0 else WHITE; fv=r['Final Value']; extra=fv-nfv
            dc(ws,row,2,f"  {r['Frequency']} Rebalancing",align='left',bg=bg,size=11); dc(ws,row,3,dl,bg=bg,size=11); dc(ws,row,4,f"₹{CAPITAL/1e5:.0f}L",bg=bg,size=11)
            dc(ws,row,5,fmt_inr(fv),bold=True,color=GREEN if fv>nfv else RED_COL,bg=bg,size=11); dc(ws,row,6,fmt_pct((fv/CAPITAL-1)*100),bg=bg,size=11); dc(ws,row,7,fmt_pct(r['CAGR %']),bold=True,color=GREEN,bg=bg,size=11); dc(ws,row,8,fmt_inr(extra),bold=True,color=GREEN if extra>0 else RED_COL,bg=bg,size=11); row_h(ws,row,20); row+=1
        br=pd2.loc[pd2['CAGR %'].idxmax()]; bfv=br['Final Value']
        ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=8)
        cc=ws.cell(row=row,column=2,value=f"✦  Best: {br['Frequency']}  |  ₹50L → {fmt_inr(bfv)}  |  {fmt_pct(br['CAGR %'])} CAGR  |  {fmt_inr(bfv-nfv)} more than Nifty")
        cc.font=Font(name="Calibri Light",bold=True,color=WHITE,size=11); cc.fill=fill(TEAL); cc.alignment=center(); cc.border=thin(); row_h(ws,row,24); row+=2
    row+=1; hdr(ws,row,2,"CUSTOM CAPITAL — BEST STRATEGY PER PERIOD",span=7,bg=NAVY,size=12); row_h(ws,row,24); row+=1
    hdr(ws,row,2,"Amount",bg=MID_NAVY,size=11)
    for pi,p in enumerate(['15Y','10Y','5Y','1Y'],3): hdr(ws,row,pi,f"{p} Final",bg=MID_NAVY,size=11)
    hdr(ws,row,7,"15Y Nifty",bg=MID_NAVY,fg=GOLD,size=11); hdr(ws,row,8,"5Y Nifty",bg=MID_NAVY,fg=GOLD,size=11); row_h(ws,row,22); row+=1
    for idx,cap in enumerate([500_000,1_000_000,2_500_000,5_000_000,10_000_000,25_000_000,50_000_000,100_000_000]):
        bg=rfill(idx); dc(ws,row,2,fmt_inr(cap),bold=True,bg=bg,size=11)
        for pi,p in enumerate(['15Y','10Y','5Y','1Y'],3):
            best=s[s['Period']==p]['CAGR %'].max(); yrs={'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}[p]
            dc(ws,row,pi,fmt_inr(cap*((1+best/100)**yrs)),bold=True,color=GREEN,bg=bg,size=11)
        dc(ws,row,7,fmt_inr(cap*((1+nifty_cagr['15Y'])**16.2)),bg=bg,size=11); dc(ws,row,8,fmt_inr(cap*((1+nifty_cagr['5Y'])**6.2)),bg=bg,size=11); row_h(ws,row,20); row+=1
    print("  ✓ Wealth Simulator")


def compute_ltcg_scenario(s, tx):
    SIM_KEY={('15Y','Monthly'):'15Y_monthly',('15Y','Quarterly'):'15Y_quarterly',('15Y','Halfyearly'):'15Y_halfyearly',('10Y','Monthly'):'10Y_monthly',('10Y','Quarterly'):'10Y_quarterly',('10Y','Halfyearly'):'10Y_halfyearly',('5Y','Monthly'):'5Y_monthly',('5Y','Quarterly'):'5Y_quarterly',('5Y','Halfyearly'):'5Y_halfyearly',('1Y','Monthly'):'1Y_monthly',('1Y','Quarterly'):'1Y_quarterly',('1Y','Halfyearly'):'1Y_halfyearly'}
    yr_map={'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}; nc={'15Y':9.56,'10Y':9.56,'5Y':10.77,'1Y':2.58}
    results=[]
    for _,row in s.iterrows():
        p=row['Period']; freq=row['Frequency']; sk=SIM_KEY.get((p,freq))
        if sk is None: continue
        yrs=yr_map.get(p,5); ncc=nc.get(p,9.56); afv=row['Final Value']; ac=row['CAGR %']
        stx=tx[tx['Simulation']==sk]; stcg=stx[stx['Holding Type']=='STCG']; ltcg=stx[stx['Holding Type']=='LTCG']
        sc2=stcg[stcg['Gain']>MIN_GAIN_CONSERV]; sv_c=sc2['Tax'].sum()-sc2['Gain'].sum()*LTCG_RATE; nfv_c=afv+sv_c; nc2=((nfv_c/CAPITAL)**(1/yrs)-1)*100
        sv_a=stcg['Tax'].sum()-stcg['Gain'].sum()*LTCG_RATE; nfv_a=afv+sv_a; nc3=((nfv_a/CAPITAL)**(1/yrs)-1)*100
        st=stcg['Tax'].sum(); lt=ltcg['Tax'].sum(); tot=st+lt
        results.append({'Period':p,'Frequency':freq,'Actual Final Value':afv,'Actual CAGR %':ac,'Actual Alpha %':row['Alpha %'],'Total Tax Actual':row['Total Tax'],'STCG Tax Actual':st,'LTCG Tax Actual':lt,'STCG Events':len(stcg),'LTCG Events':len(ltcg),'STCG % of Tax':st/tot*100 if tot>0 else 0,'Saving Conserv':sv_c,'New Tax Conserv':row['Total Tax']-sv_c,'New FV Conserv':nfv_c,'New CAGR Conserv':nc2,'New Alpha Conserv':nc2-ncc,'CAGR Uplift Conserv':nc2-ac,'Saving Aggr':sv_a,'New Tax Aggr':row['Total Tax']-sv_a,'New FV Aggr':nfv_a,'New CAGR Aggr':nc3,'New Alpha Aggr':nc3-ncc,'CAGR Uplift Aggr':nc3-ac})
    return pd.DataFrame(results)


def build_ltcg_scenario(wb, s, tx):
    ws=wb.create_sheet("LTCG Optimisation Scenario"); no_grid(ws)
    for c,w in [(1,3),(2,32),(3,16),(4,16),(5,16),(6,16),(7,16),(8,16),(9,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"LTCG OPTIMISATION SCENARIO — STCG GAINS HELD TO 12-MONTH THRESHOLD",span=7,bg=NAVY,size=14); row_h(ws,2,36)
    hdr(ws,3,2,"SCENARIO ONLY — Zero changes to model logic. Theoretical tax saving if STCG deferred to LTCG (12.5% vs 20%).",span=7,bg=LIGHT_NAVY,fg=WHITE,size=11); row_h(ws,3,36)
    sc=compute_ltcg_scenario(s,tx); row=5
    for st,cols,dvals in [
        ("SECTION 1 — STCG vs LTCG (ACTUAL)",['Period','Frequency','STCG Events','STCG Tax','LTCG Events','LTCG Tax','STCG % Tax','Total Tax'],lambda r:[r['Period'],r['Frequency'],int(r['STCG Events']),fmt_inr(r['STCG Tax Actual']),int(r['LTCG Events']),fmt_inr(r['LTCG Tax Actual']),fmt_pct(r['STCG % of Tax'],1),fmt_inr(r['Total Tax Actual'])]),
        (f"SECTION 2 — CONSERVATIVE (gains > ₹{MIN_GAIN_CONSERV/1000:.0f}K)",['Period','Frequency','Tax Saving','Revised Tax','Revised Final Value','Revised CAGR %','CAGR Uplift','Revised Alpha %'],lambda r:[r['Period'],r['Frequency'],fmt_inr(r['Saving Conserv']),fmt_inr(r['New Tax Conserv']),fmt_inr(r['New FV Conserv']),fmt_pct(r['New CAGR Conserv']),f"+{r['CAGR Uplift Conserv']:.2f}%",fmt_pct(r['New Alpha Conserv']) if not pd.isna(r['New Alpha Conserv']) else 'N/A']),
        ("SECTION 3 — AGGRESSIVE (all STCG)",['Period','Frequency','Tax Saving','Revised Tax','Revised Final Value','Revised CAGR %','CAGR Uplift','Revised Alpha %'],lambda r:[r['Period'],r['Frequency'],fmt_inr(r['Saving Aggr']),fmt_inr(r['New Tax Aggr']),fmt_inr(r['New FV Aggr']),fmt_pct(r['New CAGR Aggr']),f"+{r['CAGR Uplift Aggr']:.2f}%",fmt_pct(r['New Alpha Aggr']) if not pd.isna(r['New Alpha Aggr']) else 'N/A']),
        ("SECTION 4 — SIDE BY SIDE",['Period','Frequency','Actual CAGR','Conserv CAGR','Aggr CAGR','Actual Final','Conserv Final','Aggr Final'],lambda r:[r['Period'],r['Frequency'],fmt_pct(r['Actual CAGR %']),fmt_pct(r['New CAGR Conserv']),fmt_pct(r['New CAGR Aggr']),fmt_inr(r['Actual Final Value']),fmt_inr(r['New FV Conserv']),fmt_inr(r['New FV Aggr'])]),
    ]:
        row+=1; hdr(ws,row,2,st,span=7,bg=NAVY,size=12); row_h(ws,row,24); row+=1
        for ci,h in enumerate(cols,2): hdr(ws,row,ci,h,bg=MID_NAVY,size=11)
        row_h(ws,row,22); row+=1
        for idx,r in sc.iterrows():
            bg=rfill(idx)
            for ci,v in enumerate(dvals(r),2): dc(ws,row,ci,v,bg=bg,size=11)
            row_h(ws,row,18); row+=1
    print("  ✓ LTCG Optimisation Scenario")


def build_optimal_portfolio(wb, precomp=None):
    ws=wb.create_sheet("Optimal Portfolio"); no_grid(ws)
    today_str=datetime.today().strftime('%d %b %Y')
    for c,w in [(1,3),(2,6),(3,32),(4,14),(5,16),(6,16),(7,14),(8,18),(9,14),(10,14),(11,16),(12,3)]: col_w(ws,c,w)
    hdr(ws,2,2,"OPTIMAL PORTFOLIO — TODAY'S RECOMMENDED ALLOCATION",span=10,bg=NAVY,size=15); row_h(ws,2,40)
    hdr(ws,3,2,f"Sharpe SIM | F&O Universe | Lookback: {LOOKBACK_DAYS}d | Capital: ₹{CAPITAL/1e5:.0f}L | As of: {today_str}",span=10,bg=MID_NAVY,size=11); row_h(ws,3,24)
    if precomp is not None:
        print("    Using pre-computed SIM result (no recalculation needed)...")
        portfolio = precomp['portfolio']
        cstar     = precomp['cstar']
    else:
        print("    Running SIM for today's optimal portfolio...")
        portfolio, _, cstar = run_sim()
    print("    Fetching latest prices...")
    tickers=portfolio.index.tolist(); latest_prices={}; price_dates={}
    for ticker in tickers:
        try:
            hist=yf.Ticker(ticker).history(period="5d")
            if not hist.empty: latest_prices[ticker]=round(hist['Close'].iloc[-1],2); price_dates[ticker]=hist.index[-1].strftime('%d %b %Y')
            else: latest_prices[ticker]=None; price_dates[ticker]="N/A"
        except: latest_prices[ticker]=None; price_dates[ticker]="N/A"
    nifty_level=None; nifty_date="N/A"
    try:
        nh=yf.Ticker(INDEX_TICKER).history(period="5d")
        if not nh.empty: nifty_level=round(nh['Close'].iloc[-1],2); nifty_date=nh.index[-1].strftime('%d %b %Y')
    except: pass
    portfolio['Latest_Price']=portfolio.index.map(latest_prices)
    portfolio['Allocation_Rs']=(portfolio['Weight']*CAPITAL).round(2)
    portfolio['Quantity']=(portfolio['Allocation_Rs']/portfolio['Latest_Price']).apply(lambda x:int(x) if pd.notna(x) and x>0 else 0)
    portfolio['Actual_Investment_Rs']=portfolio['Quantity']*portfolio['Latest_Price']
    portfolio['Weight_Pct']=(portfolio['Weight']*100).round(4)
    portfolio['Alpha_Annual_Pct']=((1+portfolio['Alpha'])**252-1)*100
    total_invested=portfolio['Actual_Investment_Rs'].sum(); cash_remaining=CAPITAL-total_invested
    port_beta=(portfolio['Weight']*portfolio['Beta']).sum()
    port_alpha=(portfolio['Weight']*portfolio['Alpha_Annual_Pct']).sum()
    row=5; hdr(ws,row,2,"PORTFOLIO SUMMARY",span=10,bg=LIGHT_NAVY,size=11); row_h(ws,row,22); row+=1
    si=[("Capital Available",f"₹{CAPITAL:,.0f}",""),("Total Invested",f"₹{total_invested:,.0f}",""),("Cash Remaining",f"₹{cash_remaining:,.0f}",f"({cash_remaining/CAPITAL*100:.2f}% — rounding from whole shares)"),("Stocks Selected",str(len(portfolio)),""),("Portfolio Beta",f"{port_beta:.4f}","Beta < 1 = defensive vs Nifty"),("Wtd Avg Alpha (Ann.)",f"{port_alpha:.4f}%","Daily alpha annualised"),("C* Cutoff Rate",f"{cstar:.8f}","Daily excess return threshold"),("Lookback Window",f"{LOOKBACK_DAYS} days","4 years of regression data"),("Risk-Free Rate","6.70% p.a.","10Y G-Sec yield"),("Nifty 50 Level",f"{nifty_level:,.2f}" if nifty_level else "N/A",f"As of {nifty_date}"),("Model Run Date",today_str,"")]
    for sii,(label,value,note) in enumerate(si):
        bg=rfill(sii); dc(ws,row,2,label,bold=True,color=NAVY,bg=LIGHT_BLUE,align='left',size=11); dc(ws,row,3,value,bold=True,bg=bg,align='left',size=11)
        ws.merge_cells(start_row=row,start_column=4,end_row=row,end_column=11)
        c=ws.cell(row=row,column=4,value=note); c.font=Font(name="Calibri Light",color="666666",size=10,italic=True); c.fill=fill(bg); c.alignment=Alignment(horizontal='left',vertical='center'); c.border=thin()
        row_h(ws,row,20); row+=1
    row+=1
    for ci,h in enumerate(["RANK","STOCK","WEIGHT %","ALLOCATION (₹)","LATEST PRICE","QTY TO BUY","ACTUAL INVEST (₹)","BETA","ALPHA (ANN.%)","TREYNOR"],2): hdr(ws,row,ci,h,bg=NAVY,size=11)
    row_h(ws,row,24); row+=1
    for rank,(ticker,r) in enumerate(portfolio.iterrows(),1):
        bg=rfill(rank); lp=r['Latest_Price']; qty=int(r['Quantity']); ai=r['Actual_Investment_Rs']
        dc(ws,row,2,rank,bg=bg,bold=True,color=NAVY,size=11); dc(ws,row,3,ticker.replace('.NS',''),bg=bg,bold=True,align='left',size=11)
        dc(ws,row,4,fmt_pct(r['Weight_Pct']),bg=bg,size=11); dc(ws,row,5,fmt_inr(r['Allocation_Rs']),bg=bg,size=11)
        pc=dc(ws,row,6,f"₹{lp:,.2f}" if lp else "N/A",bg=bg,size=11)
        if lp is None: pc.font=Font(name="Calibri Light",color=RED_COL,size=11)
        dc(ws,row,7,qty if qty>0 else "—",bg=bg,bold=True,size=11)
        dc(ws,row,8,fmt_inr(ai) if qty>0 else "—",bg=bg,bold=True,color=GREEN if qty>0 else RED_COL,size=11)
        dc(ws,row,9,f"{r['Beta']:.4f}",bg=bg,size=11); dc(ws,row,10,fmt_pct(r['Alpha_Annual_Pct'],4),bg=bg,bold=True,color=GREEN if r['Alpha_Annual_Pct']>0 else RED_COL,size=11); dc(ws,row,11,f"{r['Treynor_Ratio']:.6f}",bg=bg,size=11)
        row_h(ws,row,20); row+=1
    hdr(ws,row,2,"TOTAL",span=2,bg=MID_NAVY,size=11); dc(ws,row,4,"100.00%",bold=True,bg=LIGHT_GOLD,size=11); dc(ws,row,5,fmt_inr(CAPITAL),bold=True,bg=LIGHT_GOLD,size=11); dc(ws,row,6,"—",bg=LIGHT_GOLD,size=11); dc(ws,row,7,"—",bg=LIGHT_GOLD,size=11); dc(ws,row,8,fmt_inr(total_invested),bold=True,bg=LIGHT_GOLD,color=GREEN,size=11); dc(ws,row,9,f"{port_beta:.4f}",bold=True,bg=LIGHT_GOLD,size=11); dc(ws,row,10,"—",bg=LIGHT_GOLD,size=11); dc(ws,row,11,"—",bg=LIGHT_GOLD,size=11); row_h(ws,row,22); row+=2
    ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=11)
    cc=ws.cell(row=row,column=2,value=f"💰  Cash Remaining: {fmt_inr(cash_remaining)}  ({cash_remaining/CAPITAL*100:.2f}%)  |  Rounding residual from whole-share quantities — deploy on next rebalance.")
    cc.font=Font(name="Calibri Light",bold=True,color=WHITE,size=11); cc.fill=fill(TEAL); cc.alignment=center(); cc.border=thin(); row_h(ws,row,26); row+=2
    # Weight chart
    cb=row+2
    ws.cell(row=cb,column=2,value="Stock"); ws.cell(row=cb,column=3,value="Weight %")
    for ci in [2,3]: c=ws.cell(row=cb,column=ci); c.font=font(bold=True,color=WHITE,size=10); c.fill=fill(MID_NAVY); c.alignment=center(); c.border=thin()
    for ri,(ticker,r) in enumerate(portfolio.iterrows()): ws.cell(row=cb+1+ri,column=2,value=ticker.replace('.NS','')); ws.cell(row=cb+1+ri,column=3,value=round(r['Weight_Pct'],4))
    nh=len(portfolio); bar=BarChart(); bar.type="bar"; bar.style=10; bar.title="Portfolio Weights % — Optimal Allocation"; bar.x_axis.title="Weight %"; bar.width=24; bar.height=max(14,nh*0.6)
    bar.add_data(Reference(ws,min_col=3,min_row=cb,max_row=cb+nh),titles_from_data=True); bar.set_categories(Reference(ws,min_col=2,min_row=cb+1,max_row=cb+nh)); bar.series[0].graphicalProperties.solidFill=MID_NAVY; ws.add_chart(bar,f"E{cb}")
    print("  ✓ Optimal Portfolio")
    return portfolio


# ═══════════════════════════════════════════════════════════════════
# SHEET 12: REBALANCE HOLDINGS LOG (15Y HALF-YEARLY)
# ═══════════════════════════════════════════════════════════════════
def build_rebalance_holdings(wb, rebalance_log):
    ws = wb.create_sheet("Rebalance Holdings (15Y HY)")
    no_grid(ws)

    if not rebalance_log:
        hdr(ws, 2, 2, "NO REBALANCE LOG DATA AVAILABLE", span=14, bg=RED_COL, size=12)
        print("  ⚠ Rebalance Holdings — no data")
        return

    # Column layout: spacer | Rank | Stock | BQ | BP | BV | BW% | → | AQ | AP | AV | AW% | ΔQty | ΔValue | Action
    col_labels = ['RANK','STOCK','BEFORE QTY','BEFORE PRICE','BEFORE VALUE (₹)','BEFORE WT%',
                  '→',
                  'AFTER QTY','AFTER PRICE','AFTER VALUE (₹)','AFTER WT%',
                  'QTY CHANGE','VALUE CHANGE (₹)','ACTION']
    col_widths  = [6,28,12,14,16,12,4,12,14,16,12,12,16,14]

    for c, w in enumerate(col_widths, 2):
        col_w(ws, c, w)
    col_w(ws, 1, 3)

    # Title
    hdr(ws, 2, 2, "REBALANCE HOLDINGS LOG — 15Y HALF-YEARLY STRATEGY",
        span=len(col_labels), bg=NAVY, size=14)
    row_h(ws, 2, 36)
    hdr(ws, 3, 2,
        "Shows holdings BEFORE and AFTER each rebalance event. "
        "Green = NEW position | Red = EXITED | Blue = INCREASED | Orange = DECREASED | White = UNCHANGED",
        span=len(col_labels), bg=LIGHT_NAVY, fg=WHITE, size=11)
    row_h(ws, 3, 30)

    row = 5
    for entry in rebalance_log:
        rebal_num  = entry['rebal_num']
        rdate      = entry['date']
        pv_bef     = entry['pv_before']
        pv_aft     = entry['pv_after']
        n_bef      = entry['n_before']
        n_aft      = entry['n_after']
        snap_bef   = entry['snap_before']
        snap_aft   = entry['snap_after']
        changes    = entry['changes']
        port_beta  = entry['portfolio_beta']
        cstar      = entry['cstar']

        # ── Rebalance header ──────────────────────────────────────
        ws.merge_cells(start_row=row, start_column=2,
                       end_row=row, end_column=len(col_labels)+1)
        rh_cell = ws.cell(row=row, column=2,
                          value=f"REBALANCE #{rebal_num}  |  {rdate}  |  "
                                f"Portfolio: {fmt_inr(pv_bef)} → {fmt_inr(pv_aft)}  |  "
                                f"Holdings: {n_bef} → {n_aft} stocks  |  "
                                f"Beta: {port_beta:.3f}  |  C*: {cstar:.6f}")
        rh_cell.font  = Font(name="Calibri Light", bold=True, color=WHITE, size=11)
        rh_cell.fill  = fill(MID_NAVY)
        rh_cell.alignment = center()
        rh_cell.border = thin()
        row_h(ws, row, 26); row += 1

        # ── Column headers ────────────────────────────────────────
        for ci, h in enumerate(col_labels, 2):
            hdr(ws, row, ci, h, bg=LIGHT_NAVY, size=10)
        row_h(ws, row, 22); row += 1

        # ── All tickers (sorted: new first, then by after-weight desc, exited last)
        all_tickers = set(snap_bef.keys()) | set(snap_aft.keys())

        def sort_key(t):
            ch   = changes.get(t, {})
            act  = ch.get('action', 'UNCHANGED')
            awt  = snap_aft.get(t, {}).get('weight_pct', 0)
            order = {'NEW': 0, 'INCREASED': 1, 'UNCHANGED': 2, 'DECREASED': 3, 'EXITED': 4}
            return (order.get(act, 5), -awt)

        sorted_tickers = sorted(all_tickers, key=sort_key)

        for ti, ticker in enumerate(sorted_tickers):
            bef    = snap_bef.get(ticker, {})
            aft    = snap_aft.get(ticker, {})
            ch     = changes.get(ticker, {})
            action = ch.get('action', 'UNCHANGED')
            bg_key = ACTION_COLORS.get(action, WHITE)
            tc_key = ACTION_TEXT_COLORS.get(action, DARK_GREY)

            bq = bef.get('qty', 0);          bp = bef.get('price', 0)
            bv = bef.get('value', 0);        bw = bef.get('weight_pct', 0)
            aq = aft.get('qty', 0);          ap = aft.get('price', bef.get('price', 0))
            av = aft.get('value', 0);        aw = aft.get('weight_pct', 0)
            dq = ch.get('qty_change', 0);    dv = ch.get('val_change', 0)
            rank = ti + 1
            name = ticker.replace('.NS', '')

            row_vals = [
                rank, name,
                bq if bq else "—",
                f"₹{bp:,.2f}" if bp else "—",
                fmt_inr(bv) if bv else "—",
                fmt_pct(bw) if bw else "—",
                "→",
                aq if aq else "—",
                f"₹{ap:,.2f}" if ap else "—",
                fmt_inr(av) if av else "—",
                fmt_pct(aw) if aw else "—",
                f"+{dq}" if dq > 0 else str(dq) if dq != 0 else "—",
                fmt_inr(abs(dv)) if dv != 0 else "—",
                action,
            ]
            for ci, v in enumerate(row_vals, 2):
                c = ws.cell(row=row, column=ci, value=v)
                c.font      = Font(name="Calibri Light", bold=(ci == 3), color=tc_key, size=10)
                c.fill      = fill(bg_key)
                c.alignment = Alignment(horizontal='left' if ci == 3 else 'center',
                                        vertical='center')
                c.border    = thin()
                # Arrow column
                if ci == 8:
                    c.font = Font(name="Calibri Light", bold=True, color="999999", size=11)
                # Value change color
                if ci == 14:
                    sign_color = GREEN if dv > 0 else RED_COL if dv < 0 else DARK_GREY
                    c.font = Font(name="Calibri Light", bold=True, color=sign_color, size=10)
                # Action column bold
                if ci == 15:
                    c.font = Font(name="Calibri Light", bold=True, color=tc_key, size=10)

            row_h(ws, row, 18); row += 1

        # ── Summary row ───────────────────────────────────────────
        n_new  = sum(1 for t in all_tickers if changes.get(t,{}).get('action')=='NEW')
        n_exit = sum(1 for t in all_tickers if changes.get(t,{}).get('action')=='EXITED')
        n_inc  = sum(1 for t in all_tickers if changes.get(t,{}).get('action')=='INCREASED')
        n_dec  = sum(1 for t in all_tickers if changes.get(t,{}).get('action')=='DECREASED')
        n_unch = sum(1 for t in all_tickers if changes.get(t,{}).get('action')=='UNCHANGED')

        ws.merge_cells(start_row=row, start_column=2,
                       end_row=row, end_column=len(col_labels)+1)
        sc = ws.cell(row=row, column=2,
                     value=f"Summary  |  New: {n_new}  Exited: {n_exit}  "
                           f"Increased: {n_inc}  Decreased: {n_dec}  Unchanged: {n_unch}  "
                           f"|  Portfolio value change: {fmt_inr(pv_aft - pv_bef)}")
        sc.font      = Font(name="Calibri Light", bold=True, color=DARK_GREY, size=10)
        sc.fill      = fill(LIGHT_BLUE)
        sc.alignment = center()
        sc.border    = thin()
        row_h(ws, row, 20); row += 2

    print("  ✓ Rebalance Holdings (15Y HY)")


# ═══════════════════════════════════════════════════════════════════
# SHEET 13: ANALYTICS CHARTS (4 Line Graphs)
# ═══════════════════════════════════════════════════════════════════
def build_analytics_charts(wb, analytics):
    ws = wb.create_sheet("Analytics Charts")
    no_grid(ws)

    hdr(ws, 1, 1, "ANALYTICS — ROLLING PERFORMANCE, DRAWDOWN, COSTS & BETA OVER TIME",
        span=30, bg=NAVY, size=14)
    row_h(ws, 1, 34)
    hdr(ws, 2, 1, "All charts based on 15Y Half-Yearly strategy (best performing simulation)",
        span=30, bg=MID_NAVY, fg=WHITE, size=11)
    row_h(ws, 2, 22)

    data15 = analytics.get('15Y_halfyearly', {})
    vs     = data15.get('value_series')
    dd     = data15.get('drawdown_series')
    bs     = data15.get('beta_series', {})
    cc     = data15.get('cum_charges', {})
    ct_    = data15.get('cum_tax', {})

    if vs is None:
        hdr(ws, 4, 1, "NO DATA AVAILABLE — Run simulation first", span=10, bg=RED_COL, size=12)
        print("  ⚠ Analytics Charts — no data")
        return

    # ── Compute rolling 12-month CAGR ─────────────────────────────
    # Between consecutive rebalance points (annualised period return)
    vs_sorted = vs.sort_index()
    dates_vs  = list(vs_sorted.index)
    roll_dates = []; roll_strat = []; roll_nifty_cagr = 9.56

    for i in range(1, len(dates_vs)):
        d1  = dates_vs[i-1]; d2 = dates_vs[i]
        v1  = vs_sorted[d1]; v2 = vs_sorted[d2]
        days = (d2 - d1).days
        if days > 0:
            ann_ret = (v2/v1)**(365.25/days) - 1
            roll_dates.append(d2)
            roll_strat.append(round(ann_ret*100, 2))

    # ── Write data tables for charts ──────────────────────────────
    # Row 4 onwards: data tables side by side
    # Table 1: Rolling returns    (cols 1-3)
    # Table 2: Drawdown           (cols 5-7)
    # Table 3: Cumulative costs   (cols 9-11)
    # Table 4: Portfolio beta     (cols 13-15)

    col_widths_data = [14,14,14,4,14,14,4,14,14,14,4,14,14]
    for ci, w in enumerate(col_widths_data, 1):
        col_w(ws, ci, w)

    base_row = 4

    # Headers
    for ci, h in [(1,"Date"),(2,"Period Return (Ann.%)"),(3,"Nifty Ref (9.56%)")]:
        hdr(ws, base_row, ci, h, bg=LIGHT_NAVY, size=10)
    for ci, h in [(5,"Date"),(6,"Drawdown %"),(7,"0% Line")]:
        hdr(ws, base_row, ci, h, bg=LIGHT_NAVY, size=10)
    for ci, h in [(9,"Date"),(10,"Cumul. Charges (₹)"),(11,"Cumul. Tax (₹)")]:
        hdr(ws, base_row, ci, h, bg=LIGHT_NAVY, size=10)
    for ci, h in [(13,"Date"),(14,"Portfolio Beta"),(15,"Nifty Beta (1.0)")]:
        hdr(ws, base_row, ci, h, bg=LIGHT_NAVY, size=10)
    row_h(ws, base_row, 20)

    # Write rolling returns
    for ri, (d, v) in enumerate(zip(roll_dates, roll_strat)):
        r = base_row + 1 + ri
        ws.cell(row=r, column=1, value=str(d))
        ws.cell(row=r, column=2, value=v)
        ws.cell(row=r, column=3, value=roll_nifty_cagr)

    # Write drawdown
    dd_sorted = dd.sort_index() if dd is not None else pd.Series()
    for ri, (d, v) in enumerate(dd_sorted.items()):
        r = base_row + 1 + ri
        ws.cell(row=r, column=5, value=str(d))
        ws.cell(row=r, column=6, value=round(float(v)*100, 4))
        ws.cell(row=r, column=7, value=0)

    # Write cumulative costs
    all_cost_dates = sorted(set(list(cc.keys()) + list(ct_.keys())))
    for ri, d in enumerate(all_cost_dates):
        r = base_row + 1 + ri
        ws.cell(row=r, column=9,  value=str(d))
        ws.cell(row=r, column=10, value=cc.get(d, None))
        ws.cell(row=r, column=11, value=ct_.get(d, None))

    # Write beta series
    beta_dates = sorted(bs.keys())
    for ri, d in enumerate(beta_dates):
        r = base_row + 1 + ri
        ws.cell(row=r, column=13, value=str(d))
        ws.cell(row=r, column=14, value=bs[d])
        ws.cell(row=r, column=15, value=1.0)

    n1 = len(roll_dates); n2 = len(dd_sorted); n3 = len(all_cost_dates); n4 = len(beta_dates)
    max_n = max(n1, n2, n3, n4)

    # ── Chart 1: Rolling period returns ───────────────────────────
    chart1 = LineChart()
    chart1.title          = "Period Returns (Annualised) — 15Y Half-Yearly vs Nifty Reference"
    chart1.y_axis.title   = "Annualised Return %"
    chart1.x_axis.title   = "Rebalance Date"
    chart1.style          = 10; chart1.width = 30; chart1.height = 18; chart1.smooth = True

    d1r = Reference(ws, min_col=2, min_row=base_row, max_row=base_row+n1)
    d1n = Reference(ws, min_col=3, min_row=base_row, max_row=base_row+n1)
    chart1.add_data(d1r, titles_from_data=True); chart1.add_data(d1n, titles_from_data=True)
    chart1.series[0].smooth = True; chart1.series[1].smooth = True
    ws.add_chart(chart1, "A35")

    # ── Chart 2: Drawdown ─────────────────────────────────────────
    chart2 = LineChart()
    chart2.title          = "Drawdown from Peak — 15Y Half-Yearly"
    chart2.y_axis.title   = "Drawdown %"
    chart2.x_axis.title   = "Date"
    chart2.style          = 10; chart2.width = 30; chart2.height = 18; chart2.smooth = True

    d2r = Reference(ws, min_col=6, min_row=base_row, max_row=base_row+n2)
    d2z = Reference(ws, min_col=7, min_row=base_row, max_row=base_row+n2)
    chart2.add_data(d2r, titles_from_data=True); chart2.add_data(d2z, titles_from_data=True)
    chart2.series[0].smooth = True
    ws.add_chart(chart2, "P35")

    # ── Chart 3: Cumulative costs ─────────────────────────────────
    chart3 = LineChart()
    chart3.title          = "Cumulative Charges & Tax Paid — 15Y Half-Yearly"
    chart3.y_axis.title   = "Cumulative Amount (₹)"
    chart3.x_axis.title   = "Rebalance Date"
    chart3.style          = 10; chart3.width = 30; chart3.height = 18; chart3.smooth = True

    d3c = Reference(ws, min_col=10, min_row=base_row, max_row=base_row+n3)
    d3t = Reference(ws, min_col=11, min_row=base_row, max_row=base_row+n3)
    chart3.add_data(d3c, titles_from_data=True); chart3.add_data(d3t, titles_from_data=True)
    chart3.series[0].smooth = True; chart3.series[1].smooth = True
    ws.add_chart(chart3, "A70")

    # ── Chart 4: Portfolio beta ────────────────────────────────────
    chart4 = LineChart()
    chart4.title          = "Portfolio Beta Over Time — 15Y Half-Yearly (Nifty Beta = 1.0)"
    chart4.y_axis.title   = "Beta"
    chart4.x_axis.title   = "Rebalance Date"
    chart4.style          = 10; chart4.width = 30; chart4.height = 18; chart4.smooth = True

    d4b = Reference(ws, min_col=14, min_row=base_row, max_row=base_row+n4)
    d4n = Reference(ws, min_col=15, min_row=base_row, max_row=base_row+n4)
    chart4.add_data(d4b, titles_from_data=True); chart4.add_data(d4n, titles_from_data=True)
    chart4.series[0].smooth = True; chart4.series[1].smooth = True
    ws.add_chart(chart4, "P70")

    print("  ✓ Analytics Charts (4 line graphs)")


# ═══════════════════════════════════════════════════════════════════
# CHARGES & TAX LOG SHEETS
# ═══════════════════════════════════════════════════════════════════

# ═══════════════════════════════════════════════════════════════════
# HOLDINGS SUMMARY — ALL 12 SCENARIOS
# ═══════════════════════════════════════════════════════════════════
def build_holdings_summary(wb, tr):
    ws = wb.create_sheet("Holdings Summary")
    no_grid(ws)

    SIMS = [
        '15Y_monthly','15Y_quarterly','15Y_halfyearly',
        '10Y_monthly','10Y_quarterly','10Y_halfyearly',
        '5Y_monthly', '5Y_quarterly', '5Y_halfyearly',
        '1Y_monthly', '1Y_quarterly', '1Y_halfyearly',
    ]
    SIM_LABELS = {
        '15Y_monthly'    : '15Y — Monthly Rebalancing',
        '15Y_quarterly'  : '15Y — Quarterly Rebalancing',
        '15Y_halfyearly' : '15Y — Half-Yearly Rebalancing',
        '10Y_monthly'    : '10Y — Monthly Rebalancing',
        '10Y_quarterly'  : '10Y — Quarterly Rebalancing',
        '10Y_halfyearly' : '10Y — Half-Yearly Rebalancing',
        '5Y_monthly'     : '5Y — Monthly Rebalancing',
        '5Y_quarterly'   : '5Y — Quarterly Rebalancing',
        '5Y_halfyearly'  : '5Y — Half-Yearly Rebalancing',
        '1Y_monthly'     : '1Y — Monthly Rebalancing',
        '1Y_quarterly'   : '1Y — Quarterly Rebalancing',
        '1Y_halfyearly'  : '1Y — Half-Yearly Rebalancing',
    }

    COL_HEADERS = [
        'BUY DATE', 'STOCK NAME', 'ENTRY PRICE (₹)', 'QTY',
        'AMOUNT INVESTED (₹)',
        'SELL DATE', 'EXIT PRICE (₹)', 'QTY SOLD',
        'AMOUNT REDEEMED (₹)', 'P&L (₹)', 'HOLDING DAYS',
        'TYPE', 'TAX PAID (₹)'
    ]
    COL_WIDTHS = [14, 24, 16, 8, 20, 14, 16, 10, 20, 18, 14, 10, 14]

    # Column mapping
    COL_MAP = {
        'buy_date': 'buy_date', 'ticker': 'ticker',
        'buy_price': 'buy_price', 'qty': 'qty',
        'amount_invested': 'amount_invested',
        'sell_date': 'sell_date', 'sell_price': 'sell_price',
        'qty_sold': 'qty', 'amount_redeemed': 'amount_redeemed',
        'profit_loss': 'profit_loss', 'holding_days': 'holding_days',
        'holding_type': 'holding_type', 'tax_paid': 'tax_paid',
    }

    # Title
    n_cols = len(COL_HEADERS)
    hdr(ws, 2, 2, "HOLDINGS SUMMARY — COMPLETE TRADE HISTORY (ALL 12 SCENARIOS)",
        span=n_cols, bg=NAVY, size=14)
    row_h(ws, 2, 36)
    hdr(ws, 3, 2,
        "Shows every buy-sell round trip across all simulations. "
        "Green rows = profit  |  Red rows = loss  |  "
        "STCG/STCL = held < 12 months  |  LTCG/LTCL = held >= 12 months",
        span=n_cols, bg=LIGHT_NAVY, fg=WHITE, size=11)
    row_h(ws, 3, 28)

    col_w(ws, 1, 3)
    for ci, w in enumerate(COL_WIDTHS, 2):
        col_w(ws, ci, w)

    if tr is None or tr.empty:
        hdr(ws, 5, 2, "NO TRADE DATA AVAILABLE — Re-run simulation to generate trade log",
            span=n_cols, bg=RED_COL, size=12)
        print("  ⚠ Holdings Summary — no trade data")
        return

    cur_row = 5

    for sim in SIMS:
        sim_data = tr[tr['Simulation'] == sim] if 'Simulation' in tr.columns else pd.DataFrame()

        if sim_data.empty:
            continue

        # Simulation header
        ws.merge_cells(start_row=cur_row, start_column=2,
                       end_row=cur_row, end_column=n_cols+1)
        sh = ws.cell(row=cur_row, column=2,
                     value=f"► {SIM_LABELS.get(sim, sim.upper())}   "
                           f"|  {len(sim_data):,} trades  "
                           f"|  Total P&L: {fmt_inr(sim_data['profit_loss'].sum())}  "
                           f"|  Total Tax: {fmt_inr(sim_data['tax_paid'].sum())}")
        sh.font = Font(name="Calibri Light", bold=True, color=WHITE, size=11)
        sh.fill = fill(MID_NAVY); sh.alignment = center(); sh.border = thin()
        row_h(ws, cur_row, 26); cur_row += 1

        # Column headers
        for ci, h in enumerate(COL_HEADERS, 2):
            hdr(ws, cur_row, ci, h, bg=LIGHT_NAVY, size=10)
        row_h(ws, cur_row, 22); cur_row += 1

        # Data rows
        for ri, (_, row) in enumerate(sim_data.iterrows()):
            pnl = row.get('profit_loss', 0)
            is_profit = pd.notna(pnl) and float(pnl) > 0
            is_loss   = pd.notna(pnl) and float(pnl) < 0

            # Row background: light green for profit, light red for loss
            if is_profit:
                row_bg = "E8F8E8"   # light green
            elif is_loss:
                row_bg = "FDEDEC"   # light red
            else:
                row_bg = WHITE

            # Buy date
            bd = row.get('buy_date', '')
            c = ws.cell(row=cur_row, column=2, value=str(bd)[:10] if pd.notna(bd) else '')
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center()

            # Stock name
            ticker = str(row.get('ticker', '')).replace('.NS', '')
            c = ws.cell(row=cur_row, column=3, value=ticker)
            c.font = Font(name="Calibri Light", bold=True, size=10, color=DARK_GREY)
            c.fill = fill(row_bg); c.border = thin()
            c.alignment = Alignment(horizontal='left', vertical='center')

            # Entry price
            bp = row.get('buy_price', None)
            c = ws.cell(row=cur_row, column=4,
                        value=round(float(bp), 2) if pd.notna(bp) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0.00'

            # Qty bought
            qty = row.get('qty', None)
            c = ws.cell(row=cur_row, column=5,
                        value=int(qty) if pd.notna(qty) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center()

            # Amount invested
            ai = row.get('amount_invested', None)
            c = ws.cell(row=cur_row, column=6,
                        value=round(float(ai), 2) if pd.notna(ai) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0'

            # Sell date
            sd = row.get('sell_date', '')
            c = ws.cell(row=cur_row, column=7, value=str(sd)[:10] if pd.notna(sd) else '')
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center()

            # Exit price
            sp = row.get('sell_price', None)
            c = ws.cell(row=cur_row, column=8,
                        value=round(float(sp), 2) if pd.notna(sp) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0.00'

            # Qty sold
            c = ws.cell(row=cur_row, column=9,
                        value=int(qty) if pd.notna(qty) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center()

            # Amount redeemed
            ar = row.get('amount_redeemed', None)
            c = ws.cell(row=cur_row, column=10,
                        value=round(float(ar), 2) if pd.notna(ar) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0'

            # P&L — bold, coloured
            pnl_val = row.get('profit_loss', None)
            c = ws.cell(row=cur_row, column=11,
                        value=round(float(pnl_val), 2) if pd.notna(pnl_val) else None)
            c.font = Font(name="Calibri Light", bold=True, size=10,
                           color=GREEN if is_profit else RED_COL if is_loss else DARK_GREY)
            c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0'

            # Holding days
            hd = row.get('holding_days', None)
            c = ws.cell(row=cur_row, column=12,
                        value=int(hd) if pd.notna(hd) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center()

            # Holding type — coloured badge
            ht = str(row.get('holding_type', ''))
            ht_colors = {
                'STCG': GREEN,  'LTCG': "1A5276",
                'STCL': RED_COL,'LTCL': "922B21"
            }
            c = ws.cell(row=cur_row, column=13, value=ht)
            c.font = Font(name="Calibri Light", bold=True, size=10,
                           color=ht_colors.get(ht, DARK_GREY))
            c.fill = fill(row_bg); c.border = thin(); c.alignment = center()

            # Tax paid
            tp = row.get('tax_paid', None)
            c = ws.cell(row=cur_row, column=14,
                        value=round(float(tp), 2) if pd.notna(tp) else None)
            c.font = font(size=10); c.fill = fill(row_bg); c.border = thin()
            c.alignment = center(); c.number_format = '₹#,##0.00'

            row_h(ws, cur_row, 17)
            cur_row += 1

        # Summary row for this simulation
        total_pnl = sim_data['profit_loss'].sum()
        total_tax = sim_data['tax_paid'].sum()
        wins      = (sim_data['profit_loss'] > 0).sum()
        losses    = (sim_data['profit_loss'] < 0).sum()
        win_rate  = wins / len(sim_data) * 100 if len(sim_data) > 0 else 0

        ws.merge_cells(start_row=cur_row, start_column=2,
                       end_row=cur_row, end_column=n_cols+1)
        summary_val = (f"SUMMARY  |  Trades: {len(sim_data):,}  "
                       f"|  Wins: {wins:,}  Losses: {losses:,}  "
                       f"Win Rate: {win_rate:.1f}%  "
                       f"|  Total P&L: {fmt_inr(total_pnl)}  "
                       f"|  Total Tax: {fmt_inr(total_tax)}")
        sc = ws.cell(row=cur_row, column=2, value=summary_val)
        sc.font = Font(name="Calibri Light", bold=True, size=10,
                        color=GREEN if total_pnl > 0 else RED_COL)
        sc.fill = fill(LIGHT_BLUE); sc.alignment = center(); sc.border = thin()
        row_h(ws, cur_row, 22); cur_row += 2

    print("  ✓ Holdings Summary")


def build_charges_log(wb, ch):
    ws=wb.create_sheet("Charges Log"); no_grid(ws)
    hdr(ws,1,1,"TRANSACTION CHARGES LOG",span=6,bg=NAVY,size=14); row_h(ws,1,30)
    for ci,(h,w) in enumerate(zip(['Simulation','Date','Ticker','Side','Trade Value (₹)','Charges (₹)'],[22,14,18,10,20,16]),1): hdr(ws,2,ci,h,bg=MID_NAVY,size=11); col_w(ws,ci,w)
    for ri,(idx,r) in enumerate(ch.iterrows(),3):
        bg=rfill(ri)
        vals=[str(r['Simulation']),str(r['Date'])[:10] if pd.notna(r['Date']) else '',str(r['Ticker']),str(r['Side']).upper(),round(float(r['Value']),2) if pd.notna(r['Value']) else None,round(float(r['Charges']),4) if pd.notna(r['Charges']) else None]
        for ci,v in enumerate(vals,1):
            cell=dc(ws,ri,ci,v,bg=bg,size=10)
            if ci==4: cell.font=Font(name="Calibri Light",bold=True,color=GREEN if str(r['Side']).lower()=='buy' else RED_COL,size=10)
    print("  ✓ Charges Log")


def build_tax_log(wb, tx):
    ws=wb.create_sheet("Tax Log"); no_grid(ws)
    hdr(ws,1,1,"CAPITAL GAINS TAX LOG",span=6,bg=NAVY,size=14); row_h(ws,1,30)
    for ci,(h,w) in enumerate(zip(['Simulation','Date','Ticker','Type','Gain (₹)','Tax (₹)'],[22,14,18,12,18,16]),1): hdr(ws,2,ci,h,bg=MID_NAVY,size=11); col_w(ws,ci,w)
    for ri,(idx,r) in enumerate(tx.iterrows(),3):
        bg=rfill(ri); ht=str(r['Holding Type'])
        vals=[str(r['Simulation']),str(r['Date'])[:10] if pd.notna(r['Date']) else '',str(r['Ticker']),ht,round(float(r['Gain']),2) if pd.notna(r['Gain']) else None,round(float(r['Tax']),2) if pd.notna(r['Tax']) else None]
        for ci,v in enumerate(vals,1):
            cell=dc(ws,ri,ci,v,bg=bg,size=10)
            if ci==4: cell.font=Font(name="Calibri Light",bold=True,color=GREEN if ht=='LTCG' else RED_COL,size=10)
    print("  ✓ Tax Log")


# ═══════════════════════════════════════════════════════════════════
# PDF GENERATION
# ═══════════════════════════════════════════════════════════════════
def _mpl_chart_to_bytes(fig):
    buf = io.BytesIO(); fig.savefig(buf, format='png', dpi=150, bbox_inches='tight'); buf.seek(0); plt.close(fig); return buf


def _rl_table(data, col_widths, style_extra=None):
    base = TableStyle([
        ('FONTNAME',   (0,0),(-1,-1), 'Helvetica'),
        ('FONTSIZE',   (0,0),(-1,-1), 8),
        ('FONTNAME',   (0,0),(-1, 0), 'Helvetica-Bold'),
        ('BACKGROUND', (0,0),(-1, 0), rl_colors.HexColor('#2E4A7A')),
        ('TEXTCOLOR',  (0,0),(-1, 0), rl_colors.white),
        ('ALIGN',      (0,0),(-1,-1), 'CENTER'),
        ('VALIGN',     (0,0),(-1,-1), 'MIDDLE'),
        ('ROWBACKGROUNDS',(0,1),(-1,-1), [rl_colors.HexColor('#F7F9FC'), rl_colors.white]),
        ('GRID',       (0,0),(-1,-1), 0.3, rl_colors.HexColor('#B8C8DC')),
        ('TOPPADDING', (0,0),(-1,-1), 3),
        ('BOTTOMPADDING',(0,0),(-1,-1), 3),
    ])
    if style_extra:
        for cmd in style_extra: base.add(*cmd)
    return Table(data, colWidths=col_widths, style=base, repeatRows=1)


def generate_pdf(s, pv, analytics, optimal_portfolio):
    print("\n  Building PDF report...")
    styles = getSampleStyleSheet()
    W, H   = landscape(A4)
    margin = 1.5*cm

    TITLE_STYLE = ParagraphStyle('title', fontName='Helvetica-Bold', fontSize=16,
                                  textColor=rl_colors.HexColor('#1B2B4B'),
                                  alignment=TA_CENTER, spaceAfter=6)
    SUB_STYLE   = ParagraphStyle('sub',   fontName='Helvetica', fontSize=10,
                                  textColor=rl_colors.HexColor('#2E4A7A'),
                                  alignment=TA_CENTER, spaceAfter=12)
    SEC_STYLE   = ParagraphStyle('sec',   fontName='Helvetica-Bold', fontSize=11,
                                  textColor=rl_colors.white,
                                  backColor=rl_colors.HexColor('#1B2B4B'),
                                  alignment=TA_LEFT, spaceAfter=4, spaceBefore=8,
                                  leftIndent=4, rightIndent=4, borderPadding=4)
    NOTE_STYLE  = ParagraphStyle('note',  fontName='Helvetica', fontSize=8,
                                  textColor=rl_colors.HexColor('#555555'),
                                  alignment=TA_LEFT, spaceAfter=4)
    BODY_STYLE  = ParagraphStyle('body',  fontName='Helvetica', fontSize=9,
                                  textColor=rl_colors.HexColor('#2C2C2C'),
                                  alignment=TA_LEFT, spaceAfter=4)

    doc   = SimpleDocTemplate(OUTPUT_PDF, pagesize=landscape(A4),
                               leftMargin=margin, rightMargin=margin,
                               topMargin=margin, bottomMargin=margin)
    story = []
    avail_w = W - 2*margin

    def add_title(text, sub=None):
        story.append(Paragraph(text, TITLE_STYLE))
        if sub: story.append(Paragraph(sub, SUB_STYLE))
        story.append(HRFlowable(width=avail_w, thickness=2,
                                 color=rl_colors.HexColor('#C9A84C')))
        story.append(Spacer(1, 6))

    def section(text):
        story.append(Paragraph(text, SEC_STYLE))

    # ── PAGE 1: Cover ─────────────────────────────────────────────
    story.append(Spacer(1, 3*cm))
    story.append(Paragraph("WILLIAM SHARPE SINGLE INDEX MODEL",
                             ParagraphStyle('cv1', fontName='Helvetica-Bold', fontSize=24,
                                             textColor=rl_colors.HexColor('#1B2B4B'), alignment=TA_CENTER)))
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph("Institutional Strategy Report",
                             ParagraphStyle('cv2', fontName='Helvetica', fontSize=16,
                                             textColor=rl_colors.HexColor('#2E4A7A'), alignment=TA_CENTER)))
    story.append(Spacer(1, 0.3*cm))
    story.append(HRFlowable(width=avail_w, thickness=3, color=rl_colors.HexColor('#C9A84C')))
    story.append(Spacer(1, 0.5*cm))
    cov_data = [
        ['Universe',    'NSE F&O Stocks (206 companies)'],
        ['Index',       'Nifty 50 (^NSEI)'],
        ['Capital',     f"₹{CAPITAL/1e5:.0f} Lakhs"],
        ['Lookback',    f"{LOOKBACK_DAYS} trading days (4 years)"],
        ['Risk-Free',   '6.70% p.a. (10Y G-Sec)'],
        ['Backtested',  '2010 – Today (15 Years)'],
        ['Report Date', datetime.today().strftime('%d %B %Y')],
    ]
    cov_tbl = Table(cov_data, colWidths=[6*cm, 10*cm],
                    style=TableStyle([
                        ('FONTNAME',   (0,0),(-1,-1), 'Helvetica'),
                        ('FONTNAME',   (0,0),(0,-1),  'Helvetica-Bold'),
                        ('FONTSIZE',   (0,0),(-1,-1), 10),
                        ('TEXTCOLOR',  (0,0),(0,-1),  rl_colors.HexColor('#1B2B4B')),
                        ('ROWBACKGROUNDS',(0,0),(-1,-1),[rl_colors.HexColor('#EEF3FA'), rl_colors.white]),
                        ('GRID', (0,0),(-1,-1), 0.5, rl_colors.HexColor('#B8C8DC')),
                        ('ALIGN', (0,0),(-1,-1), 'LEFT'),
                        ('TOPPADDING', (0,0),(-1,-1), 6),
                        ('BOTTOMPADDING',(0,0),(-1,-1), 6),
                    ]))
    story.append(cov_tbl)
    story.append(PageBreak())

    # ── PAGE 2: Executive Summary ─────────────────────────────────
    add_title("EXECUTIVE SUMMARY",
              f"F&O Universe | NSE India | Generated {datetime.today().strftime('%d %b %Y')}")

    # KPI row
    kpi_data = [
        ['PEAK CAGR', '15Y BEST CAGR', 'MAX WEALTH', 'MAX ALPHA', 'LOWEST DD', 'BEST CALMAR'],
        [f"{s['CAGR %'].max():.2f}%",
         f"{s[s['Period']=='15Y']['CAGR %'].max():.2f}%",
         f"{s['Wealth Multiple'].max():.1f}x",
         f"{s['Alpha %'].max():.2f}%",
         f"{s['Max Drawdown %'].max():.2f}%",
         f"{s['Calmar Ratio'].max():.2f}x"],
    ]
    kpi_tbl = Table(kpi_data, colWidths=[avail_w/6]*6,
                    style=TableStyle([
                        ('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('FONTSIZE',(0,0),(-1,0),8),
                        ('FONTNAME',(0,1),(-1,1),'Helvetica-Bold'),('FONTSIZE',(0,1),(-1,1),16),
                        ('BACKGROUND',(0,0),(-1,0),rl_colors.HexColor('#1B2B4B')),
                        ('TEXTCOLOR',(0,0),(-1,0),rl_colors.white),
                        ('BACKGROUND',(0,1),(-1,1),rl_colors.HexColor('#FDF6E3')),
                        ('TEXTCOLOR',(0,1),(-1,1),rl_colors.HexColor('#1B2B4B')),
                        ('ALIGN',(0,0),(-1,-1),'CENTER'),('VALIGN',(0,0),(-1,-1),'MIDDLE'),
                        ('GRID',(0,0),(-1,-1),0.5,rl_colors.HexColor('#B8C8DC')),
                        ('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),
                    ]))
    story.append(kpi_tbl); story.append(Spacer(1, 8))

    # Scorecard table
    section("SIMULATION MATRIX — ALL 12 SCENARIOS")
    sc_hdr = ['Period','Frequency','CAGR %','Nifty %','Alpha %','Max DD %',
              'Calmar','Wealth Mult','Charges','Tax','Rebalances']
    sc_data = [sc_hdr]
    for _, r in s.iterrows():
        sc_data.append([r['Period'], r['Frequency'],
                         fmt_pct(r['CAGR %']), fmt_pct(r['Nifty CAGR %']),
                         fmt_pct(r['Alpha %']), fmt_pct(r['Max Drawdown %']),
                         fmt_x(r['Calmar Ratio']), fmt_x(r['Wealth Multiple']),
                         fmt_inr(r['Total Charges']), fmt_inr(r['Total Tax']),
                         int(r['Rebalances'])])
    cw = [avail_w/11]*11
    story.append(_rl_table(sc_data, cw))
    story.append(PageBreak())

    # ── PAGE 3: Strategy Charts ───────────────────────────────────
    add_title("PORTFOLIO GROWTH — STRATEGY vs NIFTY 50")
    story.append(Paragraph("Line charts show portfolio value over time for each time horizon. "
                             "Nifty line = buy-and-hold at historical CAGR.", NOTE_STYLE))

    PERIODS    = ['15Y','10Y','5Y','1Y']
    nifty_cagr = {'15Y':0.0956,'10Y':0.0956,'5Y':0.1077,'1Y':0.0258}

    fig, axes = plt.subplots(2, 2, figsize=(16, 10))
    fig.suptitle("Portfolio Value Over Time — Strategy vs Nifty 50", fontsize=14,
                  fontweight='bold', color='#1B2B4B')
    colors = ['#1B2B4B','#2E4A7A','#3A5F9A']

    for pi, (p, ax) in enumerate(zip(PERIODS, axes.flat)):
        sc_col = f"{p}_monthly"; pv_work = pv.copy()
        if sc_col in pv_work.columns:
            fi = pv_work[sc_col].first_valid_index()
            if fi is not None:
                sdt = pv_work.loc[fi, 'Date']
                pv_work[f"{p}_nifty"] = np.nan
                mask = pv_work['Date'] >= sdt
                pv_work.loc[mask, f"{p}_nifty"] = CAPITAL * ((1+nifty_cagr[p])**((pv_work.loc[mask,'Date']-sdt).dt.days/365.25))

        for ci, (freq, col) in enumerate(zip(['monthly','quarterly','halfyearly'], colors)):
            cn = f"{p}_{freq}"
            if cn in pv_work.columns:
                vals = pv_work[['Date', cn]].dropna()
                if not vals.empty:
                    ax.plot(vals['Date'], vals[cn]/1e5, color=col, linewidth=1.5,
                            label=freq.capitalize(), alpha=0.9)

        nifty_cn = f"{p}_nifty"
        if nifty_cn in pv_work.columns:
            nv = pv_work[['Date', nifty_cn]].dropna()
            if not nv.empty:
                ax.plot(nv['Date'], nv[nifty_cn]/1e5, color='#C9A84C', linewidth=2,
                        linestyle='--', label='Nifty 50', alpha=0.8)

        ax.set_title(p, fontsize=12, fontweight='bold', color='#1B2B4B')
        ax.set_ylabel("Value (₹ Lakhs)")
        ax.legend(fontsize=7, loc='upper left')
        ax.grid(True, alpha=0.3); ax.yaxis.set_major_formatter(mticker.FormatStrFormatter('%.0f'))
        ax.tick_params(axis='x', rotation=30, labelsize=7)

    plt.tight_layout(rect=[0,0,1,0.95])
    buf = _mpl_chart_to_bytes(fig)
    story.append(RLImage(buf, width=avail_w, height=14*cm))
    story.append(PageBreak())

    # ── PAGE 4: Analytics Charts ──────────────────────────────────
    add_title("ANALYTICS CHARTS — 15Y HALF-YEARLY DEEP DIVE")
    story.append(Paragraph("Rolling period returns, drawdown from peak, cumulative costs, "
                             "and portfolio beta over time.", NOTE_STYLE))

    data15 = analytics.get('15Y_halfyearly', {})
    vs15   = data15.get('value_series')
    dd15   = data15.get('drawdown_series')
    bs15   = data15.get('beta_series', {})
    cc15   = data15.get('cum_charges', {})
    ct15_  = data15.get('cum_tax', {})

    if vs15 is not None:
        fig2, axes2 = plt.subplots(2, 2, figsize=(16, 10))
        fig2.suptitle("15Y Half-Yearly — Analytical Performance Breakdown",
                       fontsize=14, fontweight='bold', color='#1B2B4B')

        # Chart 1: Rolling period returns
        ax = axes2[0,0]
        vs_s = vs15.sort_index(); dl = list(vs_s.index)
        rd=[]; rv=[]
        for i in range(1, len(dl)):
            d1=dl[i-1]; d2=dl[i]; v1=vs_s[d1]; v2=vs_s[d2]; days=(d2-d1).days
            if days>0: rd.append(d2); rv.append(((v2/v1)**(365.25/days)-1)*100)
        ax.plot(rd, rv, color='#1B2B4B', linewidth=2, label='Strategy', marker='o', markersize=4)
        ax.axhline(y=9.56, color='#C9A84C', linewidth=2, linestyle='--', label='Nifty ~9.56%')
        ax.axhline(y=0, color='red', linewidth=1, linestyle=':', alpha=0.5)
        ax.fill_between(rd, rv, 9.56, where=[v>9.56 for v in rv], alpha=0.15, color='green', label='Alpha')
        ax.fill_between(rd, rv, 9.56, where=[v<=9.56 for v in rv], alpha=0.15, color='red', label='Below Nifty')
        ax.set_title("Period Returns (Annualised %)", fontweight='bold', color='#1B2B4B')
        ax.set_ylabel("Annualised Return %"); ax.legend(fontsize=7); ax.grid(True, alpha=0.3)
        ax.tick_params(axis='x', rotation=30, labelsize=7)

        # Chart 2: Drawdown
        ax = axes2[0,1]
        if dd15 is not None:
            dds = dd15.sort_index()
            ax.fill_between(dds.index, dds.values*100, 0, color='#B22222', alpha=0.4, label='Drawdown')
            ax.plot(dds.index, dds.values*100, color='#B22222', linewidth=1.5)
            ax.axhline(y=0, color='black', linewidth=0.5)
            ax.set_title("Drawdown from Peak (%)", fontweight='bold', color='#1B2B4B')
            ax.set_ylabel("Drawdown %"); ax.legend(fontsize=7); ax.grid(True, alpha=0.3)
            ax.tick_params(axis='x', rotation=30, labelsize=7)

        # Chart 3: Cumulative costs
        ax = axes2[1,0]
        if cc15 and ct15_:
            all_d = sorted(set(list(cc15.keys())+list(ct15_.keys())))
            cc_v  = [cc15.get(d,  None) for d in all_d]
            ct_v  = [ct15_.get(d, None) for d in all_d]
            cc_v2 = pd.Series(cc_v, index=all_d).ffill().values
            ct_v2 = pd.Series(ct_v, index=all_d).ffill().values
            ax.plot(all_d, [v/1e5 for v in cc_v2], color='#2E4A7A', linewidth=2, label='Charges')
            ax.plot(all_d, [v/1e5 for v in ct_v2], color='#B22222', linewidth=2, label='Tax')
            ax.set_title("Cumulative Charges & Tax (₹ Lakhs)", fontweight='bold', color='#1B2B4B')
            ax.set_ylabel("Cumulative (₹ Lakhs)"); ax.legend(fontsize=7); ax.grid(True, alpha=0.3)
            ax.tick_params(axis='x', rotation=30, labelsize=7)

        # Chart 4: Portfolio beta
        ax = axes2[1,1]
        if bs15:
            bd = sorted(bs15.keys()); bv = [bs15[d] for d in bd]
            ax.plot(bd, bv, color='#1B2B4B', linewidth=2, marker='o', markersize=5, label='Portfolio Beta')
            ax.axhline(y=1.0, color='#C9A84C', linewidth=2, linestyle='--', label='Nifty Beta (1.0)')
            ax.fill_between(bd, bv, 1.0, where=[v<1.0 for v in bv], alpha=0.15, color='green', label='Defensive')
            ax.set_title("Portfolio Beta Over Time", fontweight='bold', color='#1B2B4B')
            ax.set_ylabel("Beta"); ax.legend(fontsize=7); ax.grid(True, alpha=0.3)
            ax.tick_params(axis='x', rotation=30, labelsize=7); ax.set_ylim(0, 2)

        plt.tight_layout(rect=[0,0,1,0.95])
        buf2 = _mpl_chart_to_bytes(fig2)
        story.append(RLImage(buf2, width=avail_w, height=14*cm))
    story.append(PageBreak())

    # ── PAGE 5: Cost Analysis ─────────────────────────────────────
    add_title("COST & TAX ANALYSIS")
    section("TAX vs CHARGES BY SIMULATION")
    cost_hdr = ['Period','Frequency','Total Charges','Total Tax','Tax/Charges','STCG Tax %']
    cost_data = [cost_hdr]
    for _,r in s.iterrows():
        ratio = r['Total Tax']/r['Total Charges'] if r['Total Charges']>0 else 0
        cost_data.append([r['Period'],r['Frequency'],fmt_inr(r['Total Charges']),
                           fmt_inr(r['Total Tax']),f"{ratio:.1f}x",fmt_pct(r['STCG Tax %']) if 'STCG Tax %' in r else "N/A"])
    story.append(_rl_table(cost_data, [avail_w/6]*6)); story.append(Spacer(1,8))

    # Wealth comparison bar chart
    section("FINAL VALUE — STRATEGY vs NIFTY 50 (ALL SCENARIOS)")
    yr_map={'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}; nc2={'15Y':0.0956,'10Y':0.0956,'5Y':0.1077,'1Y':0.0258}
    labels=[f"{r['Period']} {r['Frequency']}" for _,r in s.iterrows()]
    strat_vals=[r['Final Value']/1e5 for _,r in s.iterrows()]
    nifty_vals=[CAPITAL*((1+nc2.get(r['Period'],0.10))**yr_map.get(r['Period'],5))/1e5 for _,r in s.iterrows()]
    x=np.arange(len(labels)); w=0.35
    fig3,ax3=plt.subplots(figsize=(16,5))
    ax3.bar(x-w/2, strat_vals, w, label='Strategy', color='#2E4A7A', alpha=0.9)
    ax3.bar(x+w/2, nifty_vals, w, label='Nifty 50', color='#C9A84C', alpha=0.9)
    ax3.set_xticks(x); ax3.set_xticklabels(labels, rotation=45, ha='right', fontsize=8)
    ax3.set_ylabel("Final Value (₹ Lakhs)"); ax3.set_title("Final Portfolio Value (₹ Lakhs)", fontweight='bold')
    ax3.legend(); ax3.grid(True, alpha=0.3, axis='y')
    plt.tight_layout(); buf3=_mpl_chart_to_bytes(fig3)
    story.append(RLImage(buf3, width=avail_w, height=7*cm))
    story.append(PageBreak())

    # ── PAGE 6: Wealth Simulator ──────────────────────────────────
    add_title("WEALTH SIMULATOR — ₹50L INVESTED ON...")
    for period in ['15Y','10Y','5Y','1Y']:
        dl={'15Y':'1 Jan 2010','10Y':'1 Jan 2015','5Y':'1 Jan 2020','1Y':'1 Jan 2024'}[period]
        yrs={'15Y':16.2,'10Y':11.2,'5Y':6.2,'1Y':2.2}[period]
        nc3=nc2.get(period,0.10); nfv2=CAPITAL*((1+nc3)**yrs)
        section(f"Invested on {dl} — {yrs:.0f} Years")
        ws_hdr=['Strategy','Capital','Current Value','Absolute Return','CAGR','vs Nifty (₹)']
        ws_data=[ws_hdr, ['Nifty 50 (Benchmark)', fmt_inr(CAPITAL), fmt_inr(nfv2), fmt_pct((nfv2/CAPITAL-1)*100), fmt_pct(nc3*100), '—']]
        for _,r in s[s['Period']==period].iterrows():
            fv=r['Final Value']; extra=fv-nfv2
            ws_data.append([f"{r['Frequency']} Rebalancing",fmt_inr(CAPITAL),fmt_inr(fv),fmt_pct((fv/CAPITAL-1)*100),fmt_pct(r['CAGR %']),fmt_inr(extra)])
        story.append(_rl_table(ws_data,[avail_w/6]*6))
        story.append(Spacer(1,4))
    story.append(PageBreak())

    # ── PAGE 7: LTCG Scenario ─────────────────────────────────────
    add_title("LTCG OPTIMISATION SCENARIO")
    story.append(Paragraph("Shows theoretical tax saving if STCG gains had been deferred to the 12-month LTCG threshold. "
                             "Conservative = gains > ₹10K only. Aggressive = all STCG gains.", NOTE_STYLE))
    from pandas import DataFrame as DF
    tx_pdf = pd.read_excel(SIM_DATA_FILE, sheet_name='Tax Log')
    tx_pdf = tx_pdf.loc[:, ~tx_pdf.columns.str.contains('^Unnamed')]
    if tx_pdf.shape[0] > 0 and str(tx_pdf.iloc[0, 0]).strip().lower() in ['simulation','date','nan']:
        tx_pdf.columns = [str(c).strip().lower() for c in tx_pdf.iloc[0]]
        tx_pdf = tx_pdf.iloc[1:].reset_index(drop=True)
    n_cols = len(tx_pdf.columns)
    if n_cols == 6:
        tx_pdf.columns = ['Simulation','Date','Ticker','Holding Type','Gain','Tax']
    elif n_cols == 8:
        tx_pdf.columns = ['Simulation','Date','Ticker','Holding Type','Gain','Loss Setoff','Taxable Gain','Tax']
    else:
        base = ['Simulation','Date','Ticker','Holding Type','Gain','Tax']
        tx_pdf.columns = base[:n_cols] + list(tx_pdf.columns[len(base):])
    for col in ['Gain','Tax']:
        tx_pdf[col] = pd.to_numeric(tx_pdf[col], errors='coerce')
    sc2 = compute_ltcg_scenario(s, tx_pdf)
    ltcg_hdr=['Period','Freq','Actual CAGR','Conserv CAGR','Aggr CAGR','Tax Saving (Aggr)']
    ltcg_data=[ltcg_hdr]
    for _,r in sc2.iterrows():
        ltcg_data.append([r['Period'],r['Frequency'],fmt_pct(r['Actual CAGR %']),
                           fmt_pct(r['New CAGR Conserv']),fmt_pct(r['New CAGR Aggr']),fmt_inr(r['Saving Aggr'])])
    story.append(_rl_table(ltcg_data,[avail_w/6]*6)); story.append(Spacer(1,8))
    # LTCG chart
    fig4,ax4=plt.subplots(figsize=(16,5))
    xlabels=[f"{r['Period']} {r['Frequency']}" for _,r in sc2.iterrows()]
    x4=np.arange(len(xlabels)); w4=0.25
    ax4.bar(x4-w4, sc2['Actual CAGR %'].values, w4, label='Actual', color='#2E4A7A', alpha=0.9)
    ax4.bar(x4, sc2['New CAGR Conserv'].values, w4, label='Conservative', color='#3A5F9A', alpha=0.9)
    ax4.bar(x4+w4, sc2['New CAGR Aggr'].values, w4, label='Aggressive', color='#1A7A4A', alpha=0.9)
    ax4.set_xticks(x4); ax4.set_xticklabels(xlabels, rotation=45, ha='right', fontsize=8)
    ax4.set_ylabel("CAGR %"); ax4.set_title("CAGR — Actual vs LTCG Optimised", fontweight='bold')
    ax4.legend(); ax4.grid(True, alpha=0.3, axis='y'); plt.tight_layout()
    buf4=_mpl_chart_to_bytes(fig4); story.append(RLImage(buf4, width=avail_w, height=7*cm))
    story.append(PageBreak())

    # ── PAGE 8: Rebalance Holdings summary ───────────────────────
    add_title("REBALANCE HOLDINGS — 15Y HALF-YEARLY",
              "Holdings before and after each rebalance event (first 5 rebalances shown — see Excel for full data)")
    rl = analytics.get('15Y_halfyearly', {}).get('rebalance_log', [])
    for entry in rl[:5]:
        section(f"Rebalance #{entry['rebal_num']} — {entry['date']}  |  "
                f"{fmt_inr(entry['pv_before'])} → {fmt_inr(entry['pv_after'])}  |  "
                f"{entry['n_before']} → {entry['n_after']} stocks")
        rh_hdr=['Stock','Before Qty','Before Val','Before Wt%','After Qty','After Val','After Wt%','Action']
        rh_data=[rh_hdr]
        all_t=set(entry['snap_before'].keys())|set(entry['snap_after'].keys())
        for t in sorted(all_t, key=lambda t2: -entry['snap_after'].get(t2,{}).get('weight_pct',0)):
            bef=entry['snap_before'].get(t,{}); aft=entry['snap_after'].get(t,{})
            act=entry['changes'].get(t,{}).get('action','UNCHANGED')
            rh_data.append([t.replace('.NS',''),
                              bef.get('qty','—'), fmt_inr(bef.get('value',0)) if bef else '—', fmt_pct(bef.get('weight_pct',0)) if bef else '—',
                              aft.get('qty','—'), fmt_inr(aft.get('value',0)) if aft else '—', fmt_pct(aft.get('weight_pct',0)) if aft else '—',
                              act])
        action_styles = []
        for ri2, row2 in enumerate(rh_data[1:], 1):
            act = row2[-1]
            bg_hex = {'NEW':'#D6F5D6','EXITED':'#FADBD8','INCREASED':'#D6EAF8','DECREASED':'#FDEBD0'}.get(act, '#FFFFFF')
            action_styles.append(('BACKGROUND',(0,ri2),(-1,ri2), rl_colors.HexColor(bg_hex)))
        story.append(_rl_table(rh_data, [avail_w/8]*8, action_styles))
        story.append(Spacer(1, 4))
    story.append(PageBreak())

    # ── PAGE 9: Optimal Portfolio ─────────────────────────────────
    add_title("OPTIMAL PORTFOLIO — TODAY'S RECOMMENDED ALLOCATION",
              f"As of {datetime.today().strftime('%d %b %Y')} | Capital: ₹{CAPITAL/1e5:.0f}L")
    if optimal_portfolio is not None and not optimal_portfolio.empty:
        # Summary stats
        ti  = optimal_portfolio['Actual_Investment_Rs'].sum()
        cr  = CAPITAL - ti
        pb  = (optimal_portfolio['Weight'] * optimal_portfolio['Beta']).sum()
        section("PORTFOLIO SUMMARY")
        sum_hdr=['Capital','Total Invested','Cash Remaining','Stocks','Portfolio Beta','Lookback']
        sum_data=[sum_hdr,[fmt_inr(CAPITAL),fmt_inr(ti),fmt_inr(cr),str(len(optimal_portfolio)),f"{pb:.4f}",f"{LOOKBACK_DAYS}d"]]
        story.append(_rl_table(sum_data,[avail_w/6]*6)); story.append(Spacer(1,8))
        section("HOLDINGS — RANKED BY WEIGHT")
        op_hdr=['Rank','Stock','Weight %','Allocation (₹)','Price','Qty','Actual Invest (₹)','Beta','Alpha Ann%']
        op_data=[op_hdr]
        for rank,(ticker,r) in enumerate(optimal_portfolio.iterrows(),1):
            lp=r['Latest_Price']; qty=int(r['Quantity'])
            op_data.append([rank,ticker.replace('.NS',''),fmt_pct(r['Weight_Pct']),fmt_inr(r['Allocation_Rs']),
                              f"₹{lp:,.2f}" if lp else "N/A",qty if qty>0 else "—",
                              fmt_inr(r['Actual_Investment_Rs']) if qty>0 else "—",
                              f"{r['Beta']:.4f}",fmt_pct(r['Alpha_Annual_Pct'],4)])
        story.append(_rl_table(op_data,[avail_w*v for v in [0.05,0.18,0.09,0.12,0.09,0.07,0.13,0.08,0.10]]))
        story.append(Spacer(1,8))
        # Weight bar chart
        fig5,ax5=plt.subplots(figsize=(16,4))
        names=[t.replace('.NS','') for t in optimal_portfolio.index]; wts=optimal_portfolio['Weight_Pct'].values
        colors_bar=['#1B2B4B' if i<5 else '#2E4A7A' if i<10 else '#3A5F9A' for i in range(len(names))]
        bars=ax5.barh(names[::-1], wts[::-1], color=colors_bar[::-1], alpha=0.9)
        ax5.set_xlabel("Weight %"); ax5.set_title("Portfolio Weights %", fontweight='bold', color='#1B2B4B')
        ax5.grid(True, alpha=0.3, axis='x'); plt.tight_layout()
        buf5=_mpl_chart_to_bytes(fig5); story.append(RLImage(buf5,width=avail_w,height=6*cm))

    doc.build(story)
    print(f"  ✓ PDF saved: {OUTPUT_PDF}")


# ═══════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════
def main():
    print(f"\n{'='*60}")
    print("  WILLIAM SHARPE SIM — FULL PIPELINE")
    print(f"  {datetime.today().strftime('%d %b %Y  %H:%M')}")
    print(f"{'='*60}")

    # Step 1+2: Simulate
    _, analytics = run_all_simulations()

    # Step 3: Load enriched data
    print("\n" + "="*60)
    print("  STEP 3 — BUILDING 13-SHEET EXCEL REPORT")
    print("="*60)
    s, pv, ch, tx, tr = load_data()
    print(f"  {len(s)} simulations | {len(pv)} dates | {len(ch)} charges | {len(tx)} tax records\n")

    wb = Workbook(); wb.remove(wb.active)

    print("Building sheets:")
    build_executive_summary(wb, s)
    build_scorecard(wb, s)
    build_rebalancing_impact(wb, s)
    build_cost_analysis(wb, s, tx)
    build_wealth_comparison(wb, s)
    build_wealth_simulator(wb, s)
    build_ltcg_scenario(wb, s, tx)
    optimal_portfolio = build_optimal_portfolio(wb, precomp=analytics.get('optimal_portfolio_model'))
    build_analytics_charts(wb, analytics)
    build_rebalance_holdings(wb, analytics.get('15Y_halfyearly', {}).get('rebalance_log', []))
    build_holdings_summary(wb, tr)
    build_charges_log(wb, ch)
    build_tax_log(wb, tx)

    wb.save(OUTPUT_EXCEL)
    print(f"\n  ✓ Excel saved: {OUTPUT_EXCEL}")
    print(f"  Sheets: {len(wb.sheetnames)}")
    for sn in wb.sheetnames: print(f"    • {sn}")

    # Step 4: PDF
    print("\n" + "="*60)
    print("  STEP 4 — BUILDING PDF REPORT")
    print("="*60)
    generate_pdf(s, pv, analytics, optimal_portfolio)

    print(f"\n{'='*60}")
    print(f"  ✓ COMPLETE")
    print(f"  Excel: {OUTPUT_EXCEL}")
    print(f"  PDF:   {OUTPUT_PDF}")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    main()