"""Self-contained interactive HTML report: KPI cards, Vega-Lite charts, scenario matrix and checks.

The file is standalone (no server needed to open it); charts load Vega-Lite from a CDN, so they need internet.
"""
import html
import json
import pandas as pd
import altair as alt

NAVY, BLUE, GREEN, RED, AMBER = '#1E3A8A', '#2563EB', '#16A34A', '#DC2626', '#F59E0B'

FMT = {'Probability': '{:.0%}', 'Revenue CAGR': '{:.1%}', 'FY30E EBITDA margin': '{:.1%}', 'FY30E UFCF': '{:,.0f}',
       'WACC': '{:.2%}', 'Enterprise value': '{:,.0f}', 'Equity value': '{:,.0f}', 'Price (Gordon)': '{:,.2f}',
       'Price (Exit)': '{:,.2f}', 'Price (blended)': '{:,.2f}', 'Upside / (downside)': '{:+.1%}', 'TV % of EV': '{:.0%}'}


def _money(v, ccy=''):
    if v is None or v != v:
        return 'n/a'
    a = abs(v)
    s = f'{a / 1e6:,.2f}T' if a >= 1e6 else f'{a / 1e3:,.1f}B' if a >= 1e3 else f'{a:,.0f}M'
    return f'{"-" if v < 0 else ""}{s} {ccy}'.strip()


def _fmt(v, spec='{}'):
    try:
        return spec.format(float(v))
    except (TypeError, ValueError):
        return 'n/a'


def _block(chart, cid):
    spec = json.dumps(chart.to_dict()).replace('</', '<\\/')
    return f'<div class="chart" id="{cid}"></div><script>vegaEmbed("#{cid}", {spec}, {{"actions": false}});</script>'


def _table(df, cid, index=False):
    return df.to_html(index=index, border=0, classes='tbl', escape=True, na_rep='n/a').replace('<table', f'<table id="{cid}"')


def _card(label, value, sub='', cls=''):
    return f'<div class="kpi"><div class="lbl">{html.escape(label)}</div><div class="val {cls}">{value}</div><div class="sub">{html.escape(sub)}</div></div>'


def build_report_html(d, prev=None):
    ccy = d['currency']
    hist = d['hist']
    ebitda_hist = [hist['rev'][i] - hist['cogs'][i] - hist['sga'][i] - hist['rd'][i] - hist['oth'][i] - hist['sbc'][i]
                   for i in range(3)]
    name, tick = html.escape(str(d['name'])), html.escape(str(d['ticker']))
    sector, industry = html.escape(str(d['sector'] or 'n/a')), html.escape(str(d['industry'] or 'n/a'))
    yr = [f'FY{d["last_fy"] - 2}A', f'FY{d["last_fy"] - 1}A', f'FY{d["last_fy"]}A']

    # ---- KPI cards
    cards = [_card('Share price', f'{d["price"]:,.2f}', d['price_ccy'] or ccy),
             _card('Market cap', _money(d['market_cap'], ccy), f'{d["shares"]:,.0f}m shares')]
    rating = ''
    if prev and 'Base' in prev['scen'].index:
        sc = prev['scen']
        try:
            base_px = float(sc.loc['Base', 'Price (blended)'])
            up = float(sc.loc['Base', 'Upside / (downside)'])
            wacc = float(sc.loc['Base', 'WACC'])
        except (TypeError, ValueError):
            base_px = up = wacc = None
        if base_px is not None and base_px == base_px:
            cards.append(_card('Base-case value / share', f'{base_px:,.2f}', 'blended DCF'))
            cards.append(_card('Upside / (downside)', f'{up:+.1%}', 'vs. current price', 'up' if up >= 0 else 'down'))
            cards.append(_card('Base WACC', f'{wacc:.2%}', 'CAPM + peers'))
        rating = prev.get('rating') or ''
    else:
        cards.append(_card(f'Revenue {yr[-1]}', _money(hist['rev'][2], ccy), ''))
        cards.append(_card('EBITDA margin', f'{ebitda_hist[2] / hist["rev"][2]:.1%}' if hist['rev'][2] else 'n/a', 'post-SBC'))

    # ---- charts
    charts = []
    if prev:
        sc = prev['scen']
        df = sc.drop('Probability-weighted', errors='ignore')[['Price (blended)']].reset_index()
        df.columns = ['Scenario', 'Price']
        df['Group'] = df['Scenario'].map(lambda x: x if x in ('Bear', 'Base', 'Bull') else 'Other')
        bars = alt.Chart(df).mark_bar(cornerRadiusTopRight=5, cornerRadiusBottomRight=5).encode(
            y=alt.Y('Scenario:N', sort='-x', title=None), x=alt.X('Price:Q', title=f'{ccy} per share'),
            color=alt.Color('Group:N', scale=alt.Scale(domain=['Bear', 'Base', 'Bull', 'Other'], range=[RED, BLUE, GREEN, '#94A3B8']), legend=None),
            tooltip=['Scenario', alt.Tooltip('Price:Q', format=',.2f')])
        rule = alt.Chart(pd.DataFrame({'p': [prev['price']]})).mark_rule(color=AMBER, strokeDash=[6, 4], size=2).encode(x='p:Q')
        charts.append(('Implied value per share - all scenarios (amber line = current price)',
                       _block((bars + rule).properties(width='container', height=max(260, 26 * len(df) + 60)), 'c1')))

        comp = pd.DataFrame({'Part': ['PV of explicit UFCF', 'PV of terminal value'], 'Value': [prev['pv_explicit'], prev['pv_tv']]})
        donut = alt.Chart(comp).mark_arc(innerRadius=70, outerRadius=115).encode(
            theta='Value:Q', color=alt.Color('Part:N', scale=alt.Scale(range=[BLUE, NAVY]), legend=alt.Legend(orient='bottom', title=None)),
            tooltip=['Part', alt.Tooltip('Value:Q', format=',.0f')]).properties(width='container', height=300)
        charts.append((f'EV composition - terminal value is {prev["tv_pct"]:.0%} of enterprise value', _block(donut, 'c2')))
        tr = prev['trend']
    else:
        tr = pd.DataFrame({'Year': yr, 'Revenue': hist['rev'],
                           'EBITDA margin': [ebitda_hist[i] / hist['rev'][i] if hist['rev'][i] else None for i in range(3)],
                           'Forecast': [False] * 3})

    base = alt.Chart(tr).encode(x=alt.X('Year:N', sort=None, title=None, axis=alt.Axis(labelAngle=0)))
    rev = base.mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
        y=alt.Y('Revenue:Q', title=f'Revenue ({ccy} m)'),
        color=alt.condition(alt.datum.Forecast, alt.value('#93C5FD'), alt.value(BLUE)),
        tooltip=['Year', alt.Tooltip('Revenue:Q', format=',.0f'), alt.Tooltip('EBITDA margin:Q', format='.1%')])
    mar = base.mark_line(color=AMBER, point=alt.OverlayMarkDef(color=AMBER, size=60), strokeWidth=3).encode(
        y=alt.Y('EBITDA margin:Q', title='EBITDA margin', axis=alt.Axis(format='%', orient='right')))
    charts.append(('Revenue & EBITDA margin (dark = actual, light = forecast)',
                   _block(alt.layer(rev, mar).resolve_scale(y='independent').properties(width='container', height=320), 'c3')))

    if prev:
        u = prev['ufcf'].melt('Year', var_name='Series', value_name='Value')
        charts.append(('Unlevered free cash flow vs. present value (Base)',
                       _block(alt.Chart(u).mark_bar().encode(
                           x=alt.X('Year:N', sort=None, axis=alt.Axis(labelAngle=0), title=None), xOffset='Series:N',
                           y=alt.Y('Value:Q', title=f'{ccy} m'),
                           color=alt.Color('Series:N', scale=alt.Scale(range=[BLUE, NAVY]), legend=alt.Legend(orient='bottom', title=None)),
                           tooltip=['Year', 'Series', alt.Tooltip('Value:Q', format=',.0f')]).properties(width='container', height=280), 'c4')))

        s = prev['sens'].dropna()
        s['W'] = s['WACC'].map(lambda x: f'{x:.2%}')
        s['G'] = s['g'].map(lambda x: f'{x:.2%}')
        px0 = prev['price']
        hm = alt.Chart(s).mark_rect().encode(
            x=alt.X('G:N', title='Terminal growth g', sort=None, axis=alt.Axis(labelAngle=0)), y=alt.Y('W:N', title='WACC', sort=None),
            color=alt.Color('Price:Q', scale=alt.Scale(scheme='redyellowgreen', domainMid=px0), legend=None),
            tooltip=['W', 'G', alt.Tooltip('Price:Q', format=',.2f')])
        tx = hm.mark_text(fontWeight='bold').encode(text=alt.Text('Price:Q', format=',.2f'), color=alt.value('#0F172A'))
        charts.append((f'Implied share price: WACC x terminal growth (green above current price {px0:,.2f}, red below)',
                       _block((hm + tx).properties(width='container', height=320), 'c5')))

    # ---- tables
    tables = []
    if prev:
        tbl = pd.DataFrame({c: [_fmt(v, FMT.get(c, '{}')) for v in prev['scen'][c]] for c in prev['scen'].columns},
                           index=prev['scen'].index).reset_index().rename(columns={'index': 'Scenario'})
        tables.append(('Scenario matrix', _table(tbl, 't1')))
    fin = pd.DataFrame({'Revenue': hist['rev'], 'COGS': hist['cogs'], 'SG&A': hist['sga'], 'R&D': hist['rd'],
                        'Other opex': hist['oth'], 'EBITDA (post-SBC)': ebitda_hist, 'D&A': hist['da'], 'SBC': hist['sbc'],
                        'CapEx': hist['capex'], 'Net PP&E': hist['ppe'], 'Total debt': hist['debt'], 'Cash': hist['cash']}, index=yr).T
    fin = fin.map(lambda v: f'{v:,.0f}')
    tables.append(('Historical financials from Yahoo Finance (millions)', _table(fin, 't2', index=True)))

    checks = ''
    if prev:
        rows = []
        for nm, status in prev['audit']:
            ok = str(status).startswith(('OK', 'ALL'))
            cls = 'ok' if ok else ('warn' if 'REVIEW' in str(status) else 'bad')
            rows.append(f'<li><span class="pill {cls}">{html.escape(str(status))}</span> {html.escape(str(nm))}</li>')
        checks = f'<section><h2>Model checks</h2><ul class="checks">{"".join(rows)}</ul></section>'

    chart_blocks = ''.join(f'<section><h2>{html.escape(t)}</h2>{b}</section>' for t, b in charts)
    table_blocks = ''.join(f'<section><h2>{html.escape(t)}</h2><div class="scroll">{b}</div></section>' for t, b in tables)
    rating_chip = f'<span class="chip">{html.escape(str(rating))}</span>' if rating else ''
    note = '' if prev else ('<p class="note">Charts and checks above are limited: the server preview (LibreOffice) is unavailable. '
                            'The full valuation is in the Excel workbook.</p>')

    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{tick} - DCF valuation report</title>
<style>
:root {{ --navy:#1E3A8A; --ink:#0F172A; --mut:#64748B; --line:#E2E8F0; --bg:#F8FAFC; }}
* {{ box-sizing:border-box; }}
body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif; color:var(--ink); background:var(--bg); }}
.wrap {{ max-width:1080px; margin:0 auto; padding:28px 22px 48px; }}
header {{ background:linear-gradient(115deg,#081C3F 0%,#122C5E 35%,#1D4ED8 78%,#0E9BD8 100%); color:#fff; border-radius:18px; padding:28px 30px; }}
header h1 {{ margin:0 0 4px; font-size:1.9rem; letter-spacing:-.02em; }}
header .meta {{ color:#CBDDFB; font-size:.9rem; }}
.chip {{ display:inline-block; background:rgba(255,255,255,.16); border:1px solid rgba(255,255,255,.25); padding:2px 10px; border-radius:999px; font-size:.78rem; font-weight:700; margin-left:8px; }}
.kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(190px,1fr)); gap:12px; margin:18px 0 6px; }}
.kpi {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:14px 16px; box-shadow:0 1px 3px rgba(15,23,42,.06); }}
.kpi .lbl {{ font-size:.72rem; color:var(--mut); text-transform:uppercase; letter-spacing:.6px; font-weight:700; }}
.kpi .val {{ font-size:1.5rem; font-weight:750; margin-top:2px; }}
.kpi .sub {{ font-size:.8rem; color:var(--mut); }}
.up {{ color:#15803D; }} .down {{ color:#B91C1C; }}
section {{ background:#fff; border:1px solid var(--line); border-radius:16px; padding:18px 20px; margin-top:16px; box-shadow:0 1px 3px rgba(15,23,42,.05); }}
section h2 {{ font-size:1rem; margin:0 0 12px; }}
.chart {{ width:100%; }}
.scroll {{ overflow-x:auto; }}
.tbl {{ border-collapse:collapse; width:100%; font-size:.82rem; }}
.tbl th {{ text-align:right; color:var(--mut); font-weight:700; border-bottom:2px solid var(--line); padding:6px 8px; white-space:nowrap; }}
.tbl td {{ text-align:right; border-bottom:1px solid #F1F5F9; padding:6px 8px; white-space:nowrap; }}
.tbl tr td:first-child, .tbl tr th:first-child {{ text-align:left; }}
.checks {{ list-style:none; padding:0; margin:0; }}
.checks li {{ padding:7px 0; border-bottom:1px solid #F1F5F9; font-size:.86rem; }}
.pill {{ display:inline-block; min-width:64px; text-align:center; font-weight:800; font-size:.72rem; border-radius:999px; padding:2px 10px; margin-right:8px; }}
.pill.ok {{ background:#DCFCE7; color:#166534; }} .pill.warn {{ background:#FEF3C7; color:#92400E; }} .pill.bad {{ background:#FEE2E2; color:#991B1B; }}
.note {{ background:#FEF3C7; color:#92400E; border-radius:12px; padding:12px 16px; font-size:.86rem; margin-top:16px; }}
footer {{ margin-top:22px; color:var(--mut); font-size:.76rem; line-height:1.5; }}
@media print {{ body {{ background:#fff; }} section, .kpi, header {{ box-shadow:none; }} }}
</style>
<script src="https://cdn.jsdelivr.net/npm/vega@6"></script>
<script src="https://cdn.jsdelivr.net/npm/vega-lite@6"></script>
<script src="https://cdn.jsdelivr.net/npm/vega-embed@7"></script>
</head><body><div class="wrap">
<header><h1>{name}{rating_chip}</h1>
<div class="meta">{tick} &middot; {sector} &middot; {industry} &middot; {html.escape(ccy)} millions &middot; base year FY{d['last_fy']} &middot; generated {pd.Timestamp.today():%d %b %Y}</div></header>
<div class="kpis">{''.join(cards)}</div>
{note}
{chart_blocks}
{table_blocks}
{checks}
<footer>Generated from Yahoo Finance data (unofficial, may be incomplete) and a formula-driven Excel model. Illustrative output, not investment advice.
Charts are interactive Vega-Lite embeds loaded from a CDN; the numbers are baked into this file.</footer>
</div></body></html>"""
