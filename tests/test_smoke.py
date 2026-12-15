"""Smoke test: build a workbook from fixed data and assert the corrected formulas + HTML report render.

Run with:  python tests/test_smoke.py   (or pytest tests/)
"""
import os
import sys
import tempfile

import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from openpyxl import load_workbook
from dcf.build import build_workbook
from dcf.report import build_report_html

KEYS = ['rev', 'cogs', 'sga', 'rd', 'oth', 'da', 'sbc', 'capex', 'ar', 'inv', 'oca', 'ap', 'ocl', 'ppe', 'int', 'debt', 'cash', 'equity']


def fixture():
    hist = {k: [100.0, 110.0, 120.0] for k in KEYS}
    hist['rev'] = [1000.0, 1100.0, 1200.0]
    hist['cogs'] = [600.0, 650.0, 700.0]
    hist['sga'] = [150.0, 160.0, 170.0]
    hist['sbc'] = [20.0, 22.0, 24.0]
    hist['oth'] = [30.0, 33.0, 36.0]
    return dict(ticker='TEST', name='Test Co', currency='USD', price_ccy='USD', last_fy=2025, hist=hist,
                price=50.0, shares=100.0, debt=200.0, cash=150.0, minority=10.0, pref=5.0, eff_tax=0.21, beta=1.1, de=0.3,
                ev_ebitda=12.0, sector='Technology', industry='Hardware', market_cap=5000.0,
                ref={'b': ['A', 'B'], 'p': [['X', 'Peer X', 0]], 'r': ['risk one']}, peers_data=[], missing=['inv'])


def test_workbook():
    d = fixture()
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, 'T.xlsx')
        build_workbook(d, 0.043, out)
        wb = load_workbook(out)

    assert 'DCF_Valuation' in wb.sheetnames and len(wb.sheetnames) == 18
    assert wb['DCF_Valuation']['C72'].value == '=C64/IS!F30', wb['DCF_Valuation']['C72'].value
    comps = wb['Comps']['D17'].value
    assert '-(Assumptions!$C$24-Assumptions!$C$25+Assumptions!$C$26+Assumptions!$C$27)' in comps, comps
    prec = wb['Precedents']['F16'].value
    assert '+Assumptions!C26+Assumptions!C27' in prec, prec
    assert wb['Assumptions']['C13'].value is None
    labels = [wb['Controls'][f'A{r}'].value for r in range(6, 17)]
    assert not any('Listing coverage' in str(x) for x in labels), labels
    assert wb['Controls']['C18'].value == '=IF(COUNTIF(C6:C16,"ERROR")=0,"ALL CONTROLS PASSED","REVIEW CONTROLS")'
    assert d['_used']['Share price'] == 50.0


def _prev():
    idx = ['Bear', 'Base', 'Bull', 'Probability-weighted']
    scen = pd.DataFrame({'Probability': [0.2, 0.6, 0.2, 1.0], 'WACC': [0.09, 0.085, 0.08, 0.085],
                         'Price (blended)': [40.0, 55.0, 70.0, 55.0], 'Upside / (downside)': [-0.2, 0.1, 0.4, 0.1]}, index=idx)
    return dict(scen=scen, sens=pd.DataFrame({'WACC': [0.08, 0.085, 0.09], 'g': [0.02, 0.025, 0.03], 'Price': [60.0, 55.0, 50.0]}),
                trend=pd.DataFrame({'Year': ['FY24A', 'FY25A', 'FY26E'], 'Revenue': [1000.0, 1100.0, 1210.0],
                                    'EBITDA margin': [0.2, 0.21, 0.22], 'Forecast': [False, False, True]}),
                ufcf=pd.DataFrame({'Year': ['FY26E', 'FY27E'], 'UFCF': [100.0, 110.0], 'PV of UFCF': [90.0, 95.0]}),
                pv_explicit=500.0, pv_tv=400.0, tv_pct=0.44, gordon=52.0, exitm=58.0,
                audit=[('No formula errors', 'OK'), ('Terminal ROIC vs WACC', 'REVIEW')],
                price=50.0, rating='BUY', price_target=55.0)


def test_report():
    d = fixture()
    for prev in (None, _prev()):
        page = build_report_html(d, prev)
        assert 'Test Co' in page and 'vegaEmbed' in page and '<!DOCTYPE html>' in page
        assert 'Historical financials' in page
        if prev:
            assert 'Scenario matrix' in page and 'BUY' in page and 'Model checks' in page


if __name__ == '__main__':
    test_workbook()
    test_report()
    print('smoke tests passed')
