#!/usr/bin/env python3
"""
Monthly Budget Planner — Etsy-ready XLSX generator
ebrutech studios

Builds two deliverable workbooks:
  1. Monthly-Budget-Planner-2026.xlsx          (clean, ready to use)
  2. Monthly-Budget-Planner-2026-EXAMPLE.xlsx  (same file, filled with demo data)

Both are Excel + Google Sheets compatible (no dynamic arrays, no XLOOKUP,
no macros). Run:  python3 build_planner.py [year]
"""

import os
import sys
import random
import datetime
import xlsxwriter

# ─────────────────────────────────────────────────────────────────────────────
#  BRAND PALETTE  (matches the pastel-lavender Etsy listing)
# ─────────────────────────────────────────────────────────────────────────────
P = {
    'ink':     '#1A1A2E',
    'text':    '#3D3D55',
    'muted':   '#8A8AA8',
    'deep':    '#4A0E7E',
    'plum':    '#7B2FBE',
    'lilac':   '#B57BEE',
    'lav':     '#E8D5F5',
    'lav_l':   '#F4EBFC',
    'lav_ll':  '#FAF5FF',
    'cream':   '#FFFAF7',
    'white':   '#FFFFFF',
    'green':   '#1F8A5F',
    'green_l': '#E4F6EE',
    'red':     '#C93A3A',
    'red_l':   '#FCEAEA',
    'amber':   '#B57C00',
    'amber_l': '#FFF4DB',
    'blue':    '#3B6FD4',
    'blue_l':  '#E9F0FE',
    'line':    '#E3D6F2',
    'line_d':  '#C9B3E8',
}

CHART_COLORS = ['#7B2FBE', '#B57BEE', '#5F9BE0', '#2E9E6B', '#E09B5F',
                '#E05F9B', '#9B7BEE', '#5FC8E0', '#E0C25F', '#8AA85F',
                '#D45F5F', '#5F5FE0', '#C88AE0', '#5FA8A8', '#E0855F',
                '#7BA8EE', '#A85F9B', '#9AA0B5']

TITLE_FONT = 'Georgia'
BODY_FONT  = 'Calibri'

MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
          'July', 'August', 'September', 'October', 'November', 'December']
TABS   = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
          'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

INCOME_CATS = [
    'Salary / Wages', 'Etsy Shop Sales', 'Freelance / Client Work',
    'Side Hustle', 'Investments & Interest', 'Refunds & Rebates',
    'Gifts Received', 'Other Income',
]

# (category, default monthly budget)
EXPENSE_CATS = [
    ('Housing & Rent',        1200),
    ('Utilities & Bills',      180),
    ('Food & Groceries',       450),
    ('Dining Out & Coffee',    140),
    ('Transport & Fuel',       220),
    ('Health & Medical',       120),
    ('Insurance',              150),
    ('Debt & Loan Payments',   300),
    ('Subscriptions',           60),
    ('Shopping & Clothing',    150),
    ('Personal Care',           70),
    ('Entertainment',          100),
    ('Education & Courses',     60),
    ('Travel & Holidays',      120),
    ('Gifts & Donations',       60),
    ('Etsy / Business Costs',  180),
    ('Etsy Ads & Marketing',   100),
    ('Other / Misc',            80),
]
EXP_NAMES = [c for c, _ in EXPENSE_CATS]

# ── monthly sheet anchors (1-based rows) ────────────────────────────────────
R_INC_HDR, R_INC_TOP, R_INC_END, R_INC_TOT = 6, 7, 21, 22
R_EXP_SEC, R_EXP_HDR, R_EXP_TOP, R_EXP_END, R_EXP_TOT = 24, 25, 26, 70, 71
R_SUM_HDR = 5
R_INCOME, R_EXPENSE, R_NET, R_RATE, R_BUDGET, R_LEFT = 6, 7, 8, 9, 10, 11
R_CAT_SEC, R_CAT_HDR, R_CAT_TOP = 13, 14, 15
R_CAT_END = R_CAT_TOP + len(EXPENSE_CATS) - 1          # 32
R_CAT_TOT = R_CAT_END + 1                              # 33


# ─────────────────────────────────────────────────────────────────────────────
#  FORMAT FACTORY
# ─────────────────────────────────────────────────────────────────────────────
def build_formats(wb):
    """Return a dict of every named cell format used in the workbook."""
    def f(**kw):
        kw.setdefault('font_name', BODY_FONT)
        return wb.add_format(kw)

    MONEY  = '$#,##0.00'
    MONEY0 = '$#,##0'
    PCT    = '0.0%'
    DATE   = 'dd mmm'

    F = {}

    # ── titles & banners ────────────────────────────────────────────────
    F['banner'] = f(font_name=TITLE_FONT, font_size=22, bold=True,
                    font_color=P['white'], bg_color=P['deep'],
                    align='left', valign='vcenter', indent=1)
    F['banner_sub'] = f(font_size=10, italic=True, font_color=P['lav'],
                        bg_color=P['plum'], align='left', valign='vcenter',
                        indent=2)
    F['h1'] = f(font_name=TITLE_FONT, font_size=17, bold=True,
                font_color=P['deep'], align='left', valign='vcenter')
    F['h2'] = f(font_name=TITLE_FONT, font_size=12, bold=True,
                font_color=P['white'], bg_color=P['plum'],
                align='left', valign='vcenter', indent=1)
    F['h3'] = f(font_name=TITLE_FONT, font_size=11, bold=True,
                font_color=P['deep'], align='left', valign='vcenter')
    F['sub'] = f(font_size=10, italic=True, font_color=P['muted'],
                 valign='vcenter')
    F['note'] = f(font_size=10, font_color=P['amber'], bg_color=P['amber_l'],
                  align='left', valign='vcenter', indent=1, text_wrap=True,
                  border=1, border_color='#F0DFAE')
    F['body'] = f(font_size=10.5, font_color=P['text'], valign='vcenter',
                  text_wrap=True, align='left')
    F['body_b'] = f(font_size=10.5, font_color=P['deep'], valign='vcenter',
                    text_wrap=True, align='left', bold=True)
    F['step_no'] = f(font_name=TITLE_FONT, font_size=15, bold=True,
                     font_color=P['white'], bg_color=P['lilac'],
                     align='center', valign='vcenter')
    F['bullet'] = f(font_size=10.5, font_color=P['text'], valign='vcenter',
                    align='left', indent=1)

    # ── table headers ───────────────────────────────────────────────────
    F['th'] = f(font_size=10, bold=True, font_color=P['white'],
                bg_color=P['plum'], align='center', valign='vcenter',
                border=1, border_color=P['plum'], text_wrap=True)
    F['th_l'] = f(font_size=10, bold=True, font_color=P['white'],
                  bg_color=P['plum'], align='left', valign='vcenter',
                  border=1, border_color=P['plum'], indent=1)

    # ── input cells (soft lavender = "type here") ───────────────────────
    def cell(fmt=None, bg=P['white'], align='left', bold=False,
             color=P['text'], size=10.5, indent=0):
        d = dict(font_size=size, font_color=color, bg_color=bg, align=align,
                 valign='vcenter', border=1, border_color=P['line'], bold=bold)
        if fmt:
            d['num_format'] = fmt
        if indent:
            d['indent'] = indent
        return f(**d)

    F['in_date']  = cell(DATE, P['lav_ll'], 'center')
    F['in_text']  = cell(None, P['lav_ll'], 'left', indent=1)
    F['in_cat']   = cell(None, P['lav_ll'], 'left', indent=1)
    F['in_money'] = cell(MONEY, P['lav_ll'], 'right')
    F['in_int']   = cell('#,##0', P['lav_ll'], 'right')
    F['in_pct']   = cell(PCT, P['lav_ll'], 'right')
    F['in_num']   = cell('#,##0.00', P['lav_ll'], 'right')

    F['c_text']   = cell(None, P['white'], 'left', indent=1)
    F['c_text_c'] = cell(None, P['white'], 'center')
    F['c_money']  = cell(MONEY, P['white'], 'right')
    F['c_money_g']= cell(MONEY, P['white'], 'right', color=P['green'], bold=True)
    F['c_money_r']= cell(MONEY, P['white'], 'right', color=P['red'], bold=True)
    F['c_pct']    = cell(PCT, P['white'], 'right')
    F['c_num']    = cell('#,##0.00', P['white'], 'right')
    F['c_int']    = cell('#,##0', P['white'], 'right')
    F['c_date']   = cell(DATE, P['white'], 'center')

    F['calc_money'] = cell(MONEY, P['lav_l'], 'right')
    F['calc_pct']   = cell(PCT, P['lav_l'], 'right')
    F['calc_num']   = cell('#,##0.00', P['lav_l'], 'right')
    F['calc_int']   = cell('#,##0', P['lav_l'], 'right')
    F['calc_text']  = cell(None, P['lav_l'], 'left', indent=1)
    F['calc_text_c']= cell(None, P['lav_l'], 'center')
    F['cat_name']   = cell(None, P['white'], 'left', indent=1)

    # ── total rows ──────────────────────────────────────────────────────
    F['tot_lbl'] = f(font_size=10.5, bold=True, font_color=P['white'],
                     bg_color=P['deep'], align='left', valign='vcenter',
                     indent=1, border=1, border_color=P['deep'])
    F['tot_money'] = f(font_size=11, bold=True, font_color=P['white'],
                       bg_color=P['deep'], align='right', num_format=MONEY,
                       valign='vcenter', border=1, border_color=P['deep'])
    F['tot_pct'] = f(font_size=11, bold=True, font_color=P['white'],
                     bg_color=P['deep'], align='right', num_format=PCT,
                     valign='vcenter', border=1, border_color=P['deep'])
    F['tot_num'] = f(font_size=11, bold=True, font_color=P['white'],
                     bg_color=P['deep'], align='right',
                     num_format='#,##0.00', valign='vcenter', border=1,
                     border_color=P['deep'])
    F['tot_int'] = f(font_size=11, bold=True, font_color=P['white'],
                     bg_color=P['deep'], align='right', num_format='#,##0',
                     valign='vcenter', border=1, border_color=P['deep'])
    F['tot_blank'] = f(bg_color=P['deep'], border=1, border_color=P['deep'])

    # ── summary panel rows ──────────────────────────────────────────────
    F['sp_lbl'] = f(font_size=10.5, font_color=P['text'], bg_color=P['white'],
                    align='left', valign='vcenter', indent=1,
                    border=1, border_color=P['line'])
    F['sp_val'] = f(font_size=12, bold=True, font_color=P['deep'],
                    bg_color=P['white'], align='right', num_format=MONEY,
                    valign='vcenter', border=1, border_color=P['line'])
    F['sp_val_g'] = f(font_size=12, bold=True, font_color=P['green'],
                      bg_color=P['green_l'], align='right', num_format=MONEY,
                      valign='vcenter', border=1, border_color='#C7E8D8')
    F['sp_val_r'] = f(font_size=12, bold=True, font_color=P['red'],
                      bg_color=P['red_l'], align='right', num_format=MONEY,
                      valign='vcenter', border=1, border_color='#F0CDCD')
    F['sp_val_p'] = f(font_size=12, bold=True, font_color=P['plum'],
                      bg_color=P['lav_l'], align='right', num_format=PCT,
                      valign='vcenter', border=1, border_color=P['line'])

    # ── KPI cards ───────────────────────────────────────────────────────
    F['kpi_lbl'] = f(font_size=9, bold=True, font_color=P['lav'],
                     bg_color=P['deep'], align='center', valign='vcenter')
    F['kpi_val'] = f(font_name=TITLE_FONT, font_size=19, bold=True,
                     font_color=P['white'], bg_color=P['deep'],
                     align='center', valign='vcenter', num_format='$#,##0')
    F['kpi_val_int'] = f(font_name=TITLE_FONT, font_size=19, bold=True,
                         font_color=P['white'], bg_color=P['deep'],
                         align='center', valign='vcenter', num_format='#,##0')
    F['kpi_val_pct'] = f(font_name=TITLE_FONT, font_size=19, bold=True,
                         font_color=P['white'], bg_color=P['deep'],
                         align='center', valign='vcenter', num_format='0.0%')
    F['kpi_val_num'] = f(font_name=TITLE_FONT, font_size=19, bold=True,
                         font_color=P['white'], bg_color=P['deep'],
                         align='center', valign='vcenter',
                         num_format='#,##0.00"x"')
    F['kpi_val_txt'] = f(font_name=TITLE_FONT, font_size=13, bold=True,
                         font_color=P['white'], bg_color=P['deep'],
                         align='center', valign='vcenter')
    F['kpi_foot'] = f(font_size=8.5, italic=True, font_color=P['lilac'],
                      bg_color=P['deep'], align='center', valign='vcenter')

    F['kpi2_lbl'] = f(font_size=9, bold=True, font_color=P['plum'],
                      bg_color=P['lav_l'], align='center', valign='vcenter',
                      border=1, border_color=P['line_d'])
    F['kpi2_val'] = f(font_name=TITLE_FONT, font_size=14, bold=True,
                      font_color=P['deep'], bg_color=P['lav_l'],
                      align='center', valign='vcenter', num_format='$#,##0',
                      border=1, border_color=P['line_d'])
    F['kpi2_val_txt'] = f(font_size=11, bold=True, font_color=P['deep'],
                          bg_color=P['lav_l'], align='center',
                          valign='vcenter', border=1,
                          border_color=P['line_d'])
    F['kpi2_val_pct'] = f(font_name=TITLE_FONT, font_size=14, bold=True,
                          font_color=P['deep'], bg_color=P['lav_l'],
                          align='center', valign='vcenter',
                          num_format='0.0%', border=1,
                          border_color=P['line_d'])

    # ── misc ────────────────────────────────────────────────────────────
    F['bar'] = f(font_name='Consolas', font_size=11, font_color=P['plum'],
                 bg_color=P['white'], align='left', valign='vcenter',
                 border=1, border_color=P['line'])
    F['status'] = f(font_size=10, bold=True, align='center', valign='vcenter',
                    border=1, border_color=P['line'], bg_color=P['white'],
                    font_color=P['text'])
    F['cf_good'] = f(font_color=P['green'], bold=True)
    F['cf_bad'] = f(font_color=P['red'], bold=True)
    F['cf_good_bg'] = f(font_color=P['green'], bold=True, bg_color=P['green_l'])
    F['cf_bad_bg'] = f(font_color=P['red'], bold=True, bg_color=P['red_l'])
    F['legend_lav'] = f(bg_color=P['lav_ll'], border=1, border_color=P['line'])
    F['legend_calc'] = f(bg_color=P['lav_l'], border=1, border_color=P['line'])
    F['legend_tot'] = f(bg_color=P['deep'], border=1, border_color=P['deep'])
    F['foot'] = f(font_size=9, italic=True, font_color=P['muted'],
                  align='center', valign='vcenter')
    F['setup_hdr'] = f(font_size=10, bold=True, font_color=P['white'],
                       bg_color=P['lilac'], align='left', valign='vcenter',
                       indent=1, border=1, border_color=P['lilac'])
    return F


# ─────────────────────────────────────────────────────────────────────────────
#  SHARED HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def banner(ws, F, rng_title, rng_sub, title, subtitle):
    ws.merge_range(rng_title, title, F['banner'])
    ws.merge_range(rng_sub, subtitle, F['banner_sub'])


def page(ws, first_col='B', last_col='K', last_row=60, landscape=True,
         title_rows=None):
    ws.hide_gridlines(2)
    if landscape:
        ws.set_landscape()
    ws.set_paper(9)                      # A4
    ws.fit_to_pages(1, 0)
    ws.set_margins(0.35, 0.35, 0.45, 0.4)
    ws.center_horizontally()
    ws.print_area('%s1:%s%d' % (first_col, last_col, last_row))
    ws.set_footer('&L&"Calibri,Italic"&9ebrutech studios  ·  Monthly Budget '
                  'Planner&R&"Calibri,Italic"&9Page &P of &N')
    if title_rows:
        ws.repeat_rows(*title_rows)


# ─────────────────────────────────────────────────────────────────────────────
#  1. START HERE
# ─────────────────────────────────────────────────────────────────────────────
def sheet_start(wb, F, year):
    ws = wb.add_worksheet('Start Here')
    ws.set_tab_color(P['amber'])
    page(ws, 'B', 'H', 74, landscape=False)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 6)
    ws.set_column('C:C', 26)
    ws.set_column('D:G', 14)
    ws.set_column('H:H', 16)
    ws.set_column('I:I', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 46)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:H2', 'B3:H3',
           '  Monthly Budget Planner  ·  %d' % year,
           '  Welcome! Everything you need is already built — just type your '
           'numbers in the lavender cells.')

    r = 5
    ws.set_row(r - 1, 24)
    ws.merge_range('B%d:H%d' % (r, r), '  QUICK START  ·  5 minutes', F['h2'])

    steps = [
        ('1', 'Set up once',
         'Open the "Setup" tab. Rename any income or expense category to '
         'match your life. Everything else updates automatically.'),
        ('2', 'Set your budgets',
         'On each month tab, the right-hand panel has a Budget column. Type '
         'what you PLAN to spend per category. Defaults are already filled in.'),
        ('3', 'Log as you go',
         'Enter income at the top of the month tab and expenses below it. '
         'Pick a category from the drop-down. Totals calculate instantly.'),
        ('4', 'Watch the Dashboard',
         'The Dashboard tab pulls all 12 months together with live charts, '
         'KPI cards and an on-track / over-budget status per month.'),
        ('5', 'Grow your money',
         'Use Savings Goals to track targets, Etsy Fees to price products '
         'profitably, and Ad Tracker to see which campaigns actually pay.'),
    ]
    r = 7
    for no, head, txt in steps:
        ws.set_row(r - 1, 40)
        ws.write('B%d' % r, no, F['step_no'])
        ws.write('C%d' % r, head, F['body_b'])
        ws.merge_range('D%d:H%d' % (r, r), txt, F['body'])
        r += 1

    r += 1
    ws.set_row(r - 1, 24)
    ws.merge_range('B%d:H%d' % (r, r), '  WHAT IS INSIDE  ·  8 tab types, '
                   '19 sheets', F['h2'])
    r += 1
    tabs = [
        ('Dashboard', 'Your 12-month command centre: 8 KPI cards, a full-year '
                      'table and 4 auto-updating charts.'),
        ('Jan — Dec', '12 identical month tabs. 15 income rows, 45 expense '
                      'rows, live summary and budget-vs-actual by category.'),
        ('Annual Summary', 'Every category × every month, plus totals, '
                           'monthly averages and a % of spending column.'),
        ('Savings Goals', 'Up to 12 goals with progress bars, months-to-goal '
                          'and an auto status badge.'),
        ('Etsy Fees', 'Real Etsy maths: listing, transaction, payment '
                      'processing and Offsite Ads — plus break-even price.'),
        ('Ad Tracker', 'Campaign spend, CTR, CPC, conversion rate, ROAS and '
                       'profit for every campaign.'),
        ('Setup', 'Your category lists. Rename here and every drop-down in '
                  'the workbook follows.'),
    ]
    for name, desc in tabs:
        ws.set_row(r - 1, 30)
        ws.merge_range('B%d:C%d' % (r, r), name, F['body_b'])
        ws.merge_range('D%d:H%d' % (r, r), desc, F['body'])
        r += 1

    r += 1
    ws.set_row(r - 1, 24)
    ws.merge_range('B%d:H%d' % (r, r), '  COLOUR LEGEND', F['h2'])
    r += 1
    legend = [
        ('legend_lav',  'Type here — your input cells'),
        ('legend_calc', 'Calculated for you — safe to leave alone'),
        ('legend_tot',  'Totals — always formulas, never type over these'),
    ]
    for key, txt in legend:
        ws.set_row(r - 1, 20)
        ws.merge_range('B%d:C%d' % (r, r), '', F[key])
        ws.merge_range('D%d:H%d' % (r, r), txt, F['bullet'])
        r += 1

    r += 1
    ws.set_row(r - 1, 24)
    ws.merge_range('B%d:H%d' % (r, r), '  TIPS & FAQ', F['h2'])
    r += 1
    faq = [
        ('Can I use this in Google Sheets?',
         'Yes. Upload the file to Google Drive, right-click → Open with → '
         'Google Sheets. Every formula, drop-down and chart carries over.'),
        ('How do I change the currency?',
         'Select the money columns, then Format → Cells → Currency (Excel) or '
         'Format → Number → Custom currency (Sheets). Formulas are unaffected.'),
        ('Can I add more rows?',
         'Yes. Right-click a row INSIDE the table (not the last row) and '
         'choose Insert. Totals expand automatically.'),
        ('Nothing shows on the Dashboard?',
         'The Dashboard reads the month tabs. Enter at least one figure on a '
         'month tab and it appears immediately.'),
        ('Can I reuse this next year?',
         'Yes — save a copy, clear the entries and change the year on this '
         'page. Your categories and budgets stay put.'),
        ('Do I need Excel skills?',
         'No. If you can type a number, you can use this planner. There is '
         'nothing to build and no formula to write.'),
    ]
    for q, a in faq:
        ws.set_row(r - 1, 32)
        ws.merge_range('B%d:C%d' % (r, r), q, F['body_b'])
        ws.merge_range('D%d:H%d' % (r, r), a, F['body'])
        r += 1

    r += 1
    ws.set_row(r - 1, 34)
    ws.merge_range('B%d:H%d' % (r, r),
                   'Personal-use licence. This template may not be resold, '
                   'redistributed or shared. © ebrutech studios',
                   F['note'])
    r += 2
    ws.merge_range('B%d:H%d' % (r, r),
                   'Made with care by ebrutech studios  ·  thank you for your '
                   'purchase  ·  leave a review to help a small shop grow',
                   F['foot'])
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  2. SETUP  (category lists → named ranges → every drop-down)
# ─────────────────────────────────────────────────────────────────────────────
def sheet_setup(wb, F, year):
    ws = wb.add_worksheet('Setup')
    ws.set_tab_color(P['muted'])
    page(ws, 'B', 'H', 40, landscape=False)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 30)
    ws.set_column('C:C', 14)
    ws.set_column('D:D', 4)
    ws.set_column('E:E', 30)
    ws.set_column('F:F', 4)
    ws.set_column('G:H', 18)

    ws.set_row(0, 10)
    ws.set_row(1, 40)
    ws.set_row(2, 20)
    banner(ws, F, 'B2:H2', 'B3:H3', '  Setup  ·  your categories',
           '  Rename anything below. Every drop-down and every formula in the '
           'workbook follows automatically.')

    ws.set_row(4, 22)
    ws.merge_range('B5:C5', '  EXPENSE CATEGORIES  (18)', F['h2'])
    ws.write('B6', 'Category name', F['th_l'])
    ws.write('C6', 'Default budget', F['th'])
    for i, (name, budget) in enumerate(EXPENSE_CATS):
        ws.write('B%d' % (7 + i), name, F['in_text'])
        ws.write('C%d' % (7 + i), budget, F['in_money'])
    ws.write('B%d' % (7 + len(EXPENSE_CATS)), 'TOTAL PLANNED', F['tot_lbl'])
    ws.write_formula('C%d' % (7 + len(EXPENSE_CATS)),
                     '=SUM(C7:C%d)' % (6 + len(EXPENSE_CATS)), F['tot_money'])

    ws.write('E5', '  INCOME CATEGORIES  (8)', F['h2'])
    ws.write('E6', 'Category name', F['th_l'])
    for i, name in enumerate(INCOME_CATS):
        ws.write('E%d' % (7 + i), name, F['in_text'])

    ws.merge_range('G5:H5', '  LISTS USED BY DROP-DOWNS', F['h2'])
    ws.write('G6', 'Yes / No', F['th_l'])
    ws.write('H6', 'Goal status', F['th_l'])
    for i, v in enumerate(['Yes', 'No']):
        ws.write('G%d' % (7 + i), v, F['c_text'])
    for i, v in enumerate(['Not started', 'In progress', 'Almost there',
                           'Achieved', 'On hold']):
        ws.write('H%d' % (7 + i), v, F['c_text'])

    ws.write('E17', '  AD PLATFORMS', F['h2'])
    ws.write('E18', 'Platform', F['th_l'])
    for i, v in enumerate(['Etsy Ads', 'Etsy Offsite Ads', 'Pinterest',
                           'Instagram', 'Facebook', 'TikTok', 'Google',
                           'Email', 'Influencer', 'Other']):
        ws.write('E%d' % (19 + i), v, F['c_text'])

    ws.merge_range('G14:H19',
                   'Keep the same number of rows. If you rename a category '
                   'here, rename it in the month tabs too (or simply retype '
                   'the drop-down choice) so past entries stay matched.',
                   F['note'])

    last_exp = 6 + len(EXPENSE_CATS)
    wb.define_name('ExpenseCats', "='Setup'!$B$7:$B$%d" % last_exp)
    wb.define_name('IncomeCats',  "='Setup'!$E$7:$E$%d" % (6 + len(INCOME_CATS)))
    wb.define_name('YesNo',       "='Setup'!$G$7:$G$8")
    wb.define_name('GoalStatus',  "='Setup'!$H$7:$H$11")
    wb.define_name('AdPlatforms', "='Setup'!$E$19:$E$28")
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  3. MONTH TABS  (Jan … Dec)
# ─────────────────────────────────────────────────────────────────────────────
def sheet_month(wb, F, tab, mi, year, sample=None):
    ws = wb.add_worksheet(tab)
    ws.set_tab_color(CHART_COLORS[mi % len(CHART_COLORS)])
    page(ws, 'B', 'K', R_EXP_TOT + 1, title_rows=(0, 5))
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 11)
    ws.set_column('C:C', 30)
    ws.set_column('D:D', 21)
    ws.set_column('E:E', 14)
    ws.set_column('F:F', 3)
    ws.set_column('G:G', 22)
    ws.set_column('H:J', 13)
    ws.set_column('K:K', 10)
    ws.set_column('L:L', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 42)
    ws.set_row(2, 20)
    banner(ws, F, 'B2:K2', 'B3:K3',
           '  %s  ·  %d' % (MONTHS[mi].upper(), year),
           '  Log income and expenses on the left. Your summary and budget '
           'tracker update on the right, live.')
    ws.set_row(3, 8)

    # ── INCOME ─────────────────────────────────────────────────────────
    ws.set_row(R_INC_HDR - 2, 22)
    ws.merge_range('B%d:E%d' % (R_INC_HDR - 1, R_INC_HDR - 1),
                   '  INCOME', F['h2'])
    ws.set_row(R_INC_HDR - 1, 20)
    for col, head in zip('BCDE', ['Date', 'Source / description',
                                  'Category', 'Amount']):
        ws.write('%s%d' % (col, R_INC_HDR), head,
                 F['th_l'] if col in 'CD' else F['th'])
    for r in range(R_INC_TOP, R_INC_END + 1):
        ws.set_row(r - 1, 17)
        ws.write_blank('B%d' % r, None, F['in_date'])
        ws.write_blank('C%d' % r, None, F['in_text'])
        ws.write_blank('D%d' % r, None, F['in_cat'])
        ws.write_blank('E%d' % r, None, F['in_money'])
    ws.data_validation('D%d:D%d' % (R_INC_TOP, R_INC_END),
                       {'validate': 'list', 'source': '=IncomeCats',
                        'input_title': 'Income category',
                        'input_message': 'Pick one from the list'})
    ws.set_row(R_INC_TOT - 1, 20)
    ws.merge_range('B%d:D%d' % (R_INC_TOT, R_INC_TOT), 'TOTAL INCOME',
                   F['tot_lbl'])
    ws.write_formula('E%d' % R_INC_TOT,
                     '=SUM(E%d:E%d)' % (R_INC_TOP, R_INC_END), F['tot_money'])

    # ── EXPENSES ───────────────────────────────────────────────────────
    ws.set_row(R_EXP_SEC - 2, 8)
    ws.set_row(R_EXP_SEC - 1, 22)
    ws.merge_range('B%d:E%d' % (R_EXP_SEC, R_EXP_SEC), '  EXPENSES', F['h2'])
    ws.set_row(R_EXP_HDR - 1, 20)
    for col, head in zip('BCDE', ['Date', 'Description', 'Category',
                                  'Amount']):
        ws.write('%s%d' % (col, R_EXP_HDR), head,
                 F['th_l'] if col in 'CD' else F['th'])
    for r in range(R_EXP_TOP, R_EXP_END + 1):
        ws.set_row(r - 1, 17)
        ws.write_blank('B%d' % r, None, F['in_date'])
        ws.write_blank('C%d' % r, None, F['in_text'])
        ws.write_blank('D%d' % r, None, F['in_cat'])
        ws.write_blank('E%d' % r, None, F['in_money'])
    ws.data_validation('D%d:D%d' % (R_EXP_TOP, R_EXP_END),
                       {'validate': 'list', 'source': '=ExpenseCats',
                        'input_title': 'Expense category',
                        'input_message': 'Pick one from the list'})
    ws.set_row(R_EXP_TOT - 1, 20)
    ws.merge_range('B%d:D%d' % (R_EXP_TOT, R_EXP_TOT), 'TOTAL EXPENSES',
                   F['tot_lbl'])
    ws.write_formula('E%d' % R_EXP_TOT,
                     '=SUM(E%d:E%d)' % (R_EXP_TOP, R_EXP_END), F['tot_money'])

    # ── SUMMARY PANEL ──────────────────────────────────────────────────
    ws.merge_range('G%d:K%d' % (R_SUM_HDR, R_SUM_HDR), '  MONTH SUMMARY',
                   F['h2'])
    rows = [
        (R_INCOME,  'Total income',        '=E%d' % R_INC_TOT,   'sp_val_g'),
        (R_EXPENSE, 'Total expenses',      '=E%d' % R_EXP_TOT,   'sp_val_r'),
        (R_NET,     'Net savings',         '=I%d-I%d' % (R_INCOME, R_EXPENSE),
         'sp_val'),
        (R_RATE,    'Savings rate',
         '=IFERROR(I%d/I%d,0)' % (R_NET, R_INCOME), 'sp_val_p'),
        (R_BUDGET,  'Planned budget',      '=H%d' % R_CAT_TOT,   'sp_val'),
        (R_LEFT,    'Budget remaining',
         '=I%d-I%d' % (R_BUDGET, R_EXPENSE), 'sp_val'),
    ]
    for r, lbl, formula, style in rows:
        ws.set_row(r - 1, 21)
        ws.merge_range('G%d:H%d' % (r, r), lbl, F['sp_lbl'])
        ws.merge_range('I%d:K%d' % (r, r), '', F[style])
        ws.write_formula('I%d' % r, formula, F[style], 0)
    ws.conditional_format('I%d:I%d' % (R_NET, R_NET),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['sp_val_r']})
    ws.conditional_format('I%d:I%d' % (R_LEFT, R_LEFT),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['sp_val_r']})

    # ── BUDGET vs ACTUAL ───────────────────────────────────────────────
    ws.set_row(R_CAT_SEC - 2, 8)
    ws.set_row(R_CAT_SEC - 1, 22)
    ws.merge_range('G%d:K%d' % (R_CAT_SEC, R_CAT_SEC),
                   '  BUDGET vs ACTUAL  ·  by category', F['h2'])
    ws.set_row(R_CAT_HDR - 1, 26)
    for col, head in zip('GHIJK', ['Category', 'Budget', 'Actual',
                                   'Left', '% used']):
        ws.write('%s%d' % (col, R_CAT_HDR), head,
                 F['th_l'] if col == 'G' else F['th'])
    for i, (name, budget) in enumerate(EXPENSE_CATS):
        r = R_CAT_TOP + i
        ws.set_row(r - 1, 17)
        ws.write_formula('G%d' % r, "='Setup'!$B$%d" % (7 + i), F['cat_name'],
                         name)
        ws.write('H%d' % r, budget, F['in_money'])
        ws.write_formula(
            'I%d' % r,
            '=SUMIF($D$%d:$D$%d,$G%d,$E$%d:$E$%d)'
            % (R_EXP_TOP, R_EXP_END, r, R_EXP_TOP, R_EXP_END),
            F['calc_money'], 0)
        ws.write_formula('J%d' % r, '=H%d-I%d' % (r, r), F['calc_money'], 0)
        ws.write_formula('K%d' % r, '=IFERROR(I%d/H%d,0)' % (r, r),
                         F['calc_pct'], 0)
    ws.set_row(R_CAT_TOT - 1, 20)
    ws.write('G%d' % R_CAT_TOT, 'TOTAL', F['tot_lbl'])
    for col in 'HIJ':
        ws.write_formula('%s%d' % (col, R_CAT_TOT),
                         '=SUM(%s%d:%s%d)' % (col, R_CAT_TOP, col, R_CAT_END),
                         F['tot_money'], 0)
    ws.write_formula('K%d' % R_CAT_TOT,
                     '=IFERROR(I%d/H%d,0)' % (R_CAT_TOT, R_CAT_TOT),
                     F['tot_pct'], 0)

    ws.conditional_format('K%d:K%d' % (R_CAT_TOP, R_CAT_END),
                          {'type': 'data_bar', 'bar_color': P['lav'],
                           'bar_solid': True, 'min_type': 'num',
                           'min_value': 0, 'max_type': 'num', 'max_value': 1})
    ws.conditional_format('K%d:K%d' % (R_CAT_TOP, R_CAT_END),
                          {'type': 'cell', 'criteria': '>', 'value': 1,
                           'format': F['cf_bad']})
    ws.conditional_format('J%d:J%d' % (R_CAT_TOP, R_CAT_END),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})

    ws.freeze_panes(R_INC_HDR, 0)

    # ── optional demo data ─────────────────────────────────────────────
    if sample:
        for i, (d, desc, cat, amt) in enumerate(sample['income']):
            r = R_INC_TOP + i
            if r > R_INC_END:
                break
            ws.write_datetime('B%d' % r, d, F['in_date'])
            ws.write('C%d' % r, desc, F['in_text'])
            ws.write('D%d' % r, cat, F['in_cat'])
            ws.write_number('E%d' % r, amt, F['in_money'])
        for i, (d, desc, cat, amt) in enumerate(sample['expense']):
            r = R_EXP_TOP + i
            if r > R_EXP_END:
                break
            ws.write_datetime('B%d' % r, d, F['in_date'])
            ws.write('C%d' % r, desc, F['in_text'])
            ws.write('D%d' % r, cat, F['in_cat'])
            ws.write_number('E%d' % r, amt, F['in_money'])
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  4. DASHBOARD
# ─────────────────────────────────────────────────────────────────────────────
D_TOP, D_END = 15, 26
D_TOT = 27


def sheet_dashboard(wb, F, year):
    ws = wb.add_worksheet('Dashboard')
    ws.set_tab_color(P['deep'])
    page(ws, 'B', 'I', 78)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 15)
    ws.set_column('C:E', 15)
    ws.set_column('F:F', 13)
    ws.set_column('G:H', 15)
    ws.set_column('I:I', 19)
    ws.set_column('J:J', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 48)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:I2', 'B3:I3',
           '  DASHBOARD  ·  %d' % year,
           '  Everything below updates itself. Enter your figures on the '
           'month tabs and watch this page come alive.')
    ws.set_row(3, 8)

    # ── KPI band 1 ─────────────────────────────────────────────────────
    ws.set_row(4, 17)
    ws.set_row(5, 34)
    ws.set_row(6, 15)
    cards = [
        ('B', 'C', 'ANNUAL INCOME',   '=C%d' % D_TOT, 'kpi_val',
         'everything you earned'),
        ('D', 'E', 'ANNUAL EXPENSES', '=D%d' % D_TOT, 'kpi_val',
         'everything you spent'),
        ('F', 'G', 'NET SAVINGS',     '=E%d' % D_TOT, 'kpi_val',
         'income minus expenses'),
        ('H', 'I', 'SAVINGS RATE',    '=F%d' % D_TOT, 'kpi_val_pct',
         'aim for 20% or more'),
    ]
    for c1, c2, lbl, formula, style, foot in cards:
        ws.merge_range('%s5:%s5' % (c1, c2), lbl, F['kpi_lbl'])
        ws.merge_range('%s6:%s6' % (c1, c2), '', F[style])
        ws.write_formula('%s6' % c1, formula, F[style], 0)
        ws.merge_range('%s7:%s7' % (c1, c2), foot, F['kpi_foot'])

    # ── KPI band 2 ─────────────────────────────────────────────────────
    ws.set_row(7, 8)
    ws.set_row(8, 17)
    ws.set_row(9, 26)
    cards2 = [
        ('B', 'C', 'AVG MONTHLY INCOME',
         '=IFERROR(AVERAGEIF(C%d:C%d,">0"),0)' % (D_TOP, D_END), 'kpi2_val'),
        ('D', 'E', 'AVG MONTHLY SPEND',
         '=IFERROR(AVERAGEIF(D%d:D%d,">0"),0)' % (D_TOP, D_END), 'kpi2_val'),
        ('F', 'G', 'BEST SAVING MONTH',
         '=IFERROR(IF(MAX(E%d:E%d)=0,"—",INDEX(B%d:B%d,MATCH(MAX(E%d:E%d),'
         'E%d:E%d,0))),"—")' % (D_TOP, D_END, D_TOP, D_END, D_TOP, D_END,
                                D_TOP, D_END), 'kpi2_val_txt'),
        ('H', 'I', 'TOP SPENDING CATEGORY',
         '=IFERROR(IF(MAX(\'Annual Summary\'!$O$19:$O$36)=0,"—",'
         'INDEX(\'Annual Summary\'!$B$19:$B$36,MATCH(MAX(\'Annual Summary\'!'
         '$O$19:$O$36),\'Annual Summary\'!$O$19:$O$36,0))),"—")',
         'kpi2_val_txt'),
    ]
    for c1, c2, lbl, formula, style in cards2:
        ws.merge_range('%s9:%s9' % (c1, c2), lbl, F['kpi2_lbl'])
        ws.merge_range('%s10:%s10' % (c1, c2), '', F[style])
        ws.write_formula('%s10' % c1, formula, F[style], 0)

    # ── 12-month table ─────────────────────────────────────────────────
    ws.set_row(11, 8)
    ws.set_row(12, 24)
    ws.merge_range('B13:I13', '  12-MONTH OVERVIEW  ·  pulled live from '
                   'every month tab', F['h2'])
    ws.set_row(13, 26)
    heads = ['Month', 'Income', 'Expenses', 'Net savings', 'Savings rate',
             'Budget', 'Budget left', 'Status']
    for col, head in zip('BCDEFGHI', heads):
        ws.write('%s14' % col, head, F['th_l'] if col == 'B' else F['th'])

    for i, tab in enumerate(TABS):
        r = D_TOP + i
        ws.set_row(r - 1, 19)
        ws.write('B%d' % r, MONTHS[i], F['c_text'])
        ws.write_formula('C%d' % r, "='%s'!$I$%d" % (tab, R_INCOME),
                         F['c_money'], 0)
        ws.write_formula('D%d' % r, "='%s'!$I$%d" % (tab, R_EXPENSE),
                         F['c_money'], 0)
        ws.write_formula('E%d' % r, '=C%d-D%d' % (r, r), F['calc_money'], 0)
        ws.write_formula('F%d' % r, '=IFERROR(E%d/C%d,0)' % (r, r),
                         F['calc_pct'], 0)
        ws.write_formula('G%d' % r, "='%s'!$I$%d" % (tab, R_BUDGET),
                         F['c_money'], 0)
        ws.write_formula('H%d' % r, '=G%d-D%d' % (r, r), F['calc_money'], 0)
        ws.write_formula(
            'I%d' % r,
            '=IF(C%d+D%d=0,"— no data yet",IF(D%d>G%d,"Over budget",'
            'IF(F%d>=0.2,"Great month","On track")))'
            % (r, r, r, r, r), F['status'], '')

    ws.set_row(D_TOT - 1, 22)
    ws.write('B%d' % D_TOT, 'YEAR TOTAL', F['tot_lbl'])
    for col in 'CDEGH':
        ws.write_formula('%s%d' % (col, D_TOT),
                         '=SUM(%s%d:%s%d)' % (col, D_TOP, col, D_END),
                         F['tot_money'], 0)
    ws.write_formula('F%d' % D_TOT,
                     '=IFERROR(E%d/C%d,0)' % (D_TOT, D_TOT), F['tot_pct'], 0)
    ws.write_blank('I%d' % D_TOT, None, F['tot_blank'])

    ws.conditional_format('E%d:E%d' % (D_TOP, D_END),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})
    ws.conditional_format('E%d:E%d' % (D_TOP, D_END),
                          {'type': 'cell', 'criteria': '>', 'value': 0,
                           'format': F['cf_good']})
    ws.conditional_format('H%d:H%d' % (D_TOP, D_END),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})
    ws.conditional_format('F%d:F%d' % (D_TOP, D_END),
                          {'type': '3_color_scale',
                           'min_color': '#F8D7D7', 'mid_color': '#FFF3CD',
                           'max_color': '#CDEEDF'})
    ws.conditional_format('I%d:I%d' % (D_TOP, D_END),
                          {'type': 'text', 'criteria': 'containing',
                           'value': 'Over', 'format': F['cf_bad']})
    ws.conditional_format('I%d:I%d' % (D_TOP, D_END),
                          {'type': 'text', 'criteria': 'containing',
                           'value': 'Great', 'format': F['cf_good']})
    ws.freeze_panes(14, 0)

    # ── charts ─────────────────────────────────────────────────────────
    def style_chart(ch, title):
        ch.set_title({'name': title,
                      'name_font': {'name': TITLE_FONT, 'size': 12,
                                    'bold': True, 'color': P['deep']}})
        ch.set_legend({'position': 'bottom',
                       'font': {'name': BODY_FONT, 'size': 9,
                                'color': P['text']}})
        ch.set_chartarea({'border': {'color': P['line']},
                          'fill': {'color': P['white']}})
        ch.set_plotarea({'fill': {'color': P['white']}})
        ch.set_size({'width': 470, 'height': 290})

    axis_font = {'name': BODY_FONT, 'size': 9, 'color': P['text']}
    cats = ['Dashboard', D_TOP - 1, 1, D_END - 1, 1]

    c1 = wb.add_chart({'type': 'column'})
    c1.add_series({'name': 'Income', 'categories': cats,
                   'values': ['Dashboard', D_TOP - 1, 2, D_END - 1, 2],
                   'fill': {'color': P['plum']},
                   'border': {'none': True},
                   'gap': 40, 'overlap': -12})
    c1.add_series({'name': 'Expenses', 'categories': cats,
                   'values': ['Dashboard', D_TOP - 1, 3, D_END - 1, 3],
                   'fill': {'color': P['lav']},
                   'border': {'none': True}})
    c1.set_x_axis({'num_font': axis_font, 'line': {'color': P['line_d']}})
    c1.set_y_axis({'num_font': axis_font, 'num_format': '$#,##0',
                   'major_gridlines': {'visible': True,
                                       'line': {'color': P['lav_l']}}})
    style_chart(c1, 'Income vs Expenses')
    ws.insert_chart('B30', c1)

    c2 = wb.add_chart({'type': 'line'})
    c2.add_series({'name': 'Net savings', 'categories': cats,
                   'values': ['Dashboard', D_TOP - 1, 4, D_END - 1, 4],
                   'line': {'color': P['plum'], 'width': 2.5},
                   'marker': {'type': 'circle', 'size': 6,
                              'fill': {'color': P['white']},
                              'border': {'color': P['plum']}},
                   'smooth': True})
    c2.set_x_axis({'num_font': axis_font, 'line': {'color': P['line_d']}})
    c2.set_y_axis({'num_font': axis_font, 'num_format': '$#,##0',
                   'major_gridlines': {'visible': True,
                                       'line': {'color': P['lav_l']}}})
    style_chart(c2, 'Net savings trend')
    ws.insert_chart('F30', c2)

    c3 = wb.add_chart({'type': 'doughnut'})
    c3.add_series({'name': 'Spending by category',
                   'categories': ['Annual Summary', 18, 1, 35, 1],
                   'values': ['Annual Summary', 18, 14, 35, 14],
                   'points': [{'fill': {'color': col}}
                              for col in CHART_COLORS[:18]]})
    c3.set_hole_size(52)
    style_chart(c3, 'Where your money goes')
    c3.set_size({'width': 470, 'height': 380})
    c3.set_legend({'position': 'bottom',
                   'font': {'name': BODY_FONT, 'size': 7.5,
                            'color': P['text']}})
    ws.insert_chart('B47', c3)

    c4 = wb.add_chart({'type': 'column'})
    c4.add_series({'name': 'Budget', 'categories': cats,
                   'values': ['Dashboard', D_TOP - 1, 6, D_END - 1, 6],
                   'fill': {'color': P['lilac']}, 'border': {'none': True},
                   'gap': 40, 'overlap': -12})
    c4.add_series({'name': 'Actual', 'categories': cats,
                   'values': ['Dashboard', D_TOP - 1, 3, D_END - 1, 3],
                   'fill': {'color': P['deep']}, 'border': {'none': True}})
    c4.set_x_axis({'num_font': axis_font, 'line': {'color': P['line_d']}})
    c4.set_y_axis({'num_font': axis_font, 'num_format': '$#,##0',
                   'major_gridlines': {'visible': True,
                                       'line': {'color': P['lav_l']}}})
    style_chart(c4, 'Budget vs actual spending')
    c4.set_size({'width': 470, 'height': 380})
    ws.insert_chart('F47', c4)
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  5. ANNUAL SUMMARY
# ─────────────────────────────────────────────────────────────────────────────
A_INC_TOP, A_INC_END, A_INC_TOT = 7, 14, 15
A_EXP_TOP, A_EXP_END, A_EXP_TOT = 19, 36, 37
A_NET, A_RATE, A_CUM = 39, 40, 41
MCOLS = ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N']


def sheet_annual(wb, F, year):
    ws = wb.add_worksheet('Annual Summary')
    ws.set_tab_color(P['plum'])
    page(ws, 'B', 'Q', 66, title_rows=(0, 2))
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 26)
    ws.set_column('C:N', 11)
    ws.set_column('O:O', 14)
    ws.set_column('P:P', 13)
    ws.set_column('Q:Q', 11)
    ws.set_column('R:R', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 46)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:Q2', 'B3:Q3',
           '  ANNUAL SUMMARY  ·  %d' % year,
           '  Every category against every month. 100%% automatic — there is '
           'nothing to type on this page.')
    ws.set_row(3, 8)

    def header_row(row, first):
        ws.set_row(row - 1, 24)
        ws.write('B%d' % row, first, F['th_l'])
        for i, col in enumerate(MCOLS):
            ws.write('%s%d' % (col, row), TABS[i], F['th'])
        ws.write('O%d' % row, 'Total', F['th'])
        ws.write('P%d' % row, 'Monthly avg', F['th'])
        ws.write('Q%d' % row, '% of total', F['th'])

    # income block
    ws.set_row(4, 22)
    ws.merge_range('B5:Q5', '  INCOME BY CATEGORY', F['h2'])
    header_row(6, 'Income category')
    for i, name in enumerate(INCOME_CATS):
        r = A_INC_TOP + i
        ws.set_row(r - 1, 18)
        ws.write_formula('B%d' % r, "='Setup'!$E$%d" % (7 + i),
                         F['cat_name'], name)
        for j, col in enumerate(MCOLS):
            ws.write_formula(
                '%s%d' % (col, r),
                "=SUMIF('%s'!$D$%d:$D$%d,$B%d,'%s'!$E$%d:$E$%d)"
                % (TABS[j], R_INC_TOP, R_INC_END, r, TABS[j],
                   R_INC_TOP, R_INC_END), F['calc_money'], 0)
        ws.write_formula('O%d' % r, '=SUM(C%d:N%d)' % (r, r), F['c_money'], 0)
        ws.write_formula('P%d' % r, '=O%d/12' % r, F['c_money'], 0)
        ws.write_formula('Q%d' % r, '=IFERROR(O%d/$O$%d,0)' % (r, A_INC_TOT),
                         F['c_pct'], 0)
    ws.set_row(A_INC_TOT - 1, 21)
    ws.write('B%d' % A_INC_TOT, 'TOTAL INCOME', F['tot_lbl'])
    for col in MCOLS + ['O', 'P']:
        ws.write_formula('%s%d' % (col, A_INC_TOT),
                         '=SUM(%s%d:%s%d)' % (col, A_INC_TOP, col, A_INC_END),
                         F['tot_money'], 0)
    ws.write_blank('Q%d' % A_INC_TOT, None, F['tot_blank'])

    # expense block
    ws.set_row(16, 22)
    ws.merge_range('B17:Q17', '  EXPENSES BY CATEGORY', F['h2'])
    header_row(18, 'Expense category')
    for i, (name, _b) in enumerate(EXPENSE_CATS):
        r = A_EXP_TOP + i
        ws.set_row(r - 1, 18)
        ws.write_formula('B%d' % r, "='Setup'!$B$%d" % (7 + i),
                         F['cat_name'], name)
        for j, col in enumerate(MCOLS):
            ws.write_formula(
                '%s%d' % (col, r),
                "=SUMIF('%s'!$D$%d:$D$%d,$B%d,'%s'!$E$%d:$E$%d)"
                % (TABS[j], R_EXP_TOP, R_EXP_END, r, TABS[j],
                   R_EXP_TOP, R_EXP_END), F['calc_money'], 0)
        ws.write_formula('O%d' % r, '=SUM(C%d:N%d)' % (r, r), F['c_money'], 0)
        ws.write_formula('P%d' % r, '=O%d/12' % r, F['c_money'], 0)
        ws.write_formula('Q%d' % r, '=IFERROR(O%d/$O$%d,0)' % (r, A_EXP_TOT),
                         F['c_pct'], 0)
    ws.set_row(A_EXP_TOT - 1, 21)
    ws.write('B%d' % A_EXP_TOT, 'TOTAL EXPENSES', F['tot_lbl'])
    for col in MCOLS + ['O', 'P']:
        ws.write_formula('%s%d' % (col, A_EXP_TOT),
                         '=SUM(%s%d:%s%d)' % (col, A_EXP_TOP, col, A_EXP_END),
                         F['tot_money'], 0)
    ws.write_blank('Q%d' % A_EXP_TOT, None, F['tot_blank'])

    ws.conditional_format('Q%d:Q%d' % (A_EXP_TOP, A_EXP_END),
                          {'type': 'data_bar', 'bar_color': P['lilac'],
                           'bar_solid': True})
    ws.conditional_format('O%d:O%d' % (A_EXP_TOP, A_EXP_END),
                          {'type': 'data_bar', 'bar_color': P['lav'],
                           'bar_solid': True})

    # bottom lines
    for r, label, style in ((A_NET, 'NET SAVINGS', 'sp_val'),
                            (A_RATE, 'SAVINGS RATE', 'sp_val_p'),
                            (A_CUM, 'CUMULATIVE SAVINGS', 'sp_val')):
        ws.set_row(r - 1, 21)
        ws.write('B%d' % r, label, F['setup_hdr'])
    for j, col in enumerate(MCOLS):
        ws.write_formula('%s%d' % (col, A_NET),
                         '=%s%d-%s%d' % (col, A_INC_TOT, col, A_EXP_TOT),
                         F['calc_money'], 0)
        ws.write_formula('%s%d' % (col, A_RATE),
                         '=IFERROR(%s%d/%s%d,0)' % (col, A_NET, col,
                                                    A_INC_TOT),
                         F['calc_pct'], 0)
        if j == 0:
            ws.write_formula('C%d' % A_CUM, '=C%d' % A_NET, F['calc_money'], 0)
        else:
            prev = MCOLS[j - 1]
            ws.write_formula('%s%d' % (col, A_CUM),
                             '=%s%d+%s%d' % (prev, A_CUM, col, A_NET),
                             F['calc_money'], 0)
    ws.write_formula('O%d' % A_NET, '=O%d-O%d' % (A_INC_TOT, A_EXP_TOT),
                     F['tot_money'], 0)
    ws.write_formula('P%d' % A_NET, '=O%d/12' % A_NET, F['tot_money'], 0)
    ws.write_formula('O%d' % A_RATE,
                     '=IFERROR(O%d/O%d,0)' % (A_NET, A_INC_TOT),
                     F['tot_pct'], 0)
    ws.write_formula('O%d' % A_CUM, '=N%d' % A_CUM, F['tot_money'], 0)
    for c in ('Q%d' % A_NET, 'Q%d' % A_RATE, 'Q%d' % A_CUM,
              'P%d' % A_RATE, 'P%d' % A_CUM):
        ws.write_blank(c, None, F['tot_blank'])

    ws.conditional_format('C%d:N%d' % (A_NET, A_NET),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})
    ws.freeze_panes(6, 2)

    ch = wb.add_chart({'type': 'bar'})
    ch.add_series({'name': 'Spent this year',
                   'categories': ['Annual Summary', A_EXP_TOP - 1, 1,
                                  A_EXP_END - 1, 1],
                   'values': ['Annual Summary', A_EXP_TOP - 1, 14,
                              A_EXP_END - 1, 14],
                   'fill': {'color': P['plum']}, 'border': {'none': True},
                   'gap': 45})
    ch.set_title({'name': 'Annual spending by category',
                  'name_font': {'name': TITLE_FONT, 'size': 12, 'bold': True,
                                'color': P['deep']}})
    ch.set_legend({'none': True})
    ch.set_x_axis({'num_font': {'name': BODY_FONT, 'size': 9},
                   'num_format': '$#,##0',
                   'major_gridlines': {'visible': True,
                                       'line': {'color': P['lav_l']}}})
    ch.set_y_axis({'num_font': {'name': BODY_FONT, 'size': 9},
                   'reverse': True})
    ch.set_chartarea({'border': {'color': P['line']},
                      'fill': {'color': P['white']}})
    ch.set_size({'width': 900, 'height': 430})
    ws.set_h_pagebreaks([42])
    ws.insert_chart('B44', ch)
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  6. SAVINGS GOALS
# ─────────────────────────────────────────────────────────────────────────────
G_TOP, G_END, G_TOT = 11, 22, 23


def sheet_goals(wb, F, year, filled=False):
    ws = wb.add_worksheet('Savings Goals')
    ws.set_tab_color(P['green'])
    page(ws, 'B', 'L', 44)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 26)
    ws.set_column('C:E', 14)
    ws.set_column('F:F', 10)
    ws.set_column('G:G', 20)
    ws.set_column('H:H', 15)
    ws.set_column('I:I', 12)
    ws.set_column('J:J', 13)
    ws.set_column('K:K', 14)
    ws.set_column('L:L', 26)
    ws.set_column('M:M', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 46)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:L2', 'B3:L3',
           '  SAVINGS GOALS  ·  %d' % year,
           '  Name the goal, set the target, log what you have saved. '
           'Progress bars and status update themselves.')
    ws.set_row(3, 8)

    ws.set_row(4, 17)
    ws.set_row(5, 32)
    ws.set_row(6, 15)
    cards = [
        ('B', 'C', 'TOTAL TARGET', '=C%d' % G_TOT, 'kpi_val',
         'all goals combined'),
        ('D', 'E', 'TOTAL SAVED', '=D%d' % G_TOT, 'kpi_val',
         'money already put aside'),
        ('F', 'G', 'STILL TO GO', '=E%d' % G_TOT, 'kpi_val',
         'remaining to save'),
        ('H', 'I', 'OVERALL PROGRESS', '=IFERROR(D%d/C%d,0)' % (G_TOT, G_TOT),
         'kpi_val_pct', 'across every goal'),
    ]
    for c1, c2, lbl, formula, style, foot in cards:
        ws.merge_range('%s5:%s5' % (c1, c2), lbl, F['kpi_lbl'])
        ws.merge_range('%s6:%s6' % (c1, c2), '', F[style])
        ws.write_formula('%s6' % c1, formula, F[style], 0)
        ws.merge_range('%s7:%s7' % (c1, c2), foot, F['kpi_foot'])
    ws.merge_range('J5:L7',
                   'Tip: pay your goals first. Move the monthly amount across '
                   'the day you get paid, then budget with what is left.',
                   F['note'])

    ws.set_row(7, 8)
    ws.set_row(8, 24)
    ws.merge_range('B9:L9', '  YOUR GOALS  ·  up to 12', F['h2'])
    ws.set_row(9, 28)
    heads = ['Goal', 'Target', 'Saved so far', 'Remaining', 'Progress',
             'Progress bar', 'Monthly amount', 'Months to go', 'Target date',
             'Status', 'Notes']
    for col, head in zip('BCDEFGHIJKL', heads):
        ws.write('%s10' % col, head,
                 F['th_l'] if col in 'BGL' else F['th'])

    for r in range(G_TOP, G_END + 1):
        ws.set_row(r - 1, 19)
        ws.write_blank('B%d' % r, None, F['in_text'])
        ws.write_blank('C%d' % r, None, F['in_money'])
        ws.write_blank('D%d' % r, None, F['in_money'])
        ws.write_formula('E%d' % r, '=MAX(0,C%d-D%d)' % (r, r),
                         F['calc_money'], 0)
        ws.write_formula('F%d' % r, '=IFERROR(MIN(1,D%d/C%d),0)' % (r, r),
                         F['calc_pct'], 0)
        ws.write_formula(
            'G%d' % r,
            '=IF(C%d=0,"",REPT("\u2588",ROUND(F%d*12,0))&'
            'REPT("\u2591",12-ROUND(F%d*12,0)))' % (r, r, r), F['bar'], '')
        ws.write_blank('H%d' % r, None, F['in_money'])
        ws.write_formula(
            'I%d' % r,
            '=IF(OR(C%d=0,H%d=0),"—",ROUNDUP(E%d/H%d,0))' % (r, r, r, r),
            F['calc_text_c'], '')
        ws.write_blank('J%d' % r, None, F['in_date'])
        ws.write_formula(
            'K%d' % r,
            '=IF(C%d=0,"—",IF(F%d>=1,"Achieved",IF(F%d>=0.75,'
            '"Almost there",IF(F%d>0,"In progress","Not started"))))'
            % (r, r, r, r), F['status'], '')
        ws.write_blank('L%d' % r, None, F['in_text'])

    ws.set_row(G_TOT - 1, 22)
    ws.write('B%d' % G_TOT, 'ALL GOALS', F['tot_lbl'])
    for col in 'CDE':
        ws.write_formula('%s%d' % (col, G_TOT),
                         '=SUM(%s%d:%s%d)' % (col, G_TOP, col, G_END),
                         F['tot_money'], 0)
    ws.write_formula('F%d' % G_TOT, '=IFERROR(D%d/C%d,0)' % (G_TOT, G_TOT),
                     F['tot_pct'], 0)
    ws.write_formula('H%d' % G_TOT, '=SUM(H%d:H%d)' % (G_TOP, G_END),
                     F['tot_money'], 0)
    for col in 'GIJKL':
        ws.write_blank('%s%d' % (col, G_TOT), None, F['tot_blank'])

    ws.data_validation('K%d:K%d' % (G_TOP, G_END),
                       {'validate': 'list', 'source': '=GoalStatus',
                        'show_error': False})
    ws.conditional_format('F%d:F%d' % (G_TOP, G_END),
                          {'type': 'data_bar', 'bar_color': '#A8DCC4',
                           'bar_solid': True, 'min_type': 'num',
                           'min_value': 0, 'max_type': 'num', 'max_value': 1})
    ws.conditional_format('K%d:K%d' % (G_TOP, G_END),
                          {'type': 'text', 'criteria': 'containing',
                           'value': 'Achieved', 'format': F['cf_good']})
    ws.freeze_panes(10, 0)

    ch = wb.add_chart({'type': 'bar'})
    ch.add_series({'name': 'Saved',
                   'categories': ['Savings Goals', G_TOP - 1, 1, G_END - 1, 1],
                   'values': ['Savings Goals', G_TOP - 1, 3, G_END - 1, 3],
                   'fill': {'color': P['green']}, 'border': {'none': True},
                   'overlap': 100, 'gap': 50})
    ch.add_series({'name': 'Still to go',
                   'categories': ['Savings Goals', G_TOP - 1, 1, G_END - 1, 1],
                   'values': ['Savings Goals', G_TOP - 1, 4, G_END - 1, 4],
                   'fill': {'color': P['lav']}, 'border': {'none': True}})
    ch.set_title({'name': 'Goal progress',
                  'name_font': {'name': TITLE_FONT, 'size': 12, 'bold': True,
                                'color': P['deep']}})
    ch.set_legend({'position': 'bottom',
                   'font': {'name': BODY_FONT, 'size': 9}})
    ch.set_x_axis({'num_font': {'name': BODY_FONT, 'size': 9},
                   'num_format': '$#,##0'})
    ch.set_y_axis({'num_font': {'name': BODY_FONT, 'size': 9},
                   'reverse': True})
    ch.set_chartarea({'border': {'color': P['line']},
                      'fill': {'color': P['white']}})
    ch.set_size({'width': 700, 'height': 330})
    ws.insert_chart('B26', ch)

    if filled:
        demo = [
            ('Emergency fund (6 months)', 9000, 5400, 450,
             datetime.date(year + 1, 6, 30), 'Top priority — untouchable'),
            ('New MacBook for the shop', 1800, 1250, 150,
             datetime.date(year, 11, 15), 'Waiting for a Black Friday deal'),
            ('Etsy stock & packaging', 1200, 1200, 100,
             datetime.date(year, 8, 1), 'Done — reordering in autumn'),
            ('Holiday to Lisbon', 2400, 780, 200,
             datetime.date(year + 1, 4, 1), 'Flights booked in January'),
            ('Tax set-aside (25%)', 3600, 2100, 300,
             datetime.date(year + 1, 1, 31), 'Moved every payday'),
            ('Photography kit', 900, 180, 75,
             datetime.date(year + 1, 3, 1), 'Lightbox + lens'),
        ]
        for i, (name, target, saved, monthly, dt, note) in enumerate(demo):
            r = G_TOP + i
            ws.write('B%d' % r, name, F['in_text'])
            ws.write_number('C%d' % r, target, F['in_money'])
            ws.write_number('D%d' % r, saved, F['in_money'])
            ws.write_number('H%d' % r, monthly, F['in_money'])
            ws.write_datetime('J%d' % r, dt, F['in_date'])
            ws.write('L%d' % r, note, F['in_text'])
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  7. ETSY FEE CALCULATOR
# ─────────────────────────────────────────────────────────────────────────────
E_TOP, E_END, E_TOT = 18, 47, 48


def sheet_etsy(wb, F, year, filled=False):
    ws = wb.add_worksheet('Etsy Fees')
    ws.set_tab_color('#F47843')
    page(ws, 'B', 'N', 52)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 26)
    ws.set_column('C:C', 13)
    ws.set_column('D:D', 8)
    ws.set_column('E:H', 13)
    ws.set_column('I:M', 13)
    ws.set_column('N:N', 15)
    ws.set_column('O:O', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 46)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:N2', 'B3:N3',
           '  ETSY FEE CALCULATOR  ·  what you really keep',
           '  Listing, transaction, payment processing and Offsite Ads — all '
           'of it, plus the price you need to break even.')
    ws.set_row(3, 8)

    # fee settings
    ws.set_row(4, 22)
    ws.merge_range('B5:D5', '  FEE SETTINGS  ·  edit if Etsy changes them',
                   F['h2'])
    fees = [
        ('Listing fee (per item listed)', 0.20, 'in_money'),
        ('Transaction fee', 0.065, 'in_pct'),
        ('Payment processing %', 0.03, 'in_pct'),
        ('Payment processing fixed', 0.25, 'in_money'),
        ('Offsite Ads fee (when it applies)', 0.15, 'in_pct'),
        ('Regulatory operating fee', 0.0032, 'in_pct'),
    ]
    for i, (lbl, val, style) in enumerate(fees):
        r = 6 + i
        ws.set_row(r - 1, 19)
        ws.write('B%d' % r, lbl, F['sp_lbl'])
        ws.merge_range('C%d:D%d' % (r, r), '', F[style])
        ws.write_number('C%d' % r, val, F[style])
    LIST_FEE, TXN, PAY_PCT, PAY_FIX, ADS, REG = ('$C$6', '$C$7', '$C$8',
                                                 '$C$9', '$C$10', '$C$11')

    # quick calculator
    ws.merge_range('F5:N5', '  QUICK CALCULATOR  ·  one product, one answer',
                   F['h2'])
    qc = [('Sale price', 24.00, 'in_money'),
          ('Shipping you charge', 5.00, 'in_money'),
          ('What the item costs you', 6.00, 'in_money'),
          ('What shipping costs you', 4.20, 'in_money')]
    for i, (lbl, val, style) in enumerate(qc):
        r = 6 + i
        ws.merge_range('F%d:G%d' % (r, r), lbl, F['sp_lbl'])
        ws.write_number('H%d' % r, val, F[style])
    ws.merge_range('F10:G10', 'Offsite Ads on this sale?', F['sp_lbl'])
    ws.write('H10', 'No', F['in_cat'])
    ws.data_validation('H10', {'validate': 'list', 'source': '=YesNo'})
    ws.set_row(11, 15)
    ws.set_row(12, 15)
    ws.merge_range('F12:N13',
                   'Etsy charges the Offsite Ads fee only on sales that came '
                   'from their paid ads. Break-even is the sale price where '
                   'your profit is exactly zero — never list below it.',
                   F['note'])

    gross = '($H$6+$H$7)'
    # results: label merged I:J, value merged K:N
    res = [
        ('Gross takings', '=%s' % gross, 'sp_val'),
        ('Total Etsy fees',
         '=%s+%s*%s+(%s*%s+%s)+IF($H$10="Yes",%s*%s,0)+%s*%s'
         % (LIST_FEE, gross, TXN, gross, PAY_PCT, PAY_FIX, gross, ADS,
            gross, REG), 'sp_val_r'),
        ('Your own costs', '=$H$8+$H$9', 'sp_val_r'),
        ('NET PROFIT', '=K6-K7-K8', 'sp_val_g'),
        ('Profit margin', '=IFERROR(K9/K6,0)', 'sp_val_p'),
        ('Break-even sale price',
         '=IFERROR((($C$9+$C$6+$H$8+$H$9)/(1-$C$7-$C$8-$C$11-'
         'IF($H$10="Yes",$C$10,0)))-$H$7,0)', 'sp_val'),
    ]
    for i, (lbl, formula, style) in enumerate(res):
        r = 6 + i
        ws.merge_range('I%d:J%d' % (r, r), lbl, F['sp_lbl'])
        ws.merge_range('K%d:N%d' % (r, r), '', F[style])
        ws.write_formula('K%d' % r, formula, F[style], 0)

    # bulk table
    ws.set_row(14, 8)
    ws.set_row(15, 24)
    ws.merge_range('B16:N16', '  PRODUCT PROFIT TABLE  ·  price every listing '
                   'with confidence', F['h2'])
    ws.set_row(16, 30)
    heads = ['Product / listing', 'Sale price', 'Qty', 'Shipping charged',
             'Item cost', 'Shipping cost', 'Offsite ads?', 'Gross revenue',
             'Etsy fees', 'Your costs', 'Net profit', 'Margin',
             'Break-even price']
    for col, head in zip('BCDEFGHIJKLMN', heads):
        ws.write('%s17' % col, head, F['th_l'] if col == 'B' else F['th'])

    for r in range(E_TOP, E_END + 1):
        ws.set_row(r - 1, 18)
        ws.write_blank('B%d' % r, None, F['in_text'])
        for col in 'CEFG':
            ws.write_blank('%s%d' % (col, r), None, F['in_money'])
        ws.write_blank('D%d' % r, None, F['in_int'])
        ws.write_blank('H%d' % r, None, F['in_cat'])
        ws.write_formula('I%d' % r, '=IF(C%d=0,0,C%d*MAX(1,D%d)+E%d)'
                         % (r, r, r, r), F['calc_money'], 0)
        ws.write_formula(
            'J%d' % r,
            '=IF(I%d=0,0,%s*MAX(1,D%d)+I%d*%s+(I%d*%s+%s)+'
            'IF(H%d="Yes",I%d*%s,0)+I%d*%s)'
            % (r, LIST_FEE, r, r, TXN, r, PAY_PCT, PAY_FIX, r, r, ADS, r, REG),
            F['calc_money'], 0)
        ws.write_formula('K%d' % r, '=F%d*MAX(1,D%d)+G%d' % (r, r, r),
                         F['calc_money'], 0)
        ws.write_formula('L%d' % r, '=I%d-J%d-K%d' % (r, r, r),
                         F['calc_money'], 0)
        ws.write_formula('M%d' % r, '=IFERROR(L%d/I%d,0)' % (r, r),
                         F['calc_pct'], 0)
        ws.write_formula(
            'N%d' % r,
            '=IF(C%d=0,0,IFERROR(((%s+%s*MAX(1,D%d)+F%d*MAX(1,D%d)+G%d)/'
            '(1-%s-%s-%s-IF(H%d="Yes",%s,0))-E%d)/MAX(1,D%d),0))'
            % (r, PAY_FIX, LIST_FEE, r, r, r, r, TXN, PAY_PCT, REG, r, ADS,
               r, r),
            F['calc_money'], 0)
    ws.data_validation('H%d:H%d' % (E_TOP, E_END),
                       {'validate': 'list', 'source': '=YesNo'})
    ws.data_validation('D%d:D%d' % (E_TOP, E_END),
                       {'validate': 'integer', 'criteria': '>=',
                        'value': 0, 'show_error': False})

    ws.set_row(E_TOT - 1, 22)
    ws.write('B%d' % E_TOT, 'TOTALS', F['tot_lbl'])
    for col in 'CDEFGH':
        ws.write_blank('%s%d' % (col, E_TOT), None, F['tot_blank'])
    for col in 'IJKL':
        ws.write_formula('%s%d' % (col, E_TOT),
                         '=SUM(%s%d:%s%d)' % (col, E_TOP, col, E_END),
                         F['tot_money'], 0)
    ws.write_formula('M%d' % E_TOT, '=IFERROR(L%d/I%d,0)' % (E_TOT, E_TOT),
                     F['tot_pct'], 0)
    ws.write_blank('N%d' % E_TOT, None, F['tot_blank'])

    ws.conditional_format('L%d:L%d' % (E_TOP, E_END),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})
    ws.conditional_format('M%d:M%d' % (E_TOP, E_END),
                          {'type': 'cell', 'criteria': '>=', 'value': 0.4,
                           'format': F['cf_good']})
    ws.freeze_panes(17, 0)

    if filled:
        demo = [
            ('Digital planner — printable', 12.00, 1, 0.00, 0.00, 0.00, 'No'),
            ('Lavender candle 200 g', 24.00, 1, 5.95, 6.40, 4.20, 'Yes'),
            ('Ceramic mug — hand painted', 32.00, 1, 7.50, 9.80, 6.10, 'No'),
            ('Sticker pack (set of 12)', 9.50, 2, 3.20, 1.60, 2.40, 'No'),
            ('Linen tote bag', 28.00, 1, 6.00, 11.00, 4.80, 'Yes'),
            ('Wedding invitation suite', 85.00, 1, 9.00, 22.00, 6.50, 'No'),
        ]
        for i, row in enumerate(demo):
            r = E_TOP + i
            ws.write('B%d' % r, row[0], F['in_text'])
            ws.write_number('C%d' % r, row[1], F['in_money'])
            ws.write_number('D%d' % r, row[2], F['in_int'])
            ws.write_number('E%d' % r, row[3], F['in_money'])
            ws.write_number('F%d' % r, row[4], F['in_money'])
            ws.write_number('G%d' % r, row[5], F['in_money'])
            ws.write('H%d' % r, row[6], F['in_cat'])
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  8. AD TRACKER
# ─────────────────────────────────────────────────────────────────────────────
AD_TOP, AD_END, AD_TOT = 11, 40, 41


def sheet_ads(wb, F, year, filled=False):
    ws = wb.add_worksheet('Ad Tracker')
    ws.set_tab_color(P['blue'])
    page(ws, 'B', 'P', 45)
    ws.set_column('A:A', 2.5)
    ws.set_column('B:B', 26)
    ws.set_column('C:C', 16)
    ws.set_column('D:D', 11)
    ws.set_column('E:E', 13)
    ws.set_column('F:F', 14)
    ws.set_column('G:H', 10)
    ws.set_column('I:I', 14)
    ws.set_column('J:J', 9)
    ws.set_column('K:K', 10)
    ws.set_column('L:L', 9)
    ws.set_column('M:M', 11)
    ws.set_column('N:N', 9)
    ws.set_column('O:O', 13)
    ws.set_column('P:P', 16)
    ws.set_column('Q:Q', 2.5)

    ws.set_row(0, 10)
    ws.set_row(1, 46)
    ws.set_row(2, 22)
    banner(ws, F, 'B2:P2', 'B3:P3',
           '  AD SPEND & ROI  ·  %d' % year,
           '  Log what you spend and what it brings back. The verdict column '
           'tells you what to scale and what to cut.')
    ws.set_row(3, 8)

    ws.set_row(4, 17)
    ws.set_row(5, 32)
    ws.set_row(6, 15)
    cards = [
        ('B', 'D', 'TOTAL AD SPEND', '=E%d' % AD_TOT, 'kpi_val',
         'every campaign'),
        ('E', 'G', 'REVENUE FROM ADS', '=I%d' % AD_TOT, 'kpi_val',
         'attributed sales'),
        ('H', 'J', 'OVERALL ROAS', '=IFERROR(I%d/E%d,0)' % (AD_TOT, AD_TOT),
         'kpi_val_num', 'return per $1 spent'),
        ('K', 'M', 'PROFIT FROM ADS', '=O%d' % AD_TOT, 'kpi_val',
         'revenue minus spend'),
        ('N', 'P', 'ORDERS WON', '=H%d' % AD_TOT, 'kpi_val_int',
         'total orders from ads'),
    ]
    for c1, c2, lbl, formula, style, foot in cards:
        ws.merge_range('%s5:%s5' % (c1, c2), lbl, F['kpi_lbl'])
        ws.merge_range('%s6:%s6' % (c1, c2), '', F[style])
        ws.write_formula('%s6' % c1, formula, F[style], 0)
        ws.merge_range('%s7:%s7' % (c1, c2), foot, F['kpi_foot'])

    ws.set_row(7, 8)
    ws.set_row(8, 24)
    ws.merge_range('B9:P9', '  CAMPAIGNS  ·  30 rows', F['h2'])
    ws.set_row(9, 30)
    heads = ['Campaign', 'Platform', 'Month', 'Spend', 'Impressions',
             'Clicks', 'Orders', 'Revenue', 'CTR', 'CPC', 'Conv. rate',
             'Cost / order', 'ROAS', 'Profit', 'Verdict']
    for col, head in zip('BCDEFGHIJKLMNOP', heads):
        ws.write('%s10' % col, head, F['th_l'] if col in 'BC' else F['th'])

    for r in range(AD_TOP, AD_END + 1):
        ws.set_row(r - 1, 18)
        ws.write_blank('B%d' % r, None, F['in_text'])
        ws.write_blank('C%d' % r, None, F['in_cat'])
        ws.write_blank('D%d' % r, None, F['in_cat'])
        ws.write_blank('E%d' % r, None, F['in_money'])
        ws.write_blank('F%d' % r, None, F['in_int'])
        ws.write_blank('G%d' % r, None, F['in_int'])
        ws.write_blank('H%d' % r, None, F['in_int'])
        ws.write_blank('I%d' % r, None, F['in_money'])
        ws.write_formula('J%d' % r, '=IFERROR(G%d/F%d,0)' % (r, r),
                         F['calc_pct'], 0)
        ws.write_formula('K%d' % r, '=IFERROR(E%d/G%d,0)' % (r, r),
                         F['calc_money'], 0)
        ws.write_formula('L%d' % r, '=IFERROR(H%d/G%d,0)' % (r, r),
                         F['calc_pct'], 0)
        ws.write_formula('M%d' % r, '=IFERROR(E%d/H%d,0)' % (r, r),
                         F['calc_money'], 0)
        ws.write_formula('N%d' % r, '=IFERROR(I%d/E%d,0)' % (r, r),
                         F['calc_num'], 0)
        ws.write_formula('O%d' % r, '=I%d-E%d' % (r, r), F['calc_money'], 0)
        ws.write_formula(
            'P%d' % r,
            '=IF(E%d=0,"—",IF(N%d>=3,"Scale it",IF(N%d>=1.5,"Working",'
            'IF(N%d>=1,"Break-even","Cut it"))))' % (r, r, r, r),
            F['status'], '')
    ws.data_validation('C%d:C%d' % (AD_TOP, AD_END),
                       {'validate': 'list', 'source': '=AdPlatforms'})
    ws.data_validation('D%d:D%d' % (AD_TOP, AD_END),
                       {'validate': 'list',
                        'source': TABS, 'show_error': False})

    ws.set_row(AD_TOT - 1, 22)
    ws.write('B%d' % AD_TOT, 'TOTALS', F['tot_lbl'])
    for col in 'CD':
        ws.write_blank('%s%d' % (col, AD_TOT), None, F['tot_blank'])
    ws.write_formula('E%d' % AD_TOT, '=SUM(E%d:E%d)' % (AD_TOP, AD_END),
                     F['tot_money'], 0)
    for col in 'FGH':
        ws.write_formula('%s%d' % (col, AD_TOT),
                         '=SUM(%s%d:%s%d)' % (col, AD_TOP, col, AD_END),
                         F['tot_int'], 0)
    ws.write_formula('I%d' % AD_TOT, '=SUM(I%d:I%d)' % (AD_TOP, AD_END),
                     F['tot_money'], 0)
    ws.write_formula('J%d' % AD_TOT, '=IFERROR(G%d/F%d,0)' % (AD_TOT, AD_TOT),
                     F['tot_pct'], 0)
    ws.write_formula('K%d' % AD_TOT, '=IFERROR(E%d/G%d,0)' % (AD_TOT, AD_TOT),
                     F['tot_money'], 0)
    ws.write_formula('L%d' % AD_TOT, '=IFERROR(H%d/G%d,0)' % (AD_TOT, AD_TOT),
                     F['tot_pct'], 0)
    ws.write_formula('M%d' % AD_TOT, '=IFERROR(E%d/H%d,0)' % (AD_TOT, AD_TOT),
                     F['tot_money'], 0)
    ws.write_formula('N%d' % AD_TOT, '=IFERROR(I%d/E%d,0)' % (AD_TOT, AD_TOT),
                     F['tot_num'], 0)
    ws.write_formula('O%d' % AD_TOT, '=I%d-E%d' % (AD_TOT, AD_TOT),
                     F['tot_money'], 0)
    ws.write_blank('P%d' % AD_TOT, None, F['tot_blank'])

    ws.conditional_format('N%d:N%d' % (AD_TOP, AD_END),
                          {'type': 'cell', 'criteria': '>=', 'value': 2,
                           'format': F['cf_good']})
    ws.conditional_format('N%d:N%d' % (AD_TOP, AD_END),
                          {'type': 'cell', 'criteria': 'between',
                           'minimum': 0.0001, 'maximum': 0.9999,
                           'format': F['cf_bad']})
    ws.conditional_format('O%d:O%d' % (AD_TOP, AD_END),
                          {'type': 'cell', 'criteria': '<', 'value': 0,
                           'format': F['cf_bad']})
    ws.conditional_format('P%d:P%d' % (AD_TOP, AD_END),
                          {'type': 'text', 'criteria': 'containing',
                           'value': 'Cut', 'format': F['cf_bad']})
    ws.conditional_format('P%d:P%d' % (AD_TOP, AD_END),
                          {'type': 'text', 'criteria': 'containing',
                           'value': 'Scale', 'format': F['cf_good']})
    ws.freeze_panes(10, 0)

    if filled:
        demo = [
            ('Etsy Ads — evergreen', 'Etsy Ads', 'Jan', 120, 42000, 980, 34,
             612),
            ('Pinterest idea pins', 'Pinterest', 'Feb', 60, 88000, 1400, 22,
             418),
            ('Valentines push', 'Instagram', 'Feb', 150, 51000, 1120, 41,
             902),
            ('Etsy Ads — bestsellers', 'Etsy Ads', 'Mar', 180, 61000, 1510,
             58, 1305),
            ('Spring sale reels', 'TikTok', 'Apr', 90, 120000, 2600, 19, 361),
            ('Offsite ads (auto)', 'Etsy Offsite Ads', 'May', 210, 0, 0, 47,
             1128),
            ('Email — returning buyers', 'Email', 'Jun', 25, 9000, 780, 36,
             954),
            ('Summer bundle test', 'Facebook', 'Jul', 140, 47000, 690, 12,
             204),
        ]
        for i, row in enumerate(demo):
            r = AD_TOP + i
            ws.write('B%d' % r, row[0], F['in_text'])
            ws.write('C%d' % r, row[1], F['in_cat'])
            ws.write('D%d' % r, row[2], F['in_cat'])
            ws.write_number('E%d' % r, row[3], F['in_money'])
            ws.write_number('F%d' % r, row[4], F['in_int'])
            ws.write_number('G%d' % r, row[5], F['in_int'])
            ws.write_number('H%d' % r, row[6], F['in_int'])
            ws.write_number('I%d' % r, row[7], F['in_money'])
    return ws


# ─────────────────────────────────────────────────────────────────────────────
#  DEMO DATA for the EXAMPLE workbook
# ─────────────────────────────────────────────────────────────────────────────
SEASON = [0.86, 0.88, 0.97, 1.00, 1.03, 1.05, 0.98, 0.95, 1.06, 1.12,
          1.34, 1.28]

INCOME_TEMPLATE = [
    ('Monthly salary — day job', 'Salary / Wages', 2450, 0.02),
    ('Etsy shop payout', 'Etsy Shop Sales', 980, 0.18),
    ('Freelance design work', 'Freelance / Client Work', 320, 0.45),
    ('Savings account interest', 'Investments & Interest', 18, 0.25),
]

EXPENSE_TEMPLATE = [
    ('Rent', 'Housing & Rent', 1150, 0.0),
    ('Electricity & gas', 'Utilities & Bills', 96, 0.22),
    ('Internet & mobile', 'Utilities & Bills', 58, 0.03),
    ('Weekly food shop', 'Food & Groceries', 118, 0.14),
    ('Weekly food shop', 'Food & Groceries', 104, 0.14),
    ('Market — fruit & veg', 'Food & Groceries', 46, 0.2),
    ('Coffee & lunches', 'Dining Out & Coffee', 62, 0.3),
    ('Dinner out', 'Dining Out & Coffee', 48, 0.4),
    ('Fuel', 'Transport & Fuel', 92, 0.18),
    ('Bus & metro pass', 'Transport & Fuel', 55, 0.05),
    ('Pharmacy', 'Health & Medical', 34, 0.35),
    ('Home & contents insurance', 'Insurance', 62, 0.02),
    ('Car loan payment', 'Debt & Loan Payments', 240, 0.0),
    ('Streaming + cloud storage', 'Subscriptions', 34, 0.08),
    ('Clothes', 'Shopping & Clothing', 78, 0.5),
    ('Haircut & skincare', 'Personal Care', 52, 0.25),
    ('Cinema & books', 'Entertainment', 41, 0.35),
    ('Online course', 'Education & Courses', 39, 0.6),
    ('Gift for a friend', 'Gifts & Donations', 35, 0.45),
    ('Packaging & mailers', 'Etsy / Business Costs', 88, 0.3),
    ('Craft supplies', 'Etsy / Business Costs', 124, 0.35),
    ('Etsy listing & transaction fees', 'Etsy / Business Costs', 61, 0.25),
    ('Etsy Ads', 'Etsy Ads & Marketing', 74, 0.4),
    ('Pinterest promoted pins', 'Etsy Ads & Marketing', 32, 0.5),
    ('Household bits', 'Other / Misc', 44, 0.4),
]


def make_sample(mi, year, rng):
    """Realistic-looking demo entries for one month."""
    factor = SEASON[mi]
    last_day = (datetime.date(year + (mi == 11), (mi + 2) if mi < 11 else 1, 1)
                - datetime.timedelta(days=1)).day

    def day(d):
        return datetime.date(year, mi + 1, min(d, last_day))

    income = []
    for i, (desc, cat, base, var) in enumerate(INCOME_TEMPLATE):
        amt = base * (factor if cat != 'Salary / Wages' else 1.0)
        amt *= 1 + rng.uniform(-var, var)
        income.append((day(2 + i * 7), desc, cat, round(amt, 2)))
    if mi in (10, 11):
        income.append((day(20), 'Holiday market stall', 'Side Hustle',
                       round(240 * rng.uniform(0.8, 1.3), 2)))

    expense = []
    for i, (desc, cat, base, var) in enumerate(EXPENSE_TEMPLATE):
        amt = base * (1 + rng.uniform(-var, var))
        if cat in ('Etsy / Business Costs', 'Etsy Ads & Marketing'):
            amt *= factor
        expense.append((day(1 + (i * 29) % 27), desc, cat, round(amt, 2)))
    if mi == 6:
        expense.append((day(12), 'Summer trip — flights & hotel',
                        'Travel & Holidays', 780.00))
    if mi == 11:
        expense.append((day(8), 'Christmas gifts', 'Gifts & Donations',
                        320.00))
    expense.sort(key=lambda x: x[0])
    return {'income': income, 'expense': expense}


# ─────────────────────────────────────────────────────────────────────────────
#  BUILD
# ─────────────────────────────────────────────────────────────────────────────
def build(path, year, filled=False):
    wb = xlsxwriter.Workbook(path, {'default_date_format': 'dd mmm',
                                    'strings_to_numbers': False})
    wb.set_properties({
        'title': 'Monthly Budget Planner %d' % year,
        'subject': 'Personal & Etsy shop budget planner',
        'author': 'ebrutech studios',
        'manager': 'ebrutech studios',
        'company': 'ebrutech studios',
        'category': 'Planner / Spreadsheet template',
        'keywords': 'budget, planner, etsy, spreadsheet, savings, tracker',
        'comments': 'Personal use only. Not for resale or redistribution. '
                    '(c) ebrutech studios',
    })
    F = build_formats(wb)
    rng = random.Random(20260101 + year)

    sheet_start(wb, F, year)
    sheet_dashboard(wb, F, year)
    for i, tab in enumerate(TABS):
        sheet_month(wb, F, tab, i, year,
                    sample=make_sample(i, year, rng) if filled else None)
    sheet_annual(wb, F, year)
    sheet_goals(wb, F, year, filled)
    sheet_etsy(wb, F, year, filled)
    sheet_ads(wb, F, year, filled)
    sheet_setup(wb, F, year)

    wb.worksheets()[1].activate()          # open on the Dashboard
    wb.close()
    return path


def main():
    year = int(sys.argv[1]) if len(sys.argv) > 1 else 2026
    here = os.path.dirname(os.path.abspath(__file__))
    out = os.path.join(here, 'dist')
    os.makedirs(out, exist_ok=True)
    a = build(os.path.join(out, 'Monthly-Budget-Planner-%d.xlsx' % year),
              year, filled=False)
    b = build(os.path.join(out,
                           'Monthly-Budget-Planner-%d-EXAMPLE.xlsx' % year),
              year, filled=True)
    for f in (a, b):
        print('%8.0f KB  %s' % (os.path.getsize(f) / 1024, f))


if __name__ == '__main__':
    main()
