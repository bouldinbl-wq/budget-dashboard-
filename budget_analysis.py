"""
budget_analysis.py
==================
Core logic for Zion Hill Baptist Church budget analysis.
Handles PDF parsing, status calculations, and Word report generation.
"""

import re
from datetime import datetime

# ── Constants ─────────────────────────────────────────────────────────────────
TOTAL   = 12
PCT_T   = 0.05
DOL_T   = 250

MONTH_NAMES = [
    'December','January','February','March','April','May',
    'June','July','August','September','October','November'
]

DEPTS = {
    '1 OPERATING REVENUE':    ('1',   'OPERATING REVENUE'),
    '5 FACILITY RENTALS':     ('5',   'FACILITY RENTALS'),
    '10 PERSONNEL':           ('10',  'PERSONNEL'),
    '20 OPERATING':           ('20',  'OPERATING'),
    '30 PROPERTY':            ('30',  'PROPERTY'),
    '40 CHURCH IN MINISTRY':  ('40',  'CHURCH IN MINISTRY'),
    '50 MISSIONS':            ('50',  'MISSIONS'),
    '100 RENTAL PROPERTIES':  ('100', 'RENTAL PROPERTIES'),
    '200 DONOR RESTRICTED FUNDS': ('200', 'DONOR RESTRICTED FUNDS'),
}

# ── Period Detection ──────────────────────────────────────────────────────────
def auto_detect_period():
    """
    Detect current fiscal period.
    Period 1=December, 2=January, 3=February, ..., 12=November.
    Formula: (current_month % 12) + 1
    """
    month = datetime.now().month
    return (month % 12) + 1

def get_period_label(periods):
    end_month = MONTH_NAMES[periods - 1]
    return f"Periods 1–{periods}: December 2025 – {end_month} 2026"

# ── Parsers ───────────────────────────────────────────────────────────────────
def parse_amount(s):
    if not s or not s.strip():
        return None
    s = s.strip()
    neg = '(' in s
    s = re.sub(r'[$,()]+', '', s).strip()
    try:
        v = float(s)
        return -v if neg else v
    except Exception:
        return None

def parse_pct(s):
    try:
        return float(s.strip().rstrip('%'))
    except Exception:
        return None

def fmt(n, p=True):
    if n is None:
        return '$0.00'
    return f"(${abs(n):,.2f})" if (n < 0 and p) else f"${abs(n):,.2f}"

# ── PDF Parser ────────────────────────────────────────────────────────────────
def parse_pdf(pdf_path):
    """Parse a Detail Ledger PDF and return a list of department dicts."""
    import pdfplumber

    AMT   = r'(\(\$[\d,]+\.?\d*\)|\$[\d,]+\.?\d*)'
    BLINE = re.compile(r'^(Current Period|Year-To-Date|Annual)\s+' + AMT + r'\s+' + AMT + r'\s+' + AMT + r'\s+([\d.]+)%')
    AHDR  = re.compile(r'^(\d{4,6})\s+(.+?)\s+(\(\$[\d,]+\.?\d*\)|\$[\d,]+\.?\d*)\s*$')
    ATOT  = re.compile(r'^(\d{4,6})\s+(.+?)\s+Totals?:\s+' + AMT + r'\s+' + AMT + r'\s+' + AMT + r'\s+' + AMT)
    TX    = re.compile(r'^(\d{1,2})\s+(.+?)\s+((?:CN|AP|JE|PR|CD|GE)\s+\S+)\s+(\d{1,2}/\d{1,2}/\d{4})\s+' + AMT + r'?\s*' + AMT + r'?\s*$')
    SKIP  = [re.compile(p) for p in [
        r'^Detail Ledger Report', r'^1 Zion Hill',
        r'^25-26$', r'^Account\s+Reference',
        r'^Report created on', r'^Page \d+$',
        r'^Budget Information:\s+Budget'
    ]]

    with pdfplumber.open(pdf_path) as pdf:
        lines = []
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                lines.extend(t.split('\n'))

    departments = []
    dept_map    = {}
    cur_dept = cur_acct = None

    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        if any(p.match(line) for p in SKIP):
            continue

        matched_dept = False
        for key, (code, name) in DEPTS.items():
            if line == key or line.startswith(key + ' '):
                if code not in dept_map:
                    d = {'code': code, 'name': name, 'accounts': []}
                    dept_map[code] = d
                    departments.append(d)
                cur_dept = dept_map[code]
                cur_acct = None
                matched_dept = True
                break

        if matched_dept:
            continue

        if (re.match(r'^\d+\s+[A-Z ]+Totals?:', line) or
                re.match(r'^Final\s+Totals?:', line) or
                re.match(r'^Period\s+Period', line)):
            continue
        if line.startswith('Budget Information:') and 'Budget' in line:
            continue

        m = BLINE.match(line)
        if m:
            label, b, a, bal, p = m.groups()
            if label == 'Year-To-Date' and cur_acct:
                cur_acct['budget']        = parse_amount(b)
                cur_acct['actual']        = parse_amount(a)
                cur_acct['balance']       = parse_amount(bal)
                cur_acct['pct_remaining'] = parse_pct(p)
            continue

        m = ATOT.match(line)
        if m:
            if cur_acct and cur_acct['number'] == m.group(1) and cur_acct['actual'] is None:
                cur_acct['actual'] = parse_amount(m.group(3))
            continue

        m = AHDR.match(line)
        if m:
            num, name, _ = m.groups()
            if cur_dept:
                ex = next((a for a in cur_dept['accounts'] if a['number'] == num), None)
                if not ex:
                    cur_acct = {
                        'number': num, 'name': name.strip(),
                        'budget': None, 'actual': None,
                        'balance': None, 'pct_remaining': None,
                        'transactions': []
                    }
                    cur_dept['accounts'].append(cur_acct)
                else:
                    cur_acct = ex
            continue

        m = TX.match(line)
        if m and cur_acct:
            per, desc, ref, date, a1, a2 = m.groups()
            cur_acct['transactions'].append({
                'period':      int(per),
                'description': desc.strip(),
                'reference':   ref.strip(),
                'date':        date,
                'amount':      parse_amount(a1) if a1 else (parse_amount(a2) if a2 else 0.0)
            })

    # Fill in missing values
    for d in departments:
        for a in d['accounts']:
            if a['budget']        is None: a['budget']        = 0.0
            if a['actual']        is None: a['actual']        = 0.0
            if a['pct_remaining'] is None: a['pct_remaining'] = 100.0

    return departments

# ── Status Logic ──────────────────────────────────────────────────────────────
def get_status(acct, periods):
    b = acct.get('budget') or 0
    a = acct.get('actual') or 0
    if b == 0 and a == 0:
        return {'key': 'none', 'label': '—', 'bg': None}
    if b == 0 and a != 0:
        if abs(a) >= DOL_T:
            return {'key': 'unbudgeted', 'label': 'Unbudgeted', 'bg': 'FFE0B2', 'variance': a, 'expected': 0}
        return {'key': 'none', 'label': '—', 'bg': None}
    exp  = b * periods / TOTAL
    var  = a - exp
    absp = abs(var) / abs(exp) if exp else 0
    if b > 0:
        if var >  DOL_T and absp > PCT_T:
            return {'key': 'over',  'label': 'OVER BUDGET',  'bg': 'FFCDD2', 'variance': var, 'expected': exp}
        if var < -DOL_T and absp > PCT_T:
            return {'key': 'under', 'label': 'Under Budget', 'bg': 'E8F5E9', 'variance': var, 'expected': exp}
    else:
        if var >  DOL_T and absp > PCT_T:
            return {'key': 'under_income', 'label': 'BELOW TARGET', 'bg': 'FFCDD2', 'variance': var, 'expected': exp}
        if var < -DOL_T and absp > PCT_T:
            return {'key': 'above_income', 'label': 'Above Target', 'bg': 'E8F5E9', 'variance': var, 'expected': exp}
    return {'key': 'on_track', 'label': 'On Track', 'bg': None, 'variance': var, 'expected': exp}

# ── Analysis Result for API ───────────────────────────────────────────────────
def build_analysis_result(departments, periods):
    """Return a JSON-serialisable dict for the frontend dashboard."""
    period_label = get_period_label(periods)

    dept_summaries = []
    all_flagged    = []
    total_budget   = total_actual = 0

    for dept in departments:
        active = [a for a in dept['accounts']
                  if a.get('budget', 0) != 0 or a.get('actual', 0) != 0]
        if not active:
            continue

        d_bgt = sum(a.get('budget') or 0 for a in dept['accounts'])
        d_act = sum(a.get('actual') or 0 for a in dept['accounts'])
        d_exp = d_bgt * periods / TOTAL
        d_var = d_act - d_exp

        total_budget += d_bgt
        total_actual += d_act

        accounts_data = []
        for acct in active:
            s   = get_status(acct, periods)
            exp = (acct.get('budget') or 0) * periods / TOTAL
            var = (acct.get('actual') or 0) - exp
            bgt = acct.get('budget') or 0

            acct_data = {
                'number':       acct['number'],
                'name':         acct['name'],
                'budget':       bgt,
                'actual':       acct.get('actual') or 0,
                'expected':     exp,
                'variance':     var,
                'pct_used':     abs(acct.get('actual', 0) / bgt) * 100 if bgt else 0,
                'status_key':   s['key'],
                'status_label': s['label'],
                'transactions': acct.get('transactions', [])
            }
            accounts_data.append(acct_data)

            if s['key'] in ('over', 'under_income', 'unbudgeted') and abs(s.get('variance', 0)) >= DOL_T:
                all_flagged.append({
                    'dept_code': dept['code'],
                    'dept_name': dept['name'],
                    **acct_data
                })

        dept_summaries.append({
            'code':     dept['code'],
            'name':     dept['name'],
            'budget':   d_bgt,
            'actual':   d_act,
            'expected': d_exp,
            'variance': d_var,
            'accounts': accounts_data
        })

    total_expected = total_budget * periods / TOTAL
    total_variance = total_actual - total_expected

    return {
        'periods':       periods,
        'total_periods': TOTAL,
        'period_label':  period_label,
        'report_date':   datetime.now().strftime('%B %d, %Y'),
        'summary': {
            'total_budget':   total_budget,
            'total_actual':   total_actual,
            'total_expected': total_expected,
            'total_variance': total_variance,
            'flagged_count':  len(all_flagged),
        },
        'departments': dept_summaries,
        'flagged':     all_flagged,
    }

# ── Word Report Generator ─────────────────────────────────────────────────────
def generate_docx_report(departments, periods, output_path):
    """Generate the full Budget vs. Actuals Word document."""
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    NAVY  = RGBColor(0x1B, 0x3A, 0x5C)
    BLUE  = RGBColor(0x2E, 0x75, 0xB6)
    SLATE = RGBColor(0x45, 0x5A, 0x64)
    GRAY  = RGBColor(0x78, 0x90, 0x9C)
    RED   = RGBColor(0xC6, 0x28, 0x28)
    GREEN = RGBColor(0x2E, 0x7D, 0x32)

    def _set_bg(cell, h):
        h = h.lstrip('#')
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), h); tcPr.append(shd)

    def _set_bords(cell, color='CCCCCC', sz='4'):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        tcB = OxmlElement('w:tcBorders')
        for s in ['top', 'left', 'bottom', 'right']:
            b = OxmlElement(f'w:{s}')
            b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), sz)
            b.set(qn('w:color'), color); tcB.append(b)
        tcPr.append(tcB)

    def _set_marg(cell, t=60, b=60, l=100, r=100):
        tc = cell._tc; tcPr = tc.get_or_add_tcPr()
        tcM = OxmlElement('w:tcMar')
        for s, v in [('top', t), ('bottom', b), ('left', l), ('right', r)]:
            m = OxmlElement(f'w:{s}'); m.set(qn('w:w'), str(v))
            m.set(qn('w:type'), 'dxa'); tcM.append(m)
        tcPr.append(tcM)

    def _set_widths(tbl, ws):
        t = tbl._tbl; tP = t.find(qn('w:tblPr'))
        tG = t.find(qn('w:tblGrid'))
        if tG is not None: t.remove(tG)
        tG = OxmlElement('w:tblGrid')
        for w in ws:
            gc = OxmlElement('w:gridCol'); gc.set(qn('w:w'), str(w)); tG.append(gc)
        t.insert(list(t).index(tP) + 1, tG)
        for row in tbl.rows:
            for j, c in enumerate(row.cells):
                tc = c._tc; tcPr = tc.get_or_add_tcPr()
                tcW = tcPr.find(qn('w:tcW'))
                if tcW is None:
                    tcW = OxmlElement('w:tcW'); tcPr.append(tcW)
                tcW.set(qn('w:w'), str(ws[j] if j < len(ws) else ws[-1]))
                tcW.set(qn('w:type'), 'dxa')

    def _set_row_ht(row, h):
        tr = row._tr; trPr = tr.get_or_add_trPr()
        trH = OxmlElement('w:trHeight')
        trH.set(qn('w:val'), str(h)); trH.set(qn('w:hRule'), 'atLeast')
        trPr.append(trH)

    def hcell(cell, text, bg, fs=8.5):
        _set_bg(cell, bg.lstrip('#')); _set_bords(cell, 'AAAAAA', '4'); _set_marg(cell)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.clear()
        run = p.add_run(text); run.bold = True; run.font.size = Pt(fs)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); run.font.name = 'Arial'

    def dcell(cell, text, bold=False, fs=9, color=None,
              align=WD_ALIGN_PARAGRAPH.LEFT, bg=None, italic=False):
        _set_bords(cell, 'CCCCCC', '4'); _set_marg(cell)
        if bg: _set_bg(cell, bg.lstrip('#'))
        p = cell.paragraphs[0]; p.alignment = align; p.clear()
        run = p.add_run(str(text))
        run.bold = bold; run.italic = italic
        run.font.size = Pt(fs); run.font.name = 'Arial'
        if color: run.font.color.rgb = color

    def add_p(doc, text, bold=False, sz=11, color=None,
              align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=6, italic=False):
        p = doc.add_paragraph(); p.alignment = align
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after  = Pt(after)
        run = p.add_run(text)
        run.bold = bold; run.italic = italic
        run.font.size = Pt(sz); run.font.name = 'Arial'
        if color: run.font.color.rgb = color
        return p

    def add_pb(doc):
        p = doc.add_paragraph()
        run = p.add_run()
        br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
        run._r.append(br)

    def add_hr(doc, color='4472C4'):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        pPr = p._p.get_or_add_pPr(); pBdr = OxmlElement('w:pBdr')
        bot = OxmlElement('w:bottom')
        bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '6')
        bot.set(qn('w:space'), '1'); bot.set(qn('w:color'), color)
        pBdr.append(bot); pPr.append(pBdr)

    # Period metadata
    end_month_name = MONTH_NAMES[periods - 1]
    period_label   = get_period_label(periods)
    now            = datetime.now()

    doc = Document()
    sec = doc.sections[0]
    sec.page_width    = Inches(8.5); sec.page_height   = Inches(11)
    sec.top_margin    = sec.bottom_margin = Inches(0.75)
    sec.left_margin   = sec.right_margin  = Inches(0.75)
    CW = 10080  # 7" in twips

    # Title
    add_p(doc, 'Zion Hill Baptist Church', bold=True, sz=22, color=NAVY,
          align=WD_ALIGN_PARAGRAPH.CENTER, before=20, after=3)
    add_p(doc, 'Los Angeles, CA', sz=13, color=SLATE,
          align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
    add_hr(doc)
    add_p(doc, 'BUDGET vs. ACTUALS ANALYSIS', bold=True, sz=16, color=NAVY,
          align=WD_ALIGN_PARAGRAPH.CENTER, before=8, after=3)
    add_p(doc, f'Fiscal Year 2025-26  ·  {period_label}', sz=11, color=SLATE,
          align=WD_ALIGN_PARAGRAPH.CENTER, after=3)
    add_p(doc, f'Report Date: {now.strftime("%B %d, %Y")}', sz=10, color=GRAY,
          align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
    add_hr(doc)
    add_p(doc, 'Flagging: Items where YTD actual is >5% AND >$250 from the prorated budget are flagged.',
          italic=True, sz=9, color=SLATE, align=WD_ALIGN_PARAGRAPH.CENTER, after=8)

    # Flagged summary
    flagged = [
        (d, a, get_status(a, periods))
        for d in departments for a in d['accounts']
        if get_status(a, periods)['key'] in ('over', 'under_income', 'unbudgeted')
        and abs(get_status(a, periods).get('variance', 0)) >= DOL_T
    ]

    add_pb(doc)
    add_p(doc, f"Items Requiring Attention  ({len(flagged)} accounts)",
          bold=True, sz=13, color=RED, before=0, after=4)
    add_p(doc, 'Accounts significantly over budget, below income target, or with unbudgeted spending.',
          italic=True, sz=9, color=SLATE, after=6)

    if flagged:
        FC = [540, 720, 2520, 1440, 1440, 1440, 1980]
        ft = doc.add_table(rows=1 + len(flagged), cols=7)
        for j, h in enumerate(['Dept', 'Acct #', 'Account Name',
                                'Annual Budget', 'Expected YTD', 'YTD Actual', '$ Variance']):
            hcell(ft.rows[0].cells[j], h, 'C62828', 8)
        for i, (dept, acct, s) in enumerate(flagged, 1):
            exp = (acct.get('budget') or 0) * periods / TOTAL
            var = (acct.get('actual') or 0) - exp
            row = ft.rows[i]
            for j, v in enumerate([dept['code'], acct['number'], acct['name'],
                                    fmt(acct.get('budget')), fmt(exp),
                                    fmt(acct.get('actual')), fmt(var)]):
                a = (WD_ALIGN_PARAGRAPH.RIGHT if j >= 3 else
                     (WD_ALIGN_PARAGRAPH.CENTER if j == 0 else WD_ALIGN_PARAGRAPH.LEFT))
                dcell(row.cells[j], v, fs=8, align=a,
                      bg='FFCDD2' if j == 6 else None,
                      color=RED if j == 6 else None, bold=(j == 6))
        _set_widths(ft, FC)
    else:
        add_p(doc, '✓  All accounts are within budget thresholds for this period.',
              bold=True, sz=11, color=GREEN)

    add_pb(doc)

    SCOLS = [720,  3240, 1380, 1380, 1380, 1260, 720]
    ACOLS = [1680, 1680, 1680, 1680, 1680, 1680]
    TCOLS = [540,  900,  4680, 1440, 2520]

    for dept in departments:
        active = [a for a in dept['accounts']
                  if a.get('budget', 0) != 0 or a.get('actual', 0) != 0 or a.get('transactions')]
        if not active:
            continue

        d_bgt = sum(a.get('budget') or 0 for a in dept['accounts'])
        d_act = sum(a.get('actual') or 0 for a in dept['accounts'])
        d_exp = d_bgt * periods / TOTAL
        d_var = d_act - d_exp

        add_p(doc, f"DEPT {dept['code']}: {dept['name']}", bold=True, sz=13,
              color=NAVY, before=0, after=3)
        dt = doc.add_table(rows=2, cols=4)
        for j, h in enumerate(['Dept Annual Budget',
                                f'Expected YTD ({periods}/{TOTAL})',
                                'YTD Actual', '$ Variance']):
            hcell(dt.rows[0].cells[j], h, '2E75B6', 8.5)
        for j, v in enumerate([fmt(d_bgt), fmt(d_exp), fmt(d_act), fmt(d_var)]):
            dcell(dt.rows[1].cells[j], v, bold=True, fs=10,
                  align=WD_ALIGN_PARAGRAPH.RIGHT,
                  color=RED if j == 3 and abs(d_var) > 500 else None)
        _set_widths(dt, [CW // 4] * 4)
        add_p(doc, '', after=3)

        actv = [a for a in dept['accounts'] if a.get('budget', 0) != 0 or a.get('actual', 0) != 0]
        if actv:
            add_p(doc, 'Account Summary', bold=True, sz=9.5, color=SLATE, before=2, after=3)
            st = doc.add_table(rows=1 + len(actv), cols=7)
            for j, h in enumerate(['Acct #', 'Account Name', 'Annual Budget',
                                    'Expected YTD', 'YTD Actual', '$ Variance', 'Status']):
                hcell(st.rows[0].cells[j], h, '455A64', 8)
            for i, acct in enumerate(actv, 1):
                s   = get_status(acct, periods)
                exp = (acct.get('budget') or 0) * periods / TOTAL
                var = (acct.get('actual') or 0) - exp
                bgt = acct.get('budget') or 0
                row = st.rows[i]
                for j, v in enumerate([acct['number'], acct['name'],
                                        fmt(acct.get('budget')), fmt(exp),
                                        fmt(acct.get('actual')), fmt(var), s['label']]):
                    a = (WD_ALIGN_PARAGRAPH.RIGHT if 2 <= j <= 5 else
                         (WD_ALIGN_PARAGRAPH.CENTER if j == 6 else WD_ALIGN_PARAGRAPH.LEFT))
                    bg  = ((s['bg'] or ('F5F5F5' if i % 2 == 0 else None)) if j == 6
                           else ('F5F5F5' if i % 2 == 0 else None))
                    col = ((RED if var > 250 and bgt > 0 else
                            (GREEN if var < -250 and bgt > 0 else None)) if j == 5 else None)
                    dcell(row.cells[j], v, fs=8, align=a, bg=bg, color=col)
            _set_widths(st, SCOLS)

        add_p(doc, '', after=3); add_hr(doc)

        for acct in dept['accounts']:
            has = (acct.get('budget', 0) != 0 or acct.get('actual', 0) != 0 or
                   bool(acct.get('transactions')))
            if not has:
                continue
            s   = get_status(acct, periods)
            bgt = acct.get('budget') or 0
            act = acct.get('actual') or 0
            exp = bgt * periods / TOTAL
            var = act - exp
            pct = abs(act / bgt) * 100 if bgt else 0
            txs = acct.get('transactions') or []
            flag = ' ⚠' if (s['key'] in ('over', 'under_income', 'unbudgeted') and
                            abs(s.get('variance', 0)) >= DOL_T) else ''

            add_p(doc, f"{acct['number']} – {acct['name']}{flag}", bold=True, sz=10.5,
                  color=RED if flag else BLUE, before=8, after=3)
            at = doc.add_table(rows=2, cols=6)
            for j, h in enumerate(['Annual Budget', f'Expected YTD ({periods}/{TOTAL})',
                                    'YTD Actual', '$ Variance', '% of Annual Used', 'Status']):
                hcell(at.rows[0].cells[j], h, '37474F', 8)
            for j, v in enumerate([fmt(bgt), fmt(exp), fmt(act), fmt(var),
                                    f"{pct:.1f}%", s['label']]):
                a  = WD_ALIGN_PARAGRAPH.RIGHT if j < 5 else WD_ALIGN_PARAGRAPH.CENTER
                bg = (s['bg'] if j in (3, 5) and s['key'] in ('over', 'under_income') else None)
                col = ((RED if var > 250 and bgt > 0 else
                        (GREEN if var < -250 and bgt > 0 else None)) if j == 3 else None)
                dcell(at.rows[1].cells[j], v, bold=True, fs=9, align=a, bg=bg, color=col)
            _set_widths(at, ACOLS)
            add_p(doc, '', after=3)

            if txs:
                add_p(doc, f'Transactions ({len(txs)})', italic=True, sz=8.5, color=SLATE, after=2)
                tt = doc.add_table(rows=1 + len(txs) + 1, cols=5)
                for j, h in enumerate(['Per.', 'Date', 'Description', 'Reference', 'Amount']):
                    hcell(tt.rows[0].cells[j], h, '37474F', 8)
                tot = 0
                for i, tx in enumerate(txs, 1):
                    amt = tx.get('amount') or 0; tot += amt
                    bg  = 'F5F5F5' if i % 2 == 0 else None
                    for j, v in enumerate([str(tx.get('period', '')), tx.get('date', ''),
                                           tx.get('description', ''), tx.get('reference', ''),
                                           fmt(amt)]):
                        a = (WD_ALIGN_PARAGRAPH.CENTER if j == 0 else
                             (WD_ALIGN_PARAGRAPH.RIGHT if j == 4 else WD_ALIGN_PARAGRAPH.LEFT))
                        dcell(tt.rows[i].cells[j], v, fs=8, align=a, bg=bg,
                              color=GREEN if j == 4 and amt < 0 else None)
                for j in range(5):
                    bg = 'F5F5F5'
                    if j == 3:
                        dcell(tt.rows[-1].cells[j], 'TOTAL', bold=True, fs=8.5,
                              align=WD_ALIGN_PARAGRAPH.RIGHT, bg=bg)
                    elif j == 4:
                        dcell(tt.rows[-1].cells[j], fmt(tot), bold=True, fs=8.5,
                              align=WD_ALIGN_PARAGRAPH.RIGHT, bg=bg,
                              color=GREEN if tot < 0 else None)
                    else:
                        dcell(tt.rows[-1].cells[j], '', bg=bg)
                _set_widths(tt, TCOLS)
            else:
                add_p(doc, 'No transactions recorded this period.',
                      italic=True, sz=8.5, color=GRAY, after=2)

            # Notes box
            add_p(doc, '', after=2)
            nt = doc.add_table(rows=3, cols=2)
            NOTE_COLS = [1440, CW - 1440]
            for r in range(3):
                lc = nt.rows[r].cells[0]
                _set_bg(lc, 'FFF9C4'); _set_bords(lc, 'CCCCCC', '4')
                _set_marg(lc, 80, 80, 100, 100)
                if r == 1:
                    p = lc.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run('COMMITTEE\nNOTES')
                    run.bold = True; run.font.size = Pt(8)
                    run.font.name = 'Arial'
                    run.font.color.rgb = RGBColor(0x5D, 0x40, 0x37)
                else:
                    lc.paragraphs[0].clear()
                rc = nt.rows[r].cells[1]
                _set_bords(rc, 'CCCCCC', '4'); _set_marg(rc, 80, 80, 100, 100)
                rc.paragraphs[0].add_run('').font.size = Pt(14)
            _set_widths(nt, NOTE_COLS)
            for r in nt.rows:
                _set_row_ht(r, 360)
            add_p(doc, '', after=6)

        add_pb(doc)

    doc.save(output_path)
