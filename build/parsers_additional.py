"""Additional public broker sheets, added Jan 1, 2027: Ankit's (360auto), MHR Auto Group, BENZORNOTHING."""
import re
import openpyxl
import parsers_extra as pe

def month_of(text):
    """Explicit month label -> YYYY-MM, supporting 'Infiniti DEC 26'."""
    if not text: return None
    m = pe.TAB_MONTH.search(str(text))
    if not m: return None
    mo = pe.MON[m.group(1).lower()[:3]]
    ym = re.match(r'\.?\s+(20\d\d|\d\d)\b', str(text)[m.end():])
    T = pe.b.TODAY
    if ym:
        y = int(ym.group(1))
        if y < 100: y += 2000
    else:
        y = T.year if mo <= T.month else T.year - 1
    return f'{y}-{mo:02d}'

def mark_stale(rows):
    """Apply the existing stale-month rule to every broker."""
    b = pe.b
    for r in rows:
        if '(manufacturer)' in str(r.get('broker') or ''): continue
        if re.search(r'⚠ stale tab', r.get('notes') or ''): continue
        found = False
        for field in ('source_tab', 'tab_updated_per_sheet'):
            label = r.get(field)
            if not label: continue
            for part in re.split(r';\s*', str(label)):
                if part.lower().startswith('last synced'): continue
                month = month_of(part)
                if month and pe.stale(month):
                    r['notes'] = b.join(r.get('notes'), f'⚠ stale tab "{r.get("source_tab")}" marked "{part}" (monthly program older than last month)')
                    found = True
                    break
            if found: break
    return rows

def integer(v):
    return int(round(v)) if v is not None else None

def amount(v, flags, label):
    n, problem = pe.b.parse_money(v)
    if problem:
        flags.append(f'{label}: {problem}; malformed amount (not guessed)')
    return n

def year(v):
    s = pe.b.cell_str(v) or ''
    return int(float(s)) if re.fullmatch(r'20\d\d(?:\.0)?', s) else None

def is_sold(r):
    return any(isinstance(c, str) and not c.startswith('http') and re.search(r'\bsold(?:\s*out)?\b', c, re.I) for c in r)

def p_ankit(wb):
    b = pe.b
    out = []
    makes = {'infiniti':'Infiniti','mercedes':'Mercedes-Benz','bmw':'BMW','lexus':'Lexus','volvo':'Volvo','audi':'Audi','porsche':'Porsche'}
    formulas = openpyxl.load_workbook(wb._path, data_only=False)
    B = dict(broker="Ankit's (360auto)", lh_username='360auto', spreadsheet_url=b.surl('ankit'))
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible': continue
        rows = b.rows_of(ws)
        hi, cells = b.find_header(rows, [r'^year$', r'^model$', r'^payment$'])
        if hi is None: continue
        make = next((v for k, v in makes.items() if ws.title.lower().startswith(k)), None)
        stamp = next((b.cell_str(c) for r in rows for c in r if b.cell_str(c) and b.cell_str(c).upper().startswith('LAST UPDATE')), None)
        posted = month_of(ws.title)
        if stamp:
            dm = re.search(r'([A-Za-z]{3})[A-Za-z]*\s+(\d{1,2}),\s*(20\d\d)', stamp)
            if dm and dm.group(1).lower() in b.MONTHS:
                posted = b.iso(int(dm.group(3)), b.MONTHS[dm.group(1).lower()], int(dm.group(2))) or posted
        idx = {c: j for j, c in enumerate(cells) if c}
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            first = b.cell_str(r[0]) if r else None
            if first and first.upper().startswith('LAST UPDATE'): break
            def get(name):
                j = idx.get(name)
                return r[j] if j is not None and j < len(r) else None
            model = b.cell_str(get('model'))
            if not model: continue
            flags = []
            ps = b.cell_str(get('payment')) or ''
            pay, prob = b.parse_money(get('payment'))
            if ps and not re.fullmatch(r"\$?\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?\s*(?:\+\s*T&F(?:\s*\+\s*MSD['’]?s)?)?", ps, re.I):
                flags.append(f'malformed amount "{ps}" in source sheet (not guessed)')
                pay = None
            ms = b.cell_str(get('msrp'))
            msrp = approx = None
            lb = False
            if isinstance(get('msrp'), (int, float)):
                msrp, approx = int(get('msrp')), 'N'
            elif ms:
                mm = re.fullmatch(r'\$?\s*(\d+(?:\.\d+)?)\s*k\s*\+?', ms, re.I)
                if mm:
                    msrp = int(round(float(mm.group(1)) * 1000))
                    lb = ms.rstrip().endswith('+')
                    approx = 'Y (lower bound, "k +" in sheet)' if lb else 'Y (rounded, "k" in sheet)'
                else:
                    msrp = integer(amount(ms, flags, 'MSRP'))
                    approx = 'N' if msrp else None
            tm = re.fullmatch(r'(\d+)\s*months?\s*/\s*([\d.]+)\s*k\s*miles?', b.cell_str(get('term')) or '', re.I)
            term = int(tm.group(1)) if tm else None
            miles = int(float(tm.group(2)) * 1000) if tm else None
            links = pe.row_links(formulas[ws.title], ws, i + 1)
            lk = next((pe.calc_params(u) for u in links.values() if pe.calc_params(u)), None)
            if lk:
                mm = pe.calc_mismatch(dict(lk, msrp=None if lb else lk['msrp']), term, miles, msrp)
                if lb and lk['msrp'] and msrp and not (msrp <= lk['msrp'] < msrp + 1000):
                    mm.append(f'MSRP {ms} vs link {int(lk["msrp"])}')
                if mm: flags.append('row disagrees with its own calculator link (' + ', '.join(mm) + ')')
                if pay is not None and lk['pretax'] is not None and abs(pay - lk['pretax']) > 1:
                    flags.append(f'payment {pay} vs its calculator link {lk["pretax"]}/mo pre-tax (cannot verify)')
            das = integer(lk['das']) if lk else None
            fee = b.num(get('broker fee'))
            sold = is_sold(r)
            notes = [b.cell_str(get('notes'))]
            for field in ('discount', 'lease cash', 'loyalty', 'corporate', 'a-plan'):
                val = b.cell_str(get(field))
                if val: notes.append(f'{field}: {val}')
            if ps: notes.append(f'Payment as listed: {ps}')
            if sold: notes.append('SOLD (per sheet)')
            das_text = ('$' + format(das, ',') + " (from sheet's LH calculator link)") if das is not None else None
            out.append(b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=stamp or ws.title,
                unit_type_status='New - Sold' if sold else 'New', year=year(get('year')), make=make, model=model,
                trim_description=b.cell_str(get('trim')), msrp_as_listed=ms, msrp_usd=msrp, msrp_approx=approx,
                monthly_payment_usd=pay, payment_basis='Pre-tax (+ taxes & fees)',
                due_at_signing_as_listed=das_text, das_usd=das, term_mo=term, miles_yr=miles,
                broker_service_fee=('$'+b.money_str(fee)) if fee else None, fee_num=fee,
                notes=b.join(*notes, *['⚠ '+f for f in flags]), posted_date=posted))
    return out

MHR_MODELS = ['Corolla','Camry','Tacoma','RAV4','4Runner','Sienna','Tundra','Highlander','Grand Highlander',
              'Sequoia','Prius','Crown','bZ','Land Cruiser','GR86','Supra','C-HR','Corolla Cross']

def p_mhr(wb):
    b = pe.b
    out = []
    B = dict(broker='MHR Auto Group', lh_username='MHRAutoGroup', spreadsheet_url=b.surl('mhr'),
             region='Texas only', broker_service_fee='$499 service fee')
    alltext = ' '.join(str(c) for ws in wb.worksheets if ws.sheet_state == 'visible' for r in ws.iter_rows(values_only=True) for c in r if c is not None)
    fee = 499 if re.search(r'\$499(?:\.00)?\s+SERVICE FEE', alltext, re.I) else None
    B['broker_service_fee'] = '$499 service fee' if fee else None
    tax_included = bool(re.search(r'PAYMENTS INCLUDE ALL TAXES AND FEES|PAYMENTS ARE INCLUSIVE OF TEXAS TAX', alltext, re.I))
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible': continue
        rows = b.rows_of(ws)
        hi, cells = b.find_header(rows, [r'^vehicle$', r'^payment$', r'^term$'])
        if hi is None: continue
        cv, ct, cp, cd, cm, co = [b.col(cells, p) for p in [r'^vehicle$', r'^term$', r'^payment$', r'^due at signing$', r'^msrp', r'one pay']]
        for i in range(hi + 1, len(rows)):
            r = rows[i] + [None] * 10
            name = b.cell_str(r[cv])
            if not name or not re.match(r'20\d\d\s+', name): continue
            flags = []
            kind = (b.cell_str(r[co]) if co is not None else '') or ''
            pay = amount(r[cp], flags, 'payment')
            msrp = b.num(r[cm]) if cm is not None else None
            if not msrp: msrp = None
            das = b.num(r[cd]) if cd is not None else None
            tm = re.fullmatch(r'(\d{2})\s*/\s*([\d.]+)\s*k?', b.cell_str(r[ct]) or '', re.I)
            rest = b.strip_year(name)
            make = 'Toyota' if re.match(r'TOYOTA\b', rest, re.I) else None
            rest = re.sub(r'^TOYOTA\s+', '', rest, flags=re.I).strip()
            model, trim = None, None
            for m in sorted(MHR_MODELS, key=len, reverse=True):
                if rest.lower() == m.lower() or rest.lower().startswith(m.lower() + ' '):
                    model = m
                    trim = rest[len(m):].strip().strip('-').strip() or None
                    break
            if not model: model = rest.strip(' -')
            if kind.upper() != 'MONTHLY':
                flags.append(f'not a monthly lease payment ("{kind}")')
            sold = is_sold(r)
            out.append(b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=ws.title,
                unit_type_status='New - Sold' if sold else 'New', year=b.year_of(name), make=make, model=model, trim_description=trim,
                msrp_as_listed=b.cell_str(r[cm]) if msrp else None, msrp_usd=integer(msrp),
                msrp_approx='Y (estimated MSRP per sheet)' if msrp else None,
                monthly_payment_usd=pay, payment_basis='Includes Texas taxes and fees' if tax_included else 'As listed in sheet',
                due_at_signing_as_listed=b.cell_str(r[cd]), das_usd=integer(das),
                term_mo=int(tm.group(1)) if tm else None, miles_yr=int(float(tm.group(2))*1000) if tm else None,
                fee_num=fee, notes=b.join('Texas only', 'Tier 1+ credit (720 or above)' if '720 or above' in alltext else None,
                                         'SOLD (per sheet)' if sold else None, *['⚠ '+f for f in flags]),
                posted_date=month_of(ws.title)))
    return out

def p_benz(wb):
    b = pe.b
    out = []
    B = dict(broker='BENZORNOTHING', lh_username='BENZORNOTHING', spreadsheet_url=b.surl('benz'), region='United States')
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible': continue
        rows = b.rows_of(ws)
        hi, cells = b.find_header(rows, [r'^year$', r'^model$', r'^monthly$', r'^sold$'])
        if hi is None: continue
        cols = {name: b.col(cells, p) for name, p in {
            'valid':r'^valid$', 'working':r'^working$', 'year':r'^year$', 'model':r'^model$', 'sold':r'^sold$',
            'notes':r'^notes$', 'vin':r'^vin', 'msrp':r'^msrp$', 'monthly':r'^monthly$', 'das':r'^drive off',
            'odo':r'^odo$', 'calc':r'^lh calc \d+ miles'}.items()}
        cols['term'] = next((j for j, c in enumerate(cells) if c == 'term'), None)
        fleet = next((b.cell_str(c) for r in rows[:hi] for c in r if b.cell_str(c) and 'FLEET' in b.cell_str(c).upper()), None)
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            def g(k):
                j = cols[k]
                return r[j] if j is not None and j < len(r) else None
            model = b.cell_str(g('model'))
            if not model: continue
            flags = []
            pay = amount(g('monthly'), flags, 'payment')
            msrp = integer(amount(g('msrp'), flags, 'MSRP'))
            das = integer(amount(g('das'), flags, 'DAS'))
            term = integer(b.num(g('term')))
            calc = g('calc')
            lk = pe.calc_params(calc) if isinstance(calc, str) else None
            miles = integer(lk['miles']) if lk and lk['miles'] else None
            if lk:
                mm = pe.calc_mismatch(lk, term, miles, msrp)
                if mm: flags.append('row disagrees with its own calculator link (' + ', '.join(mm) + ')')
                if pay is not None and lk['pretax'] is not None and abs(pay - lk['pretax']) > 1:
                    flags.append('payment disagrees with its calculator link (cannot verify)')
            else:
                flags.append('no calculator link to verify mileage (cannot verify)')
            sold = g('sold') is True or str(g('sold')).strip().lower() in ('true', 'yes', 'sold', '1')
            if g('valid') is False or str(g('valid')).strip().lower() in ('false', 'no', 'invalid'):
                flags.append('broker marks row invalid')
            if ws.row_dimensions[i + 1].hidden:
                flags.append('hidden row in source sheet (not published)')
            notes = [f'VIN {b.cell_str(g("vin"))}' if b.cell_str(g('vin')) else None,
                     f'Odometer {b.cell_str(g("odo"))} mi' if g('odo') is not None else None,
                     f'Sheet WORKING flag: {g("working")}' if g('working') is not None else None,
                     b.cell_str(g('notes')), fleet, 'SOLD (per sheet)' if sold else None]
            out.append(b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=ws.title,
                unit_type_status='Sold' if sold else 'Available (listed)', year=year(g('year')), make='Mercedes-Benz', model=model,
                msrp_as_listed=b.cell_str(g('msrp')), msrp_usd=msrp, msrp_approx='N' if msrp else None,
                monthly_payment_usd=pay, payment_basis='Pre-tax; shipping separate',
                due_at_signing_as_listed=('$'+format(das, ',')+' drive off (without T/L/DOC)') if das is not None else None,
                das_usd=das, term_mo=term, miles_yr=miles, notes=b.join(*notes, *['⚠ '+f for f in flags]),
                posted_date=month_of(ws.title)))
    return out


def p_golden(wb):
    b = pe.b
    out = []
    B = dict(broker='GoldenRocksAuto', lh_username='GoldenRocksAuto', spreadsheet_url=b.surl('golden'), region='California (SoCal pickup; NorCal delivery available)')
    makes = [('mercedes', 'Mercedes-Benz'), ('pors', 'Porsche'), ('bmw', 'BMW'), ('lexus', 'Lexus'),
             ('audi', 'Audi'), ('vw', 'Volkswagen'), ('toyota', 'Toyota')]
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible': continue
        make = next((v for k, v in makes if ws.title.lower().startswith(k)), None)
        if not make: continue
        rows = b.rows_of(ws)
        hi, cells = b.find_header(rows, [r'^year model', r'^msrp$', r'payment'])
        if hi is None: continue
        title = next((b.cell_str(c) for r in rows[:hi] for c in r if b.cell_str(c) and re.search(r'lease deal', b.cell_str(c), re.I)), None)
        cm, cms, ct = b.col(cells, r'^year model'), b.col(cells, r'^msrp$'), b.col(cells, r'^term$')
        cp = b.col(cells, r'^pre tax payment$|^monthly payment$|^payment$')
        if cp is None: continue
        cd, cf = b.col(cells, r'^das$'), b.col(cells, r'^broker fee$')
        extra_cols = [j for j, c in enumerate(cells) if c in ('color', 'option', 'options')]
        requirements = [re.sub(r'\s+', ' ', b.cell_str(c)) for r in rows[:hi] for c in r
                        if b.cell_str(c) and 'required' in b.cell_str(c).lower()]
        unit = 'Loaner' if re.search(r'lonaer|loaner', ws.title, re.I) else 'New'
        previous = None
        for i in range(hi + 1, len(rows)):
            r = rows[i] + [None] * 15
            name = b.cell_str(r[cm])
            payv = r[cp]
            if name and payv is None and not b.cell_str(r[ct]):
                if re.search(r'loaner', name, re.I): unit = 'Loaner'
                elif re.search(r'demo', name, re.I): unit = 'Demo'
                elif re.search(r'^new\b', name, re.I): unit = 'New'
                previous = None
                continue
            if not name and not (previous and b.cell_str(r[ct]) and payv is not None): continue
            if payv is None: continue
            flags = []
            pay = amount(payv, flags, 'payment')
            tm = re.fullmatch(r'(\d{2})\s*m(?:o|onths?)?\s*/\s*([\d.]+)\s*k', b.cell_str(r[ct]) or '', re.I)
            term = int(tm.group(1)) if tm else None
            miles = int(float(tm.group(2))*1000) if tm else None
            if name:
                model = re.sub(r'\s+', ' ', b.strip_year(name))
                model = re.sub(r'^' + re.escape(make.split('-')[0]) + r'\s+', '', model, flags=re.I)
                trim = None
                # Legitimate AMG names end in their numeric designation; keep the full name split across model and trim.
                amg = re.fullmatch(r'(AMG\s+)?(GLE|GLS|GLC|SL|S|C|E)\s+(63|53|43)', model, re.I)
                if amg and make == 'Mercedes-Benz':
                    model = ' '.join(x for x in [(amg.group(1) or '').strip(), amg.group(2)] if x)
                    trim = amg.group(2) + ' ' + amg.group(3)
                ms = b.cell_str(r[cms])
                msrp = approx = None
                if isinstance(r[cms], (int, float)):
                    msrp, approx = int(r[cms]), 'N'
                elif ms:
                    mm = re.fullmatch(r'\$?\s*(\d+(?:\.\d+)?)\s*k', ms, re.I)
                    if mm:
                        msrp, approx = int(round(float(mm.group(1))*1000)), 'Y (rounded, "k" in sheet)'
                    else:
                        msrp = integer(amount(ms, flags, 'MSRP'))
                        approx = 'N' if msrp else None
                previous = dict(year=b.year_of(name), model=model, trim=trim, ms=ms, msrp=msrp, approx=approx,
                                notes=[f'{cells[j].capitalize()}: {re.sub(chr(10), " ", b.cell_str(r[j]))}' for j in extra_cols if b.cell_str(r[j])])
            else:
                # Alternate-term continuation row directly below the vehicle; only reuse vehicle identity.
                pass
            das = integer(amount(r[cd], flags, 'DAS')) if cd is not None else None
            fee = b.num(r[cf]) if cf is not None else None
            sold = is_sold(r)
            notes = list(previous['notes'] if name else ['Alternate term listed below the same vehicle']) + requirements
            if sold: notes.append('SOLD (per sheet)')
            out.append(b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=title,
                unit_type_status=unit + (' - Sold' if sold else ''), year=previous['year'], make=make,
                model=previous['model'], trim_description=previous['trim'],
                msrp_as_listed=previous['ms'], msrp_usd=previous['msrp'], msrp_approx=previous['approx'],
                monthly_payment_usd=pay, payment_basis='Pre-tax' if 'pre tax' in cells[cp] else 'As listed in sheet',
                due_at_signing_as_listed=b.cell_str(r[cd]) if cd is not None else None, das_usd=das,
                term_mo=term, miles_yr=miles, broker_service_fee=('$'+b.money_str(fee)) if fee else None,
                fee_num=fee, notes=b.join(*notes, *['⚠ '+f for f in flags]), posted_date=month_of(title)))
    return out
