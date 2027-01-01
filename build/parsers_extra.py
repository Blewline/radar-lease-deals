"""Parsers for the brokers added Nov 10, 2026: Autologicx, NYCLIFE, Stellar Auto.
Rebuilt Dec 1, 2026 after the box wipe; regression-tested against the published Nov 10 feed.
Imported by build.py (shares deal(), parse helpers, TODAY, THREADS via the `b` module handle).
Nothing is guessed: unreadable / damaged cells leave the value empty and add a '⚠ reason' to notes,
which validate_and_export.py turns into a rejection."""
import datetime, re, urllib.parse
import openpyxl

b = None  # set by build.py: the build module (for deal, join, cell_str, num, parse_money, TODAY, THREADS ...)

MON = {'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6, 'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12}
TAB_MONTH = re.compile(r'\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\b', re.I)

def tab_month(title):
    """'Volvo OCT' -> '2026-10'; 'Maybach' etc. never match (word boundary + whole month token only)."""
    m = TAB_MONTH.search(title or '')
    if not m: return None
    mo = MON[m.group(1).lower()[:3]]
    T = b.TODAY
    y = T.year if mo <= T.month else T.year - 1
    return f'{y}-{mo:02d}'

def stale(month):
    """older than the previous month relative to the run date"""
    if not month: return False
    T = b.TODAY; py, pm = (T.year, T.month - 1) if T.month > 1 else (T.year - 1, 12)
    return month < f'{py}-{pm:02d}'

def thread_date(user, keywords, month=None):
    """latest post (PT date) by `user` in forum threads whose title mentions any keyword (and, if given, the tab month)."""
    best = None
    for tid, t in b.THREADS.items():
        if (t.get('op') or '').lower() != user.lower(): continue
        title = (t.get('title') or '').lower()
        if keywords and not any(k in title for k in keywords): continue
        for u, ts, _ in t.get('posts', []):
            if u.lower() != user.lower(): continue
            dt = datetime.datetime.fromisoformat(ts.replace('Z', '+00:00')) - datetime.timedelta(hours=8)
            if dt.date() > b.TODAY: continue
            if best is None or dt > best: best = dt
    return best.date().isoformat() if best else None

def calc_params(url):
    if not url or 'leasehackr.com' not in url or 'calculator' not in url: return None
    q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
    def g(k):
        try: return float(q[k][0])
        except (KeyError, ValueError, IndexError): return None
    return {'msrp': g('msrp'), 'months': g('months'), 'miles': g('miles'), 'pretax': g('pretax_monPmt'), 'das': g('lease_das'), 'msd': g('msd')}

def row_links(ws_f, ws_v, i):
    """hyperlink targets in sheet row i (1-based): cell hyperlinks + =HYPERLINK() formulas."""
    out = {}
    for ws in (ws_v, ws_f):
        if ws is None: continue
        for c in ws[i]:
            u = None
            if c.hyperlink is not None and c.hyperlink.target: u = c.hyperlink.target
            elif isinstance(c.value, str) and c.value.upper().startswith('=HYPERLINK('):
                m = re.search(r'HYPERLINK\(\s*"([^"]+)"', c.value, re.I); u = m.group(1) if m else None
            if u: out.setdefault(c.column - 1, u)
    return out

def calc_mismatch(link, term, miles, msrp, msrp_lb=False, tol=0.03):
    """list of 'term X vs link Y' style disagreements (empty if consistent)."""
    if not link: return []
    out = []
    if term and link['months'] and int(link['months']) != term: out.append(f'term {term} vs link {int(link["months"])}')
    if miles and link['miles'] and int(link['miles']) != miles: out.append(f'miles {miles} vs link {int(link["miles"])}')
    lm = link['msrp']
    if msrp and lm:
        # '$47xxx' lower bound: compare with the bracket midpoint (47,500) at 4% (Nov 10 accepted 47xxx vs a 48,875 link)
        bad = abs(lm - (msrp + 500)) / (msrp + 500) > 0.04 if msrp_lb else abs(lm - msrp) / msrp > tol
        if bad: out.append(f'MSRP {msrp} vs link {int(lm)}')
    return out

def money_fmt(v):
    return f'${int(v):,}' if float(v).is_integer() else f'${v:,.2f}'

CORRUPT = re.compile(r'\d+\s*Mo\s*/\s*[\d.]+\s*K', re.I)   # Autologicx find/replace damage, e.g. '$39Mo/10K9'

# ======================= Autologicx =======================
ALX_MAKE = {'ACURA': 'Acura', 'AUDI': 'Audi', 'BMW': 'BMW', 'CADILLAC': 'Cadillac', 'CHEVY': 'Chevrolet', 'FORD': 'Ford',
            'GENESIS-2026': 'Genesis', 'GENESIS-2027': 'Genesis', 'HONDA': 'Honda', 'HYUNDAI': 'Hyundai', 'INFINITI': 'Infiniti',
            'KIA': 'Kia', 'LR_RR': 'Land Rover', 'MAZDA': 'Mazda', 'NISSAN': 'Nissan', 'SUBARU': 'Subaru', 'TOYOTA': 'Toyota',
            'VW': 'Volkswagen', 'VOLVO': 'Volvo', 'CJDR': None, 'LINCOLN': 'Lincoln', 'LEXUS': 'Lexus', 'GMCHUMMER': 'GMC',
            'PORSCHE': 'Porsche', 'MERCEDES': 'Mercedes-Benz', 'BENZ': 'Mercedes-Benz', 'JEEP': 'Jeep', 'RAM': 'Ram'}
ALX_KEYWORDS = {'CHEVY': ['chevy', 'chevrolet'], 'LR_RR': ['range rover', 'land rover'], 'GENESIS-2026': ['genesis'],
                'GENESIS-2027': ['genesis'], 'VW': ['vw', 'volkswagen'], 'CJDR': ['cjdr', 'jeep'], 'GMCHUMMER': ['gmc', 'hummer']}
CJDR_MAKE = [(r'\b(wrangler|grand cherokee|gladiator|compass|cherokee|wagoneer|renegade)', 'Jeep'), (r'\b(ram|1500|2500|3500)\b', 'Ram'),
             (r'\bpacifica|voyager\b', 'Chrysler'), (r'\b(durango|charger|hornet)\b', 'Dodge')]
# distinctive model names: a row on another make's tab with one of these is a copied block (seen Nov 10: Mazda rows on Audi/VW/Volvo/Lexus tabs)
FOREIGN_MODELS = {'Mazda': r'^(CX-\d0|CX-\d\b|MAZDA ?3|MX-5)', 'Nissan': r'^(ROGUE|SENTRA|ALTIMA|KICKS|PATHFINDER|MURANO|FRONTIER|ARMADA|ARIYA|VERSA)\b',
                  'Toyota': r'^(CAMRY|COROLLA|RAV ?4|TACOMA|TUNDRA|HIGHLANDER|SEQUOIA|4RUNNER)\b', 'Honda': r'^(CIVIC|ACCORD|CR-V|HR-V|PILOT|PASSPORT|ODYSSEY)\b',
                  'Hyundai': r'^(IONIQ|ELANTRA|SONATA|TUCSON|SANTA FE|PALISADE|KONA)\b', 'Kia': r'^(SPORTAGE|SORENTO|TELLURIDE|EV9|EV6|K5|CARNIVAL)\b'}
TERM_OK = re.compile(r'^\s*(\d{2})\s*(?:Mo)?\s*/\s*(\d+(?:\.\d+)?)\s*K?\s*$', re.I)
MSRP_XXX = re.compile(r'^\$?\s*(\d{2,3})\s*[xX]{3}\s*$')

def _alx_hdr(cells):
    low = [re.sub(r'\s+', ' ', str(c)).strip().lower() if c is not None else '' for c in cells]
    if not any(re.match(r'^(year/)?model', c) for c in low): return None
    if not any(re.search(r'term', c) for c in low): return None
    H = {}
    for j, c in enumerate(low):
        if not c: continue
        if re.match(r'^year/model', c): H['ymt'] = j
        elif re.match(r'^model/trim', c) or c == 'model' and 'year' not in H and j == 0: H['mt'] = j
        elif re.match(r'^year', c): H['year'] = j
        elif re.match(r'^model', c): H['model'] = j
        elif re.match(r'^trim', c): H['trim'] = j
        elif re.match(r'^msrp', c): H['msrp'] = j
        elif re.match(r'^term', c): H['term'] = j
        elif re.match(r'^mileage', c): H['mileage'] = j
        elif re.search(r'before tax|pre tax|exclud', c): H['pre'] = j
        elif re.search(r'w/ ?tax|incl\. tax|w/taxes', c): H['with'] = j
        elif re.match(r'^monthly pmt', c): H['monthly'] = j
        elif re.match(r'^(das|due at signing)', c): H['das'] = j; H['das_first'] = '1st' in c
        elif re.match(r'^concierge', c): H['fee'] = j
        elif re.match(r'^(notes|additional rebates|rebates?|bd|code)$', c): H.setdefault('notes', []).append(j)
        elif re.match(r'^deal link', c): H['link'] = j
    if 'model' in H and 'year' not in H and H['model'] == 0: H['mt'] = H.pop('model')
    return H

def _alx_split_name(s):
    """'2026 - IONIQ 9 S RWD' / '26 Sentra SV' / 'BRONCO SPORT-BIG BEND' -> (year|None, first line, extra lines)"""
    lines = [l.strip() for l in str(s).split('\n') if l.strip()]
    if not lines: return None, None, []
    first, rest = lines[0], []
    for l in lines[1:]:   # wrapped trim text joins the name; 'w/...' package notes and 'SPECIAL EDITION' go to notes
        if re.match(r'^(w/|special edition)', l, re.I) or rest: rest.append(l)
        else: first = f'{first} {l}'
    lines = [first] + rest
    m = re.match(r"^'?(20(2[3-9])|2[3-9])\s*(-\s*)?\s+(.*)$", first) or re.match(r"^'?(20(2[3-9]))\s*-\s*(.*)$", first)
    y = None
    if m:
        g = m.group(1); y = int(g) if len(g) == 4 else 2000 + int(g)
        first = m.groups()[-1].strip()
    return y, first, lines[1:]

def p_alx(wb):
    out = []
    B = dict(broker='Autologicx', lh_username='Autologicx', spreadsheet_url=b.surl('alx'), region=None)
    wbf = openpyxl.load_workbook(wb._path, data_only=False) if getattr(wb, '_path', None) else None
    for ws in wb.worksheets:
        if ws.title not in ALX_MAKE: continue
        rows = b.rows_of(ws); wsf = wbf[ws.title] if wbf else None
        status = None; topnote = ''
        for r in rows[:12]:
            for c in r:
                s = b.cell_str(c) or ''
                if re.fullmatch(r'[A-Z ]*(UPDATED|UPDATES PENDING|PENDING UPDATES|PRICING PENDING)[A-Z ]*', s.strip()): status = s.strip()
                if 'QUOTES ARE BASED' in s: topnote = s
        kw = ALX_KEYWORDS.get(ws.title, [ws.title.lower()])
        posted = thread_date('Autologicx', kw) or thread_date('Autologicx', None)
        tabmake = ALX_MAKE[ws.title]
        H = None; hint = None; region_sfx = None
        for i, r in enumerate(rows):
            r = list(r) + [None] * 16
            nonempty = [(j, b.cell_str(c)) for j, c in enumerate(r) if b.cell_str(c)]
            h = _alx_hdr(r)
            if h: H = h; hint = None; continue
            if len(nonempty) == 1 and re.search(r'PRICING (FOR|OUTSIDE)|QUOTES BELOW', nonempty[0][1]):
                region_sfx = re.sub(r'\s+', ' ', nonempty[0][1].split('\n')[0]).strip(); continue
            if not H: continue
            g = lambda k: r[H[k]] if k in H else None
            # name
            if 'ymt' in H or 'mt' in H:
                raw = g('ymt') if 'ymt' in H else g('mt')
                if not b.cell_str(raw): continue
                y, model, extra = _alx_split_name(raw); trim = None
            else:
                yv = g('year'); model = b.cell_str(g('model'))
                if not model: continue
                y = int(yv) if isinstance(yv, (int, float)) and 2015 <= yv <= 2030 else None
                if y is None and b.cell_str(yv): continue   # text in year column = label/header row
                lines = [l.strip() for l in model.split('\n') if l.strip()]; model, extra = lines[0], lines[1:]
                trim = b.cell_str(g('trim'))
            if not model or re.match(r'^(conquest|loyalty|note|\*)', model, re.I): continue
            if tabmake: model = re.sub(r'^(' + re.escape(tabmake) + r'|' + re.escape(ws.title.split('-')[0].replace('_', ' ')) + r')\s+', '', model, flags=re.I).strip()
            pay_cells = {k: g(k) for k in ('with', 'monthly', 'pre') if k in H}
            msrp_c = g('msrp')
            nums = {k: v for k, v in pay_cells.items() if isinstance(v, (int, float))}
            texts = {k: b.cell_str(v) for k, v in pay_cells.items() if isinstance(v, str) and v.strip()}
            sold = any(re.fullmatch(r'sold([ -]out)?', t, re.I) for t in texts.values())
            corrupt_pay = {k: t for k, t in texts.items() if CORRUPT.search(t)}
            # label rows: no MSRP and no payment at all (e.g. '25 Sentra' above its trims)
            if not b.cell_str(msrp_c) and not nums and not sold and not corrupt_pay:
                if y: hint = (y, re.sub(r'\s+', ' ', str(raw if ('ymt' in H or 'mt' in H) else model)).strip())
                continue
            if not nums and not sold and not corrupt_pay: continue   # INQUIRY FORM / LOCATE ONLY / blank
            flags = []
            for k, t in corrupt_pay.items(): flags.append(f'corrupted amount "{t}" in source sheet (not guessed)')
            if 'with' in nums: pay, basis = nums['with'], 'Incl. NY/NJ tax & fees (per sheet)'
            elif 'monthly' in nums:
                pay = nums['monthly']
                basis = 'As listed ("Monthly Pmt"); sheet says quotes include taxes' if re.search(r'TAX', topnote) else 'As listed ("Monthly Pmt")'
            elif 'pre' in nums: pay, basis = nums['pre'], 'Pre-tax (per sheet)'
            else: pay, basis = None, None
            if 'pre' in nums and 'with' in nums and nums['pre'] > nums['with']:
                flags.append(f'pre-tax payment ${b.money_str(nums["pre"])} is higher than with-tax ${b.money_str(nums["with"])} (inconsistent cells)')
            # MSRP
            ms = b.cell_str(msrp_c); msrp = None; approx = None; lb = False
            if isinstance(msrp_c, (int, float)): msrp, approx = int(msrp_c), 'N'
            elif ms:
                m = MSRP_XXX.match(ms)
                if CORRUPT.search(ms): flags.append(f'corrupted MSRP cell "{ms}" in source sheet (not guessed)')
                elif m: msrp, approx, lb = int(m.group(1)) * 1000, 'Y (lower bound, "xxx" in sheet)', True
                elif re.fullmatch(r'\$?\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?', ms):
                    # Exact MSRP written as well-formed text, e.g. '$41,495'.
                    msrp, approx = int(round(float(ms.replace('$', '').replace(',', '').strip()))), 'N'
                else: flags.append(f'malformed MSRP "{ms}" in source sheet (not guessed)')
            # term / miles
            tt = b.cell_str(g('term')) or ''; term = miles = None
            tm = TERM_OK.match(tt)
            if tm: term, miles = int(tm.group(1)), int(float(tm.group(2)) * 1000)
            elif tt: flags.append(f'malformed term/miles "{tt}" in source sheet (not guessed)')
            if 'mileage' in H and miles:
                mv = b.num(g('mileage'))
                if mv is not None and mv < 1000: mv *= 1000
                if mv and int(mv) != miles:
                    flags.append(f'conflicting mileage in sheet: term says {miles:,}/yr, Mileage column says {int(mv):,}')
            # DAS
            dc = g('das'); das = None; das_l = None; first_only = False
            if 'das' in H and dc is not None:
                if isinstance(dc, (int, float)):
                    if pay is not None and (H.get('das_first') and dc == pay or dc == pay):
                        das_l, first_only = f'${b.money_str(dc)} (1st month only, per sheet)', True
                    else: das, das_l = dc, money_fmt(dc)
                else:
                    s = b.cell_str(dc)
                    if CORRUPT.search(s): flags.append(f'corrupted DAS cell "{s}" in source sheet (not guessed)')
                    elif not re.fullmatch(r'sold([ -]out)?|deal link|calc', s, re.I):
                        das_l = re.sub(r'\s+', ' ', s)
                        m = re.search(r'DAS\s*=\s*\$\s*([\d,]+)\s*$', das_l)
                        if m: das = float(m.group(1).replace(',', ''))
            # fee
            fc = g('fee'); fee = None; fee_num = None; notes_extra = []
            if isinstance(fc, (int, float)): fee_num = fc; fee = f'${int(fc)} concierge fee'
            elif b.cell_str(fc) and CORRUPT.search(b.cell_str(fc)):
                notes_extra.append(f'Concierge fee cell is corrupted in sheet ("{b.cell_str(fc)}"); fee not shown')
            # make
            make = tabmake
            if ws.title == 'CJDR': make = next((mk for pat, mk in CJDR_MAKE if re.search(pat, model, re.I)), None)
            for mk, pat in FOREIGN_MODELS.items():
                if make and mk != make and re.match(pat, model, re.I):
                    flags.append(f'"{model}" is a {mk} model on the {ws.title.title() if ws.title != "VW" else "Volkswagen"} tab (copied cells in sheet)')
            # calculator link
            links = row_links(wsf, ws, i + 1)
            lk = next((calc_params(u) for u in links.values() if calc_params(u)), None)
            mm = calc_mismatch(lk, term, miles, msrp, msrp_lb=lb)
            if mm: flags.append('row disagrees with its own calculator link (' + ', '.join(mm) + ')')
            if status and re.search(r'PENDING', status): flags.append(f'tab "{ws.title}" is marked "{status}" by the broker (pricing not current)')
            notes = [re.sub(r'\s+', ' ', b.cell_str(r[j])) for j in H.get('notes', []) if b.cell_str(r[j]) and b.cell_str(r[j]).upper() not in ('N/A', 'NA')]
            unit = 'Demo' if re.search(r'\bdemo\b', ' '.join([model] + extra), re.I) else 'New'
            if sold: unit += ' - Sold'
            d = b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=status, unit_type_status=unit, year=y, make=make,
                       model=re.sub(r'\s+', ' ', model).strip(), trim_description=trim, msrp_as_listed=ms, msrp_usd=msrp, msrp_approx=approx,
                       monthly_payment_usd=pay if not corrupt_pay.get('with' if 'with' in H else 'monthly') else None,
                       payment_basis=basis, due_at_signing_as_listed=das_l, das_usd=das, das_first_only=first_only, fee_num=fee_num,
                       term_mo=term, miles_yr=miles, broker_service_fee=fee,
                       notes=b.join(*extra, *notes, *notes_extra, 'SOLD (per sheet)' if sold else None, *['⚠ ' + f for f in flags]),
                       posted_date=posted)
            d['region'] = 'NY, NJ, CT, PA' + (f' ({region_sfx})' if region_sfx else '')
            if y is None and hint: d['_year_hint'] = hint
            out.append(d)
    return out

# ======================= NYCLIFE =======================
NYC_MAKE = [('bmw', 'BMW'), ('audi', 'Audi'), ('mercedes', 'Mercedes-Benz'), ('benz', 'Mercedes-Benz'), ('volvo', 'Volvo'), ('infiniti', 'Infiniti'),
            ('lexus', 'Lexus'), ('porsche', 'Porsche'), ('land rover', 'Land Rover'), ('polestar', 'Polestar'), ('genesis', 'Genesis'), ('acura', 'Acura')]

def p_nyc(wb):
    out = []
    B = dict(broker='NYCLIFE (nyclife)', lh_username='nyclife', spreadsheet_url=b.surl('nyc'), region='NY, NJ, PA, CT')
    wbf = openpyxl.load_workbook(wb._path, data_only=False) if getattr(wb, '_path', None) else None
    for ws in wb.worksheets:
        low = ws.title.lower()
        make = next((m for k, m in NYC_MAKE if k in low), None)
        if not make: continue
        rows = b.rows_of(ws); wsf = wbf[ws.title] if wbf else None
        mon = tab_month(ws.title); is_stale = stale(mon)
        kw = [make.lower().split('-')[0]]
        posted = (thread_date('nyclife', kw) if mon and not is_stale else None) or mon
        if posted and len(posted) == 10 and mon and posted[:7] != mon: posted = mon if posted[:7] < mon else posted
        hi = next((i for i, r in enumerate(rows) if any(b.cell_str(c) == 'Year:' for c in r)), None)
        if hi is None: continue
        hdr = [re.sub(r'\s+', ' ', b.cell_str(c) or '').lower() for c in rows[hi]] + [''] * 20
        col = lambda pat: next((j for j, c in enumerate(hdr) if re.search(pat, c)), None)
        cy, cmo, cpay, cms, cte = col(r'^year'), col(r'^model'), col(r'before tax'), col(r'^msrp'), col(r'^term')
        cdi, cfee, copt = col(r'^discount'), col(r'^broker fee'), col(r'^options')
        clinks = [j for j, c in enumerate(hdr) if 'leasehackr calculator' in c]
        tabnote = 'MSDs included in all deals (per sheet)' if any('msds included' in c for c in hdr) else None
        tiers = None; section = 'New'; secnote = None
        for i in range(hi + 1, len(rows)):
            r = list(rows[i]) + [None] * 20
            cells = [b.cell_str(c) for c in r]
            if any(c and re.match(r'corporate', c, re.I) for c in cells):
                t = {}
                for j, c in enumerate(cells):
                    if not c: continue
                    cl = c.lower()
                    if j < (min(clinks) if clinks else 99):
                        if cl.startswith('corporate'): t.setdefault('corp', j)
                        elif cl.startswith('loyalty incl'): t['loy'] = j
                        elif cl.startswith('non'): t['non'] = j
                    elif cl.startswith('loyalty') and 'loy' in t: t['loylink'] = j
                tiers = t; continue
            c0 = cells[cy] or ''
            if not isinstance(r[cy], (int, float)):
                if re.match(r'^demo', c0, re.I): section = 'Demo'; secnote = None
                elif re.match(r'^new', c0, re.I): section = 'New'; secnote = None
                if re.match(r'^(demo|new)', c0, re.I):
                    extra = [c for j, c in enumerate(cells) if c and j != cy and not re.match(r'before tax', c, re.I)]
                    msd = next((c for c in extra if re.search(r'msd', c, re.I)), None)
                    secnote = f'{msd} (per sheet)' if msd else None
                continue
            y = int(r[cy]); model = cells[cmo]
            if not model: continue
            model = re.sub(r'^' + re.escape(make.split('-')[0]) + r'\s+', '', re.sub(r'\s+', ' ', model).strip(), flags=re.I)
            flags = []; notes = []
            pcol = tiers['loy'] if tiers and 'loy' in tiers else cpay
            pv = r[pcol]
            pay = None; sold = False
            if isinstance(pv, (int, float)): pay = pv
            else:
                s = cells[pcol] or ''
                if re.fullmatch(r'-?\s*sold( out)?\s*-?', s, re.I): sold = True
                elif re.fullmatch(r'pending', s, re.I): flags.append('payment marked "pending" in sheet')
                elif s: flags.append(f'no lease payment ("{s}")')
            if tiers and 'loy' in tiers:
                tv = {k: r[tiers[k]] for k in ('corp', 'loy', 'non') if k in tiers}
                if section == 'Demo' and any(isinstance(v, str) and re.search(r'sold|pending', v, re.I) for v in tv.values()):
                    flags.append('demo unit marked sold/pending in one of its price columns'); sold = True
                tn = {k: v for k, v in tv.items() if isinstance(v, (int, float))}
                if len(tn) == 3 and not (tn['corp'] <= tn['loy'] <= tn['non']):
                    flags.append(f'pricing tiers out of order (corporate {float(tn["corp"])}, loyalty {float(tn["loy"])}, non-loyalty {float(tn["non"])}): cells cannot be verified')
                if 'corp' in tn: notes.append(f'Corporate pricing: ${b.money_str(tn["corp"])}/mo')
                if 'non' in tn: notes.append(f'Non-loyalty: ${b.money_str(tn["non"])}/mo')
                basis = 'Pre-tax, BMW loyalty included ("Loyalty Incl" column; broker fee not included)'
            else:
                basis = 'Pre-tax ("Monthly Before Tax"; broker fee not included)'
            msrp = int(r[cms]) if isinstance(r[cms], (int, float)) else None
            tt = cells[cte] or ''; tm = re.match(r'^(\d{2})\s*/\s*([\d.]+)\s*k$', tt, re.I)
            term, miles = (int(tm.group(1)), int(float(tm.group(2)) * 1000)) if tm else (None, None)
            if tt and not tm: flags.append(f'malformed term/miles "{tt}" in source sheet (not guessed)')
            if cdi is not None and isinstance(r[cdi], (int, float)) and 0 < r[cdi] < 1: notes.append(f'Discount {r[cdi] * 100:.2f}% off MSRP')
            if copt is not None and cells[copt]: notes.append(re.sub(r'\s+', ' ', cells[copt]))
            links = row_links(wsf, ws, i + 1)
            lcol = tiers.get('loylink') if tiers and 'loylink' in tiers else (clinks[0] if clinks else None)
            lk = calc_params(links.get(lcol)) if lcol is not None else None
            if lk is None: lk = next((calc_params(u) for u in links.values() if calc_params(u)), None)
            mm = calc_mismatch(lk, term, miles, msrp)
            if mm: flags.append('row disagrees with its own calculator link (' + ', '.join(mm) + ')')
            if is_stale: flags.append(f'stale tab "{ws.title}" (monthly program older than last month)')
            fee = r[cfee] if cfee is not None else None
            d = b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=ws.title, unit_type_status=section + (' - Sold' if sold else ''),
                       year=y, make=make, model=model, msrp_as_listed=b.cell_str(r[cms]), msrp_usd=msrp, msrp_approx='N' if msrp else None,
                       monthly_payment_usd=pay, payment_basis=basis, term_mo=term, miles_yr=miles,
                       broker_service_fee=f'${int(fee)}' if isinstance(fee, (int, float)) else b.cell_str(fee),
                       notes=b.join(*notes, tabnote if section == 'New' or tiers else None, secnote, 'SOLD (per sheet)' if sold else None,
                                    *['⚠ ' + f for f in flags]),
                       posted_date=posted)
            out.append(d)
    return out

# ======================= Stellar Auto =======================
STL_MAKE = [('volvo', 'Volvo'), ('mazda', 'Mazda'), ('nissan', 'Nissan'), ('infiniti', 'Infiniti'), ('benz', 'Mercedes-Benz'), ('mercedes', 'Mercedes-Benz'),
            ('polestar', 'Polestar'), ('lexus', 'Lexus'), ('bmw', 'BMW'), ('acura', 'Acura'), ('genesis', 'Genesis'), ('kia', 'Kia'), ('hyundai', 'Hyundai')]

def p_stl(wb):
    out = []
    B = dict(broker='Stellar Auto (stellarauto)', lh_username='stellarauto', spreadsheet_url=b.surl('stl'),
             region='NY, NJ, CT (local delivery); ships nationwide',
             payment_basis='Pre-tax monthly; NJ tax, inception fees & full MSDs paid at signing (per sheet + calculator link)')
    wbf = openpyxl.load_workbook(wb._path, data_only=False) if getattr(wb, '_path', None) else None
    for ws in wb.worksheets:
        low = ws.title.lower()
        if 'not in use' in low or 'not use' in low or 'target' in low: continue   # 'DEC TARGETS' = broker's working targets, not live offers
        make = next((m for k, m in STL_MAKE if re.search(r'\b' + k + r'\b', low)), None)
        if not make: continue
        rows = b.rows_of(ws); wsf = wbf[ws.title] if wbf else None
        mon = tab_month(ws.title); is_stale = stale(mon)
        posted = (thread_date('stellarauto', [make.lower().split('-')[0]]) if mon and not is_stale else None)
        if not posted or (mon and posted[:7] < mon): posted = mon
        hi = next((i for i, r in enumerate(rows) if any(b.cell_str(c) == 'INVENTORY' for c in r) and any(b.cell_str(c) == 'MODEL' for c in r)), None)
        if hi is None: continue
        hdr = [(b.cell_str(c) or '').upper() for c in rows[hi]] + [''] * 20
        col = lambda pat: next((j for j, c in enumerate(hdr) if re.search(pat, c)), None)
        ci, cy, cmo, ctr, cms, cdi, cpa = col('^INVENTORY'), col('^YEAR'), col('^MODEL'), col('^TRIM'), col(r'^(APPROX\.?\s*)?MSRP'), col('^DISC'), col('^PAYMENT')
        cnl, cdas, cloy, ccq, cco, cte, cms_d, cno = col(r'^NO LOY'), col('^DUE AT'), col('LOY'), col('^CONQUEST'), col('^(COSTCO|FLEET)'), col('^TERM'), col('^MSDS'), col('^NOTES')
        if cloy == cnl: cloy = next((j for j, c in enumerate(hdr) if 'LOY' in c and j != cnl), None)
        for i in range(hi + 1, len(rows)):
            r = list(rows[i]) + [None] * 20
            cells = [b.cell_str(c) for c in r]
            if not isinstance(r[cy], (int, float)): continue
            # Dec 15: Stellar's Nissan tab has per-car calculator blocks below the deal table (MONTHS | MILES/YR | MSRP ...);
            # their 2nd cell (10000 mi/yr) was read as a model year. Only rows whose year cell is a real model year are deals.
            if not (2000 <= r[cy] <= 2100): continue
            model = cells[cmo]
            if not model: continue
            inv = (cells[ci] or '').strip().upper()
            pv = r[cpa]; pay = pv if isinstance(pv, (int, float)) else None
            sold = inv == 'SOLD'
            if pay is None and not sold: continue
            flags = []; notes = []
            if inv == 'NA': flags.append('inventory column says NA (= none available, per sheet legend)')
            elif inv == 'LOW': notes.append('Low inventory (per sheet)')
            elif inv and inv not in ('SOLD', 'AVAIL', 'AVAILABLE', 'IN STOCK'): flags.append(f'unclear inventory status "{cells[ci].strip()}" in sheet')
            msrp = int(r[cms]) if isinstance(r[cms], (int, float)) else None
            tt = cells[cte] or ''; tm = re.match(r'^(\d{2})\s*/\s*([\d.]+)\s*k$', tt, re.I)
            term, miles = (int(tm.group(1)), int(float(tm.group(2)) * 1000)) if tm else (None, None)
            if tt and not tm: flags.append(f'malformed term/miles "{tt}" in source sheet (not guessed)')
            links = row_links(wsf, ws, i + 1)
            lk = next((calc_params(u) for u in links.values() if calc_params(u)), None)
            das = das_l = None
            if lk:
                mm = calc_mismatch(lk, term, miles, msrp)
                if mm: flags.append('row disagrees with its own calculator link (' + ', '.join(mm) + ')')
                if pay is not None and lk['pretax'] is not None and lk['pretax'] != pay:
                    if abs(lk['pretax'] - pay) <= 10: notes.append(f'Calculator link shows ${b.money_str(lk["pretax"])}/mo pre-tax')
                    else: flags.append(f'payment ${b.money_str(pay)} vs its calculator link ${b.money_str(lk["pretax"])}/mo pre-tax (cannot verify)')
                if lk['das'] is not None:
                    das = int(lk['das']); das_l = f'${das:,} (from sheet\'s LH calculator link: tax, fees & MSDs upfront)'
            dv = r[cdi] if cdi is not None else None
            if isinstance(dv, (int, float)) and 0 < dv < 1: notes.append(f'Discount {dv * 100:.1f}% off MSRP')
            for c, lab in ((cloy, 'loyalty'), (ccq, 'conquest'), (cco, hdr[cco].lower() if cco is not None else '')):
                if c is not None and isinstance(r[c], (int, float)) and r[c] > 0: notes.append(f'{lab} ${int(r[c]):,} included')
            if cnl is not None and isinstance(r[cnl], (int, float)): notes.append(f'Without loyalty: +${b.money_str(r[cnl])}/mo')
            if cms_d is not None and isinstance(r[cms_d], (int, float)) and r[cms_d] > 0: notes.append(f'{int(r[cms_d])} MSDs (refundable) in DAS')
            if cno is not None and cells[cno]: notes.append(re.sub(r'\s+', ' ', cells[cno]))
            if is_stale: flags.append(f'stale tab "{ws.title}" (monthly program older than last month)')
            d = b.deal(**B, source_tab=ws.title, tab_updated_per_sheet=ws.title, unit_type_status='New' + (' - Sold' if sold else ''),
                       year=int(r[cy]), make=make, model=re.sub(r'\s+', ' ', model).strip(), trim_description=re.sub(r'\s+', ' ', cells[ctr] or '').strip() or None,
                       msrp_as_listed=cells[cms], msrp_usd=msrp, msrp_approx=(('Y (header says "APPROX. MSRP")' if 'APPROX' in hdr[cms] else 'N') if msrp else None), monthly_payment_usd=pay,
                       due_at_signing_as_listed=das_l, das_usd=das, term_mo=term, miles_yr=miles,
                       notes=b.join(*notes, 'SOLD (per sheet)' if sold else None, *['⚠ ' + f for f in flags]), posted_date=posted)
            out.append(d)
    return out
