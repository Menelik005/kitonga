"""Local RLT preview. Source workbooks stay on this computer."""
from collections import Counter, defaultdict
from datetime import date, timedelta
from functools import lru_cache
from pathlib import Path
import calendar
import csv
import hashlib
import io
import json
import math
import os
import re

from cost_gl import summarize_cost_gl
from fob_job_view import fob_workbook_rows

import openpyxl
from pptx import Presentation

ROOT = Path(__file__).resolve().parent
REVENUE = {'7100501', '7100300', '7100301'}
WAREHOUSES = ('TPA', 'AZIMIO', 'MOFED')
BILLING_PATH = Path('/etc/secrets/commodity-billing.csv') if os.environ.get('RENDER') == 'true' else ROOT / 'commodity-billing.csv'
COMMODITY_ROWS = []
if BILLING_PATH.is_file():
    with BILLING_PATH.open(newline='', encoding='utf-8') as billing_file:
        COMMODITY_ROWS = list(csv.DictReader(billing_file))
COMMODITY_BILLING = {row['Commodity']: row['Billing Type'] for row in COMMODITY_ROWS}
COMMODITY_COLUMNS = ('Commodity', 'Billing Type', 'Service', 'Type')
BILLING_UNITS = {'Tons': 'Billed tonne', 'Container': 'Billed container'}
RATE_SECRET = Path('/etc/secrets/rates.json')
def with_bagging_account(rates):
    legacy = ['MOFED', 'SULPHUR', '', 'Bagging labour', 'TZS', 'Bag']
    return [[*row[:2], '6360005', *row[3:]] if row[:6] == legacy else row for row in rates]

RATE_TEMPLATE = with_bagging_account(json.loads((ROOT / 'rates.json').read_text()))
RATES = RATE_TEMPLATE
if os.environ.get('RENDER') == 'true' and RATE_SECRET.is_file():
    RATES = with_bagging_account(json.loads(RATE_SECRET.read_text()))
    if [row[:6] for row in RATES] != [row[:6] for row in RATE_TEMPLATE]:
        raise RuntimeError('Hosted rates must match the app rate template.')

def string(v):
    return str(v or '').strip()

def num(v):
    try:
        value = float(str(v).replace(',', ''))
        return value if math.isfinite(value) else None
    except (ValueError, TypeError):
        return None

def warehouse(v):
    v = string(v).upper()
    for key, aliases in {'TPA': ('TPA',), 'AZIMIO': ('AZIMIO',), 'MOFED': ('MOFED', 'ZAMCARGO'), 'UDA': ('UDA', 'BANDARI')}.items():
        if any(re.search(r'\b' + part + r'\b', v) for part in aliases):
            return key
    return v or 'Unallocated'

@lru_cache(maxsize=6)
def read_workbook(path, kind, modified):
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    needed = ('GL Date', 'Amount BC2') if kind == 'gl' else ('JOB Number', 'Offloaded (t)')
    try:
        for tab in book:
            report_range = None
            for row in tab.iter_rows(max_row=35, values_only=True):
                if all(h in row for h in needed):
                    return collect(tab, needed, kind), report_range
                if kind == 'gl':
                    for value in row:
                        match = re.search(r'GL Date equals Custom\s*\((\d{4}[-/]\d{2}[-/]\d{2})\s+to\s+(\d{4}[-/]\d{2}[-/]\d{2})\)', string(value), re.I)
                        if match:
                            report_range = tuple(day.replace('/', '-') for day in match.groups())
        raise ValueError(f'{Path(path).name} is missing the {kind.upper()} report headers.')
    finally:
        book.close()

def collect(tab, needed, kind):
    fields = {
        'gl': ['GL Date','GL Account Number: GL Account Number','Job File: JOB Number','Job File: Warehouse: Location Name',
               'Commodity: Product Name','Quantity','Amount BC2','Description','Expense: Expense #',
               'Project: Project Name','GL Account Number: Category Type','GL Account Number: Category',
               'Invoice Instruction: Invoice Instructions #'],
        'fob': ['JOB Number','Warehouse: Location Name','Commodity: Product Name','Method','Offloaded (t)','Total Containers','Last Offloading Date','Client: Account Name','Producer: Account Name','Status','Created Date','Tonnage Billing','Container Type']
    }[kind]
    rows = iter(tab.values)
    header = next(row for row in rows if all(h in row for h in needed))
    selectors = [header.index(h) if h in header else -1 for h in fields]
    result = []
    for row in rows:
        values = [row[i] if i >= 0 else None for i in selectors]
        if kind == 'gl':
            day, account, job, site, commodity, qty, amount, description, bill, project, category_type, category, invoice = values
            day = string(day)[:10].replace('/', '-')
            if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', day) or num(amount) is None:
                continue
            result.append((day,string(account),string(job).upper(),warehouse(site or project),string(commodity).upper(),
                           num(qty),num(amount),string(description),string(bill),string(category_type),string(category),string(invoice)))
        elif string(values[0]).upper().startswith('JOB'):
            job, site, commodity, method, tonnes, containers, last_offload, *metadata = values
            result.append((string(job).upper(),warehouse(site),string(commodity).upper(),string(method).upper(),num(tonnes),num(containers),string(last_offload)[:10].replace('/','-'),[string(v) for v in metadata]))
    if not result:
        raise ValueError(f'{tab.title} has no usable rows.')
    return result

def read_report(path, kind):
    return read_workbook(str(path), kind, path.stat().st_mtime_ns)

def read(path, kind):
    return read_report(path, kind)[0]

def combine_history(month, ledger, archives):
    """Prefer the working export on overlap and retain repeated lines within a source."""
    counts = Counter()
    history = []
    for source in (ledger, *archives):
        source_counts = Counter()
        for row in source:
            if row[0][:7] >= month:
                continue
            source_counts[row] += 1
            if source_counts[row] > counts[row]:
                history.append(row)
        counts |= source_counts
    return history

def assign_warehouses(rows, choices, exceptions=None):
    occurrences = Counter()
    for row in rows:
        day,account,job,site,_,_,amount,description,_,kind,*_ = row
        if site in WAREHOUSES or kind.lower().replace(' ', '') != 'profitandloss' or not amount:
            yield row
            continue
        fingerprint = hashlib.sha256(json.dumps(row,ensure_ascii=False).encode()).hexdigest()
        occurrences[fingerprint] += 1
        key = f'{fingerprint}-{occurrences[fingerprint]}'
        selected = choices.get(key)
        if selected not in WAREHOUSES:
            selected = None
        if exceptions is not None:
            exceptions.append([day,account,job,site,amount,description,selected,key])
        yield (*row[:3],selected,*row[4:]) if selected else row

def job_invoice_fields(rows, month):
    dates = {}
    for row in rows:
        day, account, job, _, _, _, amount, description, _, _, _, reference = row
        if (day[:7] <= month and job and account in REVENUE and amount < 0 and reference
                and not re.search(r'accru|revers|credit note|reclass|allocat',description,re.I)):
            dates[job] = max(dates.get(job,''),day)
    return dates

def invoice_fields(dates, job, month):
    day = dates.get(job)
    if not day:
        return ['No invoice identified', None, None]
    invoice_month = day[:7]
    status = 'Invoiced in selected month' if invoice_month == month else 'Invoiced in an earlier month'
    return [status,invoice_month,day]

def run(month, ledger, fob_rows, rates, prior_ledger=(), assignments=None):
    rates = with_bagging_account(rates)
    first = date.fromisoformat(month + '-01')
    prior = (first - timedelta(days=1)).isoformat()[:7]
    fob = {}
    issues = []
    for job, *info in fob_rows:
        if job in fob and fob[job] != info:
            issues.append([job,'FOB reconciliation','Conflicting duplicate job records','Review the source job quantities.'])
            fob[job] = None
        else:
            fob[job] = info
    current = [r for r in ledger if r[0].startswith(month)]
    if not current:
        raise ValueError(f'No GL transactions found for {month}.')
    rate_lookup = defaultdict(list)
    for site, product, account, charge, currency, basis, rate in rates:
        rate_lookup[site,account].append((product,charge,currency,basis,rate))
    history = combine_history(month, ledger, prior_ledger)
    assignments = assignments or {}
    exceptions = []
    invoice_dates = job_invoice_fields([*history,*current],month)
    reporting_rows = list(assign_warehouses(current,assignments.get(month,{}),exceptions))
    related = defaultdict(list)
    for r in [*history, *current]:
        if r[2] and (r[1] in REVENUE or r[1].startswith('63')):
            related[r[2],r[1]].append(r)
    by_job = defaultdict(lambda: [0,0])
    pl = defaultdict(lambda: [0,0,0])
    previous = defaultdict(lambda: [0,0,0])
    revenue_checks, reversals, costs = [], [], []
    previous_rows = (row for row in history if row[0][:7]==prior) if prior >= '2026-11' else ()
    for r in assign_warehouses(previous_rows,assignments.get(prior,{})):
        if r[9].lower().replace(' ', '') == 'profitandloss':
            record_pl(previous, r)
    for r in reporting_rows:
        day, account, job, site, product, qty, amount, description, expense, category_type, category, invoice = r
        if category_type.lower().replace(' ', '') == 'profitandloss':
            record_pl(pl,r)
        info = fob.get(job)
        if account in REVENUE and amount:
            by_job[job][0] -= amount
            if not info:
                issues.append([job or 'Unassigned','FOB reconciliation','Handling revenue job missing from FOB export',description])
            else:
                if site != 'Unallocated' and info[0] != 'Unallocated' and site != info[0]:
                    issues.append([job,'FOB reconciliation',f'GL warehouse {site} / FOB warehouse {info[0]}',description])
                if product and info[1] and product != info[1]:
                    issues.append([job,'FOB reconciliation',f'GL commodity {product} / FOB commodity {info[1]}',description])
            check_revenue(revenue_checks, r, info, rate_lookup)
        if account.startswith('63'):
            by_job[job][1] += amount
            if amount and re.search(r'revers',description,re.I) and job:
                evidence = [v for v in related[job,account] if v[0] <= day and v[8] and not re.search(r'accru|revers|prepaid',v[7],re.I)]
                detail = '; '.join(f'{e[0]} expense {e[8]}' for e in evidence[:3])
                reversals.append([job,account,day,amount,'Supplier expense reference found. Verify service period.' if evidence else 'No supplier expense reference found. Verify source history.',detail,description])
    jobs = []
    for job, (revenue, posted) in by_job.items():
        info = fob.get(job)
        if not info or info[2] != 'FOB':
            continue
        site, product, method, tonnes, containers, *_ = info
        jobs.append([job,site,product,method,tonnes,containers,revenue,posted,revenue-posted,posted/tonnes if tonnes else None,posted/containers if containers else None,*invoice_fields(invoice_dates,job,month)])
        if revenue <= 0:
            continue
        for (rate_site, account), values in rate_lookup.items():
            if rate_site != site or account in REVENUE:
                continue
            for scope,charge,currency,basis,rate in values:
                if scope not in ('All',product):
                    continue
                qty = {'Offloaded tonne':tonnes,'Container':containers}.get(basis)
                posted_lines = [v for v in related[job,account] if v[0].startswith(month)]
                supplier = any(v[8] and not re.search(r'accru|revers|prepaid',v[7],re.I) for v in related[job,account] if v[0][:7] <= month)
                reason = 'Pending rate' if rate is None else 'Verify currency conversion' if currency != 'USD' else 'Operational quantity required' if qty is None or qty <= 0 else 'Review posted costs'
                if account == '6340007' and supplier:
                    reason = 'Supplier expense reference exists. Check timing before accruing.'
                expected = rate*qty if rate is not None and qty is not None and qty > 0 else None
                costs.append([job,site,product,account,charge,currency,basis,qty,rate,expected,sum(x[6] for x in posted_lines),reason])
    proposed = []
    components = defaultdict(list)
    for row in costs:
        if row[3]:
            components[row[0], row[3]].append(row)
    for (job, account), rows in components.items():
        first = rows[0]
        posted = first[10]
        expected = sum(row[9] for row in rows) if all(row[5]=='USD' and row[9] is not None for row in rows) else None
        prior_activity = [line for line in related[job, account] if line[0][:7] <= month]
        has_journals = any(re.search(r'accru|revers|prepaid',line[7],re.I) for line in prior_activity)
        if account=='6340007':
            decision = 'Review tracking invoice and reversal history'
        elif expected is None:
            decision = 'Confirm rate, quantity or exchange rate'
        elif posted < 0 or has_journals:
            decision = 'Reconcile existing accruals, reversals or prepayments'
        elif expected > posted + .02:
            decision = 'Potential cost shortfall. Confirm service period and supplier evidence.'
        else:
            continue
        candidate = round(expected-posted,2) if decision.startswith('Potential') else None
        proposed.append([job,first[1],first[2],account,expected,posted,candidate,decision])
    pnl = []
    prior_available = bool(previous)
    for site in WAREHOUSES:
        rev, cost, other = pl[site]
        earlier = previous[site]
        margin = rev-cost-other
        variance = margin-(earlier[0]-earlier[1]-earlier[2]) if prior_available else None
        note = 'November baseline.' if month == '2026-11' else 'Prior month GL unavailable.'
        if variance is not None:
            parts = {'handling and other P&L revenue':rev-earlier[0],'cost of sales':earlier[1]-cost,'other P&L costs':earlier[2]-other}
            term = max(parts,key=lambda k:abs(parts[k]))
            note = f'Largest GL movement: {term} ({parts[term]:+,.2f}). Review job volumes, rate and posting timing.'
        pnl.append([site,rev,cost,other,margin,variance,note])
    fob_issues = [[job, 'FOB reconciliation', 'FOB job has no selected-month handling posting', 'May be open, outside the billing period or missing from the GL.']
                  for job, info in fob.items() if info and info[2]=='FOB' and info[5].startswith(month) and job not in by_job]
    return dict(month=month,through=max(r[0] for r in current),history_from=min(r[0] for r in [*history, *current]),lines=len(current),gl=current,warehouse_issues=exceptions,cost_gl=summarize_cost_gl(month, reporting_rows, fob, rates),
                jobs=sorted(jobs),job_matrix=fob_workbook_rows(sorted(jobs),reporting_rows,fob,rates),pnl=pnl,issues=issues+fob_issues,revenue=revenue_checks,reversals=reversals,costs=costs,proposed=proposed,rates=rates)

def record_pl(rollup, row):
    site, amount, category = row[3],row[6],row[10].lower()
    if site not in WAREHOUSES:
        return
    if 'revenue' in category or row[1].startswith('71'):
        rollup[site][0] -= amount
    elif 'cost of sales' in category or row[1].startswith('63'):
        rollup[site][1] += amount
    else:
        rollup[site][2] += amount

def check_revenue(out, r, info, lookup):
    day,account,job,site,product,qty,amount,description,*_ = r
    options = [(unit,rate) for scope,_,currency,unit,rate in lookup[site,account] if scope in (product,'All') and rate is not None and currency=='USD']
    unit = expected = None
    sulphur_import = account == '7100301' and product == 'SULPHUR'
    sulphur_tonnes = re.search(r'([\d,.]+)\s*(?:MT|TONS?|TONNES?)\b', description, re.I) if sulphur_import else None
    explicit_containers = re.search(r'(?<![\d.])(\d+)\s*(?:[x×*]\s*(?:20|40|45)\s*(?:FT|FEET|FOOT)\b|CONTAINERS?\b)', description, re.I)
    if sulphur_tonnes and not explicit_containers:
        unit = 'Billed tonne'
        qty = num(sulphur_tonnes[1])
        tonne_rates = [rate for basis, rate in options if basis == unit]
        stage = re.search(r'(80|20|100)\s*%', description)
        if qty is not None and len(tonne_rates) == 1:
            expected = round(qty * tonne_rates[0] * (int(stage[1])/100 if stage else 1), 2)
    elif qty and qty > 0 and (not sulphur_import or explicit_containers):
        tonnes, containers = info[3:5] if info else (None, None)
        matches = []
        if qty == containers or (explicit_containers and qty == int(explicit_containers[1])):
            matches.append('Billed container')
        if tonnes and not (sulphur_import and explicit_containers) and abs(qty-tonnes) <= max(1, tonnes*.02):
            matches.append('Billed tonne')
        if len(matches) == 1:
            unit = matches[0]
        elif not matches and not sulphur_import:
            unit = BILLING_UNITS.get(COMMODITY_BILLING.get(' '.join(product.split()).upper()))
            if unit is None and len(options) == 1:
                unit = options[0][0]
        matching_rates = [rate for basis, rate in options if basis == unit]
        if len(matching_rates) == 1:
            expected = round(qty*matching_rates[0],2)
    variance=round(abs(amount)-expected,2) if expected is not None else None
    status='Review billing unit / rate' if expected is None else 'Rate variance' if abs(variance) > 0.10 else 'Matches rate'
    if expected is None and (not options or (unit is not None and not any(basis == unit for basis, _ in options))):
        status = 'No applicable USD rate'
    if re.search(r'accru|revers',description,re.I):
        status='Journal or reversal. Review separately.'
    out.append([job,site,product,account,day,qty,unit,-amount,expected,variance,status,description])


REVENUE_PIVOT_HEADERS = [
    'Job', 'Warehouse', 'Commodity', 'GL', 'Unit', 'Billing quantity',
    'Posted USD', 'Posted USD per unit', 'Expected USD per unit',
    'Billed tonnes', 'Posted USD per tonne', 'Expected USD per tonne',
    'Billed containers', 'Posted USD per container', 'Expected USD per container',
    'Expected USD', 'Variance USD', 'Status',
]


def revenue_pivot(rows):
    groups = {}
    for index, row in enumerate(rows):
        groups.setdefault(row[0] or index, []).append(row)

    def total(lines, column):
        values = [line[column] for line in lines]
        return round(sum(values), 2) if values and all(value is not None for value in values) else None

    def quantity_and_rates(lines):
        quantity = sum(line[5] for line in lines) if lines and all(line[5] is not None for line in lines) else None
        posted, expected = total(lines, 7), total(lines, 8)
        return [quantity, posted / quantity if quantity and posted is not None else None,
                expected / quantity if quantity and expected is not None else None]

    output = []
    for lines in groups.values():
        labels = [', '.join(dict.fromkeys(str(line[col]) for line in lines if line[col])) for col in (1, 2, 3)]
        units = {line[6] for line in lines}
        unit = next(iter(units)) if len(units) == 1 else 'Mixed' if None not in units and '' not in units else 'Partly unidentified'
        tonnes = quantity_and_rates([line for line in lines if line[6] == 'Billed tonne'])
        containers = quantity_and_rates([line for line in lines if line[6] == 'Billed container'])
        single = quantity_and_rates(lines) if unit and unit not in ('Mixed', 'Partly unidentified') else [None, None, None]
        statuses = ', '.join(dict.fromkeys(line[10] for line in lines))
        output.append([lines[0][0], *labels, unit, single[0], total(lines, 7), *single[1:],
                       *tonnes, *containers, total(lines, 8), total(lines, 9), statuses])
    return output
