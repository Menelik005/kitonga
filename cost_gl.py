"""Posted expense totals and rate-matrix unit costs."""
from collections import defaultdict

WAREHOUSE_ORDER = ('TPA','AZIMIO','MOFED')
HEADERS = ['Warehouse','Cost GL','Charge','Posted cost USD','Rate basis','Quantity',
           'Cost USD per unit','Matrix rates','Review notes']

def summarize_cost_gl(month, ledger, jobs, rates):
    rate_index = defaultdict(list)
    for site, product, account, charge, currency, basis, price in rates:
        rate_index[site,account].append((product,charge,currency,basis,price))
    groups = defaultdict(list)
    for row in ledger:
        _, account, _, site, _, _, amount, _, _, kind, category, _ = row
        if (site in WAREHOUSE_ORDER and account and amount
                and kind.lower().replace(' ','')=='profitandloss'
                and not account.startswith('71') and 'revenue' not in category.lower()):
            groups[site,account].append(row)
    result = []
    for (site,account), lines in sorted(groups.items(),key=lambda group:(WAREHOUSE_ORDER.index(group[0][0]),group[0][1])):
        posted = round(sum(row[6] for row in lines),2)
        rules = set()
        missing_rule = False
        for row in lines:
            job_info = jobs.get(row[2])
            commodity = row[4] or (job_info[1] if job_info else '')
            available = rate_index[site,account]
            specific = [rule for rule in available if rule[0]==commodity]
            applicable = specific or [rule for rule in available if rule[0]=='All']
            rules.update(applicable)
            missing_rule |= not applicable
        units = sorted({rule[3] for rule in rules})
        charges = sorted({rule[1] for rule in rules})
        guidance = ', '.join(f'{currency} {price:g}/{basis.lower()}' if price is not None else f'Pending/{basis.lower()}'
                             for currency,basis,price in sorted({(r[2],r[3],r[4]) for r in rules},
                                                               key=lambda x:(x[0],x[1],x[2] is None,x[2] or 0)))
        qty = ratio = None
        if not rules:
            note = 'No matrix rate for these postings.'
        elif missing_rule:
            note = 'Some postings have no matching commodity rate.'
        elif len(units)!=1:
            note = 'Mixed rate bases. Split posted costs and quantities by charge.'
        elif units[0] not in ('Offloaded tonne','Container'):
            note = f'Verify {units[0].lower()} quantities for this GL.'
        else:
            job_ids = {row[2] for row in lines}
            job_records = [jobs.get(job) for job in job_ids]
            idx = 3 if units[0]=='Offloaded tonne' else 4
            if any(not info or not info[idx] or (info[5] and info[5][:7]>month) for info in job_records):
                note = 'One or more jobs lack a usable period quantity.'
            else:
                qty = round(sum(info[idx] for info in job_records),4)
                ratio = round(posted/qty,4) if qty>0 else None
                note = 'Posted GL total divided by the FOB quantity, counted once per job.'
        result.append([site,account,' / '.join(charges) or 'GL expense',posted,' / '.join(units),qty,ratio,guidance,note])
    return result


def cost_gl_pages(rows, amount):
    pages=[]
    headers=['GL account','Charge','Posted USD','Matrix rate','Actual unit cost']
    for site in WAREHOUSE_ORDER:
        records=[]
        for row in rows:
            if row[0]!=site:
                continue
            _,account,charge,posted,basis,_,ratio,matrix,note=row
            if ratio is not None:
                label=f'{amount(ratio)} USD/{basis.lower()}'
            else:
                label='Pending' if basis else 'No matrix basis'
            records.append([account,charge,amount(posted),matrix or '—',label])
        for offset in range(0,len(records),5):
            pages.append([f'{site} · Cost by GL'+(f' ({offset//5+1})' if offset else ''),
                          ['Posted costs are in USD. Pending unit costs require supported quantities.'],
                          [headers,*records[offset:offset+5]]])
    return pages
