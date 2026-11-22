"""Per-job schedule modeled on the supplied FOB workbook."""
from collections import defaultdict

COST_ACCOUNTS = (
    ('6340004','Clearing'),('6340115','Equipment TPA'),('6340007','Container tracking'),
    ('6340008','MOFED charges'),('6340010','National port charges'),('6340016','Transportation'),
    ('6340100','KICD / UDA charges'),('6345008','Warehouse bags'),
    ('6360005','Casual wages logistics'),('6360020','Casual wages operations'),
)
GROUPS = [
    ('Job and cargo',['Job','Warehouse','Commodity','Client','Producer','Job status','Method','Created date','Last offload',
                      'Containers','Offloaded tonnes','Tonnage billing','Container type']),
    ('Posted revenue and cost · USD',['Handling revenue','Other revenue',*[name for _,name in COST_ACCOUNTS],
                                      'Other job costs','Total costs','Total revenue','Margin']),
    ('Actual unit costs · USD',['Handling revenue / t','Cost / t','Cost / container','Margin / t',
                               *[f'{name} / unit' for _,name in COST_ACCOUNTS]]),
    ('Billing',['Invoice status','Invoice month','Invoice GL date'])
]
HEADERS=[label for _, labels in GROUPS for label in labels]

def unit_ratio(amount, denominator):
    return round(amount/denominator,4) if denominator and denominator>0 else None

def fob_workbook_rows(jobs, ledger, records, rates):
    related=defaultdict(lambda:defaultdict(float))
    known={job[0] for job in jobs}
    for row in ledger:
        if row[2] in known:
            related[row[2]][row[1]]+=row[6]
    matrix=defaultdict(list)
    for warehouse,product,account,_,_,basis,_ in rates:
        matrix[warehouse,account].append((product,basis))
    output=[]
    for row in jobs:
        job,site,product,method,tonnes,containers,handling,posted=row[:8]
        record=records.get(job)
        meta=record[6] if record and len(record)>6 else ['']*6
        client,producer,status,created,billing,container_type=meta
        ledger_amount=related[job]
        other_revenue=-sum(value for account,value in ledger_amount.items() if account.startswith('71') and account not in ('7100501','7100300','7100301'))
        amounts=[round(ledger_amount.get(code,0),2) for code,_ in COST_ACCOUNTS]
        ratios=[]
        for (code,_),amount in zip(COST_ACCOUNTS,amounts):
            entries=matrix[site,code]
            bases={basis for scope,basis in ([(scope,basis) for scope,basis in entries if scope==product] or [(scope,basis) for scope,basis in entries if scope=='All'])}
            basis=next(iter(bases)) if len(bases)==1 else None
            denom={'Offloaded tonne':tonnes,'Container':containers}.get(basis)
            ratios.append(unit_ratio(amount,denom) if amount else None)
        rev=round(handling+other_revenue,2)
        margin=round(rev-posted,2)
        output.append([job,site,product,client,producer,status,method,created,record[5] if record else '',
                       containers,tonnes,billing,container_type,
                       round(handling,2),round(other_revenue,2),*amounts,round(posted-sum(amounts),2),
                       round(posted,2),rev,margin,unit_ratio(handling,tonnes),unit_ratio(posted,tonnes),
                       unit_ratio(posted,containers),unit_ratio(margin,tonnes),*ratios,*row[11:14]])
    return output
