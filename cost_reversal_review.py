"""Review cost exceptions for the selected close period."""
from collections import defaultdict
from decimal import Decimal
import re

NON_INVOICE = re.compile(r'accru|revers|prepaid', re.I)
JOB = re.compile(r'JOB\d+')
COST_ACCOUNT = re.compile(r'63\d{5}')


def is_revenue(row):
    return row[6] and (row[1].startswith('71') or row[10].casefold() == 'revenue')


def is_cost(row):
    return row[6] and (row[1].startswith('63') or row[10].casefold() == 'cost of sales')


def total(rows):
    return float(round(sum((Decimal(str(row[6])) for row in rows), Decimal(0)), 2))


def references(rows, field):
    return ', '.join(sorted({row[field] for row in rows if row[field]}))


def review_costs(month, current, history):
    current_revenue = {row[2] for row in current if is_revenue(row)}
    revenue_months = defaultdict(set)
    invoice_postings = defaultdict(list)
    for row in history:
        if row[2] and is_revenue(row):
            revenue_months[row[2]].add(row[0][:7])
    for row in (*history, *current):
        if is_cost(row) and (row[11] or row[8]) and not NON_INVOICE.search(row[7]):
            invoice_postings[row[2], row[1]].append(row)

    groups = defaultdict(list)
    human = []
    for row in current:
        if not is_cost(row):
            continue
        day, account, job, warehouse, _, _, usd, description, expense, _, _, instruction = row
        if not job:
            human.append(['Missing job number', '', account, day, 1, usd, instruction or expense, warehouse, description])
        elif job not in current_revenue and job in revenue_months:
            groups[job, account].append(row)

    review = []
    reversals = []
    for (job, account), rows in sorted(groups.items()):
        net = total(rows)
        invoices = invoice_postings[job, account]
        current_invoices = [row for row in invoices if row[0][:7] == month]
        prior_invoices = [row for row in invoices if row[0][:7] < month]
        current_refs = references(current_invoices, 11)
        prior_refs = references(prior_invoices, 11)
        expense_refs = references(invoices, 8)
        prior_months = ', '.join(sorted({row[0][:7] for row in prior_invoices}))
        reason = ''
        if current_invoices:
            if -1000 <= net <= 500:
                status = 'Reviewed - within invoice cost band'
            else:
                reason = 'Outside invoice cost band'
        elif abs(net) <= 100:
            status = 'Reviewed - within USD 100 cutoff'
        elif prior_invoices:
            reason = 'Earlier invoice evidence only'
        elif not JOB.fullmatch(job) or not COST_ACCOUNT.fullmatch(account):
            reason = 'Job or GL format needs review'
        else:
            status = 'Reviewed - reversal VJ'
            reversals.append([job, account, net])
        if reason:
            status = 'Human review'
            human.append([reason, job, account, month, len(rows), net,
                          current_refs or prior_refs or expense_refs, '', ''])
        review.append([job, account, ', '.join(sorted(revenue_months[job])), len(rows), net,
                       'Yes' if current_invoices else 'No', current_refs, prior_months, prior_refs,
                       expense_refs, status])
    reviewed_jobs = {job for job, _ in groups}
    earlier_revenue = defaultdict(list)
    for row in history:
        if row[2] in reviewed_jobs and is_revenue(row):
            earlier_revenue[row[2], row[1], row[0][:7]].append(row)
    revenue_detail = [[job, account, period, len(rows), -total(rows)]
                      for (job, account, period), rows in sorted(earlier_revenue.items())]
    return review, human, reversals, revenue_detail
