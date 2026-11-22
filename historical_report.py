"""PowerPoint content for historical months, based on posted GL actuals."""
from collections import defaultdict
from datetime import date
from math import fsum
from report_style import pnl_page

from close import REVENUE, assign_warehouses, job_invoice_fields


def unassigned_pnl(lines, warehouses):
    """Include every P&L posting outside the report's named warehouses."""
    revenue, costs, other = [], [], []
    for row in lines:
        _, account, _, warehouse, _, _, amount, _, _, kind, category, _ = row
        if warehouse in warehouses or kind.lower().replace(' ', '') != 'profitandloss':
            continue
        category = category.lower()
        if 'revenue' in category or account.startswith('71'):
            revenue.append(-amount)
        elif 'cost of sales' in category or account.startswith('63'):
            costs.append(amount)
        else:
            other.append(amount)
    return tuple(map(fsum, (revenue, costs, other)))


def historical_pages(result, display_amount):
    month = date.fromisoformat(result['month'] + '-01').strftime('%B %Y')
    source = result.get('historical_source', 'Saved historical GL')
    coverage = (f"{result['report_start']} to {result['report_end']}"
                if result.get('report_end') else f"Latest posting: {result['through']}")
    status = 'Partial period' if result.get('partial_period') else 'Historical actuals'
    sections = result['pnl']
    assigned = {row[7]: row[6] for row in result['warehouse_issues'] if row[6]}
    warehouses = {row[0] for row in sections}
    missing = [row for row in result['warehouse_issues'] if not row[6]]
    money = lambda value: f'USD {display_amount(value)}'
    lines = list(assign_warehouses(result['gl'], assigned))
    unassigned = unassigned_pnl(lines, warehouses)
    commodity_revenue = defaultdict(float)
    for row in lines:
        _, account, _, warehouse, commodity, _, amount, *_ = row
        if account in REVENUE and warehouse in warehouses:
            commodity_revenue[commodity or 'Commodity not specified'] -= amount
    dates = job_invoice_fields(lines, result['month'])
    matched = sum(dates.get(job[0], '')[:7] == result['month'] and job[1] in warehouses for job in result['jobs'])
    pages = [
        [f'RLT Finance Summary · {month}', [f'{status} · {coverage}', f'Source: {source}']],
        pnl_page('Warehouse P&L · Actuals',
                 [(row[0],row[1:5]) for row in sections]
                 + ([('Unassigned',(*unassigned,unassigned[0]-unassigned[1]-unassigned[2]))] if missing or any(unassigned) else []),
                 [f'{len(missing)} GL lines included under Unassigned.' if missing else 'All warehouse P&L lines are assigned.',
                  'Posted actuals for the selected historical period.'],display_amount,include_total=True),
        ['Handling revenue by commodity', [
            *[f'{commodity.title()}: {money(value)}'
              for commodity,value in sorted(commodity_revenue.items(),key=lambda item:abs(item[1]),reverse=True)[:4]],
            f'{matched} matched FOB jobs with a handling invoice reference in the selected month.',
        ]],
    ]
    for site,revenue,cost,other,net,_,_ in sections:
        pages.append([f'{site} warehouse P&L', [
            f'Revenue: {money(revenue)}',
            f'Cost of sales: {money(cost)}',
            f'Other P&L costs: {money(other)}',
            f'Net P&L: {money(net)}',
        ]])
    if missing or any(unassigned):
        revenue, cost, other = unassigned
        pages.append(['Unassigned warehouse postings', [
            f'{len(missing):,} GL lines awaiting warehouse assignment.',
            f'Revenue: {money(revenue)}',
            f'Cost of sales: {money(cost)}',
            f'Other P&L costs: {money(other)}',
            f'Net P&L included in total: {money(revenue - cost - other)}',
        ]])
    pages.append(['Reconciliation notes', [
        f'{result["lines"]:,} GL transactions in the selected month.',
        f'{len(result["issues"]):,} GL-to-FOB flags and {len(result["reversals"]):,} cost reversal lines.',
        f'{len(missing):,} unresolved warehouse lines, with net signed GL amount {money(sum(row[4] for row in missing))}.',
        'Historical report uses posted actuals. Proposed accrual adjustments are excluded.',
    ]])
    return pages
