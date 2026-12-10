from email.parser import BytesParser
from email.policy import default
from http.cookies import SimpleCookie
from urllib.parse import parse_qs, urlsplit
from tempfile import TemporaryDirectory
from contextlib import ExitStack
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from collections import defaultdict
import csv
from datetime import date
from decimal import Decimal, InvalidOperation
import io
import json
import os
import re
import uuid
import zipfile

from report_style import GRAPHITE, ORANGE, PALE, render_deck, pnl_page

from cost_gl import HEADERS as COST_GL_HEADERS, summarize_cost_gl, cost_gl_pages
from fob_job_view import GROUPS as FOB_GROUPS, HEADERS as FOB_HEADERS, fob_workbook_rows, unit_ratio
from historical_report import historical_pages
from close import ROOT, RATES, read, read_report, run, openpyxl, Presentation, calendar, WAREHOUSES, job_invoice_fields, invoice_fields, assign_warehouses

import shared_close as shared
from close import COMMODITY_COLUMNS, COMMODITY_ROWS, with_bagging_account

FILES = ROOT / '.local'
FILES.mkdir(exist_ok=True, mode=0o700)
def get_run(key):
    path=FILES / f'run-{key}.json'
    if not path.is_file():
        return None
    result=json.loads(path.read_text())
    if any(len(row)==11 for row in result['jobs']):
        dates=job_invoice_fields(result['gl'],result['month'])
        for row in result['jobs']:
            if len(row)==11:
                row.extend(invoice_fields(dates,row[0],result['month']))
        result['invoice_history_complete']=False
    if 'job_matrix' not in result:
        result['job_matrix']=fob_workbook_rows(result['jobs'],result['gl'],{},result['rates'])
    if 'cost_gl' not in result:
        selected={row[7]:row[6] for row in result['warehouse_issues'] if row[6]}
        jobs={row[0]:[row[1],row[2],row[3],row[4],row[5],''] for row in result['jobs']}
        result['cost_gl']=summarize_cost_gl(result['month'],assign_warehouses(result['gl'],selected),jobs,result['rates'])
    return result

def save_run(key, result):
    target=FILES / f'run-{key}.json'
    temp=target.with_suffix('.tmp')
    temp.write_text(json.dumps(result,allow_nan=False))
    os.replace(temp,target)

def public_run(result):
    report={key:value for key,value in result.items() if key!='gl'}
    if 'job_matrix' in report:
        column=FOB_HEADERS.index('Handling revenue / t')
        handling=FOB_HEADERS.index('Handling revenue')
        tonnes=FOB_HEADERS.index('Offloaded tonnes')
        report['job_matrix']=[[*row[:column],unit_ratio(row[handling],row[tonnes]),*row[column+1:]]
                              for row in report['job_matrix']]
    return {**report,'combined_revenue':combined_revenue(result),'slides':presentation_pages(result)}

SAMPLES = {'gl': '2024todate_GL Reload Tanzania.xlsx', 'fob': '2024todate_FOB Tanzania.xlsx'}

def archived_sources():
    sources = []
    baseline = ROOT.parent / SAMPLES['gl']
    if baseline.is_file():
        sources.append((baseline.name, baseline))
    for file in sorted(FILES.glob('history-*.json')):
        record = json.loads(file.read_text())
        sources.append((record['name'], FILES / (record['token'] + '.xlsx')))
    return sources

def save_history(token, name):
    target = FILES / f'history-{token}.json'
    temp = target.with_suffix('.tmp')
    temp.write_text(json.dumps(dict(token=token,name=name)))
    os.replace(temp,target)

GL_HEADERS = ['GL date','GL account','Job','Warehouse','Commodity','Quantity','Amount BC2',
              'Description','Supplier expense reference','Category type','Category','Invoice instruction']
HEADERS = {
    'cost_gl': COST_GL_HEADERS,
    'job_matrix': FOB_HEADERS,
    'pnl': ['Warehouse','Revenue USD','Cost of sales USD','Other P&L costs USD','Net USD','Prior-month variance USD','Notes'],
    'jobs': ['Job','Warehouse','Commodity','Method','Offloaded tonnes','Containers','Revenue USD','Posted costs USD','Margin USD','Cost USD/t','Cost USD/container','Invoice status','Invoice month','Invoice GL date'],
    'revenue': ['Job','Warehouse','Commodity','GL','Date','Billing quantity','Unit','Posted USD','Expected USD','Variance USD','Status','Description'],
    'cost_reversal_review': ['Job','GL','Earlier revenue months','Cost lines','Net cost USD','Current invoice evidence','Current invoice instructions','Earlier invoice months','Earlier invoice instructions','Supplier expense references','Status'],
    'human_review': ['Reason','Job','GL','Period or posting date','Cost lines','Net cost USD','Invoice or expense reference','Warehouse','Description'],
    'earlier_revenue': ['Job','GL','Revenue posting month','Revenue lines','Net revenue USD'],
    'costs': ['Job','Warehouse','Commodity','GL','Charge','Currency','Basis','Quantity','Rate','Expected cost','Posted GL USD by account','Status'],
    'reversals': ['Job','GL','Date','Posted USD','Review','Supplier evidence','Description'],
    'warehouse_issues': ['GL date','Account','Job','Source warehouse','GL amount USD','Description','Assigned warehouse'],
    'issues': ['Job','Area','Issue','Details'],
    'proposed': ['Job','Warehouse','Commodity','GL','Expected USD','Posted USD','Potential adjustment USD','Review'],
    'rates': ['Warehouse','Commodity','GL','Charge','Currency','Basis','Rate'],
}

COMMODITY_TABLE = [[row[column] for column in COMMODITY_COLUMNS] for row in COMMODITY_ROWS]
CLIENT_HEADERS = {**HEADERS, "commodity_billing": list(COMMODITY_COLUMNS)}

COMBINED_REVENUE_HEADERS = [
    'Job', 'Warehouse', 'Commodity', 'GL', 'Container type', 'Billed tonnes',
    'Billed containers', 'Posted USD', 'Posted rate', 'Rate unit',
    'Expected rate', 'Rate variance', 'Status',
]

def combined_revenue(result):
    groups = defaultdict(list)
    for index, row in enumerate(result.get('revenue', [])):
        groups[row[0] or index].append(row)
    type_col = FOB_HEADERS.index('Container type')
    sizes = {row[0]: row[type_col] for row in result.get('job_matrix', [])}
    output = []
    for lines in groups.values():
        job = lines[0][0]
        scopes = {(row[1], row[2], row[3]) for row in lines}
        warehouse, commodity, account = [', '.join(dict.fromkeys(str(row[col]) for row in lines if row[col])) for col in (1, 2, 3)]
        size = sizes.get(job, '') or ''
        tonnes = sum(row[5] or 0 for row in lines if row[6] == 'Billed tonne')
        containers = sum(row[5] or 0 for row in lines if row[6] == 'Billed container')
        posted = round(sum(row[7] for row in lines), 2)
        container_lines = [row for row in lines if row[6] == 'Billed container']
        container_posted = sum(row[7] for row in container_lines)
        posted_per_container = container_posted / containers if containers > 0 else None
        expected_per_container = None
        if containers > 0 and all(row[8] is not None and (row[5] or 0) > 0 for row in container_lines):
            expected_per_container = sum(row[8] for row in container_lines) / containers
        container_variance = posted_per_container - expected_per_container if expected_per_container is not None else None
        actual = benchmark = variance = None
        statuses = ', '.join(dict.fromkeys(row[10] for row in lines))
        has_benchmark_size = re.match(r"^(?:20(?:GP|HC|FT|[\s'’]|$)|40GP\b)", size.strip(), re.I)
        clean = all(row[6] in ('Billed tonne', 'Billed container') and (row[5] or 0) > 0
                    and row[7] >= 0 and not re.search(r'accru|revers', row[11], re.I) for row in lines)
        if clean and tonnes > 0 and (not containers or (len(scopes) == 1 and account == '7100501')):
            actual = posted / tonnes
        if actual is not None and account == '7100501' and containers > 0:
            if has_benchmark_size:
                unit_rates = {}
                for unit in ('Billed tonne', 'Billed container'):
                    applicable = [(scope, rate) for site, scope, code, charge, currency, basis, rate in result.get('rates', [])
                                  if site == warehouse and code == account and charge == 'FOB handling'
                                  and currency == 'USD' and basis == unit and scope in (commodity, 'All')]
                    specific = [rate for scope, rate in applicable if scope == commodity]
                    selected = specific or [rate for _, rate in applicable]
                    if len(selected) == 1 and selected[0] is not None:
                        unit_rates[unit] = selected[0]
                if len(unit_rates) == 2:
                    benchmark = unit_rates['Billed tonne'] + unit_rates['Billed container'] / 25
                    variance = actual - benchmark
        rate = actual
        unit = 'USD/t' if actual is not None else ''
        if actual is None and not tonnes and posted_per_container is not None:
            rate, unit = posted_per_container, 'USD/container'
            benchmark, variance = expected_per_container, container_variance
        output.append([job, warehouse, commodity, account, size, tonnes or None, containers or None,
                       posted, rate, unit, benchmark, variance, statuses])
    return output


def excel_report(result):
    book = openpyxl.Workbook()
    book.remove(book.active)
    names={'job_matrix':'FOB job matrix','cost_gl':'Cost by GL','pnl':'Warehouse P&L','jobs':'FOB jobs','revenue':'Revenue posting lines','combined_revenue':'Revenue checks','costs':'Cost review','reversals':'Reversals','issues':'Reconciliation','rates':'Rate snapshot','proposed':'Adjustment review','warehouse_issues':'Warehouse exceptions'}
    names.update(cost_reversal_review='Cost reversal review', human_review='Human review', earlier_revenue='Earlier revenue by job and GL')
    names['gl']='Working GL' if not result['final'] else 'Confirmed GL'
    if result.get('report_end'):
        scope=book.create_sheet('Report scope')
        scope.append(['Report','Partial period' if result['partial_period'] else 'Full month'])
        scope.append(['Close month',result['month']])
        scope.append(['Coverage starts',result['report_start']])
        scope.append(['Coverage ends',result['report_end']])
        scope.append(['Latest posting',result['through']])
        scope.append(['Coverage source',result['coverage_source']])
        scope.sheet_properties.tabColor=ORANGE
        scope.sheet_view.showGridLines=False
        scope.column_dimensions['A'].width=24
        scope.column_dimensions['B'].width=28
        for cell in scope[1]:
            cell.font=openpyxl.styles.Font(bold=True,color='FFFFFF')
            cell.fill=openpyxl.styles.PatternFill('solid',fgColor=GRAPHITE)
    for name, headers in {**HEADERS,'combined_revenue':COMBINED_REVENUE_HEADERS,'gl':GL_HEADERS}.items():
        if name in ('cost_reversal_review', 'human_review', 'earlier_revenue') and name not in result:
            continue
        sheet=book.create_sheet(names[name])
        rows=combined_revenue(result) if name=='combined_revenue' else result[name]
        if name=='revenue':
            headers=[*headers[:8], 'Posted USD per unit', 'Expected USD per unit', *headers[8:]]
            rows=([*row[:8], None, None, *row[8:]] for row in rows)
        sheet.append(headers)
        for index, row in enumerate(rows,2):
            sheet.append(row[:len(headers)])
            for cell in sheet[index]:
                if cell.data_type=='f':
                    cell.data_type='s'
            if name=='revenue':
                sheet[f'I{index}']=f'=IF(OR(F{index}=0,H{index}=""),"",H{index}/F{index})'
                sheet[f'J{index}']=f'=IF(OR(F{index}=0,K{index}=""),"",K{index}/F{index})'
            if name=='pnl':
                sheet[f'E{index}']=f'=B{index}-C{index}-D{index}'
            if name=='job_matrix':
                for column,formula in {
                    'AA':f'SUM(P{index}:Z{index})','AB':f'SUM(N{index}:O{index})',
                    'AC':f'AB{index}-AA{index}','AD':f'IFERROR(IF(K{index}>0,N{index}/K{index},""),"")',
                    'AE':f'IFERROR(IF(K{index}>0,AA{index}/K{index},""),"")',
                    'AF':f'IFERROR(IF(J{index}>0,AA{index}/J{index},""),"")',
                    'AG':f'IFERROR(IF(K{index}>0,AC{index}/K{index},""),"")',
                }.items():
                    sheet[f'{column}{index}']='='+formula
            if name=='jobs':
                for col,formula in {'I':f'G{index}-H{index}','J':f'IFERROR(IF(E{index}>0,H{index}/E{index},""),"")','K':f'IFERROR(IF(F{index}>0,H{index}/F{index},""),"")'}.items():
                    sheet[f'{col}{index}']='='+formula
            for cell in sheet[index]:
                if cell.data_type in ('n','f') and cell.value is not None:
                    cell.number_format='#,##0.00##;(#,##0.00##);0.00'
        sheet.sheet_properties.tabColor=ORANGE
        sheet.sheet_view.showGridLines=False
        for row in sheet.iter_rows(min_row=2):
            if row[0].row%2==0:
                for cell in row:
                    cell.fill=openpyxl.styles.PatternFill('solid',fgColor=PALE)
            for cell in row:
                if cell.data_type in ('n','f') and cell.value is not None:
                    cell.alignment=openpyxl.styles.Alignment(horizontal='right')
        sheet.freeze_panes='A2'
        sheet.auto_filter.ref=sheet.dimensions
        for c in sheet[1]:
            c.fill=openpyxl.styles.PatternFill('solid',fgColor=GRAPHITE)
            c.font=openpyxl.styles.Font(bold=True,color='FFFFFF')
            sheet.column_dimensions[c.column_letter].width=max(16,len(c.value)+3)
    workbook=io.BytesIO()
    book.save(workbook)
    return workbook.getvalue()

def display_amount(value):
    magnitude=f'{abs(value):,.2f}'
    return f'({magnitude})' if value<0 else magnitude

def presentation_pages(result):
    cost_pages=cost_gl_pages(result.get('cost_gl',[]),display_amount)
    if result['month']<'2026-11':
        return historical_pages(result,display_amount)+cost_pages
    partial=result.get('partial_period',False)
    coverage=(f"{result['report_start']} to {result['report_end']}" if result.get('report_end')
              else f"{result['month']} · Latest posting {result['through']}")
    ref='Confirmed GL' if result['final'] else 'Working GL preview'
    title=('RLT Partial-period Close' if partial else 'RLT Month-End Close') if result['final'] else 'RLT Close · Draft'
    missing=sum(not row[6] for row in result['warehouse_issues'])
    return [[title,[f'{coverage} • {ref}','Source figures match the Excel close export.']],
            pnl_page('P&L per warehouse',[(row[0],row[1:5]) for row in result['pnl']],
                     [f'{missing} warehouse lines still need assignment. They are excluded from these totals.' if missing else 'All warehouse P&L lines are assigned.',
                      'USD amounts based on the selected GL.'],display_amount,include_total=True),
            *[[f'{row[0]} warehouse P&L'+(' · Partial period' if partial else ''),
               [f'Revenue: USD {display_amount(row[1])}',f'Cost of sales: USD {display_amount(row[2])}',
                f'Other P&L costs: USD {display_amount(row[3])}',f'Net: USD {display_amount(row[4])}',row[6]]]
              for row in result['pnl']],*cost_pages]

def powerpoint_report(result):
    return render_deck(presentation_pages(result))

FIX_HEADERS = ['Close period','Exception ID','GL date','Account','Job','Source warehouse','GL amount USD','Description','Assign to']

def fix_workbook(result, choices):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'Warehouse fixes'
    sheet.append(FIX_HEADERS)
    for day, account, job, source, amount, description, selected, key in result['warehouse_issues']:
        choice = choices.get(key,selected)
        if choice and choice not in WAREHOUSES:
            raise ValueError('Assignments must be TPA, AZIMIO or MOFED.')
        sheet.append([result['month'],key,day,account,job,source,amount,description,choice])
        for cell in sheet[sheet.max_row]:
            if cell.data_type=='f':
                cell.data_type='s'
    for cell in sheet[1]:
        cell.fill=openpyxl.styles.PatternFill('solid',fgColor='123C3A')
        cell.font=openpyxl.styles.Font(bold=True,color='FFFFFF')
    for index, width in enumerate((15,18,14,14,16,32,19,62,20),1):
        sheet.column_dimensions[openpyxl.utils.get_column_letter(index)].width=width
    sheet.column_dimensions['B'].hidden=True
    sheet.freeze_panes='A2'
    sheet.auto_filter.ref=sheet.dimensions
    if sheet.max_row>1:
        validation=openpyxl.worksheet.datavalidation.DataValidation(type='list',formula1='"TPA,AZIMIO,MOFED"',allow_blank=True,showErrorMessage=True)
        validation.error='Select TPA, AZIMIO or MOFED.'
        sheet.add_data_validation(validation)
        validation.add(f'I2:I{sheet.max_row}')
        for row in sheet.iter_rows(min_row=2,min_col=9,max_col=9):
            row[0].fill=openpyxl.styles.PatternFill('solid',fgColor='E5F2E8')
    output=io.BytesIO()
    book.save(output)
    return output.getvalue()

def read_fixes(raw, result):
    book=openpyxl.load_workbook(io.BytesIO(raw),read_only=True)
    try:
        if 'Warehouse fixes' not in book.sheetnames:
            raise ValueError('Use the Warehouse fixes workbook exported from this close.')
        rows=iter(book['Warehouse fixes'].values)
        if list(next(rows,()))[:len(FIX_HEADERS)]!=FIX_HEADERS:
            raise ValueError('The Warehouse fixes headers have changed. Use a fresh export.')
        keys={row[7] for row in result['warehouse_issues']}
        choices={}
        for line, row in enumerate(rows,2):
            if not any(value is not None for value in row):
                continue
            if len(row)<len(FIX_HEADERS) or row[0]!=result['month'] or row[1] not in keys:
                raise ValueError(f'Row {line} is from another period or GL. Export fixes for this close.')
            value=str(row[8] or '').strip().upper()
            if not value:
                continue
            if value not in WAREHOUSES:
                raise ValueError(f'Row {line} must use TPA, AZIMIO or MOFED.')
            if row[1] in choices and choices[row[1]]!=value:
                raise ValueError(f'Row {line} conflicts with an earlier assignment.')
            choices[row[1]]=value
        return choices
    finally:
        book.close()

JOURNAL_HEADERS = ['GL Account No','Sub Account Name','Debit Amount','Credit Amount','Currency',
                   'Exchange Rate Bc1','Exchange Rate Bc2','Description','Activity','Project','Department',
                   'Commodity','Due Date(Year-Month-Date)','Dealer Reference','Job File','Quantity',
                   'Date(Year-Month-Day)','Delivery','Clearing Request']

def positive_rate(value):
    try:
        rate=Decimal(str(value))
        if rate.is_finite() and rate>0:
            return format(rate,'f')
    except InvalidOperation:
        pass
    raise ValueError('Enter positive exchange rates for BC1 and BC2.')

def journal_csv(result, payload):
    reversal_vj = payload.get('reversal_vj') is True
    reversal = reversal_vj or payload.get('reversal') is True
    try:
        posting = date.fromisoformat(payload.get('reversal_date' if reversal else 'date') or '')
    except (TypeError, ValueError):
        raise ValueError('Enter a valid reversal date.' if reversal else 'Enter a valid posting date.') from None
    if reversal and posting.isoformat()[:7] <= result['month']:
        raise ValueError('The reversal date must be after the selected close month.')
    if not reversal and posting.isoformat()[:7] != result['month']:
        raise ValueError('The posting date must be within the selected close month.')
    bc1=positive_rate(payload.get('bc1'))
    bc2=positive_rate(payload.get('bc2'))
    approved=payload.get('amounts',{})
    if reversal_vj:
        if result.get('partial_period'):
            raise ValueError('Use a full-month close to export the reversal VJ.')
        eligible = result.get('reversal_vj', [])
        approved = {f'{job}|{gl}': net for job, gl, net in eligible}
        lookup = {(job, gl) for job, gl, _ in eligible}
    else:
        lookup = {(row[0],row[3]) for row in result['proposed'] if re.fullmatch(r'63\d{5}',row[3])}
    if not approved:
        if reversal_vj:
            raise ValueError('No costs qualify for the reversal VJ. Refresh the close if GL or history changed.')
        raise ValueError('Enter an approved amount on at least one adjustment row.')
    output=io.StringIO(newline='')
    writer=csv.writer(output,lineterminator='\r\n')
    writer.writerow(JOURNAL_HEADERS)
    for key, supplied in approved.items():
        job,account=key.split('|')
        if (job,account) not in lookup or not re.fullmatch(r'JOB\d+',job):
            raise ValueError('A journal line does not match the current adjustment review.')
        try:
            value=Decimal(str(supplied))
            if not value.is_finite() or value==0 or value!=value.quantize(Decimal('.01')):
                raise InvalidOperation
        except InvalidOperation:
            raise ValueError(f'{job} needs a nonzero USD amount with at most two decimal places.') from None
        absolute=format(abs(value),'.2f')
        description=f'{"Accrued" if value>0 else "Reverse accrued"} logistics expense - {result["month"]}'
        if reversal:
            description = f'Reversal of accrual journal - {result["month"]}'
        if reversal_vj:
            description = f'Reversal VJ - no invoice evidence - {result["month"]}'
        for gl, is_debit in ((account, (value > 0) != reversal), ('4050002', (value < 0) != reversal)):
            writer.writerow([gl,'',absolute if is_debit else '0', '0' if is_debit else absolute,
                             'USD',bc1,bc2,description,'','','','','','',job,'',
                             f'{posting.month}/{posting.day}/{posting.year}','',''])
    return output.getvalue().encode('utf-8')

def report_coverage(month, report_range, declared_end, last_posting):
    first = date.fromisoformat(month + '-01')
    last = first.replace(day=calendar.monthrange(first.year,first.month)[1])
    if report_range:
        start,end = (date.fromisoformat(day) for day in report_range)
    else:
        start = first
        try:
            end = date.fromisoformat(declared_end or '')
        except (TypeError,ValueError):
            raise ValueError('Enter the GL report end date because the export has no reporting date range.') from None
    if end<date.fromisoformat(last_posting) or start>end:
        raise ValueError('The reporting date range does not include the latest posting for this month.')
    if start>last or end<first:
        raise ValueError('The GL reporting date range does not overlap the selected month.')
    return dict(report_start=max(start,first).isoformat(), report_end=min(end,last).isoformat(),
                partial_period=start>first or end<last,
                coverage_source='GL export filter' if report_range else 'User-entered report date')

def check_workbook_size(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as archive:
        if sum(entry.file_size for entry in archive.infolist()) > 700_000_000:
            raise ValueError('Workbook expands beyond the preview limit.')


def message_field(message, name):
    return next((part.get_content().strip() for part in message.iter_parts()
                 if part.get_param('name', header='content-disposition') == name), '')


class Handler(BaseHTTPRequestHandler):
    def shared_token(self):
        cookies = SimpleCookie(self.headers.get('Cookie', ''))
        return cookies['rlt_staff'].value if 'rlt_staff' in cookies else None

    def shared_cookie(self, token='', age=0):
        port = self.server.server_port
        local_hosts = {f'127.0.0.1:{port}', f'localhost:{port}'}
        local_request = self.server.server_address[0] == '127.0.0.1' and self.headers.get('Host') in local_hosts
        secure = '' if local_request else '; Secure'
        self.session_cookie = f'rlt_staff={token}; Path=/api; HttpOnly; SameSite=Strict; Max-Age={age}{secure}'
        return self.json({'ok': True})

    def load_run(self, key):
        if not shared.KEY:
            return get_run(key)
        if not re.fullmatch(r'[a-f0-9]{32}', key):
            return None
        rows = shared.records(self.shared_token(), id='eq.' + key,
                              kind='in.(working_run,final_run)', select='payload')
        return rows[0]['payload'] if rows else None

    def send(self, data, content, status=200, disposition=None):
        self.send_response(status)
        self.send_header('Content-Type',content)
        self.send_header('Content-Length',str(len(data)))
        self.send_header('Cache-Control','no-store')
        if getattr(self, 'session_cookie', None):
            self.send_header('Set-Cookie', self.session_cookie)
            self.session_cookie = None
        if disposition:
            self.send_header('Content-Disposition',f'attachment; filename="{disposition}"')
        self.end_headers()
        self.wfile.write(data)

    def json(self,value,status=200):
        self.send(json.dumps(value,allow_nan=False).encode(),'application/json',status)

    def do_GET(self):
        try:
            self.get_action()
        except shared.SharedError as exc:
            self.json({'error': str(exc)}, exc.status)
        except ValueError as exc:
            self.json({'error': str(exc)}, 400)

    def get_action(self):
        route=self.path.split('?')[0]
        assets={'/':'index.html','/app.js':'app.js','/style.css':'style.css','/report-logo.png':'report-logo.png'}
        if route in assets:
            mime={'/':'text/html','/app.js':'text/javascript','/style.css':'text/css','/report-logo.png':'image/png'}
            return self.send((ROOT/assets[route]).read_bytes(),mime[route])
        if shared.KEY and route == '/api/config':
            return self.json(dict(shared=True))
        if shared.KEY and route.startswith('/api/'):
            shared.staff(self.shared_token())
        if shared.KEY and route == '/api/shared/config':
            return self.json(dict(rates=RATES, headers={**CLIENT_HEADERS, "combined_revenue": COMBINED_REVENUE_HEADERS}, fob_groups=FOB_GROUPS, samples={}, history=[], commodity_billing=COMMODITY_TABLE))
        if shared.KEY and route == '/api/shared/month':
            query = parse_qs(urlsplit(self.path).query)
            period = query.get('period', [''])[0]
            state = shared.month_state(self.shared_token(), period)
            for revision in state['rates']:
                revision['payload']['rates'] = with_bagging_account(revision['payload']['rates'])
            return self.json(state)
        if route=='/api/config':
            return self.json(dict(rates=RATES,headers={**CLIENT_HEADERS, "combined_revenue": COMBINED_REVENUE_HEADERS},fob_groups=FOB_GROUPS,samples=SAMPLES,history=[name for name,_ in archived_sources()],commodity_billing=COMMODITY_TABLE))
        match=re.fullmatch(r'/api/runs/([a-f0-9]{32})',route)
        if match:
            result=self.load_run(match[1])
            if result:
                return self.json(dict(result=public_run(result),id=match[1]))
        if re.fullmatch(r'/api/export/[a-f0-9]+/(xlsx|pptx)',route):
            _,_,_, key, kind=route.split('/')
            result=self.load_run(key)
            if result:
                data=excel_report(result) if kind=='xlsx' else powerpoint_report(result)
                title='RLT Partial Close' if result.get('partial_period') else 'RLT Close' if result['final'] else 'RLT Working GL'
                if kind=='pptx' and not result['final']:
                    title='RLT Historical Finance Summary' if result['month']<'2026-11' else 'RLT Close Draft'
                return self.send(data,'application/octet-stream',disposition=f"{title} {result['month']}.{kind}")
        self.json({'error':'File or route unavailable.'},404)

    def do_POST(self):
        try:
            if shared.KEY:
                origin = urlsplit(self.headers.get('Origin', ''))
                if origin.netloc != self.headers.get('Host') or origin.scheme not in {'http', 'https'}:
                    raise shared.SharedError('Open the app directly to make changes.', 403)
                if self.path == '/api/shared/sign-out':
                    return self.shared_cookie()
                if self.path != '/api/shared/sign-in':
                    shared.staff(self.shared_token())
            length=int(self.headers.get('Content-Length','0'))
            if length<=0 or length>51_000_000:
                raise ValueError('Upload limit is 50 MB per workbook.')
            body=self.rfile.read(length)
            if shared.KEY and self.path == '/api/shared/sign-in':
                credentials = json.loads(body)
                session = shared.request('/auth/v1/token?grant_type=password', method='POST',
                                         data=dict(email=credentials['email'], password=credentials['password']))
                shared.staff(session['access_token'])
                return self.shared_cookie(session['access_token'], int(session['expires_in']))
            if shared.KEY and self.path == '/api/shared/rates':
                payload = json.loads(body)
                month = shared.period_value(payload['month'])
                rates = payload['rates']
                if (not isinstance(rates, list) or len(rates) != len(RATES)
                    or any(not isinstance(row, list) or len(row) != 7 or with_bagging_account([row])[0][:6] != template[:6]
                           or (row[6] is not None and (type(row[6]) not in {int, float}
                               or not 0 <= row[6] < float('inf')))
                           for row, template in zip(rates, RATES))):
                    raise ValueError('Invalid rate table.')
                rates = with_bagging_account(rates)
                key = uuid.uuid4().hex
                shared.append(self.shared_token(), key, month, 'rates', {'rates': rates})
                return self.json({'id': key})
            fixes=re.fullmatch(r'/api/warehouse-fixes/([a-f0-9]{32})/(export|import)',self.path)
            result=self.load_run(fixes[1]) if fixes else None
            if fixes and not result:
                return self.json({'error':'Run the close again to get a current fixes workbook.'},404)
            if fixes and fixes[2]=='export':
                data=fix_workbook(result,json.loads(body))
                return self.send(data,'application/octet-stream',disposition=f"Warehouse fixes {result['month']}.xlsx")
            if self.path in {'/api/upload','/api/history'} or fixes:
                message=BytesParser(policy=default).parsebytes(b'Content-Type: '+self.headers['Content-Type'].encode()+b'\r\n\r\n'+body)
                part=next(p for p in message.iter_parts() if p.get_filename())
                name=Path(part.get_filename()).name
                if not name.lower().endswith('.xlsx'):
                    raise ValueError('Select an Excel .xlsx workbook.')
                raw=part.get_payload(decode=True)
                check_workbook_size(raw)
                if fixes:
                    return self.json(dict(assignments=read_fixes(raw,result)))
                token=uuid.uuid4().hex
                if shared.KEY:
                    month = shared.period_value(str(message_field(message, 'month')))
                    slot = message_field(message, 'slot')
                    if slot not in shared.WORKBOOK_KINDS or (slot == 'history') != (self.path == '/api/history'):
                        raise ValueError('Invalid workbook type.')
                    with TemporaryDirectory(prefix='rlt-close-') as folder:
                        path = Path(folder) / 'input.xlsx'
                        path.write_bytes(raw)
                        read(path, 'fob' if slot == 'fob' else 'gl')
                    shared.upload(self.shared_token(), month, slot, token, name, raw)
                    return self.json(dict(token=token, name=name))
                path = FILES / f'{token}.xlsx'
                path.write_bytes(raw)
                if self.path=='/api/history':
                    try:
                        read(path,'gl')
                        save_history(token,name)
                    except Exception:
                        path.unlink(missing_ok=True)
                        raise
                return self.json(dict(token=token,name=name,history=[name for name,_ in archived_sources()]))
            journal=re.fullmatch(r'/api/journal/([a-f0-9]{32})',self.path)
            if journal:
                selected=self.load_run(journal[1])
                if selected and selected['month']<'2026-11':
                    raise ValueError('Periods before November 2026 are available for historical preview only.')
                if not selected or selected['final']:
                    raise ValueError('Run a working close before preparing an accrual journal.')
                data=journal_csv(selected,json.loads(body))
                return self.send(data,'text/csv; charset=utf-8',disposition=f"UploadGeneralLedger_{selected['month']}.csv")
            if self.path=='/api/run':
                payload=json.loads(body)
                with ExitStack() as stack:
                    folder = Path(stack.enter_context(TemporaryDirectory(prefix='rlt-close-'))) if shared.KEY else None

                    def cloud_source(source_month, slot, token):
                        raw = shared.download(self.shared_token(), source_month, slot, token)
                        check_workbook_size(raw)
                        path = folder / (token + '.xlsx')
                        path.write_bytes(raw)
                        return path

                    state=payload['files']
                    def source_path(slot):
                        token=state.get(slot)
                        if shared.KEY:
                            if not token:
                                raise ValueError(f'Choose a {slot.upper()} workbook first.')
                            return cloud_source(month, slot, token)
                        if (token=='sample' or (slot=='fob' and not token)) and slot in SAMPLES:
                            return ROOT.parent / SAMPLES[slot]
                        if not token or not re.fullmatch(r'[a-f0-9]{32}',token):
                            raise ValueError(f'Choose a {slot.upper()} workbook first.')
                        return FILES / f'{token}.xlsx'
                    is_final=payload.get('final') is True
                    if is_final and payload.get('confirmed') is not True:
                        raise ValueError('Confirm this is the GL to use for these reports.')
                    month=shared.period_value(payload['month'])
                    first=date.fromisoformat(month+'-01')
                    if first<date(2026,11,1) and is_final:
                        raise ValueError('Periods before November 2026 are available for historical preview only.')
                    snapshot = payload.get('rates')
                    revision = None
                    if shared.KEY:
                        revision = payload.get('rate_revision')
                        if revision is not None:
                            if not re.fullmatch(r'[a-f0-9]{32}', revision):
                                raise ValueError('Invalid rate revision.')
                            rows = shared.records(self.shared_token(), id='eq.' + revision, period='eq.' + month,
                                                  kind='eq.rates', select='payload')
                            if not rows:
                                raise ValueError('This rate revision is unavailable for the selected month.')
                            snapshot = rows[0]['payload']['rates']
                        else:
                            if shared.records(self.shared_token(), period='eq.' + month, kind='eq.rates', limit=1, select='id'):
                                raise ValueError('Reload the period to use its saved rate revision.')
                            snapshot = RATES
                        archives = [(row['id'], cloud_source(row['period'], 'history', row['id']))
                                    for row in shared.history(self.shared_token())]
                    else:
                        archives = archived_sources()
                    if first<date(2026,11,1):
                        sources=[]
                        if state.get('gl'):
                            sources.append(source_path('gl'))
                        sources.extend(path for _,path in archives)
                        for path in dict.fromkeys(sources):
                            ledger,report_range=read_report(path,'gl')
                            if any(row[0][:7]==month for row in ledger):
                                break
                        else:
                            raise ValueError(f'No saved GL transactions found for {month}. Upload the GL for that month.')
                    else:
                        ledger,report_range=read_report(source_path('final' if is_final else 'gl'),'gl')
                    result=run(month,ledger,read(source_path('fob'),'fob'),snapshot,
                               [read(path,'gl') for _,path in archives], payload.get('warehouse_assignments',{}))
                    if first<date(2026,11,1):
                        result['historical_source']='Shared historical GL' if shared.KEY else path.name if path.parent!=FILES else 'Uploaded historical GL'
                    if not is_final and report_range and report_range[1]>=result['through']:
                        result.update(report_coverage(result['month'],report_range,None,result['through']))
                    if is_final:
                        result.update(report_coverage(result['month'],report_range,payload.get('final_report_end'),result['through']))
                        pending = sum(not row[6] for row in result['warehouse_issues'])
                        if pending:
                            raise ValueError(f'Assign {pending} warehouse exceptions before generating final reports.')
                    result['final']=is_final
                    key=uuid.uuid4().hex
                    if shared.KEY:
                        result.update(rate_revision=revision, source_files=state,
                                      history_sources=[key for key, _ in archives],
                                      warehouse_assignments=payload.get('warehouse_assignments', {}).get(month, {}))
                        shared.append(self.shared_token(), key, month,
                                      'final_run' if is_final else 'working_run', result)
                    else:
                        save_run(key,result)
                    return self.json(dict(result=public_run(result),id=key))
            self.json({'error':'Unknown action.'},404)
        except shared.SharedError as exc:
            self.json({'error': str(exc)}, exc.status)
        except (ValueError, KeyError, TypeError, OSError, zipfile.BadZipFile, StopIteration) as exc:
            self.json({'error':str(exc) or 'The input could not be read.'},400)

if __name__=='__main__':
    hosted = os.environ.get('RENDER') == 'true'
    if hosted and not shared.KEY:
        raise SystemExit('Set RLT_SUPABASE_PUBLISHABLE_KEY before starting on Render.')
    host = '0.0.0.0' if hosted else '127.0.0.1'
    port = int(os.environ.get('PORT', '10000') if hosted else os.environ.get('RLT_CLOSE_PORT', '4276'))
    mode = 'shared close' if shared.KEY else 'local preview'
    print(f'RLT {mode} listening on {host}:{port}', flush=True)
    ThreadingHTTPServer((host, port), Handler).serve_forever()
