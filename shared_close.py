"""Supabase REST adapter using the signed-in staff member's access token."""
import json
import os
import re
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

URL = 'https://hldqoudoazrddhxmhgfr.supabase.co'
KEY = os.environ.get('RLT_SUPABASE_PUBLISHABLE_KEY', '')
if KEY and not KEY.startswith('sb_publishable_'):
    raise RuntimeError('RLT_SUPABASE_PUBLISHABLE_KEY must be a publishable key.')

RECORDS = '/rest/v1/rlt_close_records'
OBJECTS = '/storage/v1/object'
BUCKET = '/rlt-close-workbooks/'
WORKBOOK_KINDS = {'gl', 'fob', 'final', 'history'}


class SharedError(Exception):
    def __init__(self, message, status):
        super().__init__(message)
        self.status = status


def request(path, token=None, *, method='GET', data=None, binary=False):
    headers = {'apikey': KEY}
    if token:
        headers['Authorization'] = 'Bearer ' + token
    if data is not None:
        headers['Content-Type'] = 'application/octet-stream' if isinstance(data, bytes) else 'application/json'
        if not isinstance(data, bytes):
            data = json.dumps(data, allow_nan=False).encode()
    try:
        with urlopen(Request(URL + path, data=data, headers=headers, method=method), timeout=90) as response:
            body = response.read(50_000_001 if binary else -1)
    except HTTPError as exc:
        if path.startswith('/auth/v1/token') and exc.code in (400, 401):
            raise SharedError('Sign-in failed. Check your staff email and password.', 401) from exc
        if exc.code in (401, 403):
            raise SharedError('Shared close access requires an authorized staff session.', exc.code) from exc
        raise SharedError(f'Supabase rejected the request (HTTP {exc.code}).', 502) from exc
    except (URLError, TimeoutError) as exc:
        raise SharedError('Could not reach Supabase. Try again.', 502) from exc
    if binary and len(body) > 50_000_000:
        raise SharedError('Workbook exceeds the 50 MB limit.', 400)
    return body if binary else json.loads(body) if body else None


def staff(token):
    if not token:
        raise SharedError('Sign in to the shared close.', 401)
    if not request('/rest/v1/rlt_staff?select=user_id&limit=1', token):
        raise SharedError('This account has no RLT staff access.', 403)


def records(token, **filters):
    return request(RECORDS + '?' + urlencode(filters), token)


def append(token, key, period, kind, payload):
    request(RECORDS, token, method='POST', data=dict(id=key, period=period, kind=kind, payload=payload))


def period_value(value):
    if not isinstance(value, str) or not re.fullmatch(r'[0-9]{4}-(0[1-9]|1[0-2])', value):
        raise ValueError('Choose a valid close period.')
    return value


def object_path(period, kind, key):
    if kind not in WORKBOOK_KINDS or not re.fullmatch('[a-f0-9]{32}', key):
        raise ValueError('Invalid workbook selection.')
    return BUCKET + period_value(period) + '/' + kind + '/' + key + '.xlsx'


def upload(token, period, kind, key, name, raw):
    request(OBJECTS + object_path(period, kind, key), token, method='POST', data=raw)
    # Keep the object on ambiguous network failures. The record may have committed.
    append(token, key, period, kind, {'name': name})


def download(token, period, kind, key):
    return request(OBJECTS + '/authenticated' + object_path(period, kind, key), token, binary=True)


def month_state(token, period):
    period_value(period)
    state = {}
    for kind in ('gl', 'fob', 'final', 'working_run', 'final_run'):
        select = 'id,created_at,created_by' if kind.endswith('_run') else 'id,created_at,created_by,payload'
        rows = records(token, period='eq.' + period, kind='eq.' + kind,
                       order='created_at.desc,id.desc', limit=1, select=select)
        state[kind] = next(iter(rows), None)
    runs = [row for row in (state['working_run'], state['final_run']) if row]
    state['latest_run'] = max(runs, default=None, key=lambda row: (row['created_at'], row['id']))
    state['rates'] = all_records(token, period='eq.' + period, kind='eq.rates',
                                 select='id,created_at,created_by,payload', order='created_at.desc,id.desc')
    state['history'] = [row['payload']['name'] for row in history(token)]
    return state


def history(token):
    return all_records(token, kind='eq.history', select='id,period,payload', order='created_at.asc,id.asc')


def all_records(token, **filters):
    rows = []
    while True:
        batch = records(token, limit=100, offset=len(rows), **filters)
        rows.extend(batch)
        if len(batch) < 100:
            return rows
