"""ACRIS deed ingestion and project matching for the Excel tracker."""
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from decimal import Decimal
from time import sleep
from urllib.error import HTTPError, URLError

MASTER = 'bnx9-e6tj'
PARTIES = '636b-3b5g'
LEGALS = '8h5j-fqxa'
DEED_CODES = ('DEED', 'DEED, RC', 'CORRD', 'DEED, LE', 'IDED', 'TODD',
              'DEEDP', 'DEEDO', 'DEED, TS', 'CONDEED', 'REIT')
HEADERS = {
    'ACRIS Transactions': ('Document ID', 'Recording Date', 'Document Date', 'Deed Type',
                           'Recorded Amount', 'CRFN', 'Percent Transferred', 'Source Link'),
    'ACRIS Parties': ('Document ID', 'Party Type Code', 'Name', 'Source Link'),
    'ACRIS Lots': ('Document ID', 'BBL', 'Address', 'Unit(s)', 'Borough', 'Block', 'Lot',
                   'Project ID(s)', 'Source Link'),
    'ACRIS Review': ('Document ID', 'Recording Date', 'Review Reason', 'Unmatched BBLs',
                     'Unmatched Addresses', 'Matched Project ID(s)', 'Source Link'),
}
WIDTHS = {
    'ACRIS Transactions': (23, 18, 17, 19, 21, 24, 24, 30),
    'ACRIS Parties': (23, 20, 52, 30),
    'ACRIS Lots': (23, 17, 36, 26, 13, 13, 13, 25, 30),
    'ACRIS Review': (23, 18, 31, 32, 42, 25, 30),
}


def quoted(values):
    return ','.join("'" + value.replace("'", "''") + "'" for value in values)


def paged(get, dataset, where, fields):
    data = []
    while True:
        for attempt in range(4):
            try:
                page = get(dataset, **{'$where': where, '$select': fields,
                                      '$limit': 2000, '$offset': len(data), '$order': ':id'})
                break
            except (HTTPError, URLError, TimeoutError) as error:
                if attempt == 3 or (isinstance(error, HTTPError) and error.code not in (429, 500, 502, 503, 504)):
                    raise
                sleep(2 ** attempt)
        data.extend(page)
        if len(page) < 2000:
            return data


def children(get, dataset, ids, fields):
    ids = sorted(ids)
    def batch(start):
        where = 'document_id IN (' + quoted(ids[start:start + 140]) + ')'
        return paged(get, dataset, where, fields)
    with ThreadPoolExecutor(max_workers=6) as pool:
        return [row for page in pool.map(batch, range(0, len(ids), 140)) for row in page]


def bbl_from_legal(row):
    try:
        borough, block, lot = (int(row.get(key, '')) for key in ('borough', 'block', 'lot'))
    except (ValueError, TypeError):
        return None
    if 1 <= borough <= 5 and 1 <= block <= 99999 and 1 <= lot <= 9999:
        return f'{borough}{block:05d}{lot:04d}'
    return None


def parse_date(value):
    return date.fromisoformat(value[:10]) if value else None


def unique_text(values):
    return '; '.join(sorted({str(value) for value in values if value}))


def collect(get, source_url, through):
    start = through - timedelta(days=89)
    where = (f"recorded_datetime >= '{start}T00:00:00' AND "
             f"recorded_datetime < '{through + timedelta(days=1)}T00:00:00' "
             f"AND doc_type IN ({quoted(DEED_CODES)})")
    master = {}
    for row in paged(get, MASTER, where, 'document_id,recorded_datetime,document_date,doc_type,document_amt,crfn,percent_trans,recorded_borough,modified_date'):
        key = row['document_id']
        if key not in master or row.get('modified_date', '') >= master[key].get('modified_date', ''):
            master[key] = row
    legals = children(get, LEGALS, master, 'document_id,borough,block,lot,street_number,street_name,unit')
    parcels = defaultdict(list)
    for row in legals:
        parcels[row['document_id']].append(row)
    selected = {key: value for key, value in master.items()
                if any(row.get('borough') == '1' for row in parcels[key])
                or (value.get('recorded_borough') == '1' and
                    not any(row.get('borough') in ('1', '2', '3', '4', '5') for row in parcels[key]))}
    parties = children(get, PARTIES, selected, 'document_id,party_type,name')
    transactions = []
    lots = []
    for key, row in sorted(selected.items(), key=lambda item: (item[1]['recorded_datetime'], item[0]), reverse=True):
        amt = row.get('document_amt')
        pct = row.get('percent_trans')
        transactions.append((key, parse_date(row['recorded_datetime']), parse_date(row.get('document_date')),
                             row['doc_type'], Decimal(amt) if amt is not None else None,
                             row.get('crfn'), Decimal(pct) if pct is not None else None,
                             source_url(MASTER, document_id=key)))
        by_lot = defaultdict(list)
        for legal in parcels[key]:
            raw_key = tuple(legal.get(field) for field in ('borough', 'block', 'lot'))
            by_lot[(bbl_from_legal(legal), *raw_key)].append(legal)
        for (bbl, borough, block, lot), details in by_lot.items():
            addresses = unique_text(' '.join(' '.join((r.get('street_number', ''), r.get('street_name', ''))).split()) for r in details)
            lots.append((key, bbl, addresses, unique_text(r.get('unit') for r in details),
                         borough, block, lot, None, source_url(LEGALS, document_id=key)))
    party_rows = sorted({(r['document_id'], r.get('party_type', ''), r.get('name', ''),
                          source_url(PARTIES, document_id=r['document_id'])) for r in parties})
    return transactions, party_rows, lots


def match(workbook, records, replace_rows):
    if 'ACRIS Transactions' not in workbook:
        return
    projects = {row[0] for row in records(workbook['Projects'])}
    matches = defaultdict(set)
    for project, _, bbl in records(workbook['Project Lots']):
        if project in projects and bbl:
            matches[str(bbl)].add(str(project))
    linked = defaultdict(list)
    all_lots = []
    for key, bbl, address, units, borough, block, lot, _, source in records(workbook['ACRIS Lots']):
        ids = unique_text(matches.get(bbl, ()))
        row = (key, bbl, address, units, borough, block, lot, ids, source)
        linked[key].append(row)
        all_lots.append(row)
    replace_rows(workbook['ACRIS Lots'], all_lots)
    review = []
    for key, recorded, _, _, _, _, _, source in records(workbook['ACRIS Transactions']):
        all_links = linked[key]
        unmatched = [row for row in all_links if not row[7]]
        if all_links and not unmatched:
            continue
        matched_projects = unique_text(project for row in all_links if row[7] for project in row[7].split('; '))
        if not all_links:
            reason = 'No legal lot records'
        elif matched_projects:
            reason = 'Some lots unmatched'
        elif any(row[1] for row in unmatched):
            reason = 'No project match'
        else:
            reason = 'Missing or invalid BBL'
        review.append((key, recorded, reason, unique_text(row[1] for row in unmatched),
                       unique_text(row[2] for row in unmatched), matched_projects, source))
    replace_rows(workbook['ACRIS Review'], review)
