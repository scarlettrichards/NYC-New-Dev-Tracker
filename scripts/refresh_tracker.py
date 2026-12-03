"""Refresh or approve sites in NYC New Dev Tracker. Requires openpyxl."""
import argparse
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from urllib.parse import urlencode
from urllib.request import urlopen
from zoneinfo import ZoneInfo
import json

import acris
import alerts
import zap

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HOST = 'https://data.cityofnewyork.us'
DOB = 'w9ak-ipjd'
PLUTO = '64uk-42ks'
HEADERS = {
    'Projects': ('Project ID', 'Project Name', 'Approved Date'),
    'Project Lots': ('Project ID', 'Address', 'BBL'),
    'Events': ('Filing ID', 'Address', 'BBL', 'Filing Date', 'Status', 'Job Type', 'Source Link'),
    'Needs Review': ('Review Reason', 'BBL', 'Address(es)', 'Filing Count', 'Latest Filing', 'Filing IDs', 'Source Link'),
}
WIDTHS = {
    'Projects': (20, 43, 18), 'Project Lots': (20, 40, 18),
    'Events': (23, 34, 17, 17, 36, 23, 24),
    'Needs Review': (34, 17, 38, 15, 17, 43, 24),
}


def source_url(dataset, **query):
    return f'{HOST}/resource/{dataset}.json?' + urlencode(query)


def get(dataset, **query):
    with urlopen(source_url(dataset, **query), timeout=45) as response:
        return json.load(response)


def nyc_today():
    return datetime.now(ZoneInfo('America/New_York')).date()


def valid_bbl(value):
    return isinstance(value, str) and bool(re.fullmatch(r'1[0-9]{9}', value)) and int(value[1:6]) > 0 and int(value[6:]) > 0


def filed_through(end):
    start = end - timedelta(days=44)
    where = ("borough = 'Manhattan' AND job_type IN ('New Building','Full Demolition') "
             f"AND filing_date >= '{start}T00:00:00' "
             f"AND filing_date < '{end + timedelta(days=1)}T00:00:00'")
    offset = 0
    events = {}
    while True:
        page = get(DOB, **{'$where': where, '$limit': 1000, '$offset': offset,
                           '$order': ':id', '$select': 'job_filing_number,house_no,street_name,bbl,filing_date,filing_status,job_type,:updated_at AS source_updated_at'})
        for row in page:
            filing = row['job_filing_number']
            address = ' '.join(' '.join((row.get('house_no', ''), row.get('street_name', ''))).split())
            event = (filing, address, row.get('bbl'), date.fromisoformat(row['filing_date'][:10]),
                     row.get('filing_status'), row['job_type'],
                     source_url(DOB, job_filing_number=filing))
            if filing not in events or row['source_updated_at'] >= events[filing][0]:
                events[filing] = row['source_updated_at'], event
        if len(page) < 1000:
            break
        offset += len(page)
    return {filing: item[1] for filing, item in events.items()}


def records(sheet):
    return [
        tuple(value.date() if isinstance(value, datetime) else value for value in row)
        for row in sheet.iter_rows(min_row=2, values_only=True) if row[0] is not None
    ]


def write_row(sheet, values, row_number=None):
    if row_number is None:
        row_number = sheet.max_row + 1
    for column, value in enumerate(values, start=1):
        cell = sheet.cell(row_number, column, value)
        label = sheet.cell(1, cell.column).value
        if isinstance(cell.value, str):
            cell.data_type = 's'
        if label == 'BBL':
            cell.number_format = '@'
        if label == 'Recorded Amount' and cell.value is not None:
            cell.number_format = '"$"#,##0.00'
        if isinstance(cell.value, date):
            cell.number_format = 'yyyy-mm-dd'
        if label.endswith('Source Link') and cell.value:
            cell.hyperlink = cell.value
            cell.style = 'Hyperlink'
        if label in ('Address(es)', 'Filing IDs', 'Zoning Action / Description', 'Trigger', 'Verify Next'):
            cell.alignment = Alignment(wrap_text=True, vertical='top')


def format_sheet(sheet):
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    sheet.row_dimensions[1].height = 27
    for cell, width in zip(sheet[1], WIDTHS[sheet.title]):
        cell.fill = PatternFill('solid', fgColor='173353')
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(vertical='center')
        col = get_column_letter(cell.column)
        sheet.column_dimensions[col].width = width
        if cell.value == 'BBL':
            sheet.column_dimensions[col].number_format = '@'


def replace_rows(sheet, rows):
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)
    for row_number, row in enumerate(rows, start=2):
        write_row(sheet, row, row_number)


def review(workbook):
    known_projects = {row[0] for row in records(workbook['Projects'])}
    known_lots = {row[2] for row in records(workbook['Project Lots']) if row[0] in known_projects}
    groups = defaultdict(list)
    for event in records(workbook['Events']):
        filing, _, bbl, *_ = event
        if valid_bbl(bbl) and bbl in known_lots:
            continue
        key = ('Unmatched lot', bbl) if valid_bbl(bbl) else ('Missing BBL' if not bbl else 'Invalid BBL', filing)
        groups[key].append(event)
    rows = []
    for (reason, _), events in groups.items():
        events.sort(key=lambda event: (event[3], event[0]), reverse=True)
        latest = events[0]
        bbl = latest[2]
        addresses = '; '.join(dict.fromkeys(event[1] for event in events if event[1]))
        filings = ', '.join(event[0] for event in events)
        where = f"bbl = '{bbl}' AND borough = 'Manhattan' AND job_type IN ('New Building','Full Demolition')"
        link = source_url(DOB, **{'$where': where, '$order': 'filing_date DESC'}) if valid_bbl(bbl) else latest[6]
        rows.append((reason, bbl, addresses, len(events), latest[3], filings, link))
    rows.sort(key=lambda row: (row[0] != 'Unmatched lot', -row[4].toordinal(), str(row[1])))
    replace_rows(workbook['Needs Review'], rows)


def approve(workbook, project_id, project_name, bbl):
    if not valid_bbl(bbl):
        raise ValueError('Approval requires a valid 10-digit Manhattan BBL.')
    parcels = get(PLUTO, **{'$where': f'bbl = {bbl}', '$select': 'bbl,address', '$limit': 2})
    if len(parcels) != 1 or not parcels[0].get('address'):
        raise ValueError('PLUTO did not return one verified parcel address for this BBL.')
    projects = {row[0]: row[1] for row in records(workbook['Projects'])}
    if project_id in projects and projects[project_id] != project_name:
        raise ValueError('This project ID already has a different name.')
    lots = {row[2]: row[0] for row in records(workbook['Project Lots'])}
    if bbl in lots and lots[bbl] != project_id:
        raise ValueError('This lot already belongs to another project.')
    if project_id not in projects:
        write_row(workbook['Projects'], (project_id, project_name, nyc_today()))
    if bbl not in lots:
        write_row(workbook['Project Lots'], (project_id, parcels[0]['address'], bbl))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    action = parser.add_subparsers(dest='action', required=True)
    refresh = action.add_parser('refresh', help='Upsert the latest 45 calendar days by filing ID.')
    refresh.add_argument('--through', type=date.fromisoformat, default=nyc_today())
    deeds = action.add_parser('acris', help='Replace the ACRIS tabs with the latest 90 recording days.')
    deeds.add_argument('--through', type=date.fromisoformat, default=nyc_today())
    action.add_parser('zap', help='Refresh zoning records for the three pilot tax lots.')
    action.add_parser('alerts', help='Rebuild alerts from the loaded DOB, ACRIS and ZAP records.')
    approval = action.add_parser('approve', help='Verify a BBL in PLUTO and add the project and lot.')
    approval.add_argument('project_id')
    approval.add_argument('project_name')
    approval.add_argument('verified_bbl')
    args = parser.parse_args()
    if args.workbook.exists():
        workbook = load_workbook(args.workbook)
    elif args.action == 'refresh':
        workbook = Workbook()
        workbook.remove(workbook.active)
        for name, columns in HEADERS.items():
            workbook.create_sheet(name).append(columns)
    else:
        parser.error('The workbook must exist before approving a site.')
    for name, columns in HEADERS.items():
        if name not in workbook or tuple(cell.value for cell in workbook[name][1]) != columns:
            parser.error(f'Unexpected columns on {name}. Use the original tracker headers.')

    if args.action == 'refresh':
        new = filed_through(args.through)
        events = {row[0]: row for row in records(workbook['Events'])}
        events.update(new)
        replace_rows(workbook['Events'], sorted(events.values(), key=lambda row: (row[3], row[0]), reverse=True))
        print(f'{len(new)} filings fetched. {len(events)} unique filings in Events.')
    elif args.action == 'acris':
        datasets = acris.collect(get, source_url, args.through)
        for (name, columns), rows in zip(acris.HEADERS.items(), (*datasets, [])):
            if name not in workbook:
                workbook.create_sheet(name).append(columns)
            elif tuple(cell.value for cell in workbook[name][1]) != columns:
                parser.error(f'Unexpected columns on {name}. Use the original tracker headers.')
            replace_rows(workbook[name], rows)
        print(f'{len(datasets[0])} deeds, {len(datasets[1])} parties, {len(datasets[2])} lots.')
    elif args.action == 'zap':
        if 'ACRIS Transactions' not in workbook or 'ACRIS Lots' not in workbook:
            parser.error('Import ACRIS before running ZAP.')
        datasets = zap.collect(workbook, get, source_url, records)
        for (name, columns), rows in zip(zap.HEADERS.items(), datasets):
            if name not in workbook:
                workbook.create_sheet(name).append(columns)
            elif tuple(cell.value for cell in workbook[name][1]) != columns:
                parser.error(f'Unexpected columns on {name}. Use the original tracker headers.')
            replace_rows(workbook[name], rows)
        print(f'{len(datasets[0])} ZAP projects, {len(datasets[1])} parcel links, {len(datasets[2])} activity rows.')
    elif args.action == 'alerts':
        if not {'ACRIS Transactions', 'ACRIS Lots'} <= set(workbook.sheetnames):
            parser.error('Import ACRIS before building alerts.')
        rows = alerts.build(workbook, get, records, valid_bbl)
        if 'Alerts' not in workbook:
            workbook.create_sheet('Alerts', workbook.sheetnames.index('AI Review') + 1 if 'AI Review' in workbook else None).append(alerts.HEADERS)
        elif tuple(cell.value for cell in workbook['Alerts'][1]) != alerts.HEADERS:
            parser.error('Unexpected columns on Alerts.')
        replace_rows(workbook['Alerts'], rows)
        for row_number, row in enumerate(rows, start=2):
            workbook['Alerts'].row_dimensions[row_number].height = 44 if row[1] != 'Deed watchlist' else 32
        print(f'{len(rows)} unique queue entries.')
    else:
        approve(workbook, args.project_id, args.project_name, args.verified_bbl)
    if args.action != 'alerts':
        review(workbook)
    if args.action not in ('zap', 'alerts'):
        acris.match(workbook, records, replace_rows)
    WIDTHS.update(acris.WIDTHS)
    WIDTHS.update(zap.WIDTHS)
    WIDTHS['Alerts'] = alerts.WIDTHS
    for name in HEADERS | acris.HEADERS | zap.HEADERS | {'Alerts': alerts.HEADERS}:
        if name in workbook:
            format_sheet(workbook[name])
    with NamedTemporaryFile(dir=args.workbook.parent, suffix='.xlsx', delete=False) as tmp:
        destination = Path(tmp.name)
    try:
        workbook.save(destination)
        destination.replace(args.workbook)
    finally:
        destination.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
