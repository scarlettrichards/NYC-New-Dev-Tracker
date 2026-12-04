"""Record verified condo filing checks and update the Excel comparison."""
import argparse
import csv
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HISTORY = ('Date Checked', 'Address', 'Track', 'File Number', 'Submitted', 'Accepted',
           'Sales Start', 'Status', 'Source Link', 'Notes')
WEEK = ('Address', 'Track', 'Change', 'Current Status', 'Previous Status',
        'Date Checked', 'Previous Check', 'File Number', 'Submitted', 'Accepted',
        'Sales Start', 'Source Link', 'Notes')
PROJECTS = ('Address', 'Sponsor', 'Architect of Record', 'Interior Designer',
            'Sales Team', 'Sponsor / Team Source', 'Design / Team Source')
AG = 'https://offeringplandatasearch.ag.ny.gov/REF/welcome.jsp'
PROJECT_ROWS = (
    ('101 Franklin Street', 'Franklin 2024 Propco LLC', 'Hill West Architects',
     'Rees Roberts + Partners', 'Corcoran Sunshine Marketing Group', 'https://101franklin.com/',
     'https://newyorkyimby.com/2026/03/renderings-reveal-101-franklin-streets-condo-conversion-expansion-in-tribeca-manhattan.html'),
    ('550 West 21st Street', '550W21 Owner LLC', 'SLCE Architects',
     'Thomas Juul-Hansen', 'Corcoran Sunshine Marketing Group', 'https://www.550w21.com/about',
     'https://streeteasy.com/building/550w21?unit_type=sales'),
)
COLORS = {'Baseline': 'DCEAF7', 'Changed': 'FFEDBD', 'Unchanged': 'ECF2F5'}
TRACK_ORDER = {'CPS-1': 0, 'Offering plan': 1, 'Public sales': 2}
CHECKED_DATE = (0, 4, 5, 6)


def date_value(value):
    return value.date() if isinstance(value, datetime) else value


def read_checks(path):
    with path.open(encoding='utf-8-sig', newline='') as file:
        reader = csv.DictReader(file)
        if reader.fieldnames != list(HISTORY):
            raise ValueError('Use the header row from condo/baseline.csv.')
        for row in reader:
            fields = [row[key].strip() or None for key in HISTORY]
            for index in CHECKED_DATE:
                if fields[index] and fields[index] != 'Unverified':
                    fields[index] = date.fromisoformat(fields[index])
            checked, address, track, file_number, _, _, _, status, source, _ = fields
            if not isinstance(checked, date) or not address or track not in TRACK_ORDER or not status:
                raise ValueError('Each row needs an address, recognized track, check date, and status.')
            if track != 'Public sales' and not file_number:
                raise ValueError('Filing rows require a file number or Unverified.')
            if not source or not source.startswith('https://'):
                raise ValueError('Each row requires an HTTPS source link.')
            yield tuple(fields)


def write_table(sheet, headers, values, widths, header_row=1):
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = f'C{header_row + 1}'
    for column, (heading, width) in enumerate(zip(headers, widths), start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
        cell = sheet.cell(header_row, column, heading)
        cell.fill = PatternFill('solid', fgColor='173353')
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(vertical='center', wrap_text=True)
    sheet.row_dimensions[header_row].height = 28
    for idx, row in enumerate(values, start=header_row+1):
        sheet.row_dimensions[idx].height = 43
        for column, value in enumerate(row, start=1):
            cell = sheet.cell(idx, column, value)
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            if isinstance(value, date):
                cell.number_format = 'mmm d, yyyy'
            if isinstance(value, str):
                cell.data_type = 's'
                if 'Source' in headers[column-1] and value.startswith('https://'):
                    cell.hyperlink = value
                    cell.value = 'AG search · use file number' if value == AG else 'Open source'
                    cell.style = 'Hyperlink'
                    cell.alignment = Alignment(wrap_text=True, vertical='center')
            color = COLORS.get(value) if headers[column-1] == 'Change' else None
            cell.fill = PatternFill('solid', fgColor=color or ('F0F5FA' if idx % 2 else 'FFFFFF'))
    sheet.auto_filter.ref = f'A{header_row}:{get_column_letter(len(headers))}{sheet.max_row}'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('checks', type=Path)
    args = parser.parse_args()
    if args.workbook.exists():
        workbook = load_workbook(args.workbook)
        history = workbook['Filing History']
        entries = [tuple(date_value(cell.hyperlink.target if cell.hyperlink else cell.value) for cell in row)
                   for row in history.iter_rows(min_row=2) if row[0].value]
    else:
        workbook = Workbook()
        workbook.active.title = 'This Week'
        profiles = workbook.create_sheet('Projects')
        write_table(profiles, PROJECTS, PROJECT_ROWS, (26, 27, 26, 26, 34, 26, 26))
        workbook.create_sheet('Filing History')
        entries = []

    # The same address, track, and check date updates the snapshot in place.
    checks = {(row[0], row[1], row[2]): row for row in entries}
    for row in read_checks(args.checks):
        checks[(row[0], row[1], row[2])] = row
    ordered = sorted(checks.values(), key=lambda row: (row[0], row[1], TRACK_ORDER[row[2]]))
    by_track = defaultdict(list)
    for row in ordered:
        by_track[(row[1], row[2])].append(row)

    review = []
    tracked = {row[0]: idx for idx, row in enumerate(PROJECT_ROWS)}
    for (address, track), rows in sorted(by_track.items(), key=lambda x: (
            tracked.get(x[0][0], len(tracked)), x[0][0], TRACK_ORDER[x[0][1]])):
        current = rows[-1]
        previous = rows[-2] if len(rows) > 1 else None
        change = 'Baseline' if previous is None else 'Changed' if current[3:8] != previous[3:8] else 'Unchanged'
        review.append((address, track, change, current[7], previous[7] if previous else '—',
                       current[0], previous[0] if previous else None, *current[3:7], *current[8:]))
    del workbook['This Week']
    del workbook['Filing History']
    week = workbook.create_sheet('This Week', 0)
    history = workbook.create_sheet('Filing History')
    write_table(history, HISTORY, reversed(ordered), (16, 27, 17, 15, 17, 17, 17, 35, 28, 55))
    write_table(week, WEEK, review, (25, 16, 13, 37, 30, 16, 16, 15, 16, 16, 16, 28, 53), header_row=5)
    notes = (
        ('Condo Filing Tracker', 29),
        ('Check the official filing by searching its file number. A blank acceptance field is recorded as Unverified. Public sales are tracked independently.', 23),
        ('Discovery test on Dec 4, 2026 · CD2604% returned 12 visible rows statewide. Opening CD260410 verified 327 Broome Street in Manhattan, submitted Nov 30.', 23),
        ('Public search shows file ID, name, address and type. A paid feed would need date and borough filters, coverage of new submissions and acceptances, and stable record IDs or links.', 23),
    )
    for idx, (label, height) in enumerate(notes, start=1):
        week.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=len(WEEK))
        cell = week.cell(idx, 1, label)
        cell.font = Font(bold=idx == 1, size=18 if idx == 1 else 11, color='173353')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
        week.row_dimensions[idx].height = height
    workbook.active = 0
    with NamedTemporaryFile(dir=args.workbook.parent, suffix='.xlsx', delete=False) as tmp:
        target = Path(tmp.name)
    try:
        workbook.save(target)
        target.replace(args.workbook)
    finally:
        target.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
