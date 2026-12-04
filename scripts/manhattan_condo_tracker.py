"""Apply independently checked condo observations to the Manhattan workbook."""
import argparse
import csv
from collections import defaultdict
from datetime import date
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from condo_tracker import AG, date_value, write_table

UNKNOWN = 'Unverified'
CHECKS = ('Date Checked', 'Address', 'Track', 'File ID', 'Submitted', 'Accepted',
          'Public Sales Start', 'Status', 'Lookup Result', 'Source Link', 'Notes')
HISTORY = CHECKS + ('Official Event Date', 'Date First Seen')
WEEK = ('Address', 'Neighborhood', 'What Changed', 'Previous Status', 'Current Status',
        'Official Event Date', 'Date First Seen', 'Sales Team / Public Contact', 'Source Link')
TRACKS = ('CPS-1', 'Offering plan', 'Public sales', 'AG watch')
PROFILE = ('Address', 'Aliases', 'Neighborhood', 'Developer / Sponsor', 'Architect of Record',
           'Interior Designer', 'Residential Units', 'Sales & Marketing', 'Public Sales Contact',
           'Contact Source', 'Profile Source', 'Notes', 'Tracking')
PROJECTS = PROFILE + (
    'CPS-1 File ID', 'CPS-1 Status', 'CPS-1 Submitted', 'CPS-1 Accepted', 'CPS-1 Source',
    'Offering Plan File ID', 'Offering Plan Status', 'Offering Plan Submitted',
    'Offering Plan Accepted', 'Offering Plan Source', 'Public Sales Status', 'Public Sales Start',
    'Public Sales Source', 'Last Checked', 'Last Successful Check', 'Check Result',
)


def read_csv(path, headers):
    with path.open(newline='', encoding='utf-8-sig') as source:
        rows = csv.DictReader(source)
        if tuple(rows.fieldnames or ()) != headers:
            raise ValueError(f'Unexpected columns in {path}.')
        for row in rows:
            yield tuple((row[key] or '').strip() or None for key in headers)


def read_sheet(sheet):
    for row in sheet.iter_rows(min_row=2):
        if row[0].value:
            yield tuple(date_value(cell.hyperlink.target if cell.hyperlink else cell.value) for cell in row)


def dated(value):
    return value if isinstance(value, date) else None


def event_date(row):
    return dated(row[6]) if row[2] == 'Public sales' else dated(row[5]) or dated(row[4])


def official_event(row):
    if row[2] == 'Public sales':
        return row[2]
    return f'{row[2]} ' + ('accepted' if dated(row[5]) else 'submitted')


def summarize(rows):
    """Return the latest successful observation per filing and its prior state."""
    key_rows = defaultdict(list)
    first_seen = {}
    project_first = {}
    history = []
    for row in sorted(rows, key=lambda r: (r[0], r[1], r[2], r[3] or '')):
        day, address, track, identifier, *_ = row
        key = address, track, identifier
        if row[8] == 'Failed':
            history.append((*row, None, None))
            continue
        event_key = (*key, *row[4:8])
        first_seen.setdefault(event_key, day)
        history.append((*row, event_date(row), first_seen[event_key]))
        key_rows[key].append(history[-1])
        if track in TRACKS[:2] and identifier not in (None, UNKNOWN):
            project_first.setdefault(address, day)
    return key_rows, project_first, history


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('checks', type=Path)
    parser.add_argument('--profiles', type=Path)
    args = parser.parse_args()
    exists = args.workbook.exists()
    if not exists and not args.profiles:
        parser.error('--profiles is required when creating a workbook.')
    if exists:
        workbook = load_workbook(args.workbook)
        profiles = {r[0]: r[:len(PROFILE)] for r in read_sheet(workbook['Projects'])}
        saved = [r[:len(CHECKS)] for r in read_sheet(workbook['Filing History'])]
    else:
        workbook = Workbook()
        workbook.remove(workbook.active)
        profiles, saved = {}, []
    if args.profiles:
        for row in read_csv(args.profiles, PROFILE):
            units = int(row[6]) if row[6] and row[6].isdigit() else UNKNOWN
            profiles[row[0]] = (*row[:6], units, *row[7:])
    snapshots = {(r[0], r[1], r[2], r[3]): r for r in saved}
    for raw in read_csv(args.checks, CHECKS):
        row = list(raw)
        for index in (0, 4, 5, 6):
            if row[index] and row[index] != UNKNOWN:
                row[index] = date.fromisoformat(row[index])
        if not isinstance(row[0], date) or row[1] not in profiles or row[2] not in TRACKS or row[8] not in ('Checked', 'Failed'):
            raise ValueError('Each check needs a date, tracked address, valid track and outcome.')
        if not row[9] or not row[9].startswith('https://'):
            raise ValueError('Each observation needs an HTTPS source.')
        if row[8] == 'Failed' and not row[10]:
            raise ValueError('Describe the failed lookup in Notes.')
        if row[8] == 'Checked' and not row[7]:
            raise ValueError('Each successful check needs an observed status.')
        if row[2] in TRACKS[:2] and not row[3]:
            raise ValueError('Use the original filing ID or Unverified.')
        key = tuple(row[:4])
        saved_row = snapshots.get(key)
        if row[8] == 'Failed' and saved_row and saved_row[8] == 'Checked':
            # Keep both same-day observations when a later attempt fails.
            key += ('Failed',)
        snapshots[key] = tuple(row)
    key_rows, project_first, history = summarize(snapshots.values())
    if not history:
        raise ValueError('The tracker needs at least one dated check.')
    run_day = max(row[0] for row in history)
    successful_days = {r[0] for r in history if r[8] == 'Checked'}
    previous_run = max((day for day in successful_days if day < run_day), default=None)
    failures = [r for r in history if r[0] == run_day and r[8] == 'Failed']

    def current(address, track):
        options = [rows[-1] for (a, t, _), rows in key_rows.items() if (a, t) == (address, track)]
        return max(options, key=lambda r: (bool(r[3] and r[3] != UNKNOWN),
                                           event_date(r) or date.min, r[0], r[3] or ''), default=None)

    week_rows, project_rows = [], []
    for address, profile in profiles.items():
        cps, plan, sales = (current(address, track) for track in TRACKS[:3])
        checks = [r for r in history if r[1] == address]
        last = max((r[0] for r in checks), default=None)
        successful = max((r[0] for r in checks if r[8] == 'Checked'), default=None)
        contact = ' · '.join(value for value in profile[7:9] if value and value != UNKNOWN) or UNKNOWN
        filing_fields = []
        for item in (cps, plan):
            filing_fields.extend((item[3], item[7], item[4], item[5], item[9]) if item else (UNKNOWN, UNKNOWN, UNKNOWN, UNKNOWN, AG))
        outcome = ('Lookup failed · see Filing History' if any(r[0] == last and r[8] == 'Failed' for r in checks)
                   else 'Checked' if last else UNKNOWN)
        project_rows.append((*profile, *filing_fields, *(sales[7:8] + (sales[6], sales[9]) if sales else (UNKNOWN, UNKNOWN, None)),
                             last, successful, outcome))
        if project_first.get(address) == run_day:
            last_filing = max((r for r in (cps, plan) if r), key=lambda r: event_date(r) or date.min, default=None)
            if last_filing:
                status = f'{official_event(last_filing)} · {last_filing[3]}'
                status += f'\nSales: {sales[7] if sales else UNKNOWN}'
                week_rows.append((address, profile[2], 'Added to tracker', '—', status, event_date(last_filing),
                                  run_day, contact, last_filing[9]))
            continue
        for (owner, track, identifier), series in key_rows.items():
            latest = series[-1]
            if owner != address or track == 'AG watch' or latest[0] != run_day:
                continue
            older = next((r for r in reversed(series) if r[0] < run_day), None)
            if older and latest[4:8] == older[4:8]:
                continue
            if older and all(not dated(latest[i]) and dated(older[i]) for i in (4, 5) if latest[i] != older[i]) and latest[7] == older[7]:
                continue
            if track == 'Public sales' and (latest[7] == UNKNOWN or latest[7].lower().endswith('unverified')):
                continue
            changes = []
            if track != 'Public sales':
                for index, name in ((4, 'submitted'), (5, 'accepted')):
                    if dated(latest[index]) and (not older or latest[index] != older[index]):
                        label = f'{track} {name}' + (' date updated' if older and dated(older[index]) else '')
                        changes.append((label, latest[index]))
            if not changes:
                changes.append((f'{track} status changed', event_date(latest)))
            for what, when in changes:
                week_rows.append((address, profile[2], what, older[7] if older else '—',
                                  f'{latest[7]}' + (f' · {identifier}' if identifier else ''),
                                  when, latest[-1], contact, latest[9]))

    for name in ('This Week', 'Projects', 'Filing History'):
        if name in workbook:
            del workbook[name]
    weekly = workbook.create_sheet('This Week', 0)
    # Place dated milestones first. Keep launch dates separate from filing dates.
    week_rows.sort(key=lambda row: (-(row[5] or date.min).toordinal(), row[0], row[2]))
    write_table(weekly, WEEK, week_rows, (24, 17, 23, 22, 42, 17, 17, 40, 23), header_row=5)
    heading = f'Baseline · {run_day:%b %d, %Y}' if previous_run is None else f'{run_day:%b %d, %Y} check · previous successful check {previous_run:%b %d, %Y}'
    for index, row in enumerate(week_rows, start=6):
        contact_source = profiles[row[0]][9]
        if contact_source:
            weekly.cell(index, 8).hyperlink = contact_source
    notes = ('NYC Condo Filing Tracker', heading,
             f'{len(week_rows)} update rows · {len(failures)} failed lookups' + (' · see Filing History for failures' if failures else ''),
             'AG source opens the search form. Use the file ID shown in Current Status or Filing History.')
    for index, label in enumerate(notes, start=1):
        weekly.merge_cells(start_row=index, start_column=1, end_row=index, end_column=len(WEEK))
        weekly.cell(index, 1, label).font = Font(size=18 if index == 1 else 11, bold=index < 3, color='173353')
        weekly.row_dimensions[index].height = 29 if index == 1 else 20
    write_table(workbook.create_sheet('Projects'), PROJECTS, project_rows,
                (24, 27, 17, 37, 25, 24, 14, 30, 29, 23, 23, 57, 16,
                 16, 24, 16, 16, 24, 16, 24, 16, 16, 24, 37, 16, 23, 16, 16, 28))
    write_table(workbook.create_sheet('Filing History'), HISTORY, reversed(history),
                (16, 24, 17, 15, 16, 16, 17, 37, 16, 25, 53, 17, 17))
    workbook.active = 0
    with NamedTemporaryFile(dir=args.workbook.parent, suffix='.xlsx', delete=False) as handle:
        destination = Path(handle.name)
    try:
        workbook.save(destination)
        destination.replace(args.workbook)
    finally:
        destination.unlink(missing_ok=True)


if __name__ == '__main__':
    main()
