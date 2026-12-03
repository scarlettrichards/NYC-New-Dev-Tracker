"""Build a deterministic alert queue from the live workbook's loaded records."""
import re
from collections import defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation

from acris import quoted

HEADERS = ('Alert ID', 'Queue', 'Address', 'BBL', 'Trigger', 'Trigger Date',
           'Paired Date', 'Days Apart', 'Source Link', 'Paired Source Link', 'Verify Next')
WIDTHS = (28, 24, 35, 19, 54, 16, 16, 13, 24, 24, 61)


def units(row):
    try:
        number = Decimal(row.get('proposed_dwelling_units') or '0')
        return int(number) if number.is_finite() and number > 0 else 0
    except (InvalidOperation, ValueError):
        return 0


def site_specific(bbl, description):
    # Require an explicit parcel reference. A ZAP parcel association by itself
    # can represent an area-wide action or a lot included for context.
    if re.search(rf'\b{bbl}\b', description):
        return True
    block, lot = int(bbl[1:6]), int(bbl[6:])
    for match in re.finditer(rf'\bblock\s+0*{block}\b\s*,?\s+lots?\s+([0-9][0-9, &and]*)',
                            description, re.IGNORECASE):
        if lot in {int(value) for value in re.findall(r'\d+', match[1])}:
            return True
    return False


def build(workbook, get, records, valid_bbl, details=None):
    events = records(workbook['Events'])
    initial = {row[0]: row for row in events if row[5] == 'New Building'
               and row[0].endswith('-I1') and valid_bbl(row[2])}
    if details is None:
        details = {}
        ids = sorted(initial)
        for i in range(0, len(ids), 80):
            query = {'$where': f"job_filing_number IN ({quoted(ids[i:i+80])})",
                     '$select': 'job_filing_number,proposed_dwelling_units,bbl'}
            for row in get('w9ak-ipjd', **query):
                details[row['job_filing_number']] = row
    missing = initial.keys() - details.keys()
    if missing:
        raise ValueError('DOB details missing for: ' + ', '.join(sorted(missing)))

    alerts = {}
    paired_activity = defaultdict(list)
    labels = {}
    for filing, address, bbl, when, status, kind, source in events:
        if not valid_bbl(bbl):
            continue
        labels.setdefault(bbl, address)
        if kind == 'Full Demolition':
            paired_activity[bbl].append((when, 'full-demolition filing', filing, source, status))
        elif filing in initial and details[filing].get('bbl') == bbl and (count := units(details[filing])):
            job = filing.split('-', 1)[0]
            key = f'NB:{job}:{bbl}'
            alerts[key] = (key, 'Residential application', address, bbl,
                           f'Initial new-building application · {count} proposed dwelling units'
                           + (f' · {status}' if status else ''),
                           when, None, None, source, None,
                           'Confirm residential scope, parent filing status, and first issued permit.')
    if 'ZAP Lots' in workbook and 'ZAP Projects' in workbook:
        projects = {row[0]: row for row in records(workbook['ZAP Projects'])}
        for bbl, project, _ in records(workbook['ZAP Lots']):
            row = projects.get(project)
            if valid_bbl(bbl) and row and row[6] and site_specific(bbl, row[3] or ''):
                paired_activity[bbl].append((row[6], 'site-specific zoning action', project, row[7], row[5]))

    lots = defaultdict(dict)
    for doc, bbl, address, *_ in records(workbook['ACRIS Lots']):
        lots[doc][bbl] = address or labels.get(bbl)
    matched_deeds = set()
    priority_by_lot = {}
    for doc, recorded, _, _, amount, _, _, source in records(workbook['ACRIS Transactions']):
        for bbl, address in lots[doc].items():
            if not valid_bbl(bbl):
                continue
            for when, kind, record_id, link, status in paired_activity[bbl]:
                gap = abs((when - recorded).days)
                if gap > 180:
                    continue
                matched_deeds.add(doc)
                rank = (max(recorded, when), -gap, doc, record_id)
                key = f'PRIORITY:{bbl}'
                verify = ('Confirm the demolition permit, current filing status, and any replacement-building application.'
                          if kind == 'full-demolition filing' else
                          'Confirm action scope and disposition, and verify that it applies to the current proposal.')
                transfer = '$0 recorded transfer' if amount == 0 else 'Recorded deed'
                if amount == 0:
                    verify = 'Sale price unclear. ' + verify
                alert = (key, 'Priority review', address, bbl,
                         f'{transfer} + {kind}' + (f' · {status}' if status else ''),
                         recorded, when, gap, source, link, verify)
                if bbl not in priority_by_lot or rank > priority_by_lot[bbl][0]:
                    priority_by_lot[bbl] = rank, alert
    alerts.update((row[0], row) for _, row in priority_by_lot.values())

    for doc, recorded, _, _, amount, _, _, source in records(workbook['ACRIS Transactions']):
        if doc in matched_deeds:
            continue
        bbls = sorted(bbl for bbl in lots[doc] if valid_bbl(bbl))
        addresses = '; '.join(sorted(set(filter(None, lots[doc].values()))))
        key = f'DEED:{doc}'
        trigger = 'Recorded transfer · $0 recorded, sale price unclear' if amount == 0 else 'Deed recorded'
        verify = ('Check for a same-lot demolition filing or site-specific zoning action. Screen unit transfers before escalating.'
                  if bbls else 'Verify the parcel and BBL before looking for paired activity.')
        alerts[key] = (key, 'Deed watchlist', addresses or None, '; '.join(bbls) or None,
                       trigger, recorded, None, None, source, None, verify)

    queues = {'Priority review': 0, 'Residential application': 1, 'Deed watchlist': 2}
    return sorted(alerts.values(), key=lambda r: (queues[r[1]], -(max(r[5], r[6] or date.min)).toordinal(), r[0]))
