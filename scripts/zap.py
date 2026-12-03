"""Join the three pilot tax lots to NYC Planning's ZAP project and parcel feeds."""
from datetime import date

from acris import paged, parse_date, quoted

PROJECTS = 'hgx4-8ukb'
PARCELS = '2iga-a6mk'
SITES = {
    '1007080001': '438 11th Avenue',
    '1015480027': '1645 First Avenue',
    '1016670034': '228 East 118th Street',
}
NO_MATCH = 'No ZAP match found'
HEADERS = {
    'ZAP Projects': ('ZAP Project ID', 'Project Name', 'Action Codes', 'Zoning Action / Description',
                     'Project Status', 'Latest Milestone', 'Milestone Date', 'Source Link'),
    'ZAP Lots': ('BBL', 'ZAP Project ID', 'Parcel Source Link'),
    'Site Activity': ('BBL', 'Site', 'Source', 'Record ID', 'Activity', 'Status / Milestone',
                      'Event Date', 'Source Link'),
}
WIDTHS = {
    'ZAP Projects': (20, 47, 20, 70, 24, 31, 17, 30),
    'ZAP Lots': (17, 20, 34),
    'Site Activity': (17, 29, 12, 23, 48, 35, 17, 30),
}


def milestone(row):
    if row.get('current_milestone'):
        return row['current_milestone'], parse_date(row.get('current_milestone_date'))
    for key, label in (('completed_date', 'Project completed'), ('approval_date', 'Project approved'),
                       ('certified_referred', 'Certified / referred'), ('noticed_date', 'Noticed'),
                       ('app_filed_date', 'Application filed')):
        if row.get(key):
            return label, parse_date(row[key])
    return 'Milestone not published', None


def collect(wb, get, source_url, records):
    parcels = paged(get, PARCELS, 'bbl IN (' + ','.join(SITES) + ')', 'bbl,project_id')
    links = sorted({(row['bbl'], row['project_id']) for row in parcels if row.get('project_id')})
    ids = sorted({key for _, key in links})
    rows = paged(get, PROJECTS, 'project_id IN (' + quoted(ids) + ')', '*') if ids else []
    projects = {}
    for row in rows:
        key = row['project_id']
        latest, when = milestone(row)
        projects[key] = (key, row.get('project_name'), row.get('actions'), row.get('project_brief'),
                         row.get('project_status'), latest, when, source_url(PROJECTS, project_id=key))
    lot_rows = [(bbl, key, source_url(PARCELS, bbl=bbl, project_id=key)) for bbl, key in links]
    activity = []
    linked_bbls = set()
    for bbl, key in links:
        linked_bbls.add(bbl)
        if key in projects:
            _, name, _, _, status, latest, when, source = projects[key]
            activity.append((bbl, SITES[bbl], 'ZAP', key, name, f'{latest} ({status})', when, source))
        else:
            activity.append((bbl, SITES[bbl], 'ZAP', key, 'Parcel linked; project details unavailable',
                             None, None, source_url(PROJECTS, project_id=key)))
    for bbl in SITES.keys() - linked_bbls:
        activity.append((bbl, SITES[bbl], 'ZAP', None, NO_MATCH, None, None, source_url(PARCELS, bbl=bbl)))
    deeds = {row[0]: row for row in records(wb['ACRIS Transactions'])}
    for key, bbl in sorted({(row[0], row[1]) for row in records(wb['ACRIS Lots']) if row[1] in SITES}):
        deed = deeds[key]
        activity.append((bbl, SITES[bbl], 'ACRIS', key, 'Deed recorded', deed[3], deed[1], deed[7]))
    for key, _, bbl, when, status, kind, source in records(wb['Events']):
        if bbl in SITES:
            activity.append((bbl, SITES[bbl], 'DOB', key, kind, status, when, source))
    activity.sort(key=lambda row: (row[0], -(row[6] or date.min).toordinal(), row[2], row[3] or ''))
    return list(projects.values()), lot_rows, activity
