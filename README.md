# NYC New Dev Tracker

Download [the live Excel tracker](NYC-New-Dev-Tracker.xlsx). It includes DOB filings, ACRIS deeds, ZAP records for three pilot lots, and three site briefs. The Projects tab is reserved for approved leads.

## Manhattan permit backtest

Download the [separate 12-month backtest](Manhattan-12-Month-Backtest.xlsx) for permit cohorts, lot histories, sales evidence, and the 180-day deed sample.

## Refresh the workbook

Close the workbook in Excel before running these commands from the repository root.

```sh
python -m pip install openpyxl
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx refresh
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx acris
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx zap
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx alerts
```

## Alerts

Filter the Alerts tab by Queue. Residential alerts use initial DOB NOW new-building filings already in Events with positive proposed dwelling units. Priority review uses the same BBL and a gap of at most 180 days between a deed and a full-demolition filing or a dated zoning action explicitly identifying the parcel. The priority queue shows the latest qualifying pair per lot. Other deeds stay on the watchlist, one row per document.

### Review and freshness

Enter Decision, Reason, Date Reviewed, and Next Step in your working copy of the Alerts tab. Refresh that same workbook to keep the entries by alert ID, including alerts that drop out of the queue and later return. Run Status compares generated alert fields against the last successful refresh. Review edits alone do not flag an alert as changed.

Feed Status shows the newest record loaded in the workbook and the latest date reported by each source, with the date basis and scope. To add a lead to Projects, use the explicit `approve` command with a verified BBL or enter the approved lead directly.
