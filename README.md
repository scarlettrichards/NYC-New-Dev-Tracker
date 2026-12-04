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

## Condo filing tracker

[Download the separate Condo Filing Tracker](Condo%20Filing%20Tracker.xlsx). Check filings in the [NY Attorney General's database](https://offeringplandatasearch.ag.ny.gov/REF/welcome.jsp) by file number. The official cards open through the search form, so workbook links lead to that form and the adjacent file number identifies the record.

Record checked observations using the headers in [the baseline CSV](condo/baseline.csv). Use the same address and track as the prior check, a fresh check date, and the source link. Leave non-applicable dates blank and use `Unverified` when an applicable date is unknown. Close Excel and apply the check to the same workbook.

```sh
python scripts/condo_tracker.py "Condo Filing Tracker.xlsx" path/to/checked-observations.csv
```

This Week compares each observation against the prior saved check. Filing History retains the observations, with one row per date, address, and track. Public sales are checked separately from AG status.

## Manhattan condo updates

Download [NYC Condo Filing Tracker.xlsx](NYC%20Condo%20Filing%20Tracker.xlsx). **This Week** opens to the newest changes. **Projects** keeps public contact details and the future watchlist. **Filing History** has dated checks and original file IDs.

1. In the [NY Attorney General’s Offering Plan Database](https://offeringplandatasearch.ag.ny.gov/REF/welcome.jsp), search the saved file ID and confirm the address. Also search each address and its aliases for new CPS-1 or offering-plan IDs. Open the official card and record Submitted Date and Accepted Date separately. Record a blank acceptance field as `Unverified`.
2. Check the official project or sales-team page for public sales and contact information separately. For discovery, search a year-and-series wildcard such as `CD2604%`. Screen results for a Manhattan address, open each candidate’s card to verify its date, and check it against the Projects address and alias columns. This test found CD260410 at 327 Broome Street, submitted November 30, 2026. The public search has no Manhattan date-range export for submissions or acceptances. An automated source would need a complete date-filtered feed with original IDs, both event dates, and corrections.
3. Copy the headers from [the baseline checks](manhattan-condo/baseline.csv) into a new CSV. Enter the New York check date on each observation. If a lookup fails, use `Failed` under Lookup Result and describe it in Notes. To add a newly discovered address, include it in a [profiles CSV](manhattan-condo/projects.csv) and pass `--profiles path/to/profiles.csv`. Close Excel and apply the check to your existing workbook.

```sh
python -m pip install openpyxl
python scripts/manhattan_condo_tracker.py "NYC Condo Filing Tracker.xlsx" path/to/checks.csv
```

The public lookup is manual. The script compares saved observations, preserves the last successful record after a failed lookup, and deduplicates reruns for the same date, development, track, and file ID.
