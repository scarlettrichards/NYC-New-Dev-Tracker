# NYC New Dev Tracker

Download [the live Excel tracker](NYC-New-Dev-Tracker.xlsx). It includes DOB filings, ACRIS deeds, ZAP records for three pilot lots, and three site briefs. The Projects tab is reserved for approved leads.

## Refresh the workbook

Close the workbook in Excel before running these commands from the repository root.

```sh
python -m pip install openpyxl
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx refresh
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx acris
python scripts/refresh_tracker.py NYC-New-Dev-Tracker.xlsx zap
```
