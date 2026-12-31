# Workday Timesheet Review

Generates an HTML calendar view from Workday time entry and absence data. Shows daily hours, absences, holidays, and weekly/monthly totals with variance from expected hours.

## How to get the data from Workday

### Time Entry (XLSX)

1. Open **Time Entry Approval** in Workday
2. Click **Export to Excel**
3. Save the file (e.g., `Time_Entry.xlsx`)

### Time Off (HTML)

1. Navigate to **Team → Team Time → Team Absence Calendar**
2. Do **not** select any specific worker
3. Select **Month** view
4. Save the page as **HTML (complete)** in your browser (Ctrl+S / Cmd+S)

## Usage

```
python3 review_timesheet.py <time_entry.xlsx> <time_off.html> [options]
```

### Options

| Option | Description |
|---|---|
| `--hours-per-day N` | Expected working hours per day (default: 8) |
| `--output FILE` | Output HTML file (default: `timesheet.html`) |
| `--name "Name"` | Person name, if not auto-detected from XLSX |
| `--year YYYY` | Year for dates without year in XLSX |

### Example

```
python3 review_timesheet.py Time_Entry.xlsx 'Time Off.html' --output timesheet.html
```

## Dependencies

- Python 3
- `openpyxl`
- `beautifulsoup4`

Install with:

```
pip install openpyxl beautifulsoup4
```
