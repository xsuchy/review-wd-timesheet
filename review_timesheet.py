#!/usr/bin/env python3
"""Review Workday timesheet entries as an HTML calendar."""

import argparse
import calendar
import re
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl

CZECH_HOLIDAYS = {
    (1, 1): "New Year's Day",
    (5, 1): "Labour Day",
    (5, 8): "Liberation Day",
    (7, 5): "Saints Cyril and Methodius Day",
    (7, 6): "Jan Hus Day",
    (9, 28): "Czech Statehood Day",
    (10, 28): "Independent Czechoslovak State Day",
    (11, 17): "Struggle for Freedom and Democracy Day",
    (12, 24): "Christmas Eve",
    (12, 25): "Christmas Day",
    (12, 26): "St. Stephen's Day",
}


def get_holiday_name(d):
    """Return Czech holiday name for a date, or generic 'Holiday'."""
    key = (d.month, d.day)
    # Easter Friday and Monday are movable — not included
    return CZECH_HOLIDAYS.get(key, "Holiday")
from bs4 import BeautifulSoup


def _find_header_row(sheet):
    """Find the last header row containing 'Date' column (most complete section)."""
    best = (None, [])
    for row_idx in range(1, sheet.max_row + 1):
        values = [str(c.value or "").lower() for c in list(sheet.iter_rows(min_row=row_idx, max_row=row_idx))[0]]
        if values and values[0] == "date":
            best = (row_idx, values)
    return best


def _parse_date_cell(val, year_hint):
    """Parse date from various cell formats: datetime, date, or 'Tue, 12/1' string."""
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        m = re.match(r"\w+,\s*(\d{1,2})/(\d{1,2})", val)
        if m:
            return date(year_hint, int(m.group(1)), int(m.group(2)))
    return None


def parse_xlsx(filepath, year_hint=None):
    """Parse time entry XLSX. Returns (person_name, daily_hours, absences, holidays)."""
    if year_hint is None:
        year_hint = date.today().year

    wb = openpyxl.load_workbook(filepath)
    sheet = wb[wb.sheetnames[0]]

    person_name = "Unknown"
    # Try sheet name: "Time Entry- Name - ID"
    match = re.match(r"Time Entry-\s*(.+?)\s*-\s*\d+", sheet.title)
    if match:
        person_name = match.group(1).strip()

    # Scan preamble for "Time Entry: Name - N hours from MM/DD/YYYY to MM/DD/YYYY"
    for row_idx in range(1, min(15, sheet.max_row + 1)):
        cell = sheet.cell(row=row_idx, column=1).value
        if not isinstance(cell, str):
            continue
        m = re.match(r"Time Entry:\s*(.+?)\s*-\s*\d+\s*hours?\s*from\s*(\d{2}/\d{2}/(\d{4}))", cell)
        if m:
            if person_name == "Unknown":
                person_name = m.group(1).strip()
            year_hint = int(m.group(3))
            break
        m = re.match(r"Worker[,:]?\s*(.+)", cell)
        if m and person_name == "Unknown":
            person_name = m.group(1).strip()

    header_row, headers = _find_header_row(sheet)
    if header_row is None:
        return person_name, {}, {}, {}

    col = {}
    for i, h in enumerate(headers):
        if "date" in h and "update" not in h:
            col["date"] = i
        elif "quantity" in h or h == "hours":
            col["quantity"] = i
        elif "updated" in h or "deleted" in h:
            col["status"] = i
        elif "code" in h or "tag" in h or h == "type":
            col["tag"] = i

    daily_hours = defaultdict(float)
    xlsx_absences = {}
    xlsx_holidays = {}

    for row in sheet.iter_rows(min_row=header_row + 1, values_only=True):
        dt_val = row[col["date"]]
        quantity = row[col["quantity"]]
        tag = str(row[col.get("tag", -1)] or "")

        if dt_val is None or quantity is None:
            continue
        if "status" in col:
            status = row[col["status"]]
            if isinstance(status, str) and "Deleted" in status:
                continue

        d = _parse_date_cell(dt_val, year_hint)
        if d is None:
            continue

        if isinstance(quantity, (int, float)):
            hours = float(quantity)
        else:
            q = str(quantity).strip()
            m = re.match(r"([\d.]+)\s*Hours?", q)
            if m:
                hours = float(m.group(1))
            elif q.replace(".", "", 1).isdigit():
                hours = float(q)
            else:
                continue

        if "holiday" in tag.lower():
            xlsx_holidays[d] = get_holiday_name(d)
        elif "time off" in tag.lower() or "pto" in tag.lower() or "leave" in tag.lower():
            prev_type, prev_hours = xlsx_absences.get(d, (tag, 0))
            xlsx_absences[d] = (tag, prev_hours + hours)
        else:
            daily_hours[d] += hours

    return person_name, dict(daily_hours), xlsx_absences, xlsx_holidays


def parse_date_str(s):
    """Parse 'Friday, December 25, 2026' into a date object."""
    return datetime.strptime(s.strip(), "%A, %B %d, %Y").date()


def expand_date_range(s):
    """Parse single date or 'Date to Date' range into list of dates."""
    s = s.strip()
    if " to " in s:
        start_str, end_str = s.split(" to ", 1)
        start, end = parse_date_str(start_str), parse_date_str(end_str)
        dates = []
        cur = start
        while cur <= end:
            dates.append(cur)
            cur += timedelta(days=1)
        return dates
    return [parse_date_str(s)]


def parse_time_off_html(filepath, person_name, year, month):
    """Parse Time Off HTML for absences and holidays. Supports two Workday formats."""
    with open(filepath, "r", encoding="utf-8") as f:
        soup = BeautifulSoup(f.read(), "html.parser")

    chart = soup.find(attrs={"data-automation-id": "chartOuterContainer"})
    if chart:
        return _parse_team_absence_calendar(soup, chart, person_name, year, month)
    return _parse_time_off_calendar(soup, person_name)


def _parse_time_off_calendar(soup, person_name):
    """Old format: Time Off and Leave Calendar with aria-label events."""
    absences = {}
    holidays = defaultdict(list)

    for tag in soup.find_all(attrs={"aria-label": True}):
        label = tag["aria-label"]

        hol_match = re.match(r"Holiday \| (.+?) \| (.+)$", label)
        if hol_match:
            name, date_str = hol_match.group(1), hol_match.group(2)
            try:
                d = parse_date_str(date_str)
                if name not in holidays[d]:
                    holidays[d].append(name)
            except ValueError:
                pass
            continue

        abs_match = re.match(r"Approved \| (.+?) \| (.+?) \| (.+)$", label)
        if abs_match:
            p_name = abs_match.group(1).strip()
            absence_type = abs_match.group(2).strip()
            date_part = abs_match.group(3).strip()
            if p_name.lower() == person_name.lower():
                try:
                    for d in expand_date_range(date_part):
                        absences[d] = (absence_type, None)
                except ValueError:
                    pass

    holidays_str = {d: " / ".join(names) for d, names in holidays.items()}
    return absences, holidays_str


def _parse_team_absence_calendar(soup, chart, person_name, year, month):
    """New format: Team Absence Calendar with SVG timeline events."""
    # 1. Person names in display order
    persons = []
    for opt in soup.find_all(attrs={"data-automation-id": "promptOption"}):
        name = opt.get_text(strip=True)
        if name:
            persons.append(name)

    # 2. Timeline group heights → y ranges per person
    groups = soup.find_all(attrs={"data-automation-id": "timelinegroup"})
    heights = []
    for g in groups:
        m = re.search(r"height:\s*(\d+)px", g.get("style", ""))
        heights.append(int(m.group(1)) if m else 50)

    y_start = heights[0] if heights else 35
    person_y_ranges = []
    for i, person in enumerate(persons):
        h = heights[i + 1] if (i + 1) < len(heights) else 50
        person_y_ranges.append((y_start, y_start + h, person))
        y_start += h

    # 3. Date labels → x-to-date mapping
    date_labels = {}
    for t in chart.find_all("text", attrs={"data-automation-headerlabelattribute": "headerLabelLevel1"}):
        day_text = t.get("data-automation-labeltext", "")
        if not day_text.strip().isdigit():
            continue
        g = t.parent
        while g and g.name != "g":
            g = g.parent
        if not g:
            continue
        m = re.search(r"translate\(([\d.]+)", g.get("transform", ""))
        if not m:
            continue
        x = float(m.group(1))
        date_labels[x] = int(day_text)

    if not date_labels:
        return {}, {}

    sorted_labels = sorted(date_labels.items())
    col_width = sorted_labels[1][0] - sorted_labels[0][0] if len(sorted_labels) >= 2 else 35.5
    first_x = sorted_labels[0][0]

    # Determine start date from first label day number
    first_day = sorted_labels[0][1]
    if first_day > 20:
        prev_month = month - 1 if month > 1 else 12
        prev_year = year if month > 1 else year - 1
        start_date = date(prev_year, prev_month, first_day)
    else:
        start_date = date(year, month, first_day)

    def x_to_date(x):
        idx = round((x - first_x) / col_width)
        return start_date + timedelta(days=idx)

    def y_to_person(y):
        for y_min, y_max, name in person_y_ranges:
            if y_min <= y < y_max:
                return name
        return None

    # 4. Parse event rects
    absences = {}
    holidays = {}

    for rect in chart.find_all("rect", attrs={"data-automation-id": "timelineevent"}):
        x = float(rect.get("x", 0))
        y = float(rect.get("y", 0))
        w = float(rect.get("width", 0))
        cls = rect.get("class", [])

        if "WOS0" in cls:
            d = x_to_date(x)
            if d.month == month:
                holidays.setdefault(d, get_holiday_name(d))
            continue

        person = y_to_person(y)
        if not person or person.lower() != person_name.lower():
            continue

        start_idx = round((x - first_x) / col_width)
        end_idx = round((x + w - first_x) / col_width) - 1
        for i in range(start_idx, end_idx + 1):
            d = start_date + timedelta(days=i)
            if d.month == month:
                absences[d] = ("Time Off", None)

    return absences, holidays


def generate_html(person_name, year, month, daily_hours, absences, holidays, hours_per_day):
    cal = calendar.Calendar(firstweekday=0)
    weeks = cal.monthdatescalendar(year, month)
    month_name = calendar.month_name[month]

    month_total_actual = 0.0
    month_total_expected = 0.0
    rows_html = []

    for week in weeks:
        week_actual = 0.0
        week_expected = 0.0
        cells = []

        for d in week:
            in_month = d.month == month
            is_weekend = d.weekday() >= 5
            is_holiday = d in holidays
            is_absence = d in absences
            hours = daily_hours.get(d, 0)
            absence_type, absence_hours = absences[d] if is_absence else (None, None)

            if in_month and not is_weekend and not is_holiday:
                week_expected += hours_per_day

            day_actual = 0.0
            if in_month:
                day_actual = hours
                if is_absence and not is_weekend and not is_holiday:
                    if absence_hours is not None:
                        day_actual = hours + absence_hours
                    else:
                        day_actual = max(hours, hours_per_day)
                week_actual += day_actual

            if not in_month:
                bg = "#fafafa"
            elif is_weekend:
                bg = "#f0f0f0"
            elif is_holiday:
                bg = "#e0e0e0"
            elif is_absence:
                bg = "#d4e6f1"
            elif hours == 0:
                bg = "#f8d7da"
            else:
                bg = "#ffffff"

            parts = []
            if in_month:
                parts.append(f'<div class="day-num">{d.day}</div>')
                if hours > 0:
                    parts.append(f'<div class="hours">{hours:g}h</div>')
                if is_holiday:
                    parts.append(f'<div class="holiday">{holidays[d]}</div>')
                if is_absence:
                    label = absence_type or "Time Off"
                    if absence_hours is not None and absence_hours != hours_per_day:
                        label += f": {absence_hours:g}h"
                    parts.append(f'<div class="absence">{label}</div>')
                if not is_weekend and not is_holiday and not is_absence and hours == 0:
                    parts.append('<div class="missing">\u2014</div>')

            cells.append(f'<td style="background:{bg}">{"".join(parts)}</td>')

        week_diff = week_actual - week_expected
        diff_cls = "positive" if week_diff > 0 else "negative" if week_diff < 0 else "zero"
        diff_str = f"+{week_diff:g}" if week_diff > 0 else f"{week_diff:g}"

        cells.append(f'<td class="summary">{week_actual:g}</td>')
        cells.append(f'<td class="summary {diff_cls}">{diff_str}</td>')
        rows_html.append(f'<tr>{"".join(cells)}</tr>')

        month_total_actual += week_actual
        month_total_expected += week_expected

    month_diff = month_total_actual - month_total_expected
    month_diff_cls = "positive" if month_diff > 0 else "negative" if month_diff < 0 else "zero"
    month_diff_str = f"+{month_diff:g}" if month_diff > 0 else f"{month_diff:g}"

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Timesheet: {person_name} \u2014 {month_name} {year}</title>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 20px; }}
h1 {{ font-size: 1.4em; }}
table {{ border-collapse: collapse; width: 100%; max-width: 1000px; }}
th, td {{ border: 1px solid #ccc; padding: 8px; text-align: center; vertical-align: top; min-width: 80px; }}
th {{ background: #333; color: #fff; }}
.day-num {{ font-weight: bold; font-size: 1.1em; margin-bottom: 4px; }}
.hours {{ color: #2c3e50; font-size: 1.2em; }}
.holiday {{ color: #666; font-size: 0.75em; font-style: italic; }}
.absence {{ color: #2874a6; font-size: 0.8em; }}
.missing {{ color: #c0392b; font-size: 1.2em; }}
.summary {{ font-weight: bold; font-size: 1.1em; vertical-align: middle; }}
.positive {{ color: #27ae60; }}
.negative {{ color: #c0392b; }}
.zero {{ color: #333; }}
.month-total {{ background: #f8f9fa; font-weight: bold; font-size: 1.1em; }}
.legend {{ margin-top: 20px; max-width: 1000px; }}
.legend h3 {{ font-size: 1em; margin-bottom: 8px; }}
.legend-items {{ display: flex; flex-wrap: wrap; gap: 16px; }}
.legend-item {{ display: flex; align-items: center; gap: 6px; font-size: 0.9em; }}
.legend-swatch {{ width: 20px; height: 20px; border: 1px solid #ccc; display: inline-block; }}
</style>
</head>
<body>
<h1>Timesheet: {person_name} \u2014 {month_name} {year}</h1>
<p>Expected: {hours_per_day:g}h/day</p>
<table>
<thead>
<tr><th>Mon</th><th>Tue</th><th>Wed</th><th>Thu</th><th>Fri</th><th>Sat</th><th>Sun</th><th>Total</th><th>+/\u2212</th></tr>
</thead>
<tbody>
{"".join(rows_html)}
<tr class="month-total">
<td colspan="7" style="text-align:right">Month Total (expected: {month_total_expected:g}h)</td>
<td class="summary">{month_total_actual:g}</td>
<td class="summary {month_diff_cls}">{month_diff_str}</td>
</tr>
</tbody>
</table>
<div class="legend">
<h3>Legend</h3>
<div class="legend-items">
<div class="legend-item"><span class="legend-swatch" style="background:#ffffff"></span> Work day</div>
<div class="legend-item"><span class="legend-swatch" style="background:#d4e6f1"></span> Absence (counts as full day)</div>
<div class="legend-item"><span class="legend-swatch" style="background:#e0e0e0"></span> Holiday</div>
<div class="legend-item"><span class="legend-swatch" style="background:#f0f0f0"></span> Weekend</div>
<div class="legend-item"><span class="legend-swatch" style="background:#f8d7da"></span> Missing hours</div>
</div>
</div>
</body>
</html>"""


def main():
    parser = argparse.ArgumentParser(description="Review Workday timesheet as HTML calendar")
    parser.add_argument("time_entry", help="Time Entry XLSX file")
    parser.add_argument("time_off", help="Time Off HTML file")
    parser.add_argument("--hours-per-day", type=float, default=8,
                        help="Expected hours per day (default: 8)")
    parser.add_argument("--output", default="timesheet.html",
                        help="Output HTML file (default: timesheet.html)")
    parser.add_argument("--name", help="Person name (auto-detected from XLSX if possible)")
    parser.add_argument("--year", type=int, help="Year for dates without year (default: current)")
    args = parser.parse_args()

    year_hint = args.year or date.today().year
    person_name, daily_hours, xlsx_absences, xlsx_holidays = parse_xlsx(args.time_entry, year_hint)
    if args.name:
        person_name = args.name
    print(f"Person: {person_name}")
    print(f"Time entries: {len(daily_hours)} days")
    print(f"XLSX absences: {len(xlsx_absences)} days")
    print(f"XLSX holidays: {len(xlsx_holidays)} days")

    all_dates = list(daily_hours.keys()) + list(xlsx_absences.keys()) + list(xlsx_holidays.keys())
    if all_dates:
        target_month = Counter(d.month for d in all_dates).most_common(1)[0][0]
        target_year = Counter(d.year for d in all_dates).most_common(1)[0][0]
    else:
        today = date.today()
        target_month, target_year = today.month, today.year

    absences, holidays = parse_time_off_html(args.time_off, person_name, target_year, target_month)
    print(f"HTML absences: {len(absences)} days")
    print(f"HTML holidays: {len(holidays)} days")

    # Merge: XLSX data takes precedence (has hours), HTML supplements
    for d, t in xlsx_absences.items():
        absences[d] = t
    for d, t in xlsx_holidays.items():
        holidays[d] = t

    html = generate_html(person_name, target_year, target_month,
                         daily_hours, absences, holidays, args.hours_per_day)
    output_path = Path(args.output)
    output_path.write_text(html, encoding="utf-8")
    print(f"Written to {output_path}")


if __name__ == "__main__":
    main()
