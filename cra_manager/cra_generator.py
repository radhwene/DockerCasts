import os
import xlrd
from xlutils.copy import copy
import datetime
import calendar
import holidays

def get_day_name(dt):
    """Returns day name initial (L, M, M, J, V, S, D)."""
    french_days = ['L', 'M', 'M', 'J', 'V', 'S', 'D']
    return french_days[dt.weekday()]

def get_english_day_name(dt):
    """Returns English day name abbr (Mo, Tu, We, Th, Fr, Sa, Su)."""
    english_days = ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa', 'Su']
    return english_days[dt.weekday()]

def generate_cra(year, month, days_worked, output_path):
    """
    Generates a CRA file.

    Args:
        year (int): Year
        month (int): Month (1-12)
        days_worked (list): List of integers (1-31) representing worked days.
        output_path (str): Output file path.
    """
    template_path = os.path.join(os.path.dirname(__file__), 'resources', 'CRA_template.xls')
    rb = xlrd.open_workbook(template_path, formatting_info=True)
    wb = copy(rb)
    sheet = wb.get_sheet(0)

    # Update Header
    sheet.write(10, 22, month)
    sheet.write(10, 29, year)

    # Calculate days in month
    num_days = calendar.monthrange(year, month)[1]
    base_date = datetime.date(1899, 12, 30)

    # Get French holidays
    fr_holidays = holidays.France(years=year)

    # Clear existing data
    for c in range(3, 34):
        sheet.write(15, c, "")
        sheet.write(16, c, "")
        sheet.write(17, c, "")
        sheet.write(18, c, "") # Worked
        sheet.write(19, c, "") # Off

    total_worked = 0
    total_off = 0

    for day in range(1, num_days + 1):
        dt = datetime.date(year, month, day)
        delta = dt - base_date
        excel_date = float(delta.days)

        col_idx = 2 + day # Day 1 is col 3

        # Write Date
        sheet.write(15, col_idx, excel_date)

        # Write Day Names
        sheet.write(16, col_idx, get_day_name(dt))
        sheet.write(17, col_idx, get_english_day_name(dt))

        # Check Work status
        if day in days_worked:
            sheet.write(18, col_idx, 1.0)
            total_worked += 1
        elif dt in fr_holidays:
            # It is a holiday and NOT worked
            sheet.write(19, col_idx, 1.0) # Mark as Off Day
            total_off += 1

    # Update Total Worked (Row 18, Col 35)
    sheet.write(18, 35, total_worked)
    # Update Total Off (Row 19, Col 35) ?
    # I should probably sum it too if the template supports it.
    # The template analysis showed:
    # Row 19: ... 0.0 ... 0
    # I'll check if there is a total cell for Row 19.
    # In `find_coordinates.py` output: Row 19 ended ...
    # Wait, Row 18 had Col 35: 7.0.
    # Row 19 didn't show Col 35 in the snippet.
    # Let's write it anyway, it's safer.
    sheet.write(19, 35, total_off)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"Generated CRA at {output_path}")

if __name__ == "__main__":
    generate_cra(2025, 10, [1, 2, 3], "cra_manager/test_cra.xls")
