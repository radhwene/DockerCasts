import os
import openpyxl
from openpyxl.utils import get_column_letter

def generate_ndf(year, month, name, expenses, output_path):
    """
    Generates an NDF file.

    Args:
        year (int): Year
        month (int): Month
        name (str): User Name
        expenses (list of dict): List of expenses. Each dict has 'date', 'type', 'amount', 'description'.
        output_path (str): Output file path.
    """
    template_path = os.path.join(os.path.dirname(__file__), 'resources', 'NDF_template.xlsx')
    wb = openpyxl.load_workbook(template_path)
    sheet = wb.active

    # Update Name
    sheet.cell(row=4, column=3, value=name)

    # Clear existing data rows (from row 7 downwards)
    # Use delete_rows to cleanly remove old data
    max_r = sheet.max_row
    if max_r >= 7:
        sheet.delete_rows(7, max_r - 7 + 1)

    # Write new data starting from row 7
    current_row = 7
    total = 0
    for exp in expenses:
        sheet.cell(row=current_row, column=3, value=exp.get('date'))
        sheet.cell(row=current_row, column=4, value=exp.get('type'))
        sheet.cell(row=current_row, column=5, value=exp.get('amount'))
        sheet.cell(row=current_row, column=6, value=exp.get('description'))

        try:
            val = float(exp.get('amount', 0))
            total += val
        except (ValueError, TypeError):
            pass
        current_row += 1

    # Add Total row
    sheet.cell(row=current_row+2, column=4, value="TOTAL")
    sheet.cell(row=current_row+2, column=5, value=total)

    # Ensure directory exists
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"Generated NDF at {output_path}")
