import os
import xlrd
import openpyxl
import glob

def scan_reports(data_dir):
    """
    Scans the data directory for CRA and NDF files and returns stats.

    Returns:
        dict: {
            'cras': [{'year':, 'month':, 'days_worked':, 'filename':}],
            'ndfs': [{'year':, 'month':, 'total_amount':, 'filename':}],
            'summary': {'total_days':, 'total_expenses':}
        }
    """
    cras = []
    ndfs = []
    total_days = 0
    total_expenses = 0.0

    # Walk through year/month structure
    for root, dirs, files in os.walk(data_dir):
        for file in files:
            filepath = os.path.join(root, file)

            if "CRA" in file and file.endswith('.xls'):
                try:
                    # Parse CRA
                    rb = xlrd.open_workbook(filepath, formatting_info=True)
                    sheet = rb.sheet_by_index(0)

                    try:
                        parts = file.replace('.xls', '').split('_')
                        month = int(parts[1])
                        year = int(parts[2])
                    except:
                        year = 0
                        month = 0

                    days = 0
                    try:
                        days = sheet.cell_value(18, 35)
                    except:
                        pass

                    cras.append({
                        'year': year,
                        'month': month,
                        'days_worked': days,
                        'filename': file,
                        'path': filepath
                    })
                    total_days += days
                except Exception as e:
                    print(f"Error parsing CRA {file}: {e}")

            elif "NDF" in file and file.endswith('.xlsx'):
                try:
                    # Parse NDF
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                    sheet = wb.active

                    file_total = 0.0

                    # Calculate total by summing line items until "TOTAL" label is found
                    for r in range(7, 100):
                        col4_val = sheet.cell(row=r, column=4).value
                        if str(col4_val).upper() == "TOTAL":
                            break

                        val = sheet.cell(row=r, column=5).value
                        if val is not None:
                            try:
                                file_total += float(val)
                            except (ValueError, TypeError):
                                pass

                    try:
                        parts = file.replace('.xlsx', '').split('_')
                        month = int(parts[-1])
                        year = int(parts[-2])
                    except:
                        year = 0
                        month = 0

                    ndfs.append({
                        'year': year,
                        'month': month,
                        'total_amount': file_total,
                        'filename': file,
                        'path': filepath
                    })
                    total_expenses += file_total

                except Exception as e:
                    print(f"Error parsing NDF {file}: {e}")

    return {
        'cras': cras,
        'ndfs': ndfs,
        'summary': {
            'total_days': total_days,
            'total_expenses': total_expenses
        }
    }
