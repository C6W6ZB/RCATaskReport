from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import pandas as pd
from datetime import datetime, timedelta
import os
import shutil

def autofit_excel_dimensions(output_path):
    """
    Adjusts the column widths and row heights of an Excel worksheet to fit cell contents.
    Parameters:
        output_path (str): Path to the Excel file to be modified.
    Returns:
        tuple: (Workbook, Worksheet) objects with updated dimensions.
    """
    wb = load_workbook(output_path)
    ws = wb.active

    # Autofit columns: set width based on max cell length in each column
    for col in ws.columns:
        max_length = 0
        column = col[0].column  # Get the column number
        for cell in col:
            try:
                cell_value = str(cell.value) if cell.value is not None else ""
                if len(cell_value) > max_length:
                    max_length = len(cell_value)
            except:
                pass
        adjusted_width = max_length + 2
        ws.column_dimensions[get_column_letter(column)].width = adjusted_width

    # Autofit rows: set height based on number of line breaks in each row
    for row in ws.iter_rows():
        max_height = 15  # Default row height
        for cell in row:
            if cell.value:
                lines = str(cell.value).count('\n') + 1
                if lines > 1:
                    max_height = max(max_height, lines * 15)
        ws.row_dimensions[row[0].row].height = max_height
    return wb, ws

def get_dev_lead_name(comparator_name):
    """
    Get the dev lead name for a given comparator from Excel.
    Returns "Manually assign" if not found or error.
    """
    compare_file = "QUIC P2 - Test & Learn - Compare Book.xlsx"
    compare_sheet = "P2 Compare"
    try:
        compare_df = pd.read_excel(compare_file, sheet_name=compare_sheet)
        dev_lead_row = compare_df[compare_df['Comparator Name'].astype(str).str.strip() == comparator_name]
        if not dev_lead_row.empty:
            dev_lead = dev_lead_row.iloc[0]['Dev Lead']
        else:
            dev_lead = "Manually assign"
    except Exception:
        dev_lead = "Manually assign"
    return dev_lead

def get_last_working_day(ref_date=None):
    """
    Returns the last working day (Monday-Friday) before the given date (MM-DD-YYYY format).
    If no date is provided, uses today.
    Returns date as a string in MMDDYYYY format.
    """
    if ref_date is None:
        ref_date = datetime.today()
    else:
        ref_date = pd.to_datetime(ref_date)

    last_day = ref_date - timedelta(days=1)
    while last_day.weekday() >= 5:  # 5 = Saturday, 6 = Sunday
        last_day -= timedelta(days=1)
    return last_day.strftime('%m%d%Y')

def copy_file_from_network(network_file_path):
    """
    Copies a file from a network drive to the current workspace directory.
    Returns the new file path.
    """
    workspace_dir = os.getcwd()  # Get current working directory
    if not os.path.isfile(network_file_path):
        raise FileNotFoundError(f"Source file not found: {network_file_path}")
    if not os.path.isdir(workspace_dir):
        raise NotADirectoryError(f"Workspace directory not found: {workspace_dir}")

    file_name = os.path.basename(network_file_path)
    destination_path = os.path.join(workspace_dir, file_name)
    shutil.copy2(network_file_path, destination_path)
    return destination_path