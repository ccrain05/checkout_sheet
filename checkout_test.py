"""
Script to add a new worksheet to an Excel .xlsm file
"""

import os
import csv
from copy import copy
from datetime import datetime
from openpyxl import load_workbook

try:
    import win32com.client
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False


def add_new_page(file_path, sheet_name="New Sheet", template_file="template.xlsm", template_sheet="template"):
    """
    Add a new worksheet to an existing Excel .xlsm file using a template

    Parameters:
    -----------
    file_path : str
        Path to the .xlsm file
    sheet_name : str
        Name for the new worksheet (default: "New Sheet")
    template_file : str
        Path to the template .xlsm file (default: "template.xlsm")
    template_sheet : str
        Name of the template worksheet to copy (default: "template")

    Returns:
    --------
    bool
        True if successful, False otherwise
    """
    # Use win32com method if available (copies shapes and buttons)
    if WIN32_AVAILABLE:
        return add_new_page_with_com(file_path, sheet_name, template_file, template_sheet)
    else:
        # Fallback to openpyxl method (doesn't copy shapes/buttons)
        print("Warning: pywin32 not available - shapes and buttons will not be copied")
        return add_new_page_with_openpyxl(file_path, sheet_name, template_file, template_sheet)


def add_new_page_with_com(file_path, sheet_name, template_file, template_sheet):
    """
    Add a new worksheet using win32com (copies shapes and buttons)
    """
    excel = None
    target_wb = None
    template_wb = None

    try:
        # Get absolute paths
        abs_file_path = os.path.abspath(file_path)
        abs_template_path = os.path.abspath(template_file)

        # Check if files exist
        if not os.path.exists(abs_file_path):
            print(f"Error: File not found - {abs_file_path}")
            return False
        if not os.path.exists(abs_template_path):
            print(f"Error: Template file not found - {abs_template_path}")
            return False

        print(f"Loading template from: {template_file}")

        # Start Excel application
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        # Open both workbooks
        target_wb = excel.Workbooks.Open(abs_file_path)
        template_wb = excel.Workbooks.Open(abs_template_path)

        # Check if template sheet exists
        template_ws = None
        for ws in template_wb.Worksheets:
            if ws.Name == template_sheet:
                template_ws = ws
                break

        if template_ws is None:
            sheet_names = [ws.Name for ws in template_wb.Worksheets]
            print(f"Error: Template sheet '{template_sheet}' not found in {template_file}")
            print(f"Available sheets: {', '.join(sheet_names)}")
            return False

        print(f"Template worksheet '{template_sheet}' loaded successfully")

        # Check if sheet name already exists and make it unique if necessary
        original_sheet_name = sheet_name
        if any(ws.Name == sheet_name for ws in target_wb.Worksheets):
            print(f"Warning: Sheet '{sheet_name}' already exists.")
            counter = 1
            sheet_name = f"{original_sheet_name} ({counter})"
            while any(ws.Name == sheet_name for ws in target_wb.Worksheets):
                counter += 1
                sheet_name = f"{original_sheet_name} ({counter})"
            print(f"Using sheet name: '{sheet_name}'")

        # Copy the template sheet to the target workbook
        print("Copying template content (including shapes and buttons)...")
        template_ws.Copy(Before=target_wb.Worksheets(1))

        # The copied sheet is now the first sheet
        new_ws = target_wb.Worksheets(1)
        new_ws.Name = sheet_name

        print(f"Created new worksheet: '{sheet_name}' at the leftmost position")
        print("Template content copied successfully (shapes and buttons included)")

        # Copy data from CSV file to new sheet
        # B1:G1 -> N3:S3, B4:G6 -> N4:S6, B8:G8 -> N7:S7, B10:G11 -> N8:S9, B12:G12 -> U3:Z3, B13:G13 -> U4:Z4, B67:G67 -> U5:Z5, B16:G19 -> U8:Z11, B24:G27 -> N12:S15, B54:G61 -> N16:S23
        csv_file = "config_2025Nov12_1132_copy.csv"
        if os.path.exists(csv_file):
            print(f"Copying data from {csv_file} to new sheet...")
            try:
                with open(csv_file, 'r', encoding='utf-8') as f:
                    reader = csv.reader(f)
                    all_rows = list(reader)

                    # Copy B1:G1 to N3:S3
                    if len(all_rows) >= 1 and len(all_rows[0]) >= 7:
                        values_to_copy = all_rows[0][1:7]  # B1:G1 (indices 1-6)
                        for i, value in enumerate(values_to_copy):
                            col_index = 14 + i  # N=14, O=15, P=16, Q=17, R=18, S=19
                            new_ws.Cells(3, col_index).Value = value
                        print(f"Copied B1:G1 to N3:S3")

                    # Copy B4:G6 to N4:S6
                    if len(all_rows) >= 6:  # Make sure we have at least 6 rows
                        for row_offset in range(3):  # rows 4, 5, 6 (indices 3, 4, 5)
                            csv_row_index = 3 + row_offset  # CSV rows 4-6
                            sheet_row = 4 + row_offset  # Sheet rows 4-6

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for i, value in enumerate(values_to_copy):
                                    col_index = 14 + i  # N=14, O=15, etc.
                                    new_ws.Cells(sheet_row, col_index).Value = value

                        print(f"Copied B4:G6 to N4:S6")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 6")

                    # Copy B8:G8 to N7:S7
                    if len(all_rows) >= 8 and len(all_rows[7]) >= 7:  # Row 8 is index 7
                        values_to_copy = all_rows[7][1:7]  # B8:G8 (indices 1-6)
                        for i, value in enumerate(values_to_copy):
                            col_index = 14 + i  # N=14, O=15, P=16, Q=17, R=18, S=19
                            new_ws.Cells(7, col_index).Value = value
                        print(f"Copied B8:G8 to N7:S7")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 8")

                    # Copy B10:G11 to N8:S9
                    if len(all_rows) >= 11:  # Make sure we have at least 11 rows
                        for row_offset in range(2):  # rows 10, 11
                            csv_row_index = 9 + row_offset  # CSV rows 10-11 (indices 9, 10)
                            sheet_row = 8 + row_offset  # Sheet rows 8-9

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for i, value in enumerate(values_to_copy):
                                    col_index = 14 + i  # N=14, O=15, etc.
                                    new_ws.Cells(sheet_row, col_index).Value = value

                        print(f"Copied B10:G11 to N8:S9")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 11")

                    # Copy B12:G12 to U3:Z3
                    if len(all_rows) >= 12 and len(all_rows[11]) >= 7:  # Row 12 is index 11
                        values_to_copy = all_rows[11][1:7]  # B12:G12 (indices 1-6)
                        for i, value in enumerate(values_to_copy):
                            col_index = 21 + i  # U=21, V=22, W=23, X=24, Y=25, Z=26
                            new_ws.Cells(3, col_index).Value = value
                        print(f"Copied B12:G12 to U3:Z3")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 12")

                    # Copy B13:G13 to U4:Z4
                    if len(all_rows) >= 13 and len(all_rows[12]) >= 7:  # Row 13 is index 12
                        values_to_copy = all_rows[12][1:7]  # B13:G13 (indices 1-6)
                        for i, value in enumerate(values_to_copy):
                            col_index = 21 + i  # U=21, V=22, W=23, X=24, Y=25, Z=26
                            new_ws.Cells(4, col_index).Value = value
                        print(f"Copied B13:G13 to U4:Z4")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 13")

                    # Copy B67:G67 to U5:Z5
                    if len(all_rows) >= 67 and len(all_rows[66]) >= 7:  # Row 67 is index 66
                        values_to_copy = all_rows[66][1:7]  # B67:G67 (indices 1-6)
                        for i, value in enumerate(values_to_copy):
                            col_index = 21 + i  # U=21, V=22, W=23, X=24, Y=25, Z=26
                            new_ws.Cells(5, col_index).Value = value
                        print(f"Copied B67:G67 to U5:Z5")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 67")

                    # Copy B16:G19 to U8:Z11
                    if len(all_rows) >= 19:  # Make sure we have at least 19 rows
                        for row_offset in range(4):  # rows 16, 17, 18, 19
                            csv_row_index = 15 + row_offset  # CSV rows 16-19 (indices 15, 16, 17, 18)
                            sheet_row = 8 + row_offset  # Sheet rows 8-11

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for i, value in enumerate(values_to_copy):
                                    col_index = 21 + i  # U=21, V=22, etc.
                                    new_ws.Cells(sheet_row, col_index).Value = value

                        print(f"Copied B16:G19 to U8:Z11")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 19")

                    # Copy B24:G27 to N12:S15
                    if len(all_rows) >= 27:  # Make sure we have at least 27 rows
                        for row_offset in range(4):  # rows 24, 25, 26, 27
                            csv_row_index = 23 + row_offset  # CSV rows 24-27 (indices 23, 24, 25, 26)
                            sheet_row = 12 + row_offset  # Sheet rows 12-15

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for i, value in enumerate(values_to_copy):
                                    col_index = 14 + i  # N=14, O=15, etc.
                                    new_ws.Cells(sheet_row, col_index).Value = value

                        print(f"Copied B24:G27 to N12:S15")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 27")

                    # Copy B54:G61 to N16:S23
                    if len(all_rows) >= 61:  # Make sure we have at least 61 rows
                        for row_offset in range(8):  # rows 54-61
                            csv_row_index = 53 + row_offset  # CSV rows 54-61 (indices 53-60)
                            sheet_row = 16 + row_offset  # Sheet rows 16-23

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for i, value in enumerate(values_to_copy):
                                    col_index = 14 + i  # N=14, O=15, etc.
                                    new_ws.Cells(sheet_row, col_index).Value = value

                        print(f"Copied B54:G61 to N16:S23")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 61")

                    print("Successfully copied all data from CSV")
            except Exception as e:
                print(f"Warning: Could not read CSV file: {str(e)}")
        else:
            print(f"Warning: CSV file '{csv_file}' not found - skipping data copy")

        # Set print area
        print("Setting print area to A1:J71...")
        new_ws.PageSetup.PrintArea = "A1:J71"

        # Set the view to page break preview
        excel.ActiveWindow.View = 2  # xlPageBreakPreview

        # Set zoom to 100%
        excel.ActiveWindow.Zoom = 100

        print("Print area set successfully")

        # Save and close
        target_wb.Save()
        print(f"Successfully saved changes to: {file_path}")

        return True

    except Exception as e:
        print(f"Error: {str(e)}")
        return False

    finally:
        # Clean up
        if template_wb:
            try:
                template_wb.Close(SaveChanges=False)
            except:
                pass
        if target_wb:
            try:
                target_wb.Close(SaveChanges=False)
            except:
                pass
        if excel:
            try:
                excel.Quit()
            except:
                pass


def add_new_page_with_openpyxl(file_path, sheet_name, template_file, template_sheet):
    """
    Add a new worksheet using openpyxl (fallback method - doesn't copy shapes/buttons)
    """
    try:
        # Load the template workbook
        print(f"Loading template from: {template_file}")
        template_workbook = load_workbook(template_file, keep_vba=True)

        # Check if template sheet exists
        if template_sheet not in template_workbook.sheetnames:
            print(f"Error: Template sheet '{template_sheet}' not found in {template_file}")
            print(f"Available sheets: {', '.join(template_workbook.sheetnames)}")
            return False

        template_ws = template_workbook[template_sheet]
        print(f"Template worksheet '{template_sheet}' loaded successfully")

        # Load the target workbook (keep_vba=True preserves macros in .xlsm files)
        workbook = load_workbook(file_path, keep_vba=True)

        # Check if sheet name already exists
        if sheet_name in workbook.sheetnames:
            print(f"Warning: Sheet '{sheet_name}' already exists.")
            # Append a number to make it unique
            counter = 1
            new_sheet_name = f"{sheet_name} ({counter})"
            while new_sheet_name in workbook.sheetnames:
                counter += 1
                new_sheet_name = f"{sheet_name} ({counter})"
            sheet_name = new_sheet_name
            print(f"Using sheet name: '{sheet_name}'")

        # Create a new worksheet at the leftmost position (index 0)
        new_ws = workbook.create_sheet(title=sheet_name, index=0)
        print(f"Created new worksheet: '{sheet_name}' at the leftmost position")

        # Copy all data from template worksheet to new worksheet
        print("Copying template content...")
        for row in template_ws.iter_rows():
            for cell in row:
                new_cell = new_ws[cell.coordinate]

                # Copy value
                new_cell.value = cell.value

                # Copy formatting
                if cell.has_style:
                    new_cell.font = copy(cell.font)
                    new_cell.border = copy(cell.border)
                    new_cell.fill = copy(cell.fill)
                    new_cell.number_format = cell.number_format
                    new_cell.protection = copy(cell.protection)
                    new_cell.alignment = copy(cell.alignment)

        # Copy column dimensions
        for col_letter, col_dim in template_ws.column_dimensions.items():
            new_ws.column_dimensions[col_letter].width = col_dim.width

        # Copy row dimensions
        for row_num, row_dim in template_ws.row_dimensions.items():
            new_ws.row_dimensions[row_num].height = row_dim.height

        # Copy merged cells
        for merged_cell_range in template_ws.merged_cells.ranges:
            new_ws.merge_cells(str(merged_cell_range))

        print("Template content copied successfully")

        # Copy data from CSV file to new sheet
        # B1:G1 -> N3:S3, B4:G6 -> N4:S6, B8:G8 -> N7:S7, B10:G11 -> N8:S9, B12:G12 -> U3:Z3, B13:G13 -> U4:Z4, B67:G67 -> U5:Z5, B16:G19 -> U8:Z11, B24:G27 -> N12:S15, B54:G61 -> N16:S23
        csv_file = "config_2025Nov12_1132_copy.csv"
        if os.path.exists(csv_file):
            print(f"Copying data from {csv_file} to new sheet...")
            try:
                with open(csv_file, 'r', encoding='utf-8') as f:
                    reader = csv.reader(f)
                    all_rows = list(reader)

                    # Copy B1:G1 to N3:S3
                    if len(all_rows) >= 1 and len(all_rows[0]) >= 7:
                        values_to_copy = all_rows[0][1:7]  # B1:G1 (indices 1-6)
                        target_cells = ['N3', 'O3', 'P3', 'Q3', 'R3', 'S3']
                        for cell_ref, value in zip(target_cells, values_to_copy):
                            new_ws[cell_ref].value = value
                        print(f"Copied B1:G1 to N3:S3")

                    # Copy B4:G6 to N4:S6
                    if len(all_rows) >= 6:  # Make sure we have at least 6 rows
                        target_col_letters = ['N', 'O', 'P', 'Q', 'R', 'S']
                        for row_offset in range(3):  # rows 4, 5, 6
                            csv_row_index = 3 + row_offset  # CSV rows 4-6 (indices 3, 4, 5)
                            sheet_row = 4 + row_offset  # Sheet rows 4-6

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for col_letter, value in zip(target_col_letters, values_to_copy):
                                    cell_ref = f"{col_letter}{sheet_row}"
                                    new_ws[cell_ref].value = value

                        print(f"Copied B4:G6 to N4:S6")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 6")

                    # Copy B8:G8 to N7:S7
                    if len(all_rows) >= 8 and len(all_rows[7]) >= 7:  # Row 8 is index 7
                        values_to_copy = all_rows[7][1:7]  # B8:G8 (indices 1-6)
                        target_cells = ['N7', 'O7', 'P7', 'Q7', 'R7', 'S7']
                        for cell_ref, value in zip(target_cells, values_to_copy):
                            new_ws[cell_ref].value = value
                        print(f"Copied B8:G8 to N7:S7")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 8")

                    # Copy B10:G11 to N8:S9
                    if len(all_rows) >= 11:  # Make sure we have at least 11 rows
                        target_col_letters = ['N', 'O', 'P', 'Q', 'R', 'S']
                        for row_offset in range(2):  # rows 10, 11
                            csv_row_index = 9 + row_offset  # CSV rows 10-11 (indices 9, 10)
                            sheet_row = 8 + row_offset  # Sheet rows 8-9

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for col_letter, value in zip(target_col_letters, values_to_copy):
                                    cell_ref = f"{col_letter}{sheet_row}"
                                    new_ws[cell_ref].value = value

                        print(f"Copied B10:G11 to N8:S9")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 11")

                    # Copy B12:G12 to U3:Z3
                    if len(all_rows) >= 12 and len(all_rows[11]) >= 7:  # Row 12 is index 11
                        values_to_copy = all_rows[11][1:7]  # B12:G12 (indices 1-6)
                        target_cells = ['U3', 'V3', 'W3', 'X3', 'Y3', 'Z3']
                        for cell_ref, value in zip(target_cells, values_to_copy):
                            new_ws[cell_ref].value = value
                        print(f"Copied B12:G12 to U3:Z3")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 12")

                    # Copy B13:G13 to U4:Z4
                    if len(all_rows) >= 13 and len(all_rows[12]) >= 7:  # Row 13 is index 12
                        values_to_copy = all_rows[12][1:7]  # B13:G13 (indices 1-6)
                        target_cells = ['U4', 'V4', 'W4', 'X4', 'Y4', 'Z4']
                        for cell_ref, value in zip(target_cells, values_to_copy):
                            new_ws[cell_ref].value = value
                        print(f"Copied B13:G13 to U4:Z4")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 13")

                    # Copy B67:G67 to U5:Z5
                    if len(all_rows) >= 67 and len(all_rows[66]) >= 7:  # Row 67 is index 66
                        values_to_copy = all_rows[66][1:7]  # B67:G67 (indices 1-6)
                        target_cells = ['U5', 'V5', 'W5', 'X5', 'Y5', 'Z5']
                        for cell_ref, value in zip(target_cells, values_to_copy):
                            new_ws[cell_ref].value = value
                        print(f"Copied B67:G67 to U5:Z5")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 67")

                    # Copy B16:G19 to U8:Z11
                    if len(all_rows) >= 19:  # Make sure we have at least 19 rows
                        target_col_letters = ['U', 'V', 'W', 'X', 'Y', 'Z']
                        for row_offset in range(4):  # rows 16, 17, 18, 19
                            csv_row_index = 15 + row_offset  # CSV rows 16-19 (indices 15, 16, 17, 18)
                            sheet_row = 8 + row_offset  # Sheet rows 8-11

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for col_letter, value in zip(target_col_letters, values_to_copy):
                                    cell_ref = f"{col_letter}{sheet_row}"
                                    new_ws[cell_ref].value = value

                        print(f"Copied B16:G19 to U8:Z11")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 19")

                    # Copy B24:G27 to N12:S15
                    if len(all_rows) >= 27:  # Make sure we have at least 27 rows
                        target_col_letters = ['N', 'O', 'P', 'Q', 'R', 'S']
                        for row_offset in range(4):  # rows 24, 25, 26, 27
                            csv_row_index = 23 + row_offset  # CSV rows 24-27 (indices 23, 24, 25, 26)
                            sheet_row = 12 + row_offset  # Sheet rows 12-15

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for col_letter, value in zip(target_col_letters, values_to_copy):
                                    cell_ref = f"{col_letter}{sheet_row}"
                                    new_ws[cell_ref].value = value

                        print(f"Copied B24:G27 to N12:S15")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 27")

                    # Copy B54:G61 to N16:S23
                    if len(all_rows) >= 61:  # Make sure we have at least 61 rows
                        target_col_letters = ['N', 'O', 'P', 'Q', 'R', 'S']
                        for row_offset in range(8):  # rows 54-61
                            csv_row_index = 53 + row_offset  # CSV rows 54-61 (indices 53-60)
                            sheet_row = 16 + row_offset  # Sheet rows 16-23

                            if len(all_rows[csv_row_index]) >= 7:
                                values_to_copy = all_rows[csv_row_index][1:7]  # B:G
                                for col_letter, value in zip(target_col_letters, values_to_copy):
                                    cell_ref = f"{col_letter}{sheet_row}"
                                    new_ws[cell_ref].value = value

                        print(f"Copied B54:G61 to N16:S23")
                    else:
                        print(f"Warning: CSV file has only {len(all_rows)} rows, expected at least 61")

                    print("Successfully copied all data from CSV")
            except Exception as e:
                print(f"Warning: Could not read CSV file: {str(e)}")
        else:
            print(f"Warning: CSV file '{csv_file}' not found - skipping data copy")

        # Save the workbook
        workbook.save(file_path)
        print(f"Successfully saved changes to: {file_path}")

        return True

    except FileNotFoundError as e:
        print(f"Error: File not found - {e.filename}")
        return False
    except PermissionError:
        print(f"Error: Permission denied - Make sure the file is not open in Excel")
        return False
    except Exception as e:
        print(f"Error: {str(e)}")
        return False


def set_print_area(file_path, sheet_name, print_range):
    """
    Set the print area for a specific worksheet using win32com

    Parameters:
    -----------
    file_path : str
        Path to the Excel file
    sheet_name : str
        Name of the worksheet
    print_range : str
        Print range (e.g., "A1:K71")

    Returns:
    --------
    bool
        True if successful, False otherwise
    """
    if not WIN32_AVAILABLE:
        return False

    excel = None
    workbook = None

    try:
        # Get absolute path
        abs_path = os.path.abspath(file_path)

        # Start Excel application
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        # Open the workbook
        workbook = excel.Workbooks.Open(abs_path)

        # Find and activate the worksheet
        worksheet = workbook.Worksheets(sheet_name)
        worksheet.Activate()

        # Set the print area
        worksheet.PageSetup.PrintArea = print_range

        # Set the view to page break preview
        # View types: xlNormalView = 1, xlPageBreakPreview = 2, xlPageLayoutView = 3
        excel.ActiveWindow.View = 2  # xlPageBreakPreview

        # Set zoom to 100%
        excel.ActiveWindow.Zoom = 100

        # Save and close
        workbook.Save()
        workbook.Close(SaveChanges=True)

        return True

    except Exception as e:
        print(f"Error setting print area: {str(e)}")
        return False

    finally:
        # Clean up
        if workbook:
            try:
                workbook.Close(SaveChanges=False)
            except:
                pass
        if excel:
            try:
                excel.Quit()
            except:
                pass


def close_excel_file(file_path, save_changes=True):
    """
    Check if the Excel file is currently open and close it, optionally saving changes

    Parameters:
    -----------
    file_path : str
        Path to the Excel file
    save_changes : bool
        Whether to save changes before closing (default: True)

    Returns:
    --------
    bool
        True if file was open and closed successfully, False if file wasn't open or error occurred
    """
    if not WIN32_AVAILABLE:
        print("Error: pywin32 package is required for this function.")
        print("Install it with: pip install pywin32")
        return False

    try:
        # Get absolute path
        abs_path = os.path.abspath(file_path)
        filename = os.path.basename(abs_path)

        # Try to connect to an existing Excel instance
        try:
            excel = win32com.client.GetActiveObject("Excel.Application")
        except:
            # No Excel instance is running
            print("Excel is not currently running.")
            return False

        # Search for the workbook in all open workbooks
        workbook_found = False
        for wb in excel.Workbooks:
            wb_path = os.path.abspath(wb.FullName)
            if wb_path.lower() == abs_path.lower():
                workbook_found = True
                print(f"Found open workbook: {filename}")

                if save_changes:
                    print("Saving changes...")
                    wb.Save()
                    print("Changes saved.")
                else:
                    print("Closing without saving changes...")

                # Close the workbook
                wb.Close(SaveChanges=save_changes)
                print(f"Closed workbook: {filename}")
                break

        if not workbook_found:
            print(f"File '{filename}' is not currently open in Excel.")
            return False

        return True

    except Exception as e:
        print(f"Error while closing Excel file: {str(e)}")
        return False


def main():
    """
    Main function - Example usage
    """
    # Example: Modify these values for your use case
    excel_file = "check_test.xlsm"  # Path to your .xlsm file

    # Generate sheet name using current date in YYYY.MM.DD format
    new_sheet_name = datetime.now().strftime("%Y.%m.%d")

    # Close the file if it's open (saving any edits)
    print("Checking if file is open...")
    close_excel_file(excel_file, save_changes=True)

    # Add the new page
    print("\nAdding new worksheet...")
    success = add_new_page(excel_file, new_sheet_name)

    if success:
        print("\nWorksheet added successfully!")

        # Open the file
        print(f"\nOpening {excel_file}...")
        try:
            os.startfile(os.path.abspath(excel_file))
            print("File opened successfully!")
        except Exception as e:
            print(f"Error opening file: {str(e)}")
    else:
        print("\nFailed to add worksheet.")


if __name__ == "__main__":
    main()
