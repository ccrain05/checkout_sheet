"""
Script to add a new worksheet to an Excel .xlsm file
"""

import os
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

        # Save the workbook
        workbook.save(file_path)
        print(f"Successfully saved changes to: {file_path}")

        # Set print area using win32com for reliability
        if WIN32_AVAILABLE:
            print("Setting print area to A1:J71...")
            set_print_area_success = set_print_area(file_path, sheet_name, "A1:J71")
            if set_print_area_success:
                print("Print area set successfully")
            else:
                print("Warning: Could not set print area")
        else:
            print("Warning: pywin32 not available - print area will not be set")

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
