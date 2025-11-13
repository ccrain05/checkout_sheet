"""
Script to process a space-delimited config file and save it as a CSV
"""

import os
import csv
import re
from datetime import datetime


def process_config_file(input_file, output_file=None):
    """
    Read a space-delimited config file and save it as a proper CSV
    Splits fields on two or more spaces (single spaces are preserved within fields)

    Parameters:
    -----------
    input_file : str
        Path to the input config file (delimited by 2+ spaces)
    output_file : str, optional
        Path to the output CSV file. If not provided, creates a name based on input file

    Returns:
    --------
    bool
        True if successful, False otherwise
    """
    try:
        # Check if input file exists
        if not os.path.exists(input_file):
            print(f"Error: File not found - {input_file}")
            return False

        # Generate output filename if not provided
        if output_file is None:
            base_name = os.path.splitext(input_file)[0]
            output_file = f"{base_name}_copy.csv"

        print(f"Reading config file: {input_file}")

        # Read the space-delimited file
        rows = []
        with open(input_file, 'r', encoding='utf-8') as f:
            for line in f:
                # Skip empty lines
                if line.strip():
                    # Split by two or more spaces (preserving single spaces within fields)
                    fields = re.split(r'  +', line.strip())

                    # Shift first row one cell to the right (make A1 blank)
                    if len(rows) == 0:
                        fields.insert(0, '')

                    rows.append(fields)

        if not rows:
            print("Warning: No data found in the file")
            return False

        print(f"Found {len(rows)} rows of data")

        # Write to CSV file
        print(f"Writing to CSV: {output_file}")
        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerows(rows)

        print(f"Successfully saved to: {output_file}")
        return True

    except PermissionError:
        print(f"Error: Permission denied - Make sure the file is not open")
        return False
    except Exception as e:
        print(f"Error: {str(e)}")
        return False


def main():
    """
    Main function - Process the config file
    """
    # Config file to process
    input_file = "config_2025Nov12_1132.csv"

    # Check if file exists
    if not os.path.exists(input_file):
        print(f"Error: Config file '{input_file}' not found in current directory")
        print(f"Current directory: {os.getcwd()}")
        return

    # Process the file
    success = process_config_file(input_file)

    if success:
        print("\nConfig file processed successfully!")
    else:
        print("\nFailed to process config file.")


if __name__ == "__main__":
    main()
