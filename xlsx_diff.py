#!/usr/bin/env python3
"""
XLSX Diff Tool - Compare two Excel files with multiple tabs support
"""

import sys
import pandas as pd
from openpyxl import load_workbook
from colorama import Fore, Back, Style, init
from tabulate import tabulate
from pathlib import Path
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
import warnings

# Initialize colorama for cross-platform colored output
init(autoreset=True)

# Suppress pandas warnings about engine selection
warnings.filterwarnings('ignore', category=UserWarning)


class XLSXComparator:
    def __init__(self, file1_path, file2_path):
        self.file1_path = Path(file1_path)
        self.file2_path = Path(file2_path)
        self.changes = []
        self.use_pandas_only = False
        self.engine = 'openpyxl'
        self.sheets1_manual = None
        self.sheets2_manual = None
        self.summary = {
            'sheets_added': [],
            'sheets_removed': [],
            'sheets_modified': [],
            'total_cells_changed': 0,
            'total_cells_added': 0,
            'total_cells_removed': 0
        }

    def validate_files(self):
        """Check if both files exist"""
        if not self.file1_path.exists():
            raise FileNotFoundError(f"File not found: {self.file1_path}")
        if not self.file2_path.exists():
            raise FileNotFoundError(f"File not found: {self.file2_path}")

        # Check file sizes
        size1 = self.file1_path.stat().st_size
        size2 = self.file2_path.stat().st_size
        print(f"{Fore.CYAN}File 1: {self.file1_path.name} ({size1:,} bytes)")
        print(f"{Fore.CYAN}File 2: {self.file2_path.name} ({size2:,} bytes)")

    def get_sheet_names_from_zip(self, file_path):
        """Extract sheet names directly from the Excel file's ZIP structure"""
        try:
            with zipfile.ZipFile(file_path, 'r') as zip_ref:
                # Read the workbook.xml file to get sheet information
                workbook_xml = zip_ref.read('xl/workbook.xml')
                # Parse with a lenient parser
                root = ET.fromstring(workbook_xml)

                # Find all sheet elements - handle namespaces
                sheets = []
                for elem in root.iter():
                    if 'sheet' in elem.tag.lower() and 'name' in elem.attrib:
                        sheets.append(elem.attrib['name'])

                return sheets
        except Exception as e:
            print(f"{Fore.RED}    Could not extract sheet names from ZIP: {str(e)}")
            return None

    def load_workbooks(self):
        """Load both Excel workbooks"""
        print(f"{Fore.CYAN}Loading workbooks...")
        self.use_pandas_only = False

        try:
            # Try loading with read_only mode for better compatibility
            print(f"{Fore.YELLOW}  Attempting to load with openpyxl (read-only mode)...")
            self.wb1 = load_workbook(
                self.file1_path,
                read_only=True,
                data_only=True,
                keep_vba=False
            )
            self.wb2 = load_workbook(
                self.file2_path,
                read_only=True,
                data_only=True,
                keep_vba=False
            )
            print(f"{Fore.GREEN}✓ Workbooks loaded successfully with openpyxl")
        except Exception as e:
            print(f"{Fore.YELLOW}⚠ Warning: Could not load workbooks with openpyxl")
            print(f"{Fore.YELLOW}  Error: {str(e)[:100]}...")
            print(f"{Fore.YELLOW}  Trying alternative methods...")
            self.use_pandas_only = True
            self.engine = 'openpyxl'

            # Try to get sheet names directly from the ZIP file
            print(f"{Fore.YELLOW}  Extracting sheet names from ZIP structure...")
            self.sheets1_manual = self.get_sheet_names_from_zip(self.file1_path)
            self.sheets2_manual = self.get_sheet_names_from_zip(self.file2_path)

            if self.sheets1_manual and self.sheets2_manual:
                print(f"{Fore.GREEN}✓ Successfully extracted sheet names from ZIP")
                print(f"{Fore.CYAN}    File 1 sheets: {', '.join(self.sheets1_manual)}")
                print(f"{Fore.CYAN}    File 2 sheets: {', '.join(self.sheets2_manual)}")

                # Now try to read the actual data with pandas
                # Test with first sheet
                test_sheet = self.sheets1_manual[0] if self.sheets1_manual else 0
                try:
                    print(f"{Fore.YELLOW}  Testing data reading with pandas...")
                    pd.read_excel(self.file1_path, sheet_name=test_sheet, nrows=1, engine='openpyxl')
                    pd.read_excel(self.file2_path, sheet_name=test_sheet, nrows=1, engine='openpyxl')
                    print(f"{Fore.GREEN}✓ Files are readable with pandas")
                except Exception as e2:
                    raise Exception(f"Files have corrupted XML. Cannot read data:\n  - openpyxl: {str(e)[:100]}\n  - pandas: {str(e2)[:100]}")
            else:
                raise Exception(f"Cannot extract sheet information from files. They may be severely corrupted.")

    def get_sheet_names(self):
        """Get sheet names from both workbooks"""
        if self.use_pandas_only:
            # Use manually extracted sheet names if available
            if hasattr(self, 'sheets1_manual') and hasattr(self, 'sheets2_manual'):
                if self.sheets1_manual and self.sheets2_manual:
                    sheets1 = set(self.sheets1_manual)
                    sheets2 = set(self.sheets2_manual)
                    return sheets1, sheets2

            # Otherwise try pandas
            try:
                excel_file1 = pd.ExcelFile(self.file1_path, engine=self.engine)
                excel_file2 = pd.ExcelFile(self.file2_path, engine=self.engine)
                sheets1 = set(excel_file1.sheet_names)
                sheets2 = set(excel_file2.sheet_names)
                excel_file1.close()
                excel_file2.close()
            except Exception as e:
                raise Exception(f"Cannot get sheet names: {str(e)}")
        else:
            sheets1 = set(self.wb1.sheetnames)
            sheets2 = set(self.wb2.sheetnames)
        return sheets1, sheets2

    def compare_sheets(self):
        """Compare sheets across both workbooks"""
        sheets1, sheets2 = self.get_sheet_names()

        # Find added, removed, and common sheets
        self.summary['sheets_added'] = list(sheets2 - sheets1)
        self.summary['sheets_removed'] = list(sheets1 - sheets2)
        common_sheets = sheets1 & sheets2

        print(f"\n{Fore.CYAN}{'='*80}")
        print(f"{Fore.CYAN}SHEET COMPARISON")
        print(f"{Fore.CYAN}{'='*80}")

        if self.summary['sheets_added']:
            print(f"\n{Fore.GREEN}Sheets added in {self.file2_path.name}:")
            for sheet in self.summary['sheets_added']:
                print(f"  {Fore.GREEN}+ {sheet}")

        if self.summary['sheets_removed']:
            print(f"\n{Fore.RED}Sheets removed from {self.file1_path.name}:")
            for sheet in self.summary['sheets_removed']:
                print(f"  {Fore.RED}- {sheet}")

        # Compare common sheets
        for sheet_name in sorted(common_sheets):
            self.compare_sheet_content(sheet_name)

    def compare_sheet_content(self, sheet_name):
        """Compare content of a specific sheet"""
        print(f"\n{Fore.YELLOW}{'─'*80}")
        print(f"{Fore.YELLOW}Comparing sheet: '{sheet_name}'")
        print(f"{Fore.YELLOW}{'─'*80}")

        try:
            # Read sheets as DataFrames with the selected engine
            engine = self.engine if self.use_pandas_only else 'openpyxl'
            df1 = pd.read_excel(
                self.file1_path,
                sheet_name=sheet_name,
                header=None,
                engine=engine
            )
            df2 = pd.read_excel(
                self.file2_path,
                sheet_name=sheet_name,
                header=None,
                engine=engine
            )

            # Fill NaN values with empty string for comparison
            df1 = df1.fillna('')
            df2 = df2.fillna('')

            sheet_changes = []
            cells_changed = 0
            cells_added = 0
            cells_removed = 0

            # Get dimensions
            max_rows = max(len(df1), len(df2))
            max_cols = max(len(df1.columns), len(df2.columns))

            # Compare cell by cell
            for row in range(max_rows):
                for col in range(max_cols):
                    cell_ref = self.get_cell_reference(row, col)

                    val1 = None
                    val2 = None

                    # Get values safely
                    if row < len(df1) and col < len(df1.columns):
                        val1 = df1.iloc[row, col]

                    if row < len(df2) and col < len(df2.columns):
                        val2 = df2.iloc[row, col]

                    # Convert to string for comparison
                    val1_str = str(val1) if val1 != '' and pd.notna(val1) else ''
                    val2_str = str(val2) if val2 != '' and pd.notna(val2) else ''

                    # Detect changes
                    if val1_str != val2_str:
                        if val1_str == '' and val2_str != '':
                            change_type = 'ADDED'
                            cells_added += 1
                            color = Fore.GREEN
                        elif val1_str != '' and val2_str == '':
                            change_type = 'REMOVED'
                            cells_removed += 1
                            color = Fore.RED
                        else:
                            change_type = 'MODIFIED'
                            cells_changed += 1
                            color = Fore.YELLOW

                        change = {
                            'sheet': sheet_name,
                            'cell': cell_ref,
                            'type': change_type,
                            'old_value': val1_str[:50] if len(val1_str) > 50 else val1_str,
                            'new_value': val2_str[:50] if len(val2_str) > 50 else val2_str,
                            'color': color
                        }
                        sheet_changes.append(change)

            # Display changes for this sheet
            if sheet_changes:
                self.summary['sheets_modified'].append(sheet_name)
                self.summary['total_cells_changed'] += cells_changed
                self.summary['total_cells_added'] += cells_added
                self.summary['total_cells_removed'] += cells_removed

                print(f"\n{Fore.MAGENTA}Found {len(sheet_changes)} cell differences:")

                # Display changes in a table
                table_data = []
                for change in sheet_changes[:50]:  # Limit to first 50 changes per sheet
                    table_data.append([
                        f"{change['color']}{change['cell']}",
                        f"{change['color']}{change['type']}",
                        f"{Fore.RED}{change['old_value']}" if change['old_value'] else '',
                        f"{Fore.GREEN}{change['new_value']}" if change['new_value'] else ''
                    ])

                headers = ['Cell', 'Change Type', 'Old Value', 'New Value']
                print(tabulate(table_data, headers=headers, tablefmt='grid'))

                if len(sheet_changes) > 50:
                    print(f"\n{Fore.YELLOW}... and {len(sheet_changes) - 50} more changes")

                self.changes.extend(sheet_changes)
            else:
                print(f"{Fore.GREEN}✓ No differences found in this sheet")

        except Exception as e:
            print(f"{Fore.RED}Error comparing sheet '{sheet_name}': {str(e)}")

    def get_cell_reference(self, row, col):
        """Convert row/col indices to Excel cell reference (e.g., A1, B2)"""
        col_letter = ''
        col_num = col + 1
        while col_num > 0:
            col_num, remainder = divmod(col_num - 1, 26)
            col_letter = chr(65 + remainder) + col_letter
        return f"{col_letter}{row + 1}"

    def print_summary(self):
        """Print a summary of all changes"""
        print(f"\n{Fore.CYAN}{'='*80}")
        print(f"{Fore.CYAN}SUMMARY")
        print(f"{Fore.CYAN}{'='*80}\n")

        summary_data = [
            ['File 1', str(self.file1_path.name)],
            ['File 2', str(self.file2_path.name)],
            ['', ''],
            ['Sheets Added', f"{Fore.GREEN}{len(self.summary['sheets_added'])}"],
            ['Sheets Removed', f"{Fore.RED}{len(self.summary['sheets_removed'])}"],
            ['Sheets Modified', f"{Fore.YELLOW}{len(self.summary['sheets_modified'])}"],
            ['', ''],
            ['Cells Modified', f"{Fore.YELLOW}{self.summary['total_cells_changed']}"],
            ['Cells Added', f"{Fore.GREEN}{self.summary['total_cells_added']}"],
            ['Cells Removed', f"{Fore.RED}{self.summary['total_cells_removed']}"],
            ['', ''],
            ['Total Changes', f"{Fore.MAGENTA}{len(self.changes)}"]
        ]

        print(tabulate(summary_data, tablefmt='simple'))

        if len(self.changes) == 0 and len(self.summary['sheets_added']) == 0 and len(self.summary['sheets_removed']) == 0:
            print(f"\n{Fore.GREEN}{'='*80}")
            print(f"{Fore.GREEN}✓ Files are identical!")
            print(f"{Fore.GREEN}{'='*80}\n")
        else:
            print(f"\n{Fore.YELLOW}{'='*80}")
            print(f"{Fore.YELLOW}Files have differences - see details above")
            print(f"{Fore.YELLOW}{'='*80}\n")

    def run(self):
        """Run the comparison"""
        print(f"\n{Fore.CYAN}{'='*80}")
        print(f"{Fore.CYAN}XLSX DIFF TOOL")
        print(f"{Fore.CYAN}{'='*80}\n")

        self.validate_files()
        self.load_workbooks()
        self.compare_sheets()
        self.print_summary()


def main():
    if len(sys.argv) != 3:
        print(f"{Fore.RED}Usage: python xlsx_diff.py <file1.xlsx> <file2.xlsx>")
        print(f"{Fore.YELLOW}Example: python xlsx_diff.py old_file.xlsx new_file.xlsx")
        sys.exit(1)

    file1 = sys.argv[1]
    file2 = sys.argv[2]

    try:
        comparator = XLSXComparator(file1, file2)
        comparator.run()
    except Exception as e:
        print(f"\n{Fore.RED}Error: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()
