#!/usr/bin/env python3
"""
XLSX Diff Tool - Robust version that handles corrupted Excel files
by reading directly from the ZIP structure
"""

import sys
import pandas as pd
from colorama import Fore, init
from tabulate import tabulate
from pathlib import Path
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
import warnings
import re

# Initialize colorama for cross-platform colored output
init(autoreset=True)
warnings.filterwarnings('ignore', category=UserWarning)


class RobustXLSXReader:
    """Reads Excel files by directly parsing the internal XML files"""

    def __init__(self, file_path):
        self.file_path = Path(file_path)
        self.sheets = {}
        self.sheet_names = []

    def load(self):
        """Load the Excel file"""
        try:
            with zipfile.ZipFile(self.file_path, 'r') as zip_ref:
                # Get sheet names
                workbook_xml = zip_ref.read('xl/workbook.xml').decode('utf-8', errors='ignore')
                self.sheet_names = self._extract_sheet_names(workbook_xml)

                # Try to load shared strings (but don't fail if corrupted)
                self.shared_strings = self._load_shared_strings(zip_ref)

                # Load each sheet's data
                for idx, sheet_name in enumerate(self.sheet_names, 1):
                    if sheet_name.startswith('_xlnm.'):
                        continue  # Skip Excel internal sheets
                    try:
                        sheet_xml_path = f'xl/worksheets/sheet{idx}.xml'
                        if sheet_xml_path in zip_ref.namelist():
                            sheet_data = zip_ref.read(sheet_xml_path).decode('utf-8', errors='ignore')
                            self.sheets[sheet_name] = self._parse_sheet_data(sheet_data, sheet_name)
                    except Exception as e:
                        print(f"{Fore.YELLOW}    Warning: Could not load sheet '{sheet_name}': {str(e)[:50]}")

            return True
        except Exception as e:
            print(f"{Fore.RED}Error loading {self.file_path.name}: {str(e)}")
            return False

    def _extract_sheet_names(self, workbook_xml):
        """Extract sheet names from workbook.xml"""
        try:
            # Use regex as fallback for corrupted XML
            pattern = r'name="([^"]+)"'
            matches = re.findall(pattern, workbook_xml)
            return [m for m in matches if not m.startswith('_xlnm.')]
        except Exception:
            return []

    def _load_shared_strings(self, zip_ref):
        """Try to load shared strings, return empty dict if corrupted"""
        try:
            if 'xl/sharedStrings.xml' in zip_ref.namelist():
                ss_xml = zip_ref.read('xl/sharedStrings.xml').decode('utf-8', errors='ignore')
                # Parse with regex to handle corrupted XML
                strings = []
                # Find all <t>...</t> tags
                pattern = r'<t[^>]*>(.*?)</t>'
                matches = re.findall(pattern, ss_xml, re.DOTALL)
                for match in matches:
                    # Decode XML entities
                    text = match.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
                    strings.append(text)
                return strings
            return []
        except Exception:
            return []

    def _parse_sheet_data(self, sheet_xml, sheet_name):
        """Parse worksheet data from XML"""
        data = defaultdict(dict)

        try:
            # Find all cell references and values
            # Pattern for cells: <c r="A1" ...><v>value</v></c>
            cell_pattern = r'<c[^>]*r="([A-Z]+\d+)"[^>]*(?:t="([^"]*)")?[^>]*>(?:<v>([^<]*)</v>)?'
            matches = re.findall(cell_pattern, sheet_xml)

            for cell_ref, cell_type, value in matches:
                if not value:
                    continue

                # Parse cell reference (e.g., "A1" -> row 0, col 0)
                col_str = ''.join(c for c in cell_ref if c.isalpha())
                row_str = ''.join(c for c in cell_ref if c.isdigit())

                row = int(row_str) - 1
                col = self._col_to_num(col_str)

                # Handle cell type
                if cell_type == 's':  # Shared string
                    try:
                        idx = int(value)
                        if idx < len(self.shared_strings):
                            value = self.shared_strings[idx]
                    except (ValueError, IndexError):
                        pass

                data[row][col] = value

        except Exception as e:
            print(f"{Fore.YELLOW}      Warning parsing sheet data: {str(e)[:50]}")

        return data

    def _col_to_num(self, col_str):
        """Convert column letter to number (A=0, B=1, ..., AA=26, etc.)"""
        num = 0
        for c in col_str:
            num = num * 26 + (ord(c.upper()) - ord('A') + 1)
        return num - 1

    def get_dataframe(self, sheet_name):
        """Convert sheet data to pandas DataFrame"""
        if sheet_name not in self.sheets:
            return pd.DataFrame()

        data = self.sheets[sheet_name]
        if not data:
            return pd.DataFrame()

        # Find dimensions
        max_row = max(data.keys()) if data else 0
        max_col = max(max(row_data.keys()) for row_data in data.values() if row_data) if data else 0

        # Create 2D array
        arr = [['' for _ in range(max_col + 1)] for _ in range(max_row + 1)]

        for row_idx, row_data in data.items():
            for col_idx, value in row_data.items():
                if row_idx <= max_row and col_idx <= max_col:
                    arr[row_idx][col_idx] = value

        return pd.DataFrame(arr)


class XLSXComparator:
    def __init__(self, file1_path, file2_path):
        self.file1_path = Path(file1_path)
        self.file2_path = Path(file2_path)
        self.changes = []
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

        size1 = self.file1_path.stat().st_size
        size2 = self.file2_path.stat().st_size
        print(f"{Fore.CYAN}File 1: {self.file1_path.name} ({size1:,} bytes)")
        print(f"{Fore.CYAN}File 2: {self.file2_path.name} ({size2:,} bytes)")

    def load_workbooks(self):
        """Load both Excel workbooks using robust reader"""
        print(f"{Fore.CYAN}Loading workbooks with robust XML parser...")

        print(f"{Fore.YELLOW}  Loading {self.file1_path.name}...")
        self.reader1 = RobustXLSXReader(self.file1_path)
        if not self.reader1.load():
            raise Exception("Failed to load first file")

        print(f"{Fore.YELLOW}  Loading {self.file2_path.name}...")
        self.reader2 = RobustXLSXReader(self.file2_path)
        if not self.reader2.load():
            raise Exception("Failed to load second file")

        print(f"{Fore.GREEN}✓ Workbooks loaded successfully")
        print(f"{Fore.CYAN}  File 1: {len(self.reader1.sheet_names)} sheets")
        print(f"{Fore.CYAN}  File 2: {len(self.reader2.sheet_names)} sheets")

    def compare_sheets(self):
        """Compare sheets across both workbooks"""
        sheets1 = set(self.reader1.sheet_names)
        sheets2 = set(self.reader2.sheet_names)

        self.summary['sheets_added'] = list(sheets2 - sheets1)
        self.summary['sheets_removed'] = list(sheets1 - sheets2)
        common_sheets = sheets1 & sheets2

        print(f"\n{Fore.CYAN}{'='*80}")
        print(f"{Fore.CYAN}SHEET COMPARISON")
        print(f"{Fore.CYAN}{'='*80}")

        if self.summary['sheets_added']:
            print(f"\n{Fore.GREEN}Sheets added: {len(self.summary['sheets_added'])}")
            for sheet in self.summary['sheets_added'][:10]:
                print(f"  {Fore.GREEN}+ {sheet}")
            if len(self.summary['sheets_added']) > 10:
                print(f"  {Fore.GREEN}... and {len(self.summary['sheets_added']) - 10} more")

        if self.summary['sheets_removed']:
            print(f"\n{Fore.RED}Sheets removed: {len(self.summary['sheets_removed'])}")
            for sheet in self.summary['sheets_removed'][:10]:
                print(f"  {Fore.RED}- {sheet}")
            if len(self.summary['sheets_removed']) > 10:
                print(f"  {Fore.RED}... and {len(self.summary['sheets_removed']) - 10} more")

        print(f"\n{Fore.CYAN}Comparing {len(common_sheets)} common sheets...\n")

        # Compare common sheets
        for idx, sheet_name in enumerate(sorted(common_sheets), 1):
            self.compare_sheet_content(sheet_name, idx, len(common_sheets))

    def get_cell_reference(self, row, col):
        """Convert row/col indices to Excel cell reference (e.g., A1, B2)"""
        col_letter = ''
        col_num = col + 1
        while col_num > 0:
            col_num, remainder = divmod(col_num - 1, 26)
            col_letter = chr(65 + remainder) + col_letter
        return f"{col_letter}{row + 1}"

    def compare_sheet_content(self, sheet_name, idx, total):
        """Compare content of a specific sheet"""
        print(f"{Fore.YELLOW}[{idx}/{total}] Comparing '{sheet_name}'...")

        try:
            df1 = self.reader1.get_dataframe(sheet_name)
            df2 = self.reader2.get_dataframe(sheet_name)

            df1 = df1.fillna('')
            df2 = df2.fillna('')

            sheet_changes = []
            max_rows = max(len(df1), len(df2))
            max_cols = max(len(df1.columns) if len(df1) > 0 else 0,
                          len(df2.columns) if len(df2) > 0 else 0)

            for row in range(max_rows):
                for col in range(max_cols):
                    val1 = ''
                    val2 = ''

                    if row < len(df1) and col < len(df1.columns):
                        val1 = str(df1.iloc[row, col]) if df1.iloc[row, col] != '' else ''

                    if row < len(df2) and col < len(df2.columns):
                        val2 = str(df2.iloc[row, col]) if df2.iloc[row, col] != '' else ''

                    if val1 != val2:
                        cell_ref = self.get_cell_reference(row, col)

                        if val1 == '' and val2 != '':
                            change_type = 'ADDED'
                            color = Fore.GREEN
                            self.summary['total_cells_added'] += 1
                        elif val1 != '' and val2 == '':
                            change_type = 'REMOVED'
                            color = Fore.RED
                            self.summary['total_cells_removed'] += 1
                        else:
                            change_type = 'MODIFIED'
                            color = Fore.YELLOW
                            self.summary['total_cells_changed'] += 1

                        # Truncate long values for display
                        val1_display = val1[:50] + '...' if len(val1) > 50 else val1
                        val2_display = val2[:50] + '...' if len(val2) > 50 else val2

                        sheet_changes.append({
                            'cell': cell_ref,
                            'type': change_type,
                            'old_value': val1_display,
                            'new_value': val2_display,
                            'color': color
                        })

            if sheet_changes:
                self.summary['sheets_modified'].append(sheet_name)
                print(f"  {Fore.MAGENTA}Found {len(sheet_changes)} differences:\n")

                # Display changes in a table (limit to first 50 per sheet)
                table_data = []
                for change in sheet_changes[:50]:
                    table_data.append([
                        f"{change['color']}{change['cell']}",
                        f"{change['color']}{change['type']}",
                        f"{Fore.RED}{change['old_value']}" if change['old_value'] else '',
                        f"{Fore.GREEN}{change['new_value']}" if change['new_value'] else ''
                    ])

                headers = ['Cell', 'Change Type', 'Old Value', 'New Value']
                print(tabulate(table_data, headers=headers, tablefmt='grid'))

                if len(sheet_changes) > 50:
                    print(f"\n  {Fore.YELLOW}... and {len(sheet_changes) - 50} more changes")

                print()  # Add blank line after each sheet with changes
                self.changes.extend(sheet_changes)
            else:
                print(f"  {Fore.GREEN}✓ No differences found\n")

        except Exception as e:
            print(f"  {Fore.RED}Error: {str(e)[:100]}\n")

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
            ['Total Cell Changes', f"{Fore.MAGENTA}{self.summary['total_cells_changed'] + self.summary['total_cells_added'] + self.summary['total_cells_removed']}"]
        ]

        print(tabulate(summary_data, tablefmt='simple'))

        total_changes = (len(self.summary['sheets_added']) +
                        len(self.summary['sheets_removed']) +
                        self.summary['total_cells_changed'] +
                        self.summary['total_cells_added'] +
                        self.summary['total_cells_removed'])

        if total_changes == 0:
            print(f"\n{Fore.GREEN}{'='*80}")
            print(f"{Fore.GREEN}✓ Files are identical!")
            print(f"{Fore.GREEN}{'='*80}\n")
        else:
            print(f"\n{Fore.YELLOW}{'='*80}")
            print(f"{Fore.YELLOW}Files have {total_changes} total differences")
            print(f"{Fore.YELLOW}{'='*80}\n")

    def run(self):
        """Run the comparison"""
        print(f"\n{Fore.CYAN}{'='*80}")
        print(f"{Fore.CYAN}XLSX DIFF TOOL - ROBUST MODE")
        print(f"{Fore.CYAN}{'='*80}\n")

        self.validate_files()
        self.load_workbooks()
        self.compare_sheets()
        self.print_summary()


def main():
    if len(sys.argv) != 3:
        print(f"{Fore.RED}Usage: python xlsx_diff_robust.py <file1.xlsx> <file2.xlsx>")
        print(f"{Fore.YELLOW}Example: python xlsx_diff_robust.py old_file.xlsx new_file.xlsx")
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
