# XLSX Diff Tool

A Docker-based tool to compare two Excel (.xlsx) files with support for multiple sheets/tabs. Shows a colorful, detailed comparison of all changes including added, removed, and modified cells.

## Features

- **Robust parsing** - Works with corrupted or invalid Excel files (handles broken XML)
- **Multiple sheets/tabs** - Compares files with hundreds of sheets
- **Detailed change display** - Shows exact cell references with old and new values
- **Cell-by-cell comparison** - Detects ADDED, REMOVED, and MODIFIED cells
- **Visual color-coded output** - Green for additions, red for removals, yellow for modifications
- **Progress tracking** - Shows real-time progress when comparing many sheets
- **Comprehensive summary** - Statistics on all changes across all sheets
- **Containerized with Docker** - No need to install Python or dependencies locally

## Prerequisites

- Docker
- Docker Compose

## Quick Start

1. Build the Docker image:
```bash
docker-compose build
```

2. Place your Excel files in the project directory

3. Run the comparison:
```bash
docker-compose run --rm xlsx-diff file1.xlsx file2.xlsx
```

## Creating Sample Files for Testing

To test the tool, you can generate sample XLSX files with pre-defined differences:

```bash
docker-compose run --rm create-samples
```

This will create a `samples/` directory with two Excel files:
- `sample1.xlsx` - Original data with 3 sheets (Employees, Sales, Inventory)
- `sample2.xlsx` - Modified data with various changes and an additional sheet

Then test the comparison:
```bash
docker-compose run --rm xlsx-diff samples/sample1.xlsx samples/sample2.xlsx
```

## Usage Examples

### Compare two files in the current directory
```bash
docker-compose run --rm xlsx-diff old_data.xlsx new_data.xlsx
```

### Compare files in a subdirectory
```bash
docker-compose run --rm xlsx-diff data/january.xlsx data/february.xlsx
```

### Test with sample files
```bash
docker-compose run --rm xlsx-diff samples/sample1.xlsx samples/sample2.xlsx
```

## Output Format

The tool provides a detailed comparison report with:

### 1. Sheet Comparison
- Lists sheets that were added (green)
- Lists sheets that were removed (red)
- Identifies sheets that exist in both files for comparison

### 2. Cell-by-Cell Comparison
For each sheet with differences, the tool displays a detailed table showing:
- **Cell reference** (e.g., A1, B5, D10)
- **Change type**: ADDED, REMOVED, or MODIFIED
- **Old value** from the first file
- **New value** from the second file

Example output:
```
[2/3] Comparing 'Sales'...
  Found 5 differences:

+--------+---------------+-------------+-------------+
| Cell   | Change Type   | Old Value   |   New Value |
+========+===============+=============+=============+
| B3     | MODIFIED      | 55000       |       58000 |
+--------+---------------+-------------+-------------+
| D3     | MODIFIED      | 23000       |       26000 |
+--------+---------------+-------------+-------------+
| B6     | ADDED         |             |       62000 |
+--------+---------------+-------------+-------------+
```

For sheets without differences, it simply shows "✓ No differences found".

### 3. Summary
- Total number of sheets added/removed/modified
- Total number of cells changed/added/removed
- Overall comparison status

## Color Coding

- **GREEN**: Added sheets or cells
- **RED**: Removed sheets or cells
- **YELLOW**: Modified cells or sheets with changes
- **CYAN**: Headers and section titles
- **MAGENTA**: Important statistics

## File Structure

```
xlsx_diff/
├── docker-compose.yml    # Docker Compose configuration
├── Dockerfile           # Docker image definition
├── requirements.txt     # Python dependencies
├── xlsx_diff.py        # Main comparison script
├── README.md           # This file
└── samples/            # Sample files for testing (optional)
```

## How It Works

The tool uses a robust parsing approach that works even with corrupted Excel files:

1. **Loads Excel files** by reading their internal ZIP structure
2. **Extracts sheet names** directly from the workbook.xml file
3. **Parses cell data** using lenient XML parsing with fallback to regex patterns
4. **Handles corrupted shared strings** - the common source of Excel file corruption
5. **Compares sheets** - identifies added, removed, and common sheets
6. **Cell-by-cell comparison** for each common sheet:
   - Compares every cell value
   - Categorizes changes as ADDED, REMOVED, or MODIFIED
   - Displays detailed tables showing exact changes
7. **Generates comprehensive summary** with color-coded statistics

This robust approach allows the tool to handle:
- Files with corrupted or invalid XML
- Large files with hundreds of sheets
- Files created by various tools and applications
- Files with special characters or complex formatting

## Troubleshooting

### Files not found
Make sure your XLSX files are in the project directory or a subdirectory. The Docker container has access to the entire project directory.

### Permission issues
If you encounter permission issues, ensure Docker has access to the directory:
```bash
chmod -R 755 .
```

### Rebuild the image
If you make changes to the code or dependencies:
```bash
docker-compose build --no-cache
```

### Corrupted or invalid XML errors
The tool is specifically designed to handle Excel files with corrupted XML (a common issue with large or complex files). If you encounter errors like "could not read strings" or "invalid XML", the robust version should handle it automatically. The tool will:
1. Detect the corruption
2. Fall back to direct ZIP/XML parsing
3. Extract data using lenient parsing methods
4. Continue with the comparison

This has been successfully tested with files containing 187+ sheets and corrupted sharedStrings.xml.

## Technical Details

- **Base Image**: Python 3.11-slim
- **Key Libraries**:
  - openpyxl: Reading/writing Excel files
  - pandas: Data manipulation and comparison
  - colorama: Cross-platform colored terminal output
  - tabulate: Pretty-printing tables

## Limitations

- Only supports .xlsx files (not .xls or other older Excel formats)
- Large files with millions of cells may take longer to process
- Output is limited to the first 50 changes per sheet for readability (full count is still shown)
- Cell values longer than 50 characters are truncated in the display (full values are still compared)
- Formulas are shown as their calculated values, not the formula text
- Formatting and styling differences are not detected (only cell values)

## License

This tool is provided as-is for comparison purposes.
