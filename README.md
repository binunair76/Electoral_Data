# Excel Data Grouping Program

A Python program that processes Excel files with multiple sheets, groups data by "OldWard No/ House No." column within each sheet, and creates an output file with the same sheet structure.

## Features

- **Multi-sheet Processing**: Handles Excel files with multiple sheets
- **Sheet Structure Preservation**: Maintains the same sheet names and structure in output
- **Data Validation**: Validates ward numbers using ###/### pattern (e.g., "092/937")
- **Smart Grouping**: Groups data by ward number within each sheet separately
- **Combined Output**: Creates Excel file with same sheets as input
- **Header Preservation**: Keeps first three rows as headers in each output sheet
- **Error Handling**: Handles invalid/malformed data appropriately

## Requirements

- Python 3.7+
- pandas
- openpyxl

## Installation

1. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. Run the program:
```bash
python excel_grouper.py
```

2. Enter the path to your Excel file when prompted

2. The program will:
   - Process all sheets in the Excel file
   - Group data by "OldWard No/ House No." column within each sheet
   - Create output file with same sheet structure as input
   - Each output sheet contains grouped data from corresponding input sheet

## Input File Format

- Excel file (.xlsx) with multiple sheets
- Each sheet should have the same format:
  - First three rows: Headers (preserved in output)
  - Data starts from row 4
  - "OldWard No/ House No." column typically in column D

## Output

The program creates `CombinedExcelGroups.xlsx` containing:
- Same sheet structure as the input file
- Each sheet has original headers from the first three rows
- Data within each sheet grouped by ward number (sorted ascending)
- Invalid/malformed data at the bottom of each respective sheet

## Data Validation

- Valid ward numbers must match pattern: `###/###` (three digits, slash, three digits)
- Examples: "092/937", "001/234", "999/000"
- Invalid entries are grouped separately at the end of the output

## Example Workflow

```
Excel Data Grouping Program
========================================
Enter the path to the Excel file: data.xlsx
Processing Excel file: data.xlsx
Processing sheet: Sheet1
  - Found 85 valid groups
  - Found 7 invalid/malformed rows
Processing sheet: Sheet2
  - Found 100 valid groups
  - Found 6 invalid/malformed rows
Processed 2 sheets total

Creating output file: CombinedExcelGroups.xlsx
  - Creating sheet: Sheet1
    - 250 rows written
  - Creating sheet: Sheet2
    - 280 rows written
Output saved to: CombinedExcelGroups.xlsx
Total data rows processed: 500

Process completed successfully!
Output file: CombinedExcelGroups.xlsx
```

## Error Handling

The program includes error handling for:
- Missing or inaccessible files
- Empty sheets
- Malformed data
- Missing columns
- File permission issues

## Project Structure

```
Electoral Data/
├── excel_grouper.py          # Main program
├── requirements.txt          # Python dependencies
├── README.md                # This file
└── .github/
    └── copilot-instructions.md # Project documentation
```