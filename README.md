# Excel Data Grouping Program

A Python program that processes Excel files with multiple sheets, groups data by "OldWard No/ House No." column within each sheet, and creates an output file with the same sheet structure.

## Features

- **Multi-sheet Processing**: Handles Excel files with multiple sheets
- **Sheet Structure Preservation**: Maintains the same sheet names and structure in output
- **Data Validation**: Validates ward numbers using ###/### pattern (e.g., "092/937")
- **Smart Grouping**: Groups data by ward number within each sheet separately
- **Combined Output**: Creates Excel file with same sheets as input
- **Header Preservation**: Keeps first three rows as headers in each output sheet
- **Demographic Analysis**: Counts voters by gender and age groups
- **Dashboard Creation**: Comprehensive summary with gender, age statistics, and TC references
- **Border Styling**: Professional Excel formatting with borders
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

The program creates `ElectoralData_WithDashboard.xlsx` containing:
- Same sheet structure as the input file
- Each sheet has original headers from the first three rows
- Data within each sheet grouped by ward number (sorted ascending)
- Invalid/malformed data at the bottom of each respective sheet
- Professional border styling for all cells
- Gender and age demographic analysis for each sheet
- **Dashboard Sheet** with comprehensive statistics:
  - Total gender counts (Male/Female)
  - Age group breakdowns (New Voters 18-21, Youth >21-<40, Middle-aged 40-<60, Elders ≥60)
  - TC (Territory Code) references from each sheet's D2 cell
  - Unique value counts from column D for each sheet
- Bold formatting for Dashboard labels

## Data Validation

- Valid ward numbers must match pattern: `###/###` (three digits, slash, three digits)
- Examples: "092/937", "001/234", "999/000"
- Invalid entries are grouped separately at the end of the output

## Example Workflow

```
Excel Data Grouping Program
========================================
Enter the path to the Excel file: "C:\Users\user\Downloads\Pettah New.xlsx"
Processing Excel file: C:\Users\user\Downloads\Pettah New.xlsx
Processing sheet: PS1
  - Found 37 valid groups
  - Found 1360 invalid/malformed rows
Processing sheet: PS2
  - Found 43 valid groups
  - Found 1321 invalid/malformed rows
Processing sheet: PS3
  - Found 351 valid groups
  - Found 34 invalid/malformed rows
[...more sheets...]
Processed 7 sheets total

Creating output file: ElectoralData_WithDashboard.xlsx
  - Creating sheet: PS1
    - 1465 rows written with borders
    - M #681, F #781
  - Creating sheet: PS2
    - 1475 rows written with borders  
    - M #694, F #778
[...more sheets...]
  - Creating Dashboard sheet
    - Dashboard created with gender and age statistics
    - Age groups: New 236, Youth 2755, Middle 4074, Elders 2799
Output saved to: ElectoralData_WithDashboard.xlsx
Total data rows processed: 9864

Process completed successfully!
Output file: ElectoralData_WithDashboard.xlsx
```

## Dashboard Layout

The Dashboard sheet is organized as follows:

```
Row 1: [Empty]
Row 2: Male | [Count]
Row 3: Female | [Count] 
Row 4: Total Voters | [Count]
Row 5: New Voters | [Count]
Row 6: Youth | [Count]
Row 7: Middle-aged | [Count]
Row 8: Elders/Seniors | [Count]
Row 9: [Empty] | [Empty] | Number of TC
Row 10: ='PS1'!D2 | [Empty] | [Unique Count PS1]
Row 11: ='PS2'!D2 | [Empty] | [Unique Count PS2]
Row 12: ='PS3'!D2 | [Empty] | [Unique Count PS3]
Row 13: ='PS4'!D2 | [Empty] | [Unique Count PS4]
Row 14: ='PS5'!D2 | [Empty] | [Unique Count PS5]
Row 15: ='PS6'!D2 | [Empty] | [Unique Count PS6]
Row 16: ='PS7'!D2 | [Empty] | [Unique Count PS7]
```

- **Column B:** Contains labels and Excel formulas referencing D2 cells from each sheet
- **Column C:** Contains demographic counts and unique value counts from column D
- **Bold formatting** is applied to all labels in column B (rows 2-8)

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