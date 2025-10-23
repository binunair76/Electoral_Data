#!/usr/bin/env python3
"""
Excel Data Grouping Program

This program processes Excel files with multiple sheets, groups data by
"OldWard No/ House No." column, and combines all results into a single
output Excel file with preserved headers.

Requirements:
- pandas
- openpyxl
"""

import pandas as pd
import re
import os
from typing import Dict, Any
from openpyxl.styles import Border, Side


class ExcelDataGrouper:
    """Handles Excel file processing and data grouping operations."""

    def __init__(self):
        self.pattern = re.compile(r'^\d{3}/\d{3}$')  # Pattern for ###/###
        self.sheet_data = {}  # Store data for each sheet

    def validate_ward_number(self, value: Any) -> bool:
        """Validate if the ward number matches the ###/### pattern."""
        if pd.isna(value) or not isinstance(value, str):
            return False
        return bool(self.pattern.match(str(value).strip()))

    def process_excel_file(self, file_path: str) -> Dict:
        """Process all sheets in the Excel file and group data by sheet."""
        print(f"Processing Excel file: {file_path}")

        try:
            # Read all sheets
            excel_data = pd.read_excel(file_path, sheet_name=None, header=None)

            for sheet_name, df in excel_data.items():
                print(f"Processing sheet: {sheet_name}")

                if df.empty:
                    print(f"  - Sheet '{sheet_name}' is empty, skipping...")
                    continue

                # Store headers for this specific sheet
                sheet_headers = None
                if len(df) >= 3:
                    sheet_headers = df.iloc[:3].copy()

                # Initialize sheet data
                sheet_valid_groups = {}
                sheet_invalid_rows = []

                # Process data rows (starting from row 4, which is index 3)
                if len(df) > 3:
                    data_rows = df.iloc[3:].copy()

                    # Group data by ward number (assuming column D is index 3)
                    ward_col_index = 3  # Column D (0-indexed)

                    if data_rows.shape[1] <= ward_col_index:
                        warning_msg = f"  - Warning: Sheet '{sheet_name}' " \
                                    f"doesn't have enough columns"
                        print(warning_msg)
                        continue

                    # Group by ward number for this sheet
                    for idx, row in data_rows.iterrows():
                        if ward_col_index < len(row):
                            ward_value = row.iloc[ward_col_index]
                        else:
                            ward_value = None

                        if self.validate_ward_number(ward_value):
                            ward_key = str(ward_value).strip()
                            if ward_key not in sheet_valid_groups:
                                sheet_valid_groups[ward_key] = []
                            sheet_valid_groups[ward_key].append(row)
                        else:
                            sheet_invalid_rows.append(row)

                    print(f"  - Found {len(sheet_valid_groups)} valid groups")
                    invalid_count = len(sheet_invalid_rows)
                    print(f"  - Found {invalid_count} invalid/malformed rows")

                # Store sheet data including its own headers
                self.sheet_data[sheet_name] = {
                    'valid_groups': sheet_valid_groups,
                    'invalid_rows': sheet_invalid_rows,
                    'headers': sheet_headers
                }

            print(f"Processed {len(self.sheet_data)} sheets total")

            return {
                'sheet_data': self.sheet_data
            }

        except Exception as e:
            print(f"Error processing file: {str(e)}")
            raise

    def count_genders(self, sheet_info):
        """Count male and female entries in the Gender/Age column."""
        # Gender/Age column is column F (index 5)
        gender_col_index = 5  # Column F (0-indexed)
        
        male_count = 0
        female_count = 0
        
        # Count in valid groups
        valid_groups = sheet_info['valid_groups']
        for group_data in valid_groups.values():
            for row in group_data:
                if gender_col_index < len(row):
                    gender_val = str(row.iloc[gender_col_index])
                    gender_val = gender_val.strip().upper()
                    # Count M and F separately - a cell can contain both
                    if 'M' in gender_val:
                        male_count += 1
                    if 'F' in gender_val:
                        female_count += 1
        
        # Count in invalid rows
        invalid_rows = sheet_info['invalid_rows']
        for row in invalid_rows:
            if gender_col_index < len(row):
                gender_val = str(row.iloc[gender_col_index])
                gender_val = gender_val.strip().upper()
                # Count M and F separately - a cell can contain both
                if 'M' in gender_val:
                    male_count += 1
                if 'F' in gender_val:
                    female_count += 1
        
        return male_count, female_count

    def count_age_groups(self, sheet_info):
        """Count age groups from column F."""
        # Age categories: 18-21, >21-<40, 40-<60, >=60
        new_voters = 0    # 18-21
        youth = 0         # >21 and <40
        middle_aged = 0   # >=40 and <60
        elders = 0        # >=60
        
        gender_col_index = 5  # Column F (0-indexed)
        
        # Count in valid groups
        valid_groups = sheet_info['valid_groups']
        for group_data in valid_groups.values():
            for row in group_data:
                if gender_col_index < len(row):
                    gender_val = str(row.iloc[gender_col_index])
                    age = self.extract_age(gender_val)
                    if age is not None:
                        if 18 <= age <= 21:
                            new_voters += 1
                        elif 21 < age < 40:
                            youth += 1
                        elif 40 <= age < 60:
                            middle_aged += 1
                        elif age >= 60:
                            elders += 1
        
        # Count in invalid rows
        invalid_rows = sheet_info['invalid_rows']
        for row in invalid_rows:
            if gender_col_index < len(row):
                gender_val = str(row.iloc[gender_col_index])
                age = self.extract_age(gender_val)
                if age is not None:
                    if 18 <= age <= 21:
                        new_voters += 1
                    elif 21 < age < 40:
                        youth += 1
                    elif 40 <= age < 60:
                        middle_aged += 1
                    elif age >= 60:
                        elders += 1
        
        return new_voters, youth, middle_aged, elders

    def extract_age(self, gender_val):
        """Extract age from strings like 'M / 25' or 'F / 30'."""
        try:
            # Look for pattern like "M / 25" or "F / 30"
            if '/' in gender_val:
                parts = gender_val.split('/')
                if len(parts) >= 2:
                    age_str = parts[1].strip()
                    return int(age_str)
        except (ValueError, IndexError):
            pass
        return None

    def count_unique_d_values(self, sheet_info):
        """Count unique values in column D starting from row 4."""
        unique_values = set()
        
        # Count in valid groups
        valid_groups = sheet_info['valid_groups']
        for group_data in valid_groups.values():
            for row in group_data:
                if len(row) > 3:  # Column D (index 3)
                    value = str(row.iloc[3]).strip()
                    if value and value != 'nan' and value != '':
                        unique_values.add(value)
        
        # Count in invalid rows (starting from row 4, so skip first 3)
        invalid_rows = sheet_info['invalid_rows']
        for i, row in enumerate(invalid_rows):
            if i >= 3 and len(row) > 3:  # Skip first 3 rows, check column D
                value = str(row.iloc[3]).strip()
                if value and value != 'nan' and value != '':
                    unique_values.add(value)
        
        return len(unique_values)

    def create_dashboard_sheet(self, writer):
        """Create a Dashboard sheet with summary gender and age counts."""
        print("  - Creating Dashboard sheet")
        
        # Calculate total gender counts across all sheets
        total_male_count = 0
        total_female_count = 0
        
        # Calculate total age group counts across all sheets
        total_new_voters = 0
        total_youth = 0
        total_middle_aged = 0
        total_elders = 0
        
        for sheet_info in self.sheet_data.values():
            male_count, female_count = self.count_genders(sheet_info)
            total_male_count += male_count
            total_female_count += female_count
            
            age_groups = self.count_age_groups(sheet_info)
            new_voters, youth, middle_aged, elders = age_groups
            total_new_voters += new_voters
            total_youth += youth
            total_middle_aged += middle_aged
            total_elders += elders
        
        total_voters = total_male_count + total_female_count
        
        # Create dashboard data
        dashboard_data = [
            [''] * 5,  # Empty row
            ['', 'Male', total_male_count],
            ['', 'Female', total_female_count],
            ['', 'Total Voters', total_voters],
            ['', 'New Voters', total_new_voters],
            ['', 'Youth', total_youth],
            ['', 'Middle-aged', total_middle_aged],
            ['', 'Elders / Seniors', total_elders],
            ['', '', 'Number of TC'],  # Row 9 - C9 has "Number of TC"
            ['', "='PS1'!D2", ''],  # Row 10
            ['', "='PS2'!D2", ''],  # Row 11
            ['', "='PS3'!D2", ''],  # Row 12
            ['', "='PS4'!D2", ''],  # Row 13
            ['', "='PS5'!D2", ''],  # Row 14
            ['', "='PS6'!D2", ''],  # Row 15
            ['', "='PS7'!D2", '']   # Row 16
        ]
        
        # Create DataFrame and write to Dashboard sheet
        dashboard_df = pd.DataFrame(dashboard_data)
        dashboard_df.to_excel(writer, sheet_name='Dashboard',
                              index=False, header=False)
        
        # Format the Dashboard sheet
        workbook = writer.book
        worksheet = workbook['Dashboard']
        
        # Make column B labels bold
        from openpyxl.styles import Font
        bold_font = Font(bold=True)
        
        for row_num in range(2, 9):  # B2 to B8
            cell = worksheet[f'B{row_num}']
            cell.font = bold_font
        
        # Add unique counts from column D for each sheet
        sheet_names = ['PS1', 'PS2', 'PS3', 'PS4', 'PS5', 'PS6', 'PS7']
        for i, sheet_name in enumerate(sheet_names):
            if sheet_name in self.sheet_data:
                # Count unique values in column D starting from row 4
                sheet_info = self.sheet_data[sheet_name]
                unique_count = self.count_unique_d_values(sheet_info)
                # Place count in column C (rows 10-16)
                cell = worksheet[f'C{10 + i}']
                cell.value = unique_count
        
        print("    - Dashboard created with gender and age statistics")
        print(f"    - Age groups: New {total_new_voters}, "
              f"Youth {total_youth}, Middle {total_middle_aged}, "
              f"Elders {total_elders}")

    def create_output_file(self, output_path: str):
        """Create the output Excel file with multiple sheets and borders."""
        print(f"Creating output file: {output_path}")

        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for sheet_name, sheet_info in self.sheet_data.items():
                print(f"  - Creating sheet: {sheet_name}")

                # Prepare output data for this sheet
                output_rows = []
                group_end_rows = []  # Track where each group ends for borders

                # Add headers specific to this sheet
                header_count = 0
                sheet_headers = sheet_info.get('headers')
                if sheet_headers is not None:
                    for _, header_row in sheet_headers.iterrows():
                        output_rows.append(header_row.tolist())
                        header_count += 1

                # Add valid groups data (sorted) for this sheet
                valid_groups = sheet_info['valid_groups']
                invalid_rows = sheet_info['invalid_rows']

                sorted_groups = sorted(valid_groups.keys())
                current_row = header_count

                for group_key in sorted_groups:
                    group_data = valid_groups[group_key]

                    for _, row in enumerate(group_data):
                        row_data = row.tolist()
                        output_rows.append(row_data)
                        current_row += 1

                    # Mark the end of this group for border
                    if group_data:
                        group_end_rows.append(current_row)

                # Add invalid rows at the bottom for this sheet
                for row in invalid_rows:
                    row_data = row.tolist()
                    output_rows.append(row_data)
                    current_row += 1

                # Create DataFrame and write to sheet
                if output_rows:
                    output_df = pd.DataFrame(output_rows)
                    output_df.to_excel(writer, sheet_name=sheet_name,
                                       index=False, header=False)

                    # Add borders after writing data
                    workbook = writer.book
                    worksheet = workbook[sheet_name]

                    # Create border style
                    border = Border(bottom=Side(style='thin'))

                    # Apply borders to the end of each group
                    for end_row in group_end_rows:
                        # Apply border to all columns in the row
                        for col in range(1, len(output_rows[0]) + 1):
                            cell = worksheet.cell(row=end_row, column=col)
                            cell.border = border

                    # Count genders and add to E1 and E2
                    male_count, female_count = self.count_genders(sheet_info)
                    worksheet['E1'] = f"M #{male_count}"
                    worksheet['E2'] = f"F #{female_count}"

                    row_count = len(output_rows)
                    print(f"    - {row_count} rows written with borders")
                    print(f"    - M #{male_count}, F #{female_count}")
                else:
                    # Create empty sheet with just headers from this sheet
                    sheet_headers = sheet_info.get('headers')
                    if sheet_headers is not None:
                        header_rows = []
                        for _, header_row in sheet_headers.iterrows():
                            header_rows.append(header_row.tolist())
                        output_df = pd.DataFrame(header_rows)
                        output_df.to_excel(writer, sheet_name=sheet_name,
                                           index=False, header=False)
                        
                        # Add gender counts even for empty sheets
                        workbook = writer.book
                        worksheet = workbook[sheet_name]
                        counts = self.count_genders(sheet_info)
                        male_count, female_count = counts
                        worksheet['E1'] = f"M #{male_count}"
                        worksheet['E2'] = f"F #{female_count}"
                        
                    print("    - Empty sheet created")

            # Create Dashboard sheet
            self.create_dashboard_sheet(writer)

        print(f"Output saved to: {output_path}")

        # Calculate total rows across all sheets
        total_rows = 0
        for sheet_info in self.sheet_data.values():
            valid_groups = sheet_info['valid_groups']
            valid_count = sum(len(groups) for groups in valid_groups.values())
            invalid_count = len(sheet_info['invalid_rows'])
            total_rows += valid_count + invalid_count
        print(f"Total data rows processed: {total_rows}")


def main():
    """Main function to run the Excel data grouping program."""
    print("Excel Data Grouping Program")
    print("=" * 40)

    # Get input file
    input_file = input("Enter the path to the Excel file: ").strip().strip('"')

    if not os.path.exists(input_file):
        print(f"Error: File '{input_file}' not found.")
        return

    # Initialize processor
    processor = ExcelDataGrouper()

    try:
        # Process the file
        processor.process_excel_file(input_file)

        # Create output file
        output_file = "ElectoralData_WithDashboard.xlsx"
        processor.create_output_file(output_file)

        print("\nProcess completed successfully!")
        print(f"Output file: {output_file}")

    except Exception as e:
        print(f"Error: {str(e)}")
        return


if __name__ == "__main__":
    main()
