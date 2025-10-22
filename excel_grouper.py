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
        self.headers = None
        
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
                
                # Store headers from first sheet (assuming all sheets have same format)
                if self.headers is None and len(df) >= 3:
                    self.headers = df.iloc[:3].copy()
                
                # Initialize sheet data
                sheet_valid_groups = {}
                sheet_invalid_rows = []
                
                # Process data rows (starting from row 4, which is index 3)
                if len(df) > 3:
                    data_rows = df.iloc[3:].copy()
                    
                    # Group data by ward number (assuming column D is index 3)
                    ward_col_index = 3  # Column D (0-indexed)
                    
                    if data_rows.shape[1] <= ward_col_index:
                        print(f"  - Warning: Sheet '{sheet_name}' doesn't have enough columns")
                        continue
                    
                    # Group by ward number for this sheet
                    for idx, row in data_rows.iterrows():
                        ward_value = row.iloc[ward_col_index] if ward_col_index < len(row) else None
                        
                        if self.validate_ward_number(ward_value):
                            ward_key = str(ward_value).strip()
                            if ward_key not in sheet_valid_groups:
                                sheet_valid_groups[ward_key] = []
                            sheet_valid_groups[ward_key].append(row)
                        else:
                            sheet_invalid_rows.append(row)
                    
                    print(f"  - Found {len(sheet_valid_groups)} valid groups")
                    print(f"  - Found {len(sheet_invalid_rows)} invalid/malformed rows")
                
                # Store sheet data
                self.sheet_data[sheet_name] = {
                    'valid_groups': sheet_valid_groups,
                    'invalid_rows': sheet_invalid_rows
                }
            
            print(f"Processed {len(self.sheet_data)} sheets total")
            
            return {
                'sheet_data': self.sheet_data,
                'headers': self.headers
            }
            
        except Exception as e:
            print(f"Error processing file: {str(e)}")
            raise
    
    def create_output_file(self, output_path: str):
        """Create the output Excel file with multiple sheets and borders."""
        print(f"Creating output file: {output_path}")
        
        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
            for sheet_name, sheet_info in self.sheet_data.items():
                print(f"  - Creating sheet: {sheet_name}")
                
                # Prepare output data for this sheet
                output_rows = []
                group_end_rows = []  # Track where each group ends for borders
                
                # Add headers
                header_count = 0
                if self.headers is not None:
                    for _, header_row in self.headers.iterrows():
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
                    
                    row_count = len(output_rows)
                    print(f"    - {row_count} rows written with borders")
                else:
                    # Create empty sheet with just headers
                    if self.headers is not None:
                        header_rows = []
                        for _, header_row in self.headers.iterrows():
                            header_rows.append(header_row.tolist())
                        output_df = pd.DataFrame(header_rows)
                        output_df.to_excel(writer, sheet_name=sheet_name,
                                           index=False, header=False)
                    print("    - Empty sheet created")
        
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
        output_file = "CombinedExcelGroups.xlsx"
        processor.create_output_file(output_file)
        
        print("\nProcess completed successfully!")
        print(f"Output file: {output_file}")
        
    except Exception as e:
        print(f"Error: {str(e)}")
        return


if __name__ == "__main__":
    main()