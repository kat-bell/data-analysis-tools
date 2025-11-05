import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border
import os

def analyze_excel_file(file_path):
    """
    Comprehensive analysis of Excel file structure, formulas, and data.
    """
    print(f"Analyzing Excel file: {file_path}")
    print("=" * 80)
    
    if not os.path.exists(file_path):
        print(f"Error: File not found at {file_path}")
        return
    
    try:
        # Load workbook with openpyxl for detailed analysis
        wb = openpyxl.load_workbook(file_path, data_only=False)
        
        # Basic file info
        print(f"File size: {os.path.getsize(file_path):,} bytes")
        print(f"Number of worksheets: {len(wb.worksheets)}")
        print(f"Worksheet names: {wb.sheetnames}")
        print()
        
        # Analyze each worksheet
        for sheet_name in wb.sheetnames:
            print(f"WORKSHEET: '{sheet_name}'")
            print("-" * 50)
            
            ws = wb[sheet_name]
            
            # Basic sheet info
            print(f"Dimensions: {ws.max_row} rows × {ws.max_column} columns")
            print(f"Used range: A1:{get_column_letter(ws.max_column)}{ws.max_row}")
            
            # Find data ranges
            data_cells = 0
            formula_cells = 0
            formatted_cells = 0
            
            formulas_found = []
            cell_values_sample = []
            
            # Analyze cells
            for row in range(1, min(ws.max_row + 1, 101)):  # Limit to first 100 rows for performance
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row, column=col)
                    
                    if cell.value is not None:
                        data_cells += 1
                        
                        # Sample cell values (first 20)
                        if len(cell_values_sample) < 20:
                            cell_ref = f"{get_column_letter(col)}{row}"
                            cell_values_sample.append(f"{cell_ref}: {cell.value}")
                    
                    # Check for formulas
                    if cell.data_type == 'f':  # Formula
                        formula_cells += 1
                        cell_ref = f"{get_column_letter(col)}{row}"
                        formulas_found.append(f"{cell_ref}: {cell.value}")
                    
                    # Check for formatting
                    if (cell.font.name != 'Calibri' or 
                        cell.font.size != 11 or 
                        cell.fill.start_color.index != 0 or
                        cell.alignment.horizontal != 'general'):
                        formatted_cells += 1
            
            print(f"Data cells (non-empty): {data_cells}")
            print(f"Formula cells: {formula_cells}")
            print(f"Formatted cells: {formatted_cells}")
            print()
            
            # Show sample cell values
            if cell_values_sample:
                print("Sample cell values:")
                for sample in cell_values_sample[:10]:
                    print(f"  {sample}")
                print()
            
            # Show formulas
            if formulas_found:
                print("Formulas found:")
                for formula in formulas_found[:10]:
                    print(f"  {formula}")
                if len(formulas_found) > 10:
                    print(f"  ... and {len(formulas_found) - 10} more formulas")
                print()
            
            # Check for named ranges
            print("Named ranges in workbook:")
            if wb.defined_names:
                for name in wb.defined_names:
                    print(f"  {name.name}: {name.value}")
            else:
                print("  None found")
            print()
            
            # Try to identify table structure using pandas
            try:
                df = pd.read_excel(file_path, sheet_name=sheet_name, nrows=20)
                print(f"Detected columns (first 20 rows): {list(df.columns)}")
                print(f"Data types: {dict(df.dtypes)}")
                print()
                
                # Show first few rows
                print("First 5 rows of data:")
                print(df.head().to_string(index=False))
                print()
                
            except Exception as e:
                print(f"Could not read as DataFrame: {e}")
                print()
            
            print("=" * 80)
            print()
        
        wb.close()
        
    except Exception as e:
        print(f"Error analyzing file: {e}")

if __name__ == "__main__":
    file_path = r"C:\Users\Katherine Bell\OneDrive - Recnation Storage\Desktop\Revenue Mgmt\In Progress Templates\IOS Deal Funnel\IOS Deal Funnel (Final).xlsx"
    analyze_excel_file(file_path)