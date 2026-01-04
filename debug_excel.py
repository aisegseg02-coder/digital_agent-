import pandas as pd
import openpyxl

def debug_excel_file(excel_path, sheet_name="Content Plan"):
    """
    Debug function to inspect Excel file structure
    """
    print(f"=" * 70)
    print(f"DEBUGGING EXCEL FILE: {excel_path}")
    print(f"=" * 70)
    
    try:
        # Method 1: Check available sheets
        print("\n1. AVAILABLE SHEETS:")
        xl_file = pd.ExcelFile(excel_path)
        print(f"   Sheets found: {xl_file.sheet_names}")
        
        # Method 2: Load workbook with openpyxl
        print("\n2. OPENPYXL INSPECTION:")
        wb = openpyxl.load_workbook(excel_path)
        print(f"   Sheets: {wb.sheetnames}")
        
        # Try to read the specified sheet
        if sheet_name in xl_file.sheet_names:
            print(f"\n3. READING SHEET: '{sheet_name}'")
            
            # Read without header first
            df_raw = pd.read_excel(excel_path, sheet_name=sheet_name, header=None)
            print(f"   Total rows: {len(df_raw)}")
            print(f"   Total columns: {len(df_raw.columns)}")
            
            print("\n4. FIRST 10 ROWS (RAW):")
            print(df_raw.head(10))
            
            # Find header row
            print("\n5. SEARCHING FOR HEADER ROW (looking for 'NUM'):")
            header_row_idx = None
            for idx, row in df_raw.iterrows():
                row_values = [str(cell).strip().upper() for cell in row if pd.notna(cell)]
                print(f"   Row {idx}: {row_values[:5]}...")  # Show first 5 values
                
                if any("NUM" in val for val in row_values):
                    header_row_idx = idx
                    print(f"   ✓ FOUND HEADER at row {idx}")
                    break
            
            if header_row_idx is None:
                print("   ⚠ NO 'NUM' HEADER FOUND - trying row 0 as header")
                header_row_idx = 0
            
            # Read with correct header
            print(f"\n6. READING WITH HEADER ROW {header_row_idx}:")
            df = pd.read_excel(excel_path, sheet_name=sheet_name, header=header_row_idx)
            print(f"   Columns found: {list(df.columns)}")
            print(f"   Rows after header: {len(df)}")
            
            print("\n7. FIRST 5 DATA ROWS:")
            print(df.head())
            
            # Check for empty rows
            print("\n8. CHECKING FOR EMPTY ROWS:")
            df.columns = [str(col).strip().lower().replace(" ", "_") for col in df.columns]
            print(f"   Normalized columns: {list(df.columns)}")
            
            # Count non-empty rows
            non_empty = 0
            for idx, row in df.iterrows():
                # Check if any cell has data
                has_data = any(pd.notna(val) and str(val).strip() != '' for val in row)
                if has_data:
                    non_empty += 1
                    if non_empty <= 3:  # Show first 3 non-empty rows
                        print(f"   Row {idx} (non-empty): {dict(row.head(3))}")
            
            print(f"\n   Total non-empty rows: {non_empty}")
            
            return df
        else:
            print(f"\n❌ ERROR: Sheet '{sheet_name}' not found!")
            print(f"   Available sheets: {xl_file.sheet_names}")
            return None
            
    except Exception as e:
        print(f"\n❌ ERROR: {str(e)}")
        import traceback
        traceback.print_exc()
        return None


# FIXED VERSION OF extract_excel_to_json
def extract_excel_to_json_fixed(excel_path, sheet_name="Content Plan"):
    """
    FIXED: Extract design data from Excel sheet to structured JSON
    """
    try:
        # Read Excel file - first check what sheets exist
        xl_file = pd.ExcelFile(excel_path)
        
        if sheet_name not in xl_file.sheet_names:
            raise Exception(f"Sheet '{sheet_name}' not found. Available: {xl_file.sheet_names}")
        
        # Read without header first to find it
        df_raw = pd.read_excel(excel_path, sheet_name=sheet_name, header=None)
        
        # Find header row (where cell contains "NUM")
        header_row_idx = None
        for idx, row in df_raw.iterrows():
            if any(pd.notna(cell) and "NUM" in str(cell).strip().upper() for cell in row):
                header_row_idx = idx
                break
        
        if header_row_idx is None:
            # If no NUM found, try first row
            header_row_idx = 0
            print(f"⚠ Warning: 'NUM' header not found, using row 0 as header")
        else:
            print(f"✓ Found header at row {header_row_idx}")
        
        # Re-read with correct header
        df = pd.read_excel(excel_path, sheet_name=sheet_name, header=header_row_idx)
        
        # Remove completely empty rows
        df = df.dropna(how='all')
        
        print(f"📊 Original columns: {list(df.columns)}")
        
        # Normalize column names
        df.columns = [str(col).strip().lower().replace(" ", "_") for col in df.columns]
        
        print(f"📊 Normalized columns: {list(df.columns)}")
        print(f"📊 Total rows (after removing empty): {len(df)}")
        
        # Map possible column variations
        column_mapping = {
            'num': ['num', 'number', '#', 'no', 'no.'],
            'design_text': ['design_text', 'design', 'text', 'headline'],
            'copy': ['copy', 'caption', 'description'],
            'type_of_content': ['type_of_content', 'type', 'content_type', 'category'],
            'design_size': ['design_size', 'size', 'dimensions'],
            'inspiration': ['inspiration', 'reference', 'mood'],
            'product_name': ['product_name', 'product'],
            'product_link': ['product_link', 'link', 'url'],
            'designs_link': ['designs_link', 'design_link'],
            'hashtags': ['hashtags', 'tags', 'hash']
        }
        
        # Find actual column names
        actual_columns = {}
        for target, variations in column_mapping.items():
            for var in variations:
                if var in df.columns:
                    actual_columns[target] = var
                    print(f"   ✓ Mapped '{target}' -> '{var}'")
                    break
        
        if not actual_columns:
            print("❌ ERROR: No columns mapped! Check your Excel file structure.")
            print(f"   Available columns: {list(df.columns)}")
            return {
                "brand": "Kenan",
                "source": {"file": excel_path, "sheet": sheet_name},
                "designs": [],
                "error": "No recognized columns found"
            }
        
        # Extract designs
        designs = []
        for idx, row in df.iterrows():
            # Build design object
            design = {}
            has_any_data = False
            
            for field, col_name in actual_columns.items():
                val = row.get(col_name)
                if pd.notna(val) and str(val).strip() != '':
                    design[field] = str(val).strip()
                    has_any_data = True
                else:
                    design[field] = ""
            
            # Only add if row has some data
            if has_any_data:
                designs.append(design)
        
        print(f"✓ Extracted {len(designs)} designs")
        
        # Build final JSON
        result = {
            "brand": "Kenan",
            "source": {
                "file": excel_path,
                "sheet": sheet_name
            },
            "designs": designs
        }
        
        return result
        
    except Exception as e:
        print(f"❌ ERROR in extract_excel_to_json: {str(e)}")
        import traceback
        traceback.print_exc()
        raise


if __name__ == "__main__":
    import sys
    
    # Test file
    test_file = "content_plan.xlsx"
    
    if len(sys.argv) > 1:
        test_file = sys.argv[1]
    
    print("🔍 EXCEL DEBUG TOOL\n")
    
    # Run debug
    df = debug_excel_file(test_file)
    
    if df is not None:
        print("\n" + "=" * 70)
        print("TESTING FIXED EXTRACTION")
        print("=" * 70)
        
        result = extract_excel_to_json_fixed(test_file)
        
        print("\n📄 EXTRACTED JSON:")
        import json
        print(json.dumps(result, ensure_ascii=False, indent=2))