"""
Data Validator for Employment Analysis
Checks if Excel files are present and properly formatted before running the main app
"""

import pandas as pd
import os
from pathlib import Path

def validate_data_files(data_folder="data"):
    """Validate that required Excel files exist and have proper structure"""
    
    data_path = Path(data_folder)
    
    print("🔍 Employment Data Validation")
    print("=" * 50)
    
    # Required files
    required_files = {
        "UM3.xlsx": "Primary unemployment data by age and duration",
    }
    
    # Optional files
    optional_files = {
        "6291001.xlsx": "Labour force status by age",
        "6291020a.xlsx": "Unemployed persons by age", 
        "6291023b.xlsx": "Underutilisation by age",
        "LM3a.xlsx": "Youth labour force status",
        "6291014d.xlsx": "Job search duration"
    }
    
    validation_results = {}
    
    # Check if data folder exists
    if not data_path.exists():
        print(f"❌ Data folder '{data_folder}' does not exist!")
        print(f"📁 Please create the folder and add your Excel files.")
        return False
    
    print(f"📁 Data folder: {data_path.absolute()}")
    print(f"📂 Contents: {list(data_path.glob('*'))}")
    print()
    
    # Validate required files
    print("🔍 Required Files:")
    for filename, description in required_files.items():
        file_path = data_path / filename
        if file_path.exists():
            try:
                # Try to read the file and check structure
                df = pd.read_excel(file_path, sheet_name=None)  # Read all sheets
                
                if "Data 1" in df:
                    data_sheet = pd.read_excel(file_path, sheet_name="Data 1", header=3)
                    rows, cols = data_sheet.shape
                    print(f"  ✅ {filename} - {description}")
                    print(f"     📊 Sheet 'Data 1': {rows} rows, {cols} columns")
                    validation_results[filename] = "valid"
                else:
                    print(f"  ⚠️  {filename} - Missing 'Data 1' sheet")
                    print(f"     📋 Available sheets: {list(df.keys())}")
                    validation_results[filename] = "missing_sheet"
                    
            except Exception as e:
                print(f"  ❌ {filename} - Error reading file: {str(e)}")
                validation_results[filename] = "error"
        else:
            print(f"  ❌ {filename} - File not found")
            validation_results[filename] = "missing"
    
    print()
    
    # Validate optional files
    print("🔍 Optional Files:")
    for filename, description in optional_files.items():
        file_path = data_path / filename
        if file_path.exists():
            try:
                df = pd.read_excel(file_path, sheet_name=None)
                sheets = list(df.keys())
                print(f"  ✅ {filename} - {description}")
                print(f"     📋 Sheets: {sheets}")
                validation_results[filename] = "valid"
            except Exception as e:
                print(f"  ⚠️  {filename} - Error reading: {str(e)}")
                validation_results[filename] = "error"
        else:
            print(f"  ➖ {filename} - Not found (optional)")
            validation_results[filename] = "missing_optional"
    
    print()
    
    # Check UM3.xlsx structure in detail (most important file)
    um3_path = data_path / "UM3.xlsx"
    if um3_path.exists() and validation_results.get("UM3.xlsx") == "valid":
        print("🔍 Detailed UM3.xlsx Structure Analysis:")
        try:
            # Read the data sheet
            um3_df = pd.read_excel(um3_path, sheet_name="Data 1", header=3)
            
            print(f"  📊 Data dimensions: {um3_df.shape[0]} rows × {um3_df.shape[1]} columns")
            print(f"  📋 Column names: {list(um3_df.columns)}")
            
            # Check for expected columns
            expected_cols = ['Month', 'Age', 'Duration', 'Unemployed total', 'Number of weeks', 'Unemployed looked']
            
            # Sample first few rows
            print(f"  📝 Sample data (first 3 rows):")
            for i in range(min(3, len(um3_df))):
                row_data = [str(x)[:20] + "..." if len(str(x)) > 20 else str(x) for x in um3_df.iloc[i].values[:6]]
                print(f"     Row {i}: {' | '.join(row_data)}")
            
            # Check unique age groups
            if len(um3_df.columns) > 1:
                unique_ages = um3_df.iloc[:, 1].dropna().unique()
                print(f"  👥 Age groups found: {list(unique_ages)[:10]}...")
                
            # Check for numeric data
            numeric_cols = []
            for col in um3_df.columns:
                if um3_df[col].dtype in ['int64', 'float64']:
                    numeric_cols.append(col)
            print(f"  🔢 Numeric columns: {numeric_cols}")
            
        except Exception as e:
            print(f"  ❌ Error analyzing UM3.xlsx structure: {str(e)}")
    
    print()
    
    # Overall validation result
    required_valid = all(validation_results.get(f) == "valid" for f in required_files.keys())
    
    if required_valid:
        print("✅ Validation Successful!")
        print("🚀 Ready to run the Streamlit app: streamlit run app.py")
        return True
    else:
        print("❌ Validation Failed!")
        print("🔧 Please fix the issues above before running the app.")
        
        # Provide specific guidance
        if validation_results.get("UM3.xlsx") == "missing":
            print("\n💡 Quick Fix:")
            print("1. Ensure UM3.xlsx is in the data folder")
            print("2. Check the file name matches exactly (case-sensitive)")
            print("3. Verify the file is not corrupted")
        
        return False

def check_sample_data(data_folder="data"):
    """Show sample data from UM3.xlsx for verification"""
    
    um3_path = Path(data_folder) / "UM3.xlsx"
    
    if not um3_path.exists():
        print("❌ UM3.xlsx not found for sample data check")
        return
    
    try:
        print("\n📋 Sample Data from UM3.xlsx:")
        print("=" * 50)
        
        # Read with different approaches to find the right structure
        df_raw = pd.read_excel(um3_path, sheet_name="Data 1", header=None)
        print("📄 Raw file structure (first 10 rows):")
        for i in range(min(10, len(df_raw))):
            row_data = [str(x)[:15] + "..." if len(str(x)) > 15 else str(x) for x in df_raw.iloc[i].values[:6]]
            print(f"  Row {i}: {' | '.join(row_data)}")
        
        print("\n📊 Processed data (header at row 3):")
        df_processed = pd.read_excel(um3_path, sheet_name="Data 1", header=3)
        print(f"Columns: {list(df_processed.columns)}")
        print(df_processed.head())
        
    except Exception as e:
        print(f"❌ Error reading sample data: {str(e)}")

if __name__ == "__main__":
    # Run validation
    success = validate_data_files()
    
    if success:
        print("\n" + "=" * 50)
        check_sample_data()
    
    print("\n" + "=" * 50)
    print("🎯 Next Steps:")
    if success:
        print("1. Run: streamlit run app.py")
        print("2. Open your browser to http://localhost:8501")
        print("3. Click 'Load & Analyze Data' in the sidebar")
    else:
        print("1. Fix the data file issues above")
        print("2. Re-run this validator: python data_validator.py")
        print("3. Once validation passes, run: streamlit run app.py")