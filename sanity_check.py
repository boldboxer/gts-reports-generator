"""
SANITY CHECK FOR LEARNER REPORT DATA (FIXED)
--------------------------------------------
Validates Google Sheets format and data structure before generating reports.
Checks for proper headers, data types, and required columns.
"""

import os
import re
import pandas as pd
import numpy as np

# Configuration - Same as main.py
import json

CURRENT_GRADE = "Grade 2"

with open("grade_links.json") as f:
    GRADE_LINKS = json.load(f)

if CURRENT_GRADE not in GRADE_LINKS:
    raise ValueError(f"Grade '{CURRENT_GRADE}' not found in grade_links.json")

LEARNING_AREA_LINKS = GRADE_LINKS[CURRENT_GRADE]["LEARNING_AREA_LINKS"]
TOTALS_SHEET_LINKS = GRADE_LINKS[CURRENT_GRADE]["TOTALS_SHEET_LINKS"]

def format_google_sheet_url(url: str) -> str:
    """Convert any Google Sheet link into a CSV export link."""
    match = re.search(r"/d/([a-zA-Z0-9-_]+)", url)
    gid_match = re.search(r"gid=(\d+)", url)
    if not match:
        raise ValueError("Invalid Google Sheets URL.")
    sheet_id = match.group(1)
    gid = gid_match.group(1) if gid_match else "0"
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

def load_sheet_with_validation(url: str, sheet_name: str, expected_headers=3):
    """Load a sheet and validate basic structure."""
    try:
        csv_link = format_google_sheet_url(url)
        print(f"🔗 Loading {sheet_name}...")
        
        # Try to load with multiple header rows
        df = pd.read_csv(csv_link, header=list(range(expected_headers)), engine="python", on_bad_lines="skip")
        
        print(f"   ✅ Successfully loaded")
        print(f"   📊 Shape: {df.shape[0]} rows × {df.shape[1]} columns")
        
        return df, None
        
    except Exception as e:
        return None, f"❌ Failed to load {sheet_name}: {e}"

def check_learning_area_structure(df, area_name):
    """Check if learning area sheet has correct structure."""
    print(f"\n📘 Checking {area_name} structure...")
    
    issues = []
    
    # Check header levels
    if df.columns.nlevels < 3:
        issues.append(f"❌ Expected 3 header rows, found {df.columns.nlevels}")
        return issues
    
    # Check for required metadata columns in row 3
    third_row_headers = [str(col[2]).lower().strip() for col in df.columns if len(col) > 2]
    
    required_meta = ["term", "year", "admission no", "name", "grade"]
    missing_meta = [field for field in required_meta if field not in third_row_headers]
    
    if missing_meta:
        issues.append(f"❌ Missing metadata columns: {missing_meta}")
    else:
        print(f"   ✅ All metadata columns present")
    
    # Check for strands and sub-strands
    strand_cols = [col for col in df.columns if len(col) > 1 and not pd.isna(col[0]) and str(col[0]).strip()]
    if not strand_cols:
        issues.append("❌ No strand columns found (empty first header row)")
    else:
        print(f"   ✅ Found {len(strand_cols)} strand columns")
    
    # Check for comment and total columns
    comment_cols = [col for col in df.columns if "comment" in " ".join(str(x) for x in col).lower()]
    total_cols = [col for col in df.columns if "total" in " ".join(str(x) for x in col).lower()]
    
    if not comment_cols:
        issues.append("⚠️ No comment column found")
    else:
        print(f"   ✅ Comment column found")
    
    if not total_cols:
        issues.append("⚠️ No total column found")
    else:
        print(f"   ✅ Total column found")
    
    # Check for actual learner data
    meta_mask = [any(field in str(col[2]).lower() for field in required_meta) for col in df.columns if len(col) > 2]
    if sum(meta_mask) >= 3:  # At least 3 meta columns found
        name_col_idx = [i for i, col in enumerate(df.columns) if len(col) > 2 and "name" in str(col[2]).lower()]
        if name_col_idx:
            name_col = df.columns[name_col_idx[0]]
            learner_names = df[name_col].dropna()
            # Convert to string for safe comparison
            valid_learners = learner_names[~learner_names.astype(str).str.lower().isin(["name", "names", ""])]
            
            if len(valid_learners) == 0:
                issues.append("❌ No learner names found in data")
            else:
                print(f"   ✅ Found {len(valid_learners)} learners: {list(valid_learners.head(3).astype(str))}{'...' if len(valid_learners) > 3 else ''}")
    
    return issues

def check_totals_sheet_structure(df, sheet_name):
    """Check if totals sheet has correct structure."""
    print(f"\n📊 Checking {sheet_name} structure...")
    
    issues = []

    # FIX: Convert admission numbers from floats to strings immediately
    adm_col = next((col for col in df.columns if "admission" in str(col).lower()), None)
    if adm_col:
        # Check for float values and convert them
        original_adm = df[adm_col].dropna()
        float_count = sum(isinstance(x, (float, np.floating)) for x in original_adm if pd.notna(x))
        
        if float_count > 0:
            # Convert floats to strings and remove .0
            df[adm_col] = df[adm_col].astype(str).str.replace(r'\.0$', '', regex=True)
            print(f"   🔧 Fixed {float_count} admission numbers from float to string")
    
    # Check for required columns
    all_columns = [str(col).lower() for col in df.columns]
    
    required_cols = ["admission", "name", "grade"]
    missing_cols = [col for col in required_cols if not any(col in col_name for col_name in all_columns)]
    
    if missing_cols:
        issues.append(f"❌ Missing required columns: {missing_cols}")
    else:
        print(f"   ✅ All required columns present")
    
    # Find admission column
    adm_col = next((col for col in df.columns if "admission" in str(col).lower()), None)
    if adm_col:
        # Convert admission numbers to string and clean them
        adm_data = df[adm_col].dropna().astype(str).str.strip()
        
        # Remove .0 from numeric strings and clean up
        adm_data = adm_data.str.replace(r'\.0$', '', regex=True)
        adm_data = adm_data.str.replace(r'\.0+$', '', regex=True)  # Handle multiple zeros
        
        unique_adm = adm_data.unique()
        print(f"   📋 Admission numbers: {len(unique_adm)} unique values")
        print(f"   📝 Sample (cleaned): {list(unique_adm[:5])}{'...' if len(unique_adm) > 5 else ''}")
        
        # Check for numeric values that got converted to floats (informational only)
        original_adm = df[adm_col].dropna()
        float_count = sum(isinstance(x, (float, np.floating)) for x in original_adm if pd.notna(x))
        if float_count > 0:
            print(f"   💡 Note: {float_count} admission numbers loaded as floats (will be handled automatically)")
    else:
        issues.append("❌ Cannot find admission column")
    
    # Check for learning areas and scores
    score_indicators = ["exam", "term", "average", "comment"]
    score_cols = [col for col in df.columns if any(indicator in str(col).lower() for indicator in score_indicators)]
    
    if not score_cols:
        issues.append("❌ No score/performance columns found")
    else:
        print(f"   ✅ Found {len(score_cols)} score/performance columns")
    
    # Check for actual data - FIXED: Handle mixed data types safely
    if adm_col:
        name_col = next((col for col in df.columns if "name" in str(col).lower()), None)
        if name_col:
            # Convert to string for safe filtering
            name_data = df[name_col].astype(str).str.strip().str.lower()
            valid_learners = df[~df[name_col].isna() & ~name_data.isin(["name", "names", "nan", ""])]
            
            if len(valid_learners) == 0:
                issues.append("❌ No learner data found")
            else:
                print(f"   ✅ Found {len(valid_learners)} learners with data")
                # Show sample names with proper formatting
                sample_names = valid_learners[name_col].head(3).astype(str).str.strip().tolist()
                print(f"   👥 Sample names: {sample_names}{'...' if len(valid_learners) > 3 else ''}")
    
    return issues

def check_data_consistency(learning_area_dfs, totals_dfs):
    """Check consistency between learning areas and totals data."""
    print(f"\n🔍 CHECKING DATA CONSISTENCY...")
    print("=" * 50)
    
    issues = []
    
    # Collect all admission numbers from learning areas
    all_learning_area_adm = set()
    for area_name, (df, _) in learning_area_dfs.items():
        if df is not None:
            # Find admission column in third header row
            adm_cols = [col for col in df.columns if len(col) > 2 and "admission" in str(col[2]).lower()]
            if adm_cols:
                adm_col = adm_cols[0]
                adm_numbers = df[adm_col].dropna().astype(str).str.strip()
                valid_adm = adm_numbers[~adm_numbers.str.lower().isin(["admission no", "admission", ""])]
                all_learning_area_adm.update(valid_adm.unique())
    
    # Collect admission numbers from totals - CLEANED VERSION
    all_totals_adm = set()
    for totals_name, (df, _) in totals_dfs.items():
        if df is not None:
            adm_col = next((col for col in df.columns if "admission" in str(col).lower()), None)
            if adm_col:
                # Clean admission numbers by removing .0 and converting to string
                adm_numbers = df[adm_col].dropna().astype(str).str.strip()
                adm_numbers = adm_numbers.str.replace(r'\.0$', '', regex=True)
                adm_numbers = adm_numbers.str.replace(r'\.0+$', '', regex=True)
                valid_adm = adm_numbers[~adm_numbers.str.lower().isin(["admission no", "admission", ""])]
                all_totals_adm.update(valid_adm.unique())
    
    print(f"   📚 Learning Areas: {len(all_learning_area_adm)} unique admission numbers")
    print(f"   📊 Totals Sheets: {len(all_totals_adm)} unique admission numbers")
    
    # Show actual values for debugging
    print(f"   📝 Learning Area Admission Nos: {sorted(list(all_learning_area_adm))[:5]}")
    print(f"   📝 Totals Admission Nos: {sorted(list(all_totals_adm))[:5]}")
    
    # Check for mismatches
    only_in_learning = all_learning_area_adm - all_totals_adm
    only_in_totals = all_totals_adm - all_learning_area_adm
    
    if only_in_learning:
        issues.append(f"⚠️ Admission numbers only in learning areas: {sorted(list(only_in_learning))[:3]}{'...' if len(only_in_learning) > 3 else ''}")
    
    if only_in_totals:
        issues.append(f"⚠️ Admission numbers only in totals: {sorted(list(only_in_totals))[:3]}{'...' if len(only_in_totals) > 3 else ''}")
    
    common_adm = all_learning_area_adm & all_totals_adm
    if common_adm:
        print(f"   ✅ {len(common_adm)} common admission numbers")
        print(f"   📝 Common samples: {sorted(list(common_adm))[:3]}{'...' if len(common_adm) > 3 else ''}")
    else:
        issues.append("❌ No common admission numbers found between learning areas and totals")
    
    return issues

def check_admission_number_format(learning_area_dfs, totals_dfs):
    """Check if admission numbers have consistent format."""
    print(f"\n🔢 CHECKING ADMISSION NUMBER FORMATS...")
    
    issues = []
    
    all_adm_numbers = []
    
    # Check learning areas
    for area_name, (df, _) in learning_area_dfs.items():
        if df is not None:
            adm_cols = [col for col in df.columns if len(col) > 2 and "admission" in str(col[2]).lower()]
            if adm_cols:
                adm_col = adm_cols[0]
                adm_numbers = df[adm_col].dropna().astype(str).str.strip()
                valid_adm = adm_numbers[~adm_numbers.str.lower().isin(["admission no", "admission", ""])]
                all_adm_numbers.extend(valid_adm.tolist())
    
    # Check totals - CLEANED VERSION
    for totals_name, (df, _) in totals_dfs.items():
        if df is not None:
            adm_col = next((col for col in df.columns if "admission" in str(col).lower()), None)
            if adm_col:
                # Clean admission numbers from totals
                adm_numbers = df[adm_col].dropna().astype(str).str.strip()
                adm_numbers = adm_numbers.str.replace(r'\.0$', '', regex=True)
                adm_numbers = adm_numbers.str.replace(r'\.0+$', '', regex=True)
                valid_adm = adm_numbers[~adm_numbers.str.lower().isin(["admission no", "admission", ""])]
                all_adm_numbers.extend(valid_adm.tolist())
    
    if all_adm_numbers:
        # Check for mixed data types
        numeric_count = sum(adm.isdigit() for adm in all_adm_numbers)
        string_count = len(all_adm_numbers) - numeric_count
        
        print(f"   📊 Total admission numbers: {len(all_adm_numbers)}")
        print(f"   🔢 Numeric format: {numeric_count}")
        print(f"   📝 String format: {string_count}")
        
        if numeric_count > 0 and string_count > 0:
            issues.append("⚠️ Mixed admission number formats (numbers and strings)")
        
        # Show samples of each format
        numeric_samples = [adm for adm in all_adm_numbers if adm.isdigit()][:3]
        string_samples = [adm for adm in all_adm_numbers if not adm.isdigit()][:3]
        
        if numeric_samples:
            print(f"   🔢 Numeric samples: {numeric_samples}")
        if string_samples:
            print(f"   📝 String samples: {string_samples}")
            
        # Check for .0 patterns specifically
        dot_zero_count = sum('.0' in adm for adm in all_adm_numbers)
        if dot_zero_count > 0:
            issues.append(f"⚠️ Found {dot_zero_count} admission numbers with '.0' suffix (float conversion issue)")
            dot_zero_samples = [adm for adm in all_adm_numbers if '.0' in adm][:3]
            print(f"   🔧 '.0' samples: {dot_zero_samples}")
    
    return issues

def generate_summary_report(learning_area_issues, totals_issues, consistency_issues, format_issues):
    """Generate a comprehensive summary report."""
    print(f"\n" + "="*60)
    print(f"📋 SANITY CHECK SUMMARY REPORT")
    print("="*60)
    
    total_issues = (sum(len(issues) for issues in learning_area_issues.values()) +
                   sum(len(issues) for issues in totals_issues.values()) +
                   len(consistency_issues) + len(format_issues))
    
    if total_issues == 0:
        print(f"🎉 ALL CHECKS PASSED! Your data is ready for report generation.")
        return True
    else:
        print(f"⚠️  Found {total_issues} issue(s) that need attention:")
        
        # Learning area issues
        for area_name, issues in learning_area_issues.items():
            if issues:
                print(f"\n📘 {area_name}:")
                for issue in issues:
                    print(f"   {issue}")
        
        # Totals issues
        for totals_name, issues in totals_issues.items():
            if issues:
                print(f"\n📊 {totals_name}:")
                for issue in issues:
                    print(f"   {issue}")
        
        # Consistency issues
        if consistency_issues:
            print(f"\n🔍 Data Consistency:")
            for issue in consistency_issues:
                print(f"   {issue}")
        
        # Format issues
        if format_issues:
            print(f"\n🔢 Data Format:")
            for issue in format_issues:
                print(f"   {issue}")
        
        print(f"\n💡 Recommendation: Fix the issues above before running main.py")
        return False

def main():
    """Run comprehensive sanity checks on all data sources."""
    print("🔍 LEARNER REPORT DATA SANITY CHECK")
    print("=" * 60)
    print("This script validates your Google Sheets data structure")
    print("before generating learner performance reports.")
    print("=" * 60)
    
    # Load all sheets
    learning_area_dfs = {}
    totals_dfs = {}
    
    print(f"\n📥 LOADING LEARNING AREA SHEETS...")
    for area_name, url in LEARNING_AREA_LINKS.items():
        df, error = load_sheet_with_validation(url, area_name, expected_headers=3)
        learning_area_dfs[area_name] = (df, error)
    
    print(f"\n📥 LOADING TOTALS SHEETS...")
    for totals_name, url in TOTALS_SHEET_LINKS.items():
        df, error = load_sheet_with_validation(url, totals_name, expected_headers=2)
        totals_dfs[totals_name] = (df, error)
    
    # Check learning area structures
    learning_area_issues = {}
    for area_name, (df, error) in learning_area_dfs.items():
        if error:
            learning_area_issues[area_name] = [error]
        else:
            issues = check_learning_area_structure(df, area_name)
            learning_area_issues[area_name] = issues
    
    # Check totals structures
    totals_issues = {}
    for totals_name, (df, error) in totals_dfs.items():
        if error:
            totals_issues[totals_name] = [error]
        else:
            issues = check_totals_sheet_structure(df, totals_name)
            totals_issues[totals_name] = issues
    
    # Check data consistency
    consistency_issues = check_data_consistency(learning_area_dfs, totals_dfs)
    
    # Check admission number formats
    format_issues = check_admission_number_format(learning_area_dfs, totals_dfs)
    
    # Generate final report
    all_good = generate_summary_report(learning_area_issues, totals_issues, consistency_issues, format_issues)
    
    if all_good:
        print(f"\n✅ You can now run: python main.py")
    else:
        print(f"\n❌ Please fix the issues above before running main.py")
    
    return all_good

if __name__ == "__main__":
    main()