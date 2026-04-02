#!/usr/bin/env python3
"""
CSV Comparison Tool
Compare two large CSV files and report differences.
"""

import pandas as pd
import sys
from pathlib import Path
import argparse


def compare_csvs(file1_path, file2_path, key_columns=None, output_dir=None):
    """
    Compare two CSV files and report differences.
    
    Args:
        file1_path: Path to first CSV file
        file2_path: Path to second CSV file
        key_columns: List of column names to use as unique identifiers (optional)
        output_dir: Directory to save difference reports (optional)
    
    Returns:
        Dictionary with comparison results
    """
    print(f"Loading {file1_path}...")
    df1 = pd.read_csv(file1_path)
    print(f"  Loaded {len(df1)} rows, {len(df1.columns)} columns")
    
    print(f"Loading {file2_path}...")
    df2 = pd.read_csv(file2_path)
    print(f"  Loaded {len(df2)} rows, {len(df2.columns)} columns")
    
    results = {}
    
    # Check if columns match
    cols1 = set(df1.columns)
    cols2 = set(df2.columns)
    
    if cols1 != cols2:
        print("\n⚠️  COLUMN DIFFERENCES FOUND:")
        only_in_file1 = cols1 - cols2
        only_in_file2 = cols2 - cols1
        
        if only_in_file1:
            print(f"  Columns only in {Path(file1_path).name}:")
            for col in sorted(only_in_file1):
                print(f"    - {col}")
        
        if only_in_file2:
            print(f"  Columns only in {Path(file2_path).name}:")
            for col in sorted(only_in_file2):
                print(f"    - {col}")
        
        # Use only common columns for comparison
        common_cols = sorted(cols1 & cols2)
        print(f"\n  Using {len(common_cols)} common columns for comparison")
        df1 = df1[common_cols]
        df2 = df2[common_cols]
        
        results['column_diff'] = {
            'only_in_file1': list(only_in_file1),
            'only_in_file2': list(only_in_file2)
        }
    else:
        print(f"\n✓ Column names match ({len(df1.columns)} columns)")
    
    # If no key columns specified, use all columns as key
    if key_columns is None:
        print("\n⚠️  No key columns specified. Using full row comparison.")
        print("   (This may be slow for large files. Consider specifying key columns.)")
        
        # Convert to string for comparison to handle different data types
        df1_str = df1.astype(str).apply(lambda x: '|'.join(x), axis=1)
        df2_str = df2.astype(str).apply(lambda x: '|'.join(x), axis=1)
        
        # Find rows only in file1
        only_in_1_mask = ~df1_str.isin(df2_str)
        only_in_1 = df1[only_in_1_mask]
        
        # Find rows only in file2
        only_in_2_mask = ~df2_str.isin(df1_str)
        only_in_2 = df2[only_in_2_mask]
        
        print(f"\n📊 COMPARISON RESULTS:")
        print(f"  Rows only in {Path(file1_path).name}: {len(only_in_1)}")
        print(f"  Rows only in {Path(file2_path).name}: {len(only_in_2)}")
        print(f"  Common rows: {len(df1) - len(only_in_1)}")
        
        if len(only_in_1) == 0 and len(only_in_2) == 0:
            print("\n✅ FILES ARE IDENTICAL!")
            results['identical'] = True
        else:
            print("\n❌ FILES HAVE DIFFERENCES")
            results['identical'] = False
            
            # Save differences to files if output directory specified
            if output_dir:
                output_path = Path(output_dir)
                output_path.mkdir(parents=True, exist_ok=True)
                
                if len(only_in_1) > 0:
                    out_file = output_path / f"only_in_{Path(file1_path).stem}.csv"
                    only_in_1.to_csv(out_file, index=False)
                    print(f"\n  Saved rows only in file1 to: {out_file}")
                
                if len(only_in_2) > 0:
                    out_file = output_path / f"only_in_{Path(file2_path).stem}.csv"
                    only_in_2.to_csv(out_file, index=False)
                    print(f"  Saved rows only in file2 to: {out_file}")
        
        results['only_in_file1'] = only_in_1
        results['only_in_file2'] = only_in_2
        
    else:
        print(f"\n🔑 Using key columns: {key_columns}")
        
        # Validate key columns exist
        missing_cols = set(key_columns) - set(df1.columns)
        if missing_cols:
            raise ValueError(f"Key columns not found: {missing_cols}")
        
        # Set index to key columns
        df1_keyed = df1.set_index(key_columns)
        df2_keyed = df2.set_index(key_columns)
        
        # Find rows only in each file
        only_in_1_idx = df1_keyed.index.difference(df2_keyed.index)
        only_in_2_idx = df2_keyed.index.difference(df1_keyed.index)
        
        only_in_1 = df1_keyed.loc[only_in_1_idx].reset_index()
        only_in_2 = df2_keyed.loc[only_in_2_idx].reset_index()
        
        # Find common rows and check for value differences
        common_idx = df1_keyed.index.intersection(df2_keyed.index)
        
        if len(common_idx) > 0:
            df1_common = df1_keyed.loc[common_idx]
            df2_common = df2_keyed.loc[common_idx]
            
            # Compare values
            comparison = df1_common.compare(df2_common)
            
            if len(comparison) > 0:
                different_rows = comparison.index.unique()
                print(f"\n📊 COMPARISON RESULTS:")
                print(f"  Rows only in {Path(file1_path).name}: {len(only_in_1)}")
                print(f"  Rows only in {Path(file2_path).name}: {len(only_in_2)}")
                print(f"  Common rows: {len(common_idx)}")
                print(f"  Rows with different values: {len(different_rows)}")
                
                print("\n❌ FILES HAVE DIFFERENCES")
                results['identical'] = False
                results['value_differences'] = comparison.reset_index()
                
                # Save differences
                if output_dir:
                    output_path = Path(output_dir)
                    output_path.mkdir(parents=True, exist_ok=True)
                    
                    if len(only_in_1) > 0:
                        out_file = output_path / f"only_in_{Path(file1_path).stem}.csv"
                        only_in_1.to_csv(out_file, index=False)
                        print(f"\n  Saved rows only in file1 to: {out_file}")
                    
                    if len(only_in_2) > 0:
                        out_file = output_path / f"only_in_{Path(file2_path).stem}.csv"
                        only_in_2.to_csv(out_file, index=False)
                        print(f"  Saved rows only in file2 to: {out_file}")
                    
                    diff_file = output_path / "value_differences.csv"
                    comparison.to_csv(diff_file)
                    print(f"  Saved value differences to: {diff_file}")
                    
                    # Create detailed comparison report
                    detailed_diffs = []
                    for idx in different_rows:
                        row1 = df1_common.loc[idx]
                        row2 = df2_common.loc[idx]
                        
                        for col in df1_common.columns:
                            if pd.notna(row1[col]) or pd.notna(row2[col]):
                                if row1[col] != row2[col]:
                                    diff_row = {**dict(zip(key_columns, idx if isinstance(idx, tuple) else [idx]))}
                                    diff_row['column'] = col
                                    diff_row['value_file1'] = row1[col]
                                    diff_row['value_file2'] = row2[col]
                                    detailed_diffs.append(diff_row)
                    
                    if detailed_diffs:
                        detailed_df = pd.DataFrame(detailed_diffs)
                        detail_file = output_path / "detailed_differences.csv"
                        detailed_df.to_csv(detail_file, index=False)
                        print(f"  Saved detailed differences to: {detail_file}")
                        
            else:
                print(f"\n📊 COMPARISON RESULTS:")
                print(f"  Rows only in {Path(file1_path).name}: {len(only_in_1)}")
                print(f"  Rows only in {Path(file2_path).name}: {len(only_in_2)}")
                print(f"  Common rows: {len(common_idx)}")
                
                if len(only_in_1) == 0 and len(only_in_2) == 0:
                    print("\n✅ FILES ARE IDENTICAL!")
                    results['identical'] = True
                else:
                    print("\n⚠️  FILES HAVE DIFFERENT ROWS")
                    results['identical'] = False
        else:
            print(f"\n📊 COMPARISON RESULTS:")
            print(f"  Rows only in {Path(file1_path).name}: {len(only_in_1)}")
            print(f"  Rows only in {Path(file2_path).name}: {len(only_in_2)}")
            print(f"  Common rows: 0")
            print("\n❌ NO COMMON ROWS FOUND")
            results['identical'] = False
        
        results['only_in_file1'] = only_in_1
        results['only_in_file2'] = only_in_2
    
    return results


# ==================== CONFIGURATION ====================
# Set your file paths here if you don't want to use command-line arguments
FILE1_PATH = "src/data/2_enriched/your_file1.csv"  # Replace with your first file path
FILE2_PATH = "src/data/3_kpis/your_file2.csv"      # Replace with your second file path
KEY_COLUMNS = None  # Example: ["Position ID", "Date"] or None for full row comparison
OUTPUT_DIR = None   # Example: "./differences" or None to not save files
# ========================================================


def main():
    parser = argparse.ArgumentParser(
        description='Compare two CSV files and report differences.',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Basic comparison
  python csv_compare.py file1.csv file2.csv
  
  # Comparison with key columns
  python csv_compare.py file1.csv file2.csv --keys id date
  
  # Save differences to output directory
  python csv_compare.py file1.csv file2.csv --output ./differences
  
  # Combination
  python csv_compare.py file1.csv file2.csv --keys id --output ./diffs
  
  # Or just edit the paths at the top of the script and run it directly
        """
    )
    
    parser.add_argument('file1', nargs='?', default=FILE1_PATH, help='Path to first CSV file')
    parser.add_argument('file2', nargs='?', default=FILE2_PATH, help='Path to second CSV file')
    parser.add_argument(
        '--keys', '-k',
        nargs='+',
        default=KEY_COLUMNS,
        help='Column names to use as unique identifiers (e.g., --keys id date)'
    )
    parser.add_argument(
        '--output', '-o',
        default=OUTPUT_DIR,
        help='Directory to save difference reports'
    )
    
    args = parser.parse_args()
    
    # Validate files exist
    if not Path(args.file1).exists():
        print(f"Error: File not found: {args.file1}")
        sys.exit(1)
    
    if not Path(args.file2).exists():
        print(f"Error: File not found: {args.file2}")
        sys.exit(1)
    
    try:
        results = compare_csvs(
            args.file1,
            args.file2,
            key_columns=args.keys,
            output_dir=args.output
        )
        
        # Exit with appropriate code
        sys.exit(0 if results.get('identical', False) else 1)
        
    except Exception as e:
        print(f"\n❌ Error: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(2)


if __name__ == '__main__':
    main()
