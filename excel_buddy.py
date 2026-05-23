#!/usr/bin/env python3
"""
Excel Automation Toolkit — Merge, Clean, Convert Excel files from CLI.

Usage:
  python3 excel_buddy.py --merge data/*.xlsx -o merged.xlsx
  python3 excel_buddy.py --clean dirty.xlsx -o clean.xlsx
  python3 excel_buddy.py --convert data.csv -o data.xlsx
"""
import argparse
import os
import sys
import glob


def merge_files(input_paths, output_path):
    """Merge multiple Excel files into one."""
    try:
        import pandas as pd
    except ImportError:
        sys.exit("❌ pandas not installed. Run: pip install pandas openpyxl")

    all_dfs = []
    for path in input_paths:
        for f in sorted(glob.glob(path)):
            if not os.path.exists(f):
                print(f"  ⚠️  Skipping {f}: not found")
                continue
            try:
                df = pd.read_excel(f)
                df['_source'] = os.path.basename(f)
                all_dfs.append(df)
                print(f"  ✓ {f}: {len(df)} rows")
            except Exception as e:
                print(f"  ✗ {f}: {e}")

    if not all_dfs:
        sys.exit("❌ No valid Excel files found to merge.")

    result = pd.concat(all_dfs, ignore_index=True)
    result.to_excel(output_path, index=False)
    print(f"\n✅ Merged {len(all_dfs)} files → {output_path} ({len(result)} rows total)")


def clean_file(input_path, output_path):
    """Clean Excel file: remove duplicates, handle nulls."""
    try:
        import pandas as pd
    except ImportError:
        sys.exit("❌ pandas not installed. Run: pip install pandas openpyxl")

    if not os.path.exists(input_path):
        sys.exit(f"❌ File not found: {input_path}")

    df = pd.read_excel(input_path)
    before = len(df)

    print(f"📊 Loaded: {input_path}")
    print(f"   Rows: {len(df)}, Columns: {list(df.columns)}")

    # Remove duplicate rows
    dups_before = len(df)
    df = df.drop_duplicates()
    dups_removed = dups_before - len(df)
    if dups_removed:
        print(f"   🗑️  Removed {dups_removed} duplicate rows")

    # Handle nulls
    nulls = df.isnull().sum()
    null_cols = nulls[nulls > 0]
    if not null_cols.empty:
        print(f"   ⚠️  Columns with null values:")
        for col, count in null_cols.items():
            print(f"       {col}: {count} nulls → filled with ''/0")
            if df[col].dtype in ('int64', 'float64'):
                df[col] = df[col].fillna(0)
            else:
                df[col] = df[col].fillna('')

    # Strip whitespace from string columns
    for col in df.select_dtypes(include='object').columns:
        df[col] = df[col].astype(str).str.strip()

    df.to_excel(output_path, index=False)
    after = len(df)
    print(f"\n✅ Cleaned: {before} → {after} rows → {output_path}")


def convert_file(input_path, output_path):
    """Convert between CSV and Excel."""
    try:
        import pandas as pd
    except ImportError:
        sys.exit("❌ pandas not installed. Run: pip install pandas openpyxl")

    if not os.path.exists(input_path):
        sys.exit(f"❌ File not found: {input_path}")

    ext_in = os.path.splitext(input_path)[1].lower()
    ext_out = os.path.splitext(output_path)[1].lower()

    # Read
    if ext_in in ('.xlsx', '.xls'):
        df = pd.read_excel(input_path)
        print(f"  ✓ Read Excel: {len(df)} rows")
    elif ext_in == '.csv':
        df = pd.read_csv(input_path)
        print(f"  ✓ Read CSV: {len(df)} rows")
    else:
        sys.exit(f"❌ Unsupported input format: {ext_in}")

    # Write
    if ext_out in ('.xlsx', '.xls'):
        df.to_excel(output_path, index=False)
    elif ext_out == '.csv':
        df.to_csv(output_path, index=False)
    else:
        sys.exit(f"❌ Unsupported output format: {ext_out}")

    print(f"✅ Converted → {output_path} ({len(df)} rows)")


def main():
    parser = argparse.ArgumentParser(
        description="Excel Automation Toolkit — merge, clean, convert",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --merge "data/*.xlsx" -o merged.xlsx
  %(prog)s --clean messy.xlsx -o clean.xlsx
  %(prog)s --convert data.csv -o data.xlsx
        """
    )
    parser.add_argument('--merge', nargs='+', metavar='GLOB',
                        help='Merge multiple Excel files (e.g., "data/*.xlsx")')
    parser.add_argument('--clean', metavar='FILE',
                        help='Clean an Excel file (dedup, fill nulls, trim)')
    parser.add_argument('--convert', nargs=2, metavar=('INPUT', 'OUTPUT'),
                        help='Convert between CSV and Excel')
    parser.add_argument('-o', '--output', default=None,
                        help='Output file path')

    args = parser.parse_args()

    if args.merge:
        if not args.output:
            sys.exit("❌ Please specify --output/-o for merged file")
        merge_files(args.merge, args.output)
    elif args.clean:
        out = args.output or args.clean.replace('.xlsx', '_clean.xlsx').replace('.xls', '_clean.xls').replace('.csv', '_clean.csv')
        if out == args.clean:
            out = 'cleaned_' + out
        clean_file(args.clean, out)
    elif args.convert:
        inp, out = args.convert
        convert_file(inp, out)
    else:
        parser.print_help()


if __name__ == '__main__':
    main()
