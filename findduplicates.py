#!/usr/bin/env python3
"""
Find duplicate filenames across multiple Excel reports.

This script scans a folder of Excel files and identifies filenames that appear
in multiple reports, useful for cross-referencing forensic evidence.
"""
import os
import pandas as pd
import argparse
import sys


def find_duplicates(folder_path, filename_column, output_file, min_count=2):
    """
    Find duplicate filenames across multiple Excel files.

    Args:
        folder_path: Path to folder containing Excel files
        filename_column: Name of the column containing filenames
        output_file: Path to output Excel file
        min_count: Minimum number of files a filename must appear in to be considered a duplicate

    Returns:
        Number of duplicates found
    """
    all_data = []

    # Validate inputs
    if not os.path.exists(folder_path):
        print(f"[-] Error: Folder '{folder_path}' does not exist.")
        return -1

    if not os.path.isdir(folder_path):
        print(f"[-] Error: '{folder_path}' is not a directory.")
        return -1

    # Loop through all Excel files in the folder
    excel_files = [f for f in os.listdir(folder_path) if f.endswith((".xlsx", ".xls"))]

    if not excel_files:
        print(f"[-] No Excel files found in '{folder_path}'.")
        return 0

    print(f"[*] Found {len(excel_files)} Excel files to process...")

    for file in excel_files:
        filepath = os.path.join(folder_path, file)
        try:
            df = pd.read_excel(filepath, usecols=[filename_column])
            df["SourceFile"] = file  # Keep track of which Excel file this row came from
            all_data.append(df)
            print(f"[+] Processed: {file}")
        except ValueError as e:
            print(f"[!] Skipping {file}: Column '{filename_column}' not found")
        except Exception as e:
            print(f"[!] Skipping {file}: {e}")

    # Combine everything into one DataFrame
    if all_data:
        combined = pd.concat(all_data, ignore_index=True)

        # Group by filename and collect the unique files each appears in
        grouped = combined.groupby(filename_column)["SourceFile"].unique().reset_index()

        # Keep only filenames that appear in min_count or more different Excel files
        grouped["FileCount"] = grouped["SourceFile"].apply(len)
        duplicates = grouped[grouped["FileCount"] >= min_count]

        if not duplicates.empty:
            # Sort by file count (most duplicates first)
            duplicates = duplicates.sort_values("FileCount", ascending=False)

            if output_file.endswith(".csv"):
                duplicates.to_csv(output_file, index=False)
            else:
                duplicates.to_excel(output_file, index=False)

            print(f"\n[+] Found {len(duplicates)} duplicate filenames")
            print(f"[+] Duplicates report saved to {output_file}")
            return len(duplicates)
        else:
            print(f"\n[-] No filenames found appearing in {min_count}+ files.")
            return 0
    else:
        print("[-] No Excel files were successfully processed.")
        return 0


def main():
    parser = argparse.ArgumentParser(
        description="Find duplicate filenames across multiple Excel reports",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --folder ./reports --column Filename --output duplicates.xlsx
  %(prog)s -f ./evidence -c "File Name" -o results.csv --min-count 3
        """
    )

    parser.add_argument(
        "-f", "--folder",
        required=True,
        help="Path to folder containing Excel files"
    )

    parser.add_argument(
        "-c", "--column",
        required=True,
        help="Name of the column containing filenames"
    )

    parser.add_argument(
        "-o", "--output",
        required=True,
        help="Output file path (.xlsx or .csv)"
    )

    parser.add_argument(
        "-m", "--min-count",
        type=int,
        default=2,
        help="Minimum number of files a filename must appear in (default: 2)"
    )

    args = parser.parse_args()

    result = find_duplicates(args.folder, args.column, args.output, args.min_count)

    if result == -1:
        sys.exit(1)


if __name__ == "__main__":
    main()
