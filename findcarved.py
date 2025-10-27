#!/usr/bin/env python3
"""
Identify carved, deleted, or orphaned files from forensic Excel reports.

This script scans Excel files for entries indicating files found in special
forensic locations like $OrphanFiles, $RECYCLE.BIN, or Unallocated space.
"""
import os
import pandas as pd
import argparse
import sys


def find_carved_files(folder_path, output_file, file_name_col="File Name", file_path_col="File Path", keywords=None):
    """
    Find files from special forensic locations in Excel reports.

    Args:
        folder_path: Path to folder containing Excel files
        output_file: Path to output Excel file
        file_name_col: Name of the column containing file names
        file_path_col: Name of the column containing file paths
        keywords: List of keywords to search for in file paths

    Returns:
        Number of carved files found
    """
    if keywords is None:
        keywords = ["$OrphanedFiles", "$OrphanFiles", "$RECYCLE.BIN", "Unallocated Files"]

    all_matches = []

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
    print(f"[*] Searching for keywords: {', '.join(keywords)}")

    for file in excel_files:
        filepath = os.path.join(folder_path, file)
        try:
            df = pd.read_excel(filepath, usecols=[file_name_col, file_path_col])

            # Check for rows where File Path contains any of the keywords
            mask = df[file_path_col].astype(str).apply(
                lambda x: any(keyword in x for keyword in keywords)
            )
            matches = df[mask].copy()
            matches["SourceFile"] = file

            if not matches.empty:
                all_matches.append(matches)
                print(f"[+] Found {len(matches)} carved files in: {file}")
            else:
                print(f"[ ] No carved files in: {file}")

        except ValueError as e:
            print(f"[!] Skipping {file}: Required columns not found")
        except Exception as e:
            print(f"[!] Skipping {file}: {e}")

    # Combine and save to Excel
    if all_matches:
        result = pd.concat(all_matches, ignore_index=True)

        # Add a column to indicate which keyword matched
        def find_matching_keyword(path):
            path_str = str(path)
            for keyword in keywords:
                if keyword in path_str:
                    return keyword
            return "Unknown"

        result["MatchedKeyword"] = result[file_path_col].apply(find_matching_keyword)

        # Sort by source file and matched keyword
        result = result.sort_values(["SourceFile", "MatchedKeyword"])

        if output_file.endswith(".csv"):
            result.to_csv(output_file, index=False)
        else:
            result.to_excel(output_file, index=False)

        print(f"\n[+] Found {len(result)} total carved/deleted files")
        print(f"[+] Carved files report saved to {output_file}")

        # Print summary by keyword
        print("\n[*] Summary by type:")
        for keyword in keywords:
            count = len(result[result["MatchedKeyword"] == keyword])
            if count > 0:
                print(f"    - {keyword}: {count} files")

        return len(result)
    else:
        print("\n[-] No matching files found across all Excel files.")
        return 0


def main():
    parser = argparse.ArgumentParser(
        description="Identify carved, deleted, or orphaned files from forensic Excel reports",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --folder ./reports --output carved.xlsx
  %(prog)s -f ./evidence -o results.csv --file-name "File Name" --file-path "File Path"
  %(prog)s -f ./data -o carved.xlsx --keywords "$OrphanFiles" "$RECYCLE.BIN"
        """
    )

    parser.add_argument(
        "-f", "--folder",
        required=True,
        help="Path to folder containing Excel files"
    )

    parser.add_argument(
        "-o", "--output",
        required=True,
        help="Output file path (.xlsx or .csv)"
    )

    parser.add_argument(
        "--file-name",
        default="File Name",
        help="Name of the column containing file names (default: 'File Name')"
    )

    parser.add_argument(
        "--file-path",
        default="File Path",
        help="Name of the column containing file paths (default: 'File Path')"
    )

    parser.add_argument(
        "-k", "--keywords",
        nargs="+",
        help="Keywords to search for in file paths (default: $OrphanedFiles, $OrphanFiles, $RECYCLE.BIN, Unallocated Files)"
    )

    args = parser.parse_args()

    result = find_carved_files(
        args.folder,
        args.output,
        file_name_col=args.file_name,
        file_path_col=args.file_path,
        keywords=args.keywords
    )

    if result == -1:
        sys.exit(1)


if __name__ == "__main__":
    main()
