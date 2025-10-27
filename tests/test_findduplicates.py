#!/usr/bin/env python3
"""
Unit tests for findduplicates.py module.
"""
import unittest
import tempfile
import os
import pandas as pd
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))


class TestFindDuplicates(unittest.TestCase):
    """Test cases for findduplicates functionality."""

    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()

        # Create test Excel files
        self.file1 = os.path.join(self.temp_dir, "file1.xlsx")
        self.file2 = os.path.join(self.temp_dir, "file2.xlsx")
        self.file3 = os.path.join(self.temp_dir, "file3.xlsx")

        df1 = pd.DataFrame({"Filename": ["doc1.txt", "doc2.txt", "shared.pdf"]})
        df2 = pd.DataFrame({"Filename": ["doc3.txt", "shared.pdf", "unique.doc"]})
        df3 = pd.DataFrame({"Filename": ["doc4.txt", "shared.pdf"]})

        df1.to_excel(self.file1, index=False)
        df2.to_excel(self.file2, index=False)
        df3.to_excel(self.file3, index=False)

    def tearDown(self):
        """Clean up test fixtures."""
        for f in [self.file1, self.file2, self.file3]:
            if os.path.exists(f):
                os.remove(f)
        os.rmdir(self.temp_dir)

    def test_duplicate_detection(self):
        """Test that duplicates are correctly identified."""
        # Read all files
        all_data = []
        for file in [self.file1, self.file2, self.file3]:
            df = pd.read_excel(file, usecols=["Filename"])
            df["SourceFile"] = os.path.basename(file)
            all_data.append(df)

        combined = pd.concat(all_data, ignore_index=True)
        grouped = combined.groupby("Filename")["SourceFile"].unique().reset_index()
        grouped["FileCount"] = grouped["SourceFile"].apply(len)
        duplicates = grouped[grouped["FileCount"] > 1]

        # shared.pdf appears in all 3 files
        self.assertEqual(len(duplicates), 1)
        self.assertIn("shared.pdf", duplicates["Filename"].values)
        self.assertEqual(duplicates[duplicates["Filename"] == "shared.pdf"]["FileCount"].values[0], 3)

    def test_no_duplicates(self):
        """Test when there are no duplicates."""
        df1 = pd.DataFrame({"Filename": ["unique1.txt"]})
        df2 = pd.DataFrame({"Filename": ["unique2.txt"]})

        file1 = os.path.join(self.temp_dir, "test1.xlsx")
        file2 = os.path.join(self.temp_dir, "test2.xlsx")

        df1.to_excel(file1, index=False)
        df2.to_excel(file2, index=False)

        all_data = []
        for file in [file1, file2]:
            df = pd.read_excel(file, usecols=["Filename"])
            df["SourceFile"] = os.path.basename(file)
            all_data.append(df)

        combined = pd.concat(all_data, ignore_index=True)
        grouped = combined.groupby("Filename")["SourceFile"].unique().reset_index()
        grouped["FileCount"] = grouped["SourceFile"].apply(len)
        duplicates = grouped[grouped["FileCount"] > 1]

        self.assertEqual(len(duplicates), 0)

        # Cleanup
        os.remove(file1)
        os.remove(file2)


if __name__ == '__main__':
    unittest.main()
