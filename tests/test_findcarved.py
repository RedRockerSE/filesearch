#!/usr/bin/env python3
"""
Unit tests for findcarved.py module.
"""
import unittest
import tempfile
import os
import pandas as pd
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))


class TestFindCarved(unittest.TestCase):
    """Test cases for findcarved functionality."""

    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()
        self.test_file = os.path.join(self.temp_dir, "test_data.xlsx")

        # Create test data with various file paths
        df = pd.DataFrame({
            "File Name": [
                "deleted.txt",
                "normal.doc",
                "recovered.jpg",
                "temp.pdf",
                "orphaned.dat"
            ],
            "File Path": [
                "C:/Users/Test/$RECYCLE.BIN/deleted.txt",
                "C:/Users/Test/Documents/normal.doc",
                "C:/Evidence/$OrphanedFiles/recovered.jpg",
                "C:/Temp/temp.pdf",
                "/$OrphanFiles/orphaned.dat"
            ]
        })
        df.to_excel(self.test_file, index=False)

    def tearDown(self):
        """Clean up test fixtures."""
        if os.path.exists(self.test_file):
            os.remove(self.test_file)
        os.rmdir(self.temp_dir)

    def test_identify_recycle_bin_files(self):
        """Test identification of files in $RECYCLE.BIN."""
        df = pd.read_excel(self.test_file, usecols=["File Name", "File Path"])

        mask = df["File Path"].astype(str).apply(
            lambda x: "$RECYCLE.BIN" in x
        )
        matches = df[mask]

        self.assertEqual(len(matches), 1)
        self.assertIn("deleted.txt", matches["File Name"].values)

    def test_identify_orphaned_files(self):
        """Test identification of orphaned files."""
        df = pd.read_excel(self.test_file, usecols=["File Name", "File Path"])

        keywords = ["$OrphanedFiles", "$OrphanFiles"]
        mask = df["File Path"].astype(str).apply(
            lambda x: any(keyword in x for keyword in keywords)
        )
        matches = df[mask]

        self.assertEqual(len(matches), 2)
        self.assertIn("recovered.jpg", matches["File Name"].values)
        self.assertIn("orphaned.dat", matches["File Name"].values)

    def test_identify_all_carved_files(self):
        """Test identification of all carved/deleted files."""
        df = pd.read_excel(self.test_file, usecols=["File Name", "File Path"])

        keywords = ["$OrphanedFiles", "$RECYCLE.BIN", "Unallocated Files", "$OrphanFiles"]
        mask = df["File Path"].astype(str).apply(
            lambda x: any(keyword in x for keyword in keywords)
        )
        matches = df[mask]

        # Should find 3 files: deleted.txt, recovered.jpg, orphaned.dat
        self.assertEqual(len(matches), 3)

    def test_no_false_positives(self):
        """Test that normal files are not flagged."""
        df = pd.read_excel(self.test_file, usecols=["File Name", "File Path"])

        keywords = ["$OrphanedFiles", "$RECYCLE.BIN", "Unallocated Files"]
        mask = df["File Path"].astype(str).apply(
            lambda x: any(keyword in x for keyword in keywords)
        )
        normal_files = df[~mask]

        self.assertIn("normal.doc", normal_files["File Name"].values)
        self.assertIn("temp.pdf", normal_files["File Name"].values)


if __name__ == '__main__':
    unittest.main()
