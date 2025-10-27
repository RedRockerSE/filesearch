#!/usr/bin/env python3
"""
Unit tests for filesearch.py module.
"""
import unittest
from unittest.mock import Mock, patch, MagicMock
import tempfile
import os
import pandas as pd
import zipfile
from datetime import datetime
import sys

# Add parent directory to path to import filesearch
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

import filesearch


class TestSearchInZip(unittest.TestCase):
    """Test cases for search_in_zip function."""

    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()
        self.zip_path = os.path.join(self.temp_dir, "test.zip")

        # Create a test ZIP file
        with zipfile.ZipFile(self.zip_path, 'w') as zf:
            zf.writestr("test_file.txt", "test content")
            zf.writestr("subfolder/another_file.txt", "more content")

    def tearDown(self):
        """Clean up test fixtures."""
        if os.path.exists(self.zip_path):
            os.remove(self.zip_path)
        os.rmdir(self.temp_dir)

    def test_search_finds_existing_file(self):
        """Test that search_in_zip finds existing files."""
        filenames = ["test_file.txt"]
        results = filesearch.search_in_zip(filenames, self.zip_path)

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]["searched_filename"], "test_file.txt")
        self.assertEqual(results[0]["found_path"], "test_file.txt")

    def test_search_finds_file_in_subfolder(self):
        """Test that search_in_zip finds files in subfolders."""
        filenames = ["another_file.txt"]
        results = filesearch.search_in_zip(filenames, self.zip_path)

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]["searched_filename"], "another_file.txt")
        self.assertEqual(results[0]["found_path"], "subfolder/another_file.txt")

    def test_search_returns_empty_for_nonexistent_file(self):
        """Test that search_in_zip returns empty list for non-existent files."""
        filenames = ["nonexistent.txt"]
        results = filesearch.search_in_zip(filenames, self.zip_path)

        self.assertEqual(len(results), 0)

    def test_search_is_case_insensitive(self):
        """Test that search_in_zip is case insensitive."""
        filenames = ["TEST_FILE.TXT"]
        results = filesearch.search_in_zip(filenames, self.zip_path)

        # Should find test_file.txt
        self.assertEqual(len(results), 1)


class TestSearchInDrive(unittest.TestCase):
    """Test cases for search_in_drive function."""

    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()
        self.test_file = os.path.join(self.temp_dir, "test_file.txt")
        with open(self.test_file, 'w') as f:
            f.write("test content")

    def tearDown(self):
        """Clean up test fixtures."""
        if os.path.exists(self.test_file):
            os.remove(self.test_file)
        os.rmdir(self.temp_dir)

    def test_search_finds_existing_file(self):
        """Test that search_in_drive finds existing files."""
        filenames = ["test_file.txt"]
        results = filesearch.search_in_drive(filenames, self.temp_dir)

        self.assertEqual(len(results), 1)
        self.assertEqual(results[0]["searched_filename"], "test_file.txt")
        self.assertIn("test_file.txt", results[0]["found_path"])

    def test_search_returns_empty_for_nonexistent_file(self):
        """Test that search_in_drive returns empty list for non-existent files."""
        filenames = ["nonexistent.txt"]
        results = filesearch.search_in_drive(filenames, self.temp_dir)

        self.assertEqual(len(results), 0)


class TestSearchFiles(unittest.TestCase):
    """Test cases for main search_files function."""

    def setUp(self):
        """Set up test fixtures."""
        self.temp_dir = tempfile.mkdtemp()
        self.excel_path = os.path.join(self.temp_dir, "test.xlsx")
        self.output_path = os.path.join(self.temp_dir, "output.xlsx")

        # Create test Excel file
        df = pd.DataFrame({"Filename": ["test1.txt", "test2.txt"]})
        df.to_excel(self.excel_path, index=False)

    def tearDown(self):
        """Clean up test fixtures."""
        for f in [self.excel_path, self.output_path]:
            if os.path.exists(f):
                os.remove(f)
        os.rmdir(self.temp_dir)

    def test_raises_error_for_invalid_column(self):
        """Test that search_files raises error for invalid column name."""
        with self.assertRaises(ValueError):
            filesearch.search_files(
                self.excel_path,
                "NonExistentColumn",
                self.output_path,
                zip_path="dummy.zip"
            )

    def test_raises_error_for_no_source(self):
        """Test that search_files raises error when no source is provided."""
        with self.assertRaises(ValueError):
            filesearch.search_files(
                self.excel_path,
                "Filename",
                self.output_path
            )


if __name__ == '__main__':
    unittest.main()
