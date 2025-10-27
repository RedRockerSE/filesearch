# FileSearch Tests

This directory contains unit tests for the filesearch project.

## Running Tests

### Run all tests:
```bash
pytest
```

### Run with coverage:
```bash
pytest --cov=. --cov-report=html
```

### Run specific test file:
```bash
pytest tests/test_filesearch.py
```

### Run specific test class:
```bash
pytest tests/test_filesearch.py::TestSearchInZip
```

### Run specific test method:
```bash
pytest tests/test_filesearch.py::TestSearchInZip::test_search_finds_existing_file
```

## Test Structure

- `test_filesearch.py` - Tests for main filesearch.py functionality
  - TestSearchInZip - Tests for ZIP archive searching
  - TestSearchInDrive - Tests for live filesystem searching
  - TestSearchFiles - Tests for main search_files function

- `test_findduplicates.py` - Tests for duplicate file detection
  - TestFindDuplicates - Tests for finding duplicate filenames across Excel files

- `test_findcarved.py` - Tests for carved/deleted file identification
  - TestFindCarved - Tests for identifying files in special forensic locations

## Note on EWF Tests

Tests for EWF (E01) image handling are not included in the automated test suite as they require:
- Forensic library dependencies (pyewf, pytsk3)
- Sample EWF image files
- System-level permissions

For manual testing of EWF functionality, create sample E01 images and test against real forensic data.

## Adding New Tests

1. Create a new test file following the naming convention `test_*.py`
2. Import unittest and any required modules
3. Create test classes inheriting from `unittest.TestCase`
4. Add setUp/tearDown methods for test fixtures
5. Write test methods starting with `test_`
6. Run pytest to verify tests pass
