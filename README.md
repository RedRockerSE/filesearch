# FileSearch

A collection of forensic tools for searching and analyzing files across various sources including ZIP archives, live drives, and forensic disk images (EWF/E01 format).

## Features

- **filesearch.py**: Search for specific filenames from an Excel list across multiple sources:
  - ZIP archives
  - Live file systems
  - Forensic disk images (EWF/E01)
  - Supports deleted file recovery from forensic images

- **ewf.py**: Standalone EWF image file searcher with partition support

- **ewf2.py**: Enhanced EWF searcher with $OrphanFiles support for carved/orphaned files

- **findduplicates.py**: Find duplicate filenames across multiple Excel reports

- **findcarved.py**: Identify carved, deleted, or orphaned files from forensic reports

## Installation

### Prerequisites

This tool requires forensic libraries that are typically available on Kali Linux or other forensic distributions.

#### On Kali Linux / Debian-based systems:

```bash
sudo apt update
sudo apt install python3-libewf python3-pytsk3
```

#### Create Virtual Environment with System Packages

```bash
python3 -m venv --system-site-packages forensic-env
source forensic-env/bin/activate
```

#### Install Python Dependencies

```bash
pip install -r requirements.txt
```

#### Verify Installation

```bash
python -c "import pyewf, pytsk3; print('Forensic libs OK')"
```

## Usage

### filesearch.py - Main File Search Tool

Search for filenames from an Excel file across different sources.

**Search in ZIP archive:**
```bash
./filesearch.py --excel filenames.xlsx --column "Filename" --output results.xlsx --zip archive.zip
```

**Search in live file system:**
```bash
./filesearch.py --excel filenames.xlsx --column "Filename" --output results.csv --drive /media/evidence
```

**Search in EWF forensic image:**
```bash
./filesearch.py --excel filenames.xlsx --column "Filename" --output results.xlsx --ewf evidence.E01
```

**Arguments:**
- `--excel`: Path to Excel file containing filenames to search for
- `--column`: Name of the column containing filenames
- `--output`: Output file path (.csv or .xlsx)
- `--zip`: Path to ZIP archive (mutually exclusive with --drive and --ewf)
- `--drive`: Path to directory or mounted drive to search
- `--ewf`: Path to EWF/E01 forensic image file

**Output columns:**
- searched_filename: The filename you were looking for
- found_path: Full path where the file was found
- file_size: Size in bytes
- compress_size: Compressed size (ZIP only)
- date_time: Modification timestamp
- source: Source location (includes "(Deleted)" flag for recovered files)

### ewf.py - Standalone EWF File Search

Search for files within EWF forensic images with automatic partition detection.

```bash
./ewf.py evidence.E01 "document.pdf"
```

**Features:**
- Automatic partition detection (NTFS, FAT)
- Searches both allocated and deleted files
- Recursive directory traversal

### ewf2.py - EWF Search with Orphaned Files

Extended version of ewf.py that also searches $OrphanFiles (carved/orphaned files).

```bash
./ewf2.py evidence.E01 "photo.jpg"
```

**Features:**
- All features from ewf.py
- Searches $OrphanFiles directory for carved/deleted files
- Shows full path in results

### findduplicates.py - Find Duplicate Filenames

Analyze multiple Excel reports to find filenames that appear in multiple files.

**Current usage (edit config in script):**
```python
folder_path = "./excel_files"
filename_column = "Filename"
output_file = "duplicates_report.xlsx"
```

```bash
python findduplicates.py
```

**Output:**
- Filename: The duplicate filename
- SourceFile: Array of Excel files containing this filename
- FileCount: Number of files containing this filename

### findcarved.py - Identify Carved/Deleted Files

Extract entries from Excel reports that indicate carved, deleted, or orphaned files.

**Current usage (edit config in script):**
```python
folder_path = "./excel_files"
output_file = "carved_report.xlsx"
```

**Searches for files in:**
- $OrphanedFiles
- $RECYCLE.BIN
- Unallocated Files

```bash
python findcarved.py
```

## Output Formats

Both CSV and Excel output formats are supported for most tools. Specify the desired format using the file extension in the `--output` parameter.

## Use Cases

### Digital Forensics
- Search for specific files of interest across forensic images
- Identify deleted or carved files
- Cross-reference filenames across multiple evidence sources

### Incident Response
- Locate specific files across multiple systems
- Find duplicate files across different locations
- Identify files in recycle bins or deleted locations

### E-Discovery
- Search for documents by filename across archives
- Generate reports of file locations and metadata
- Track files across multiple data sources

## Requirements

See `requirements.txt` for Python package dependencies. System packages (libewf, pytsk3) must be installed separately via package manager.

## License

See LICENSE file for details.

## Contributing

Contributions are welcome! Please submit issues and pull requests on the project repository.

## Support

For issues or questions, please open an issue on the project repository.
