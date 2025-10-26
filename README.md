# DOCX Comparator

A simple Python application that compares two DOCX files to check if everything in the first file is present in the second file. Now with HTML reporting!

## Features

- Compares text content between two DOCX files
- Identifies missing text elements
- Reports whether files are identical
- Handles paragraphs and tables
- Generates detailed HTML reports with visual formatting
- Provides clickable links to open reports directly

## Requirements

- Python 3.x
- python-docx library

## Installation

1. Clone or download this repository
2. Install the required dependencies:
   ```
   pip install -r requirements.txt
   ```

## Usage

Run the script from the command line:

```
python docx_comparator.py <file1.docx> <file2.docx>
```

Where:
- `file1.docx` is the source file (the one you're checking)
- `file2.docx` is the target file (the one you're comparing against)

## Example

```
python docx_comparator.py document1.docx document2.docx
```

The script will output:
- Whether the files are identical
- Number of elements in each file
- Any missing text elements
- Path to the generated HTML report
- Clickable link to open the report directly

## Test Files

This repository includes sample files to test the comparator:

- `sample1.docx` - Base document
- `sample2.docx` - Document with extra content (all of sample1 plus more)
- `sample3.docx` - Document with missing content (subset of sample1)

Try these comparisons:
```
python docx_comparator.py sample1.docx sample2.docx
python docx_comparator.py sample1.docx sample3.docx
```

## HTML Reports

After each comparison, the application generates a detailed HTML report with:
- File information
- Comparison metrics
- Visual indicators for identical/not identical status
- List of missing elements (if any)
- Professional styling for easy reading

The report will be saved in the same directory with a timestamped filename like `comparison_report_20231201_120000.html`.

## How It Works

The application:
1. Extracts all text elements from both DOCX files
2. Compares each text element from file1 with those in file2
3. Reports any text elements from file1 that are not found in file2
4. Generates an HTML report with detailed findings
5. Provides a clickable link to open the report directly

## Limitations

- Currently compares only text content (not images, headers, footers)
- Exact text matching (whitespace sensitive)
- Does not compare formatting/styles in detail

## License

MIT