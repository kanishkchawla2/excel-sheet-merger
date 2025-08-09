# Excel Sheet Merger Tool

This Python tool helps you combine specific sheets from multiple Excel files into one master file. It's particularly useful for consolidating financial statements, reports, or any other Excel data that follows a similar structure across multiple files.

## Features

- Merge specific sheets from multiple Excel files
- Flexible sheet name matching with partial search
- Customizable output sheet naming
- Detailed processing summary with an index sheet
- Support for .xlsx files
- Error handling and validation
- User-friendly command-line interface

## Requirements

- Python 3.x
- pandas
- openpyxl

## Usage

1. Run the script: `python os.py`
2. Follow the interactive prompts to:
   - Specify the source folder containing Excel files
   - Define how many types of sheets to extract
   - Configure search terms for each sheet type
   - Set output file name

The tool will create a new Excel file with all matched sheets and an index for easy reference.
