# Work Definition & Labour Hour Checker

A desktop automation tool that validates Work Definitions for part numbers and extracts labor hours from an active Excel workbook.

## Features

- Automated validation of Work Definitions for multiple part numbers
- Integration with active Microsoft Excel instances via win32com
- Real-time progress tracking and logging
- Structured error handling with user-friendly dialogs
- Automatic result export with timestamped filenames

## Prerequisites

- Windows operating system
- Microsoft Excel installed
- Python 3.8 or higher

## Installation

1. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. **Prepare the Input File**
   - Launch the application by running `python main_gui.py`
   - If `PartNumbers_Input.xlsx` doesn't exist, it will be automatically created
   - Open `PartNumbers_Input.xlsx` and paste your part numbers into Column A (starting from row 2)
   - Save the file

2. **Prepare Excel**
   - Open Microsoft Excel
   - Open the workbook named `Work Definitions.xlsx`
   - Navigate to the sheet named `Operation Resources`
   - Keep Excel open with this sheet active

3. **Run the Automation**
   - Launch the application: `python main_gui.py`
   - Click the "Execute Automation" button
   - Monitor the progress in the log widget
   - Results will be saved to `Work_Definition_Results.xlsx` (or with timestamp if file exists)

## How It Works

The automation performs the following steps for each part number:

1. Writes the part number to cell D8 in the active Excel sheet
2. Programmatically clicks the Search button under the "Manage Work Definitions" tab
3. Waits for the "Invoke Actions" popup modal to close
4. Reads the value from cell L7
5. Evaluates the result:
   - If L7 = 0: Status = "No WD", Labor Hours = 0
   - If L7 ≠ 0: Status = "Has WD", Labor Hours = value from L7

## Output

Results are saved to an Excel file with the following columns:
- Part Number
- Status (Has WD / No WD / Error)
- Labor Hours

## Error Handling

The application includes comprehensive error handling:
- Validates input file existence and format
- Verifies Excel is running with the correct workbook and sheet
- Handles COM object cleanup to prevent orphaned Excel processes
- Provides clear error messages via dialog boxes

## Troubleshooting

- **Excel not found**: Ensure Excel is open with "Work Definitions.xlsx" loaded
- **Wrong sheet**: Make sure the "Operation Resources" sheet is active before running
- **Search button not working**: The automation uses Excel's built-in Search command; ensure the ribbon interface is accessible
- **Timeout on "Invoke Actions"**: If the popup takes longer than 120 seconds to close, the automation will timeout

## Architecture

- `excel_automator.py`: Handles all win32com Excel automation logic
- `main_gui.py`: CustomTkinter GUI interface with progress tracking
- Modular design for easy maintenance and testing

## Version

Made by sankar | v1.0
