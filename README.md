# Calendar Link Generator

A Python tool that generates Google Calendar and Outlook Calendar links from Excel event data. Designed to be reusable and portable for integration into other applications.

## Features

- Reads Excel files with event data
- Generates Google Calendar links
- Generates Outlook Calendar links
- Outputs Excel file with calendar links added
- Handles duplicate column names automatically
- Flexible date/time parsing

## Installation

1. Install Python 3.7 or higher
2. Install required dependencies:

```bash
pip install -r requirements.txt
```

## Usage

### As a Standalone Script

```bash
python calendar_link_generator.py <input_excel_file> [output_excel_file]
```

**Example:**
```bash
python calendar_link_generator.py events.xlsx events_with_links.xlsx
```

If no output file is specified, the output will be saved as `<input_file>_output.xlsx`.

### As a Python Module

```python
from calendar_link_generator import process_excel_file

# Process Excel file
df = process_excel_file('input.xlsx', 'output.xlsx')

# The returned DataFrame contains all original columns plus:
# - 'Google Calendar Link'
# - 'Outlook Calendar Link'
```

## Input Format

The Excel file must contain the following columns:

- **No**: Row number (optional)
- **Date**: Event date (e.g., "1 Dec 2025" or Excel date format)
- **Day**: Day of week (optional)
- **Time**: Event time (e.g., "19:00")
- **Event**: Event type (e.g., "Ladies")
- **Div**: Division
- **Sctn**: Section
- **League / Cup**: League or Cup name
- **Your Club**: Your club name
- **Team No.**: Your team number (first occurrence)
- **v**: Separator (optional)
- **Home / Away**: Home or Away indicator
- **Opposition Club**: Opposing club name
- **Team No.**: Opposition team number (second occurrence - may have same name)
- **Venue / Hall**: Venue location

## Output Format

The output Excel file contains all original columns plus two new columns:

- **Google Calendar Link**: Clickable link to add event to Google Calendar
- **Outlook Calendar Link**: Clickable link to add event to Outlook Calendar

## Event Details

- **Duration**: All events are 2 hours long
- **Title Format**: `league game: [Event] - [Div] - [Sctn] - [League / Cup] - [Team No.] v [Team No.] - @[Venue / Hall] - Again [Opposition Club]`

## Example

**Input row:**
```
No: 1
Date: 1 Dec 2025
Time: 19:00
Event: Ladies
Div: 1
Sctn: 1
League / Cup: League
Your Club: Mount Pleasant
Team No.: L1
Opposition Club: Ailesbury
Team No.: L1
Venue / Hall: Mount Pleasant
```

**Generated title:**
```
league game: Ladies - 1 - 1 - League - L1 v L1 - @Mount Pleasant - Again Ailesbury
```

## Integration

This module is designed to be easily integrated into other applications. Key functions:

- `process_excel_file(input_file, output_file)`: Main processing function
- `generate_google_calendar_link(row, start_dt, end_dt)`: Generate Google Calendar link
- `generate_outlook_calendar_link(row, start_dt, end_dt)`: Generate Outlook Calendar link
- `generate_event_title(row)`: Generate event title from row data

## Requirements

- Python 3.7+
- pandas >= 2.0.0
- openpyxl >= 3.1.0

## Notes

- Date formats are automatically detected (string format "1 Dec 2025" or Excel date objects)
- Time formats support "HH:MM" format
- Duplicate column names (like "Team No." appearing twice) are handled automatically
- Empty or invalid rows are skipped with a warning message

