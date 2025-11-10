"""
Calendar Link Generator
Generates Google Calendar and Outlook Calendar links from Excel event data.
Can be used as a standalone script or imported as a module.
"""

import pandas as pd
from datetime import datetime, timedelta
from urllib.parse import quote
import sys
import os


def parse_date_time(date_val, time_val):
    """
    Parse date and time values into datetime objects.
    
    Args:
        date_val: Date value (can be string like "1 Dec 2025" or datetime object)
        time_val: Time value (can be string like "19:00" or time object)
    
    Returns:
        tuple: (start_datetime, end_datetime) where end is 2 hours after start
    """
    # Handle date - could be string or datetime
    if isinstance(date_val, datetime):
        date_obj = date_val
    elif isinstance(date_val, pd.Timestamp):
        date_obj = date_val.to_pydatetime()
    else:
        # Try to parse as string
        date_str = str(date_val).strip()
        try:
            date_obj = datetime.strptime(date_str, "%d %b %Y")
        except ValueError:
            # Try other common formats
            try:
                date_obj = datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                date_obj = pd.to_datetime(date_str).to_pydatetime()
    
    # Handle time - could be string or time object
    if isinstance(time_val, datetime):
        hour = time_val.hour
        minute = time_val.minute
    elif isinstance(time_val, pd.Timestamp):
        hour = time_val.hour
        minute = time_val.minute
    else:
        # Parse time string (e.g., "19:00")
        time_str = str(time_val).strip()
        time_parts = time_str.split(":")
        hour = int(time_parts[0])
        minute = int(time_parts[1]) if len(time_parts) > 1 else 0
    
    # Combine date and time to create start datetime
    # Note: Only the start time is provided in the Excel sheet
    start_datetime = date_obj.replace(hour=hour, minute=minute, second=0, microsecond=0)
    
    # End datetime is always exactly 2 hours after start datetime
    # This is a fixed duration - end time is NOT provided in the Excel sheet
    end_datetime = start_datetime + timedelta(hours=2)
    
    return start_datetime, end_datetime


def format_datetime_for_google(dt):
    """Format datetime for Google Calendar URL (YYYYMMDDTHHMMSSZ)."""
    # Google Calendar expects UTC time in format YYYYMMDDTHHMMSSZ
    # For simplicity, we'll use local time (user should adjust timezone if needed)
    return dt.strftime("%Y%m%dT%H%M%S")


def format_datetime_for_outlook(dt):
    """Format datetime for Outlook Calendar URL (ISO 8601)."""
    # Outlook expects ISO 8601 format
    return dt.strftime("%Y-%m-%dT%H:%M:%S")


def get_column_value(row, possible_names):
    """Get value from row using one of the possible column names."""
    for name in possible_names:
        if name in row.index:
            val = row.get(name, '')
            if pd.notna(val):
                return str(val).strip()
    return ''


def generate_event_title(row):
    """
    Generate event title from row data.
    Format: "league game: [Event] - [Div] - [Sctn] - [League / Cup] - [Team No.] v [Team No.] - @[Venue / Hall] - Again [Opposition Club]"
    """
    event = get_column_value(row, ['Event'])
    div = get_column_value(row, ['Div'])
    sctn = get_column_value(row, ['Sctn'])
    league_cup = get_column_value(row, ['League / Cup'])
    
    # Handle duplicate "Team No." columns
    # The first "Team No." is for "Your Club", the second is for "Opposition Club"
    team_no_cols = [col for col in row.index if 'Team No' in str(col)]
    
    # Get Your Club team number (first Team No. column)
    team_no = ''
    if len(team_no_cols) >= 1:
        team_no = get_column_value(row, [team_no_cols[0]])
    
    # Get Opposition team number (second Team No. column)
    opp_team_no = ''
    if len(team_no_cols) >= 2:
        opp_team_no = get_column_value(row, [team_no_cols[1]])
    elif len(team_no_cols) == 1:
        # Only one Team No. column, use it for both
        opp_team_no = team_no
    
    venue = get_column_value(row, ['Venue / Hall'])
    opposition = get_column_value(row, ['Opposition Club'])
    
    # Build title as specified: "league game: [event] - [div] - [section] - [League/Cup] - [TeamNo.] v [TeamNo.] - @[Venue-Hall] - Again [OppositionClub]"
    title = f"Badminton Game: {event} - Div: {div} - Section: {sctn} - {league_cup} - {team_no} v {opp_team_no} - @{venue} - Against {opposition}"
    
    return title


def generate_google_calendar_link(row, start_dt, end_dt):
    """
    Generate Google Calendar link.
    Format: https://calendar.google.com/calendar/render?action=TEMPLATE&...
    """
    title = generate_event_title(row)
    location = get_column_value(row, ['Venue / Hall'])
    
    # Format dates for Google Calendar
    start_str = format_datetime_for_google(start_dt)
    end_str = format_datetime_for_google(end_dt)
    
    # Build description
    description_parts = []
    your_club = get_column_value(row, ['Your Club'])
    if your_club:
        description_parts.append(f"Your Club: {your_club}")
    home_away = get_column_value(row, ['Home / Away'])
    if home_away:
        description_parts.append(f"Home / Away: {home_away}")
    opposition = get_column_value(row, ['Opposition Club'])
    if opposition:
        description_parts.append(f"Opposition: {opposition}")
    
    description = " | ".join(description_parts)
    
    # Build URL
    params = {
        'action': 'TEMPLATE',
        'text': title,
        'dates': f"{start_str}/{end_str}",
        'details': description,
        'location': location
    }
    
    url = "https://calendar.google.com/calendar/render?" + "&".join(
        [f"{k}={quote(str(v))}" for k, v in params.items()]
    )
    
    return url


def generate_outlook_calendar_link(row, start_dt, end_dt):
    """
    Generate Outlook Calendar link.
    Format: https://outlook.live.com/calendar/0/deeplink/compose?...
    """
    title = generate_event_title(row)
    location = get_column_value(row, ['Venue / Hall'])
    
    # Format dates for Outlook
    start_str = format_datetime_for_outlook(start_dt)
    end_str = format_datetime_for_outlook(end_dt)
    
    # Build description
    description_parts = []
    your_club = get_column_value(row, ['Your Club'])
    if your_club:
        description_parts.append(f"Your Club: {your_club}")
    home_away = get_column_value(row, ['Home / Away'])
    if home_away:
        description_parts.append(f"Home / Away: {home_away}")
    opposition = get_column_value(row, ['Opposition Club'])
    if opposition:
        description_parts.append(f"Opposition: {opposition}")
    
    description = " | ".join(description_parts)
    
    # Build URL
    params = {
        'subject': title,
        'startdt': start_str,
        'enddt': end_str,
        'location': location,
        'body': description
    }
    
    url = "https://outlook.live.com/calendar/0/deeplink/compose?" + "&".join(
        [f"{k}={quote(str(v))}" for k, v in params.items()]
    )
    
    return url


def validate_sheet_columns(df):
    """
    Validate if a DataFrame has the required columns.
    
    Args:
        df: pandas DataFrame to validate
    
    Returns:
        tuple: (is_valid, missing_columns_list)
    """
    required_columns = ['Date', 'Time', 'Event', 'Div', 'Sctn', 'League / Cup', 
                       'Venue / Hall', 'Opposition Club']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    # Check for at least one "Team No." column
    team_no_cols = [col for col in df.columns if 'Team No' in str(col)]
    if not team_no_cols:
        missing_columns.append('Team No.')
    
    return len(missing_columns) == 0, missing_columns


def find_valid_sheet(excel_file, preferred_sheet_name=None):
    """
    Find a valid sheet in the Excel file.
    
    Args:
        excel_file: Path to Excel file
        preferred_sheet_name: Preferred sheet name to look for first
    
    Returns:
        tuple: (sheet_name, pandas.DataFrame)
    """
    # Get all sheet names
    try:
        excel_file_obj = pd.ExcelFile(excel_file)
        sheet_names = excel_file_obj.sheet_names
    except Exception as e:
        raise ValueError(f"Error reading Excel file: {str(e)}")
    
    # First, try the preferred sheet name if provided
    if preferred_sheet_name:
        if preferred_sheet_name in sheet_names:
            try:
                df = pd.read_excel(excel_file, sheet_name=preferred_sheet_name)
                is_valid, missing = validate_sheet_columns(df)
                if is_valid:
                    return preferred_sheet_name, df
            except Exception as e:
                print(f"Warning: Could not read sheet '{preferred_sheet_name}': {str(e)}")
    
    # Try to find 'PLEASE DO NOT TOUCH! Club Fixtu' or similar
    target_sheet_pattern = 'PLEASE DO NOT TOUCH! Club Fixtu'
    for sheet_name in sheet_names:
        if target_sheet_pattern in sheet_name:
            try:
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
                is_valid, missing = validate_sheet_columns(df)
                if is_valid:
                    return sheet_name, df
            except Exception as e:
                print(f"Warning: Could not read sheet '{sheet_name}': {str(e)}")
                continue
    
    # Scan all sheets for one that matches requirements
    for sheet_name in sheet_names:
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet_name)
            is_valid, missing = validate_sheet_columns(df)
            if is_valid:
                return sheet_name, df
        except Exception as e:
            print(f"Warning: Could not read sheet '{sheet_name}': {str(e)}")
            continue
    
    # No valid sheet found
    raise ValueError("No sheet found with the required columns. Required columns: Date, Time, Event, Div, Sctn, League / Cup, Team No., Venue / Hall, Opposition Club")


def process_excel_file(input_file, output_file=None, sheet_name=None):
    """
    Process Excel file and generate calendar links.
    
    Args:
        input_file: Path to input Excel file
        output_file: Path to output Excel file (default: input_file with '_output' suffix)
        sheet_name: Optional sheet name to target. If not provided, will search for 
                   'PLEASE DO NOT TOUCH! Club Fixtu' or scan all sheets for valid one.
    
    Returns:
        pandas.DataFrame: DataFrame with added calendar link columns
    """
    # Find and read the appropriate sheet
    found_sheet_name, df = find_valid_sheet(input_file, sheet_name)
    print(f"Using sheet: '{found_sheet_name}'")
    
    # Validate required columns (handle duplicate "Team No." columns)
    is_valid, missing_columns = validate_sheet_columns(df)
    if not is_valid:
        raise ValueError(f"Sheet '{found_sheet_name}' is missing required columns: {', '.join(missing_columns)}")
    
    # Initialize new columns
    df['Google Calendar Link'] = ''
    df['Outlook Calendar Link'] = ''
    
    # Process each row
    for idx, row in df.iterrows():
        try:
            # Skip if date or time is empty/NaN
            if pd.isna(row['Date']) or pd.isna(row['Time']):
                continue
            
            start_dt, end_dt = parse_date_time(row['Date'], row['Time'])
            
            # Generate calendar links
            google_link = generate_google_calendar_link(row, start_dt, end_dt)
            outlook_link = generate_outlook_calendar_link(row, start_dt, end_dt)
            
            # Add to dataframe
            df.at[idx, 'Google Calendar Link'] = google_link
            df.at[idx, 'Outlook Calendar Link'] = outlook_link
            
        except Exception as e:
            print(f"Warning: Error processing row {idx + 1}: {str(e)}")
            continue
    
    # Generate output filename if not provided
    if output_file is None:
        base_name = os.path.splitext(input_file)[0]
        output_file = f"{base_name}_output.xlsx"
    
    # Write to Excel
    try:
        df.to_excel(output_file, index=False)
        print(f"Output written to: {output_file}")
    except Exception as e:
        raise ValueError(f"Error writing Excel file: {str(e)}")
    
    return df


def main():
    """Main function for command-line usage."""
    if len(sys.argv) < 2:
        print("Usage: python calendar_link_generator.py <input_excel_file> [output_excel_file] [sheet_name]")
        print("\nExample:")
        print("  python calendar_link_generator.py events.xlsx events_with_links.xlsx")
        print("  python calendar_link_generator.py events.xlsx events_with_links.xlsx 'Sheet1'")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    sheet_name = sys.argv[3] if len(sys.argv) > 3 else None
    
    if not os.path.exists(input_file):
        print(f"Error: Input file '{input_file}' not found.")
        sys.exit(1)
    
    try:
        df = process_excel_file(input_file, output_file, sheet_name)
        print(f"Successfully processed {len(df)} rows.")
    except Exception as e:
        print(f"Error: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()

