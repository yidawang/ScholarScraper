import sys
from google.oauth2 import service_account
from googleapiclient.discovery import build
import pandas as pd
import os.path
import os
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

def get_env_var(var_name, default=None, required=True):
    """Get environment variable with optional default and validation"""
    value = os.getenv(var_name, default)
    if required and not value:
        raise ValueError(f"Required environment variable {var_name} is not set. Please check your .env file.")
    return value

# Scopes required for Google Sheets API
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

def get_google_auth():
    """
    Handle Google Sheets authentication using a service account key.

    Unlike the interactive OAuth flow, this needs no browser and no cached
    token, so it runs unattended from cron indefinitely.
    Returns credentials object
    """
    key_file = get_env_var('GOOGLE_SERVICE_ACCOUNT_FILE',
                           'service-account.json', required=False)

    if not os.path.exists(key_file):
        raise FileNotFoundError(
            f"Service account key '{key_file}' not found. Download the JSON key from "
            f"the Google Cloud Console, and share the spreadsheet with the key's "
            f"client_email address as an Editor."
        )

    return service_account.Credentials.from_service_account_file(
        key_file, scopes=SCOPES)

def get_excel_sheet_names(excel_file):
    """
    Get all sheet names from Excel file
    """
    try:
        xl = pd.ExcelFile(excel_file)
        return xl.sheet_names
    except Exception as e:
        print(f"Error reading Excel file: {str(e)}")
        return []

def create_or_update_sheets(service, spreadsheet_id, sheet_names):
    """
    Create or update sheets in Google Spreadsheet to match Excel structure
    """
    try:
        # Get existing sheets
        spreadsheet = service.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
        existing_sheets = {sheet['properties']['title'] for sheet in spreadsheet['sheets']}
        
        # Prepare batch update request
        batch_requests = []
        
        # Add new sheets if they don't exist
        for sheet_name in sheet_names:
            if sheet_name not in existing_sheets:
                batch_requests.append({
                    'addSheet': {
                        'properties': {
                            'title': sheet_name
                        }
                    }
                })
        
        # Execute batch update if needed
        if batch_requests:
            service.spreadsheets().batchUpdate(
                spreadsheetId=spreadsheet_id,
                body={'requests': batch_requests}
            ).execute()
            
    except Exception as e:
        print(f"Error updating sheet structure: {str(e)}")
        raise

def clean_data_for_sheets(df):
    """Clean DataFrame to ensure it's compatible with Google Sheets"""
    # First fill NaN values with empty strings
    df = df.fillna('')
    
    # Convert to list format
    data = [df.columns.values.tolist()] + df.values.tolist()
    
    # Additional cleaning to ensure all values are strings and handle any edge cases
    # A column with any blank is read back as float64, so 566 becomes 566.0;
    # turn whole-number floats back into ints before stringifying.
    def to_text(cell):
        if pd.isna(cell):
            return ''
        if isinstance(cell, float) and cell.is_integer():
            return str(int(cell))
        return str(cell)

    return [[to_text(cell) for cell in row] for row in data]


def update_google_sheet(spreadsheet_id, excel_file):
    """
    Update Google Spreadsheet with all sheets from Excel file
    """
    try:
        # Get authentication and build service
        creds = get_google_auth()
        service = build('sheets', 'v4', credentials=creds)
        
        # Get sheet names from Excel
        sheet_names = get_excel_sheet_names(excel_file)
        if not sheet_names:
            raise ValueError("No sheets found in Excel file")
        
        # Create or update sheets structure
        create_or_update_sheets(service, spreadsheet_id, sheet_names)
        
        # Clear and update each sheet
        for sheet_name in sheet_names:
            # Read data from Excel sheet
            df = pd.read_excel(excel_file, sheet_name=sheet_name)
            
            # Convert DataFrame to list for Google Sheets
            data = clean_data_for_sheets(df)
            
            # Clear existing data
            range_name = f"'{sheet_name}'!A1:ZZ"
            service.spreadsheets().values().clear(
                spreadsheetId=spreadsheet_id,
                range=range_name
            ).execute()
            
            # Update with new data
            service.spreadsheets().values().update(
                spreadsheetId=spreadsheet_id,
                range=f"'{sheet_name}'!A1",
                valueInputOption='RAW',
                body={'values': data}
            ).execute()
            
            print(f"Successfully updated sheet: {sheet_name}")
        
        print("All sheets updated successfully")
        
    except Exception as e:
        print(f"Error updating Google Spreadsheet: {str(e)}")
        raise

def main():
    """
    Main function to run the script
    """
    try:
        # Load configuration from environment variables
        excel_filename = get_env_var('EXCEL_FILENAME')
        spreadsheet_id = get_env_var('GOOGLE_SPREADSHEET_ID')
        
        # Update Google Spreadsheet
        update_google_sheet(spreadsheet_id, excel_filename)
        
    except Exception as e:
        print(f"Error in main execution: {str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    main()
    