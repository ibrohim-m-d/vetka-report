# Sync Groups to Google Sheets

A standalone Python application that fetches group names from the Call Center API and syncs them to a Google Sheet.

## Features

- ✅ Fetches all unique group names from the API
- ✅ Writes them to Google Sheets in batched requests (efficient)
- ✅ Automatically creates or updates the "Groups" worksheet
- ✅ Formats header row with bold white text on dark background
- ✅ Sorts groups alphabetically

## Installation

1. Install required dependencies:
```bash
pip install -r requirements_sheets.txt
```

Or manually:
```bash
pip install gspread google-auth-oauthlib google-auth
```

## Configuration

Make sure your `.env` file contains:

```
AUTO_SOV_API_URL=https://auto-sov.kontaktmarkazi.uz
TOKEN_AUTH=<your-token>
GOOGLE_SHEETS_KEY=<your-service-account-json>
GOOGLE_SHEETS_ID=<your-spreadsheet-id>
```

### Getting the Google Sheets ID

From your Google Sheet URL:
```
https://docs.google.com/spreadsheets/d/1EAgLGuwmsbks7pFZ_7rL70e1KDs2DcrbzrC33pLQxYo/edit?gid=0
                                        ^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^
                                        This is your GOOGLE_SHEETS_ID
```

## Usage

Run the script:
```bash
python sync_groups_to_sheets.py
```

Expected output:
```
Fetching groups from https://auto-sov.kontaktmarkazi.uz/reports/PeriodReportBy-groupHourly...
Status: 200
Found 119 unique groups
Successfully wrote 119 groups to Google Sheets
Spreadsheet: https://docs.google.com/spreadsheets/d/1EAgLGuwmsbks7pFZ_7rL70e1KDs2DcrbzrC33pLQxYo
```

## How It Works

1. **Fetch Groups**: Queries the Call Center API for the previous month's data
2. **Extract Unique Groups**: Collects all unique group names from the response
3. **Sort**: Alphabetically sorts the groups
4. **Batch Write**: Efficiently writes all groups to Google Sheets in one API call
5. **Format**: Applies header formatting (bold, centered, dark background)

## API Details

- **Endpoint**: `/reports/PeriodReportBy-groupHourly`
- **Date Range**: Previous month (1st to last day)
- **Response**: Contains `slujba_name` or `group_name` fields from which groups are extracted

## Troubleshooting

### "Quota exceeded" error
- Wait a few minutes and try again
- Google Sheets has rate limits per minute

### "APIError: 404"
- Check that `GOOGLE_SHEETS_ID` is correct
- Make sure the service account has access to the spreadsheet (share it with the service account email)

### "Authorization failed"
- Verify `GOOGLE_SHEETS_KEY` is properly formatted JSON in `.env`
- Check that `TOKEN_AUTH` token is valid

## Schedule It

To run this daily, create a Windows Task Scheduler task or add to cron:

**Windows (Command Prompt - Run as Administrator):**
```cmd
schtasks /create /tn "Sync Groups to Sheets" /tr "python C:\path\to\sync_groups_to_sheets.py" /sc daily /st 23:00
```

**Linux/Mac (crontab):**
```bash
0 23 * * * cd /path/to/project && python sync_groups_to_sheets.py
```

This will run every day at 11 PM.

## Notes

- Groups are fetched from the **previous month's data** (first day to last day)
- Groups are sorted **alphabetically**
- The script creates a new "Groups" worksheet if it doesn't exist
- All previous data in the "Groups" sheet is cleared and replaced
