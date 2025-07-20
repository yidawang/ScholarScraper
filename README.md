## Google Scholar Scraper

A Python toolkit to automatically scrape Google Scholar profile data and upload results to Google Sheets. Designed to run periodically via crontab for citation tracking over time.

### Scripts

- **`scholar-scraper.py`** - Scrapes Google Scholar profiles for citation data and metrics
- **`write-to-google-doc.py`** - Uploads Excel spreadsheets to Google Sheets

### Dependencies

Install required packages:
```bash
pip install scholarly pandas openpyxl google-auth-oauthlib google-auth-httplib2 google-api-python-client python-dotenv
```

### Configuration

This project uses environment variables for configuration loaded automatically from a `.env` file. No sensitive information is stored in the code.

#### 1. Create your environment file
Copy the example file and customize it:
```bash
cp env.example .env
```

The scripts will automatically load variables from the `.env` file using the `python-dotenv` library.

#### 2. Edit your .env file
Update the following required variables in your `.env` file:

```bash
# Google Scholar Configuration
SCHOLAR_PROFILE_URL=https://scholar.google.com/citations?user=YOUR_USER_ID_HERE

# Email Configuration (for sending metrics summaries)
GMAIL_SENDER=your-email@gmail.com
GMAIL_APP_PASSWORD=your-16-character-app-password
RECIPIENT_EMAIL=recipient@gmail.com

# Google Sheets Configuration
GOOGLE_SPREADSHEET_ID=your-google-spreadsheet-id-here
EXCEL_FILENAME=scholar_citations.xlsx
```

#### 3. How to get the required values:

**SCHOLAR_PROFILE_URL**: 
- Go to your Google Scholar profile
- Copy the full URL (should contain `user=` parameter)

**GMAIL_APP_PASSWORD**:
- Enable 2-factor authentication on your Gmail account
- Generate an app-specific password in Google Account settings
- Use this 16-character password with spaces, enclosed in quotes: `"abcd efgh ijkl mnop"`
- Do not use your regular Gmail password

**GOOGLE_SPREADSHEET_ID**:
- Create a new Google Spreadsheet
- Copy the ID from the URL (the long string between `/d/` and `/edit`)

#### 4. Optional: Customize delay settings
You can adjust scraping delays to avoid detection:
```bash
# Optional delay customization (in seconds)
DELAY_BASE_MIN=5
DELAY_BASE_MAX=10
DELAY_BREAK_MIN=20
DELAY_BREAK_MAX=40
SESSION_PAPERS_MIN=15
SESSION_PAPERS_MAX=25
```

### Usage

#### Run the scraper:
```bash
python scholar-scraper.py
```

#### Upload to Google Sheets:
```bash
python write-to-google-doc.py
```

#### Set up periodic execution:
Add to your crontab to run daily at 9 AM:
```bash
0 9 * * * cd /path/to/ScholarScraper && python scholar-scraper.py && python write-to-google-doc.py
```

### Google Sheets API Setup

To upload data to Google Sheets, you need to set up the Google Sheets API:

#### 1. Create Google Cloud Project
1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project or select existing one
3. Enable Google Sheets API
4. Configure OAuth consent screen (may need to refresh browser afterward)
5. Create credentials (OAuth 2.0 Client ID)
6. Download the credentials and save as `credentials.json` in the project directory

#### 2. First-time Authentication
- On first run, the script will open a browser for OAuth authentication
- This creates a `token.pickle` file for future use
- For headless servers: run locally first to generate `token.pickle`, then transfer it

### Features

- **Smart Citation Tracking**: Merges historical data using case-insensitive title matching
- **Human-like Behavior**: Random delays and breaks to avoid detection
- **Comprehensive Metrics**: Calculates h-index, i10-index, and citation trends
- **Email Notifications**: Sends summary emails after each run
- **Excel + Google Sheets**: Local storage with cloud backup
- **Configurable Delays**: Customizable timing to match your needs

### Output

The scraper generates:
- `scholar_citations_{author_name}.xlsx` with citation data and metrics history
- Email summary with key metrics
- Google Sheets upload (if configured)
