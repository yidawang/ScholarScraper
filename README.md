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
`run_daily.sh` runs both scripts in order (skipping the upload if the scrape
fails) and logs to `logs/run-YYYY-MM-DD.log`. Add to your crontab:
```bash
CRON_TZ=America/Los_Angeles
0 8 * * * /usr/bin/flock -n /path/to/ScholarScraper/.cron.lock /path/to/ScholarScraper/run_daily.sh
```
`CRON_TZ` keeps it at 8 AM local across DST changes even when the system clock
is UTC; `flock` prevents overlap if a previous crawl is still running.

### Google Sheets API Setup

To upload data to Google Sheets, you need to set up the Google Sheets API:

Authentication uses a **service account**, so it needs no browser and no cached
token — important because the interactive OAuth flow issues refresh tokens that
expire after 7 days while the consent screen is in "Testing" status, which would
silently break a daily cron job.

#### 1. Create Google Cloud Project
1. Go to [Google Cloud Console](https://console.cloud.google.com/)
2. Create a new project or select an existing one
3. **APIs & Services → Library** → enable **Google Sheets API**

#### 2. Create the service account key
1. **APIs & Services → Credentials → Create Credentials → Service account**
2. Give it a name, then **Create and continue** (no roles needed — access is
   granted by sharing the spreadsheet, not by IAM)
3. Open the account → **Keys → Add key → Create new key → JSON** → download
4. Save it as `service-account.json` in the project directory (already
   gitignored). To use a different path, set `GOOGLE_SERVICE_ACCOUNT_FILE`.

#### 3. Share the spreadsheet with the service account
The service account has its own empty Drive and cannot see your files unless you
share them explicitly.

1. Open the JSON key and copy the `client_email` value
   (`...@<project>.iam.gserviceaccount.com`)
2. Open your Google Spreadsheet → **Share** → paste that address → give it
   **Editor** → Share

The key does not expire, so this is a one-time setup.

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
- `backups/` — a dated snapshot of the workbook taken before each rewrite

### Data safety

Data flows in one direction only: Scholar → local workbook → Google Sheets. The
upload **clears** each sheet before writing, and nothing is ever read back from
Google Sheets, so the local `.xlsx` is the single source of truth.

Two guards protect it:

- **`backups/`** holds a dated copy of the workbook taken immediately before it
  is overwritten, keeping the last 30. Since the Google Sheet is a write-only
  mirror, this is the only way back from a bad run. Restore with
  `cp backups/<newest>.xlsx <workbook>.xlsx`.
- **Missing-history check.** If the workbook is gone but `backups/` is not empty,
  the scraper aborts instead of silently starting a fresh history — which would
  otherwise propagate to Google Sheets and erase the accumulated data. The abort
  is non-zero, so `run_daily.sh` skips the upload. On a genuine first run (no
  workbook *and* no backups) it just prints a notice and continues.

`EXCEL_FILENAME` is the single source of truth for the workbook path, shared by
both scripts. If it is unset, the scraper falls back to deriving the name from
the Scholar display name — fragile, because a change to that name silently
starts a new history while the uploader keeps reading the old file.
