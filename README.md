## Google Scholar Scraper

A Python toolkit to automatically scrape Google Scholar profile data and upload results to Google Sheets. Designed to run daily via a systemd timer for citation tracking over time.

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
fails) and logs to `logs/run-YYYY-MM-DD.log`. Schedule it with a **systemd user
timer**, not cron: Debian/Ubuntu's cron ignores `CRON_TZ` and runs every job in
the system timezone (see LIMITATIONS in `man 5 crontab`), so a local-time
schedule silently fires at the wrong hour.

`~/.config/systemd/user/scholar-scraper.service`:
```ini
[Unit]
Description=Google Scholar citation crawl and Google Sheets upload

[Service]
Type=oneshot
WorkingDirectory=/path/to/ScholarScraper
ExecStart=/path/to/ScholarScraper/run_daily.sh
TimeoutStartSec=4h
```

`~/.config/systemd/user/scholar-scraper.timer`:
```ini
[Unit]
Description=Daily Google Scholar crawl at 08:00 America/Los_Angeles

[Timer]
OnCalendar=*-*-* 08:00:00 America/Los_Angeles
Persistent=true

[Install]
WantedBy=timers.target
```

```bash
systemctl --user daemon-reload
systemctl --user enable --now scholar-scraper.timer
systemctl --user list-timers scholar-scraper.timer   # confirm the next elapse
loginctl enable-linger "$USER"                       # run while logged out
```

`OnCalendar` honours the inline timezone and follows DST automatically (15:00
UTC in summer, 16:00 UTC in winter, always 08:00 local). `Persistent=true` runs
a missed job on the next boot, which cron cannot do. systemd will not start a
second instance while one is still running, so no `flock` is needed.

### Google Sheets API Setup

To upload data to Google Sheets, you need to set up the Google Sheets API:

Authentication uses a **service account**, so it needs no browser and no cached
token — important because the interactive OAuth flow issues refresh tokens that
expire after 7 days while the consent screen is in "Testing" status, which would
silently break the daily scheduled run.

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

Running twice on the same date is safe: the day's citation column and its
metrics row are replaced rather than duplicated. (Previously the second run
died on `columns overlap but no suffix specified`.)

`EXCEL_FILENAME` is the single source of truth for the workbook path, shared by
both scripts. If it is unset, the scraper falls back to deriving the name from
the Scholar display name — fragile, because a change to that name silently
starts a new history while the uploader keeps reading the old file.
