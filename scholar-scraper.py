from scholarly import scholarly
import pandas as pd
import time
from datetime import datetime
import random
import re
import os
import glob
import shutil
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# Daily snapshots of the workbook, taken before it is rewritten.
BACKUP_DIR = 'backups'
BACKUP_RETENTION = 30

def get_env_var(var_name, default=None, required=True):
    """Get environment variable with optional default and validation"""
    value = os.getenv(var_name, default)
    if required and not value:
        raise ValueError(f"Required environment variable {var_name} is not set. Please check your .env file.")
    return value

def get_delay_settings():
    """Get delay settings from environment variables with defaults"""
    return {
        'base_min': float(get_env_var('DELAY_BASE_MIN', '5', required=False)),
        'base_max': float(get_env_var('DELAY_BASE_MAX', '10', required=False)),
        'break_min': float(get_env_var('DELAY_BREAK_MIN', '20', required=False)),
        'break_max': float(get_env_var('DELAY_BREAK_MAX', '40', required=False)),
        'session_papers_min': int(get_env_var('SESSION_PAPERS_MIN', '15', required=False)),
        'session_papers_max': int(get_env_var('SESSION_PAPERS_MAX', '25', required=False))
    }

def human_like_delay():
    """Add a more human-like delay between requests"""
    delay_settings = get_delay_settings()
    
    # More natural typing/reading pattern - sometimes quick, sometimes taking a break
    base_delay = random.uniform(delay_settings['base_min'], delay_settings['base_max'])
    
    # Occasionally add a longer "coffee break" delay
    if random.random() < 0.1:  # 10% chance of a longer delay
        base_delay += random.uniform(delay_settings['break_min'], delay_settings['break_max'])
        
    return base_delay

def calculate_metrics(citations_list):
    """
    Calculate h-index and i10-index from citation counts
    """
    if not citations_list:
        return 0, 0
    
    # Sort citations in descending order
    sorted_citations = sorted(citations_list, reverse=True)
    
    # Calculate h-index
    h_index = 0
    for i, citation_count in enumerate(sorted_citations, 1):
        if citation_count >= i:
            h_index = i
        else:
            break
    
    # Calculate i10-index
    i10_index = sum(1 for citation_count in sorted_citations if citation_count >= 10)
    
    return h_index, i10_index

def resolve_output_filename(author_name=None):
    """
    Single source of truth for the workbook path.

    EXCEL_FILENAME is authoritative so that this script and write-to-google-doc.py
    can never disagree about which file to use. Only when it is unset do we fall
    back to deriving the name from the author, which is fragile: if the display
    name on the Scholar profile ever changes, the derived name changes with it and
    the run silently starts a fresh history.
    """
    configured = get_env_var('EXCEL_FILENAME', required=False)
    if configured:
        return configured

    if author_name is None:
        return None

    safe_author_name = re.sub(r'[<>:"/\\|?* ]', '_', author_name)
    return f'scholar_citations_{safe_author_name}.xlsx'


def ensure_history_present(filename):
    """
    Abort if the workbook is missing even though earlier runs prove it should exist.

    Without this guard the scraper would silently restart from zero, and
    write-to-google-doc.py would then clear the accumulated history off Google
    Sheets, which is unrecoverable because nothing is ever read back from there.
    """
    if os.path.exists(filename):
        return

    prior = sorted(glob.glob(os.path.join(BACKUP_DIR, '*.xlsx')))
    if prior:
        raise SystemExit(
            f"ERROR: '{filename}' is missing, but {len(prior)} backup(s) exist in "
            f"'{BACKUP_DIR}/', so this is not a first run.\n"
            f"Refusing to start a fresh history, which would wipe the accumulated "
            f"citation data from Google Sheets.\n"
            f"Restore the newest snapshot and rerun:\n"
            f"    cp '{prior[-1]}' '{filename}'"
        )

    print(f"Notice: '{filename}' not found and no backups exist "
          f"— treating this as a genuine first run.")


def backup_workbook(filename):
    """
    Snapshot the workbook before it is rewritten, keeping the most recent copies.

    The Google Sheet is a write-only mirror, so this local snapshot is the only
    way back from a bad run.
    """
    if not os.path.exists(filename):
        return

    os.makedirs(BACKUP_DIR, exist_ok=True)
    stem = os.path.splitext(os.path.basename(filename))[0]
    dest = os.path.join(BACKUP_DIR, f"{stem}-{datetime.now().strftime('%Y-%m-%d')}.xlsx")
    shutil.copy2(filename, dest)
    print(f"Backed up workbook to {dest}")

    # Names sort chronologically because the stem is constant and the date is ISO.
    for old in sorted(glob.glob(os.path.join(BACKUP_DIR, '*.xlsx')))[:-BACKUP_RETENTION]:
        os.remove(old)
        print(f"Removed old backup {old}")


def load_existing_data(filename, year):
    """
    Load existing data from file if it exists
    Returns tuple of (papers_df, metrics_df) for specified year
    
    Parameters:
    filename (str): Path to the Excel file
    year (int): Year to load data for
    """
    citation_sheet = f'Citation Data {year}'
    metrics_sheet = f'Metrics History {year}'
    
    try:
        if os.path.exists(filename):
            # Try to read year-specific citation data
            try:
                papers_df = pd.read_excel(filename, sheet_name=citation_sheet)
                if papers_df.index.name != 'Title' and 'Title' in papers_df.columns:
                    papers_df.set_index('Title', inplace=True)
            except:
                # Sheet for this year doesn't exist yet
                papers_df = None
            
            # Try to read year-specific metrics history
            try:
                metrics_df = pd.read_excel(filename, sheet_name=metrics_sheet)
            except:
                metrics_df = None
                
            return papers_df, metrics_df
    except Exception as e:
        print(f"Error loading existing data: {str(e)}")
    return None, None

def scrape_scholar_profile(url):
    """
    Scrape publication data from a Google Scholar profile URL
    """
    try:
        user_match = re.search(r'user=([^&]+)', url)
        if not user_match:
            raise ValueError("Could not extract user ID from URL")
        
        user_id = user_match.group(1)
        print(f"Extracted user ID: {user_id}")
        
        print("Searching for author profile...")

        # Add some initial delay before starting
        time.sleep(human_like_delay())

        search_query = scholarly.search_author_id(user_id)

        # Add a delay after searching for the author
        time.sleep(human_like_delay())

        author = scholarly.fill(search_query)
        
        if not author:
            raise ValueError("Could not find author profile")
            
        author_name = author.get('name', 'unknown_author')
        print(f"Found author: {author_name}")
        
        # Dictionary to store paper data
        paper_dict = {}
        
        print("\nRetrieving publications...")

        # Limit papers per session to avoid detection
        delay_settings = get_delay_settings()
        max_papers_per_session = random.randint(delay_settings['session_papers_min'], delay_settings['session_papers_max'])
        papers_this_session = 0
        
        for idx, pub in enumerate(author['publications'], 1):
            try:
                # Check if we need to take a longer break
                if papers_this_session >= max_papers_per_session:
                    long_break = random.uniform(60, 120)  # 1-2 minute break
                    print(f"Taking a short break... resuming in about {int(long_break)} seconds")
                    time.sleep(long_break)
                    papers_this_session = 0
                
                # Human-like delay between papers
                delay = human_like_delay()
                time.sleep(delay)

                pub_filled = scholarly.fill(pub)
                citations = pub_filled.get('num_citations', 0)
                paper_name = pub_filled['bib'].get('title', '').strip()
                
                if paper_name:
                    paper_dict[paper_name] = citations
                    print(f"Processed paper {idx}: {paper_name[:50]}...")
                    papers_this_session += 1
                
            except Exception as e:
                print(f"Error processing publication: {str(e)}")
                # Add an extra delay if there's an error
                time.sleep(random.uniform(10, 20))
                continue
        
        return paper_dict, author_name
        
    except Exception as e:
        print(f"Error: {str(e)}")
        return None, None

def normalize_title(title):
    """
    Normalize paper title by removing extra whitespace and converting to lowercase
    """
    if pd.isna(title):
        return title
    return ' '.join(str(title).lower().split())

def merge_citation_data(existing_df, new_citations, current_date):
    """
    Merge existing citation data with new citations using case-insensitive title matching
    """
    citation_col = f'citations_{current_date}'
    
    if existing_df is None:
        # First run - create new DataFrame
        df = pd.DataFrame.from_dict(new_citations, orient='index', columns=[citation_col])
        df.index.name = 'Title'
        # Store original titles as a column
        df['Original_Title'] = df.index
        # Create normalized index
        df.index = df.index.map(normalize_title)
    else:
        # Add new column to existing data
        df = existing_df.copy()
        
        # If Original_Title column doesn't exist in existing data, create it
        if 'Original_Title' not in df.columns:
            df['Original_Title'] = df.index
            df.index = df.index.map(normalize_title)
        
        # Create new DataFrame with normalized titles as index
        new_df = pd.DataFrame.from_dict(new_citations, orient='index', columns=[citation_col])
        new_df.index.name = 'Title'
        # Store original titles temporarily with a different name
        new_df['New_Original_Title'] = new_df.index
        new_df.index = new_df.index.map(normalize_title)
        
        # Merge existing and new data
        # A rerun on the same date collides with the column written earlier, which
        # pandas rejects outright. Drop the stale one so the fresh figures win.
        if citation_col in df.columns:
            df = df.drop(columns=citation_col)

        df = df.join(new_df[[citation_col, 'New_Original_Title']], how='outer')
        
        # Update Original_Title for any new entries
        mask = df['Original_Title'].isna()
        df.loc[mask, 'Original_Title'] = df.loc[mask, 'New_Original_Title']
        
        # Drop the temporary column
        df = df.drop('New_Original_Title', axis=1)
    
    return df

def send_metrics_email(recipient_email, total_papers, total_citations, h_index, i10_index, author_name):
    """
    Send an email with the citation metrics summary
    
    Parameters:
    total_papers (int): Total number of papers
    total_citations (int): Total number of citations
    h_index (int): Current h-index
    i10_index (int): Current i10-index
    author_name (str): Name of the author
    """
    import smtplib
    from email.mime.text import MIMEText
    from email.mime.multipart import MIMEMultipart
    from datetime import datetime
    
    # Email settings from environment variables
    sender_email = get_env_var('GMAIL_SENDER')
    sender_password = get_env_var('GMAIL_APP_PASSWORD')
    
    # Create message
    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_email
    msg['Subject'] = f'Google Scholar Metrics Update - {author_name} - {datetime.now().strftime("%Y-%m-%d")}'
    
    # Create email body
    body = f"""
    Google Scholar Metrics Update for {author_name}
    Date: {datetime.now().strftime('%Y-%m-%d')}
    
    Summary:
    - Total Papers: {total_papers}
    - Total Citations: {total_citations}
    - h-index: {h_index}
    - i10-index: {i10_index}
    
    This is an automated message from your Google Scholar Citation Scraper.
    """
    
    msg.attach(MIMEText(body, 'plain'))
    
    server = None
    try:
        # Create SMTP session
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        
        # Login
        server.login(sender_email, sender_password)
        
        # Send email
        text = msg.as_string()
        server.sendmail(sender_email, recipient_email, text)
        print(f"\nMetrics summary email sent successfully to {recipient_email}")
        
    except Exception as e:
        print(f"\nError sending email: {str(e)}")
        
    finally:
        # The connection may already be gone; a failed quit must not abort the
        # run, or the Google Sheets upload is skipped.
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass

def main():
    print("Google Scholar Citation Scraper")
    print("------------------------------")
    
    # Load configuration from environment variables
    url = get_env_var('SCHOLAR_PROFILE_URL')

    # Check for a vanished history before the crawl, which takes many minutes,
    # rather than discovering it afterwards.
    configured_filename = resolve_output_filename()
    if configured_filename:
        ensure_history_present(configured_filename)

    print("\nStarting search...")
    print(f"Using URL: {url}")

    # Add initial randomized delay to simulate human starting the browser
    initial_delay = random.uniform(3, 8)
    print(f"Initializing session...")
    time.sleep(initial_delay)
    
    # Get new citation data
    paper_dict, author_name = scrape_scholar_profile(url)
    
    if paper_dict is not None and author_name is not None:
        current_date = datetime.now().strftime('%Y-%m-%d')
        current_year = datetime.now().year
        citation_col = f'citations_{current_date}'
        
        # Prepare filename
        output_filename = resolve_output_filename(author_name)
        if not configured_filename:
            ensure_history_present(output_filename)

        # Load existing data for current year
        existing_papers_df, existing_metrics_df = load_existing_data(output_filename, current_year)
        
        # Merge existing and new citation data
        papers_df = merge_citation_data(existing_papers_df, paper_dict, current_date)
        
        # Sort by latest citation count
        papers_df = papers_df.sort_values(citation_col, ascending=False)
        
        # Calculate metrics for current citations
        current_citations = papers_df[citation_col].fillna(0).astype(int)
        h_index, i10_index = calculate_metrics(current_citations.tolist())
        total_citations = current_citations.sum()
        
        # Create or update metrics history
        current_metrics = pd.DataFrame({
            'Date': [current_date],
            'Total Citations': [total_citations],
            'h-index': [h_index],
            'i10-index': [i10_index],
            'Total Papers': [len(papers_df)]
        })
        
        if existing_metrics_df is not None:
            # Drop any row already recorded for today so a rerun replaces it
            # rather than appending a second row with the same date.
            same_day = pd.to_datetime(existing_metrics_df['Date']).dt.strftime(
                '%Y-%m-%d') == current_date
            metrics_df = pd.concat(
                [existing_metrics_df[~same_day], current_metrics], ignore_index=True)
        else:
            metrics_df = current_metrics
            
        # Sort metrics by date
        metrics_df['Date'] = pd.to_datetime(metrics_df['Date'])
        metrics_df = metrics_df.sort_values('Date', ascending=True)
        metrics_df['Date'] = metrics_df['Date'].dt.strftime('%Y-%m-%d')
        
        # Sort papers columns chronologically
        papers_df = papers_df.reindex(sorted(papers_df.columns), axis=1)

        # Reset index to Original_Title before saving
        papers_df.index = papers_df['Original_Title']
        papers_df = papers_df.drop('Original_Title', axis=1)
        papers_df.index.name = 'Title'
        
        # Prepare year-based sheet names
        citation_sheet = f'Citation Data {current_year}'
        metrics_sheet = f'Metrics History {current_year}'
        
        # Snapshot the previous version before overwriting it
        backup_workbook(output_filename)

        # Save to Excel with year-based sheets
        if os.path.exists(output_filename):
            # Append to existing file
            with pd.ExcelWriter(output_filename, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                papers_df.to_excel(writer, sheet_name=citation_sheet)
                metrics_df.to_excel(writer, sheet_name=metrics_sheet, index=False)
        else:
            # Create new file
            with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
                papers_df.to_excel(writer, sheet_name=citation_sheet)
                metrics_df.to_excel(writer, sheet_name=metrics_sheet, index=False)
        
        # Print summary
        print(f"\nTotal papers: {len(papers_df)}")
        print("\nMetrics for current crawl:")
        print(f"Total Citations: {total_citations}")
        print(f"h-index: {h_index}")
        print(f"i10-index: {i10_index}")
        
        # Send email summary
        recipient_email = get_env_var('RECIPIENT_EMAIL')
        if recipient_email:
            send_metrics_email(
                recipient_email=recipient_email,
                total_papers=len(papers_df),
                total_citations=total_citations,
                h_index=h_index,
                i10_index=i10_index,
                author_name=author_name
            )
        else:
            print("\nNo recipient email address found in environment variables")
        print("----------------")

if __name__ == "__main__":
    main()
