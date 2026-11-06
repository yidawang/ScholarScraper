"""Email the output of a failed run. Usage: notify_error.py <step> <output-file>"""
import smtplib
import sys
from datetime import datetime
from email.mime.text import MIMEText

from dotenv import load_dotenv
import os

MAX_CHARS = 8000


def main():
    load_dotenv()
    step, path = sys.argv[1], sys.argv[2]
    with open(path, errors='replace') as f:
        output = f.read()
    if len(output) > MAX_CHARS:
        output = "...(truncated)...\n" + output[-MAX_CHARS:]

    sender = os.getenv('GMAIL_SENDER')
    recipient = os.getenv('RECIPIENT_EMAIL')
    msg = MIMEText(f"Step failed: {step}\n\nOutput:\n\n{output}", 'plain')
    msg['From'] = sender
    msg['To'] = recipient
    msg['Subject'] = f"Google Scholar scraper FAILED - {step} - {datetime.now():%Y-%m-%d}"

    server = None
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(sender, os.getenv('GMAIL_APP_PASSWORD'))
        server.sendmail(sender, recipient, msg.as_string())
        print(f"Error email sent to {recipient}")
    except Exception as e:
        print(f"Could not send error email: {e}")
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()
