#!/usr/bin/env bash
# Daily Google Scholar crawl + Google Sheets upload.
# Invoked by cron; safe to run by hand too.
set -uo pipefail

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PYTHON="$REPO_DIR/.venv/bin/python"
LOG_DIR="$REPO_DIR/logs"
LOG_FILE="$LOG_DIR/run-$(date +%Y-%m-%d).log"

mkdir -p "$LOG_DIR"
cd "$REPO_DIR" || exit 1

# Without this, stdout is block-buffered under cron and the log stays empty
# until the (multi-hour) crawl finishes.
export PYTHONUNBUFFERED=1

{
    echo "=== Run started $(date -Is) ==="

    "$PYTHON" scholar-scraper.py
    scraper_status=$?
    echo "--- scholar-scraper.py exited with $scraper_status ---"

    if [ "$scraper_status" -eq 0 ]; then
        "$PYTHON" write-to-google-doc.py
        echo "--- write-to-google-doc.py exited with $? ---"
    else
        echo "Skipping upload because the scraper failed."
    fi

    echo "=== Run finished $(date -Is) ==="
    echo
} >>"$LOG_FILE" 2>&1

# Keep the last 30 daily logs.
ls -1t "$LOG_DIR"/run-*.log 2>/dev/null | tail -n +31 | xargs -r rm -f
