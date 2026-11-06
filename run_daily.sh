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

# Mail the output of a failed step (everything this run has logged so far).
notify_failure() {
    local out
    out="$(mktemp)"
    tail -c +"$((run_start + 1))" "$LOG_FILE" >"$out"
    "$PYTHON" notify_error.py "$1" "$out" || true
    rm -f "$out"
}

run_start=$(stat -c %s "$LOG_FILE" 2>/dev/null || echo 0)

{
    echo "=== Run started $(date -Is) ==="

    "$PYTHON" scholar-scraper.py
    scraper_status=$?
    echo "--- scholar-scraper.py exited with $scraper_status ---"

    if [ "$scraper_status" -eq 0 ]; then
        "$PYTHON" write-to-google-doc.py
        upload_status=$?
        echo "--- write-to-google-doc.py exited with $upload_status ---"
        [ "$upload_status" -ne 0 ] && failed_step="write-to-google-doc.py"
    else
        echo "Skipping upload because the scraper failed."
        failed_step="scholar-scraper.py"
    fi

    if [ -n "${failed_step:-}" ]; then
        notify_failure "$failed_step"
    fi

    echo "=== Run finished $(date -Is) ==="
    echo
} >>"$LOG_FILE" 2>&1

# Keep the last 30 daily logs.
ls -1t "$LOG_DIR"/run-*.log 2>/dev/null | tail -n +31 | xargs -r rm -f
