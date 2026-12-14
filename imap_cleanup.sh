#!/usr/bin/env bash
# Mailbox cleanup over IMAP (any server, Gmail detected) using the settings and keys in .env
#
#   ./imap_cleanup.sh                  preview: first 50 decisions, nothing is changed
#   ./imap_cleanup.sh folders          list folders and the Trash folder that will be used
#   ./imap_cleanup.sh run --limit 200  move DELETE messages to Trash, stop after 200
#   ./imap_cleanup.sh run              go through everything (Ctrl+C to stop, run again to continue)
#   ./imap_cleanup.sh run --delete-rules-only
#   ./imap_cleanup.sh mark-read        mark everything matching the query as read
#   ./imap_cleanup.sh reset            forget saved progress
#
# More accounts: one env file each, e.g.  ENV_FILE=.env.work ./imap_cleanup.sh run
set -euo pipefail
cd "$(dirname "$0")"

ENV_FILE="${ENV_FILE:-.env}"
if [ ! -f "$ENV_FILE" ]; then
  echo "Missing $ENV_FILE - run: cp .env.example $ENV_FILE   and fill in your keys"; exit 1
fi
set -a; . "./$ENV_FILE"; set +a

# GMAIL_* names from older .env files still work
IMAP_HOST="${IMAP_HOST:-imap.gmail.com}"
IMAP_USER="${IMAP_USER:-${GMAIL_USER:-}}"
IMAP_PASSWORD="${IMAP_PASSWORD:-${GMAIL_APP_PASSWORD:-}}"
IMAP_QUERY="${IMAP_QUERY:-${GMAIL_QUERY:-}}"

[ -n "$IMAP_USER" ] || { echo "Set IMAP_USER in $ENV_FILE"; exit 1; }
[ -n "$IMAP_PASSWORD" ] || { echo "Set IMAP_PASSWORD in $ENV_FILE"; exit 1; }
if [ "${AI_PROVIDER:-}" = "openai" ] && [ -z "${AI_API_KEY:-}" ]; then
  echo "Set AI_API_KEY in $ENV_FILE (or AI_PROVIDER=\"none\" for rules only)"; exit 1
fi
# app passwords are shown with spaces (Gmail); IMAP wants them without
case "$IMAP_HOST" in *gmail.com|*googlemail.com) IMAP_PASSWORD="${IMAP_PASSWORD// /}";; esac
export IMAP_PASSWORD

if [ ! -x .venv/bin/python ]; then
  echo "Installing Python packages into .venv ..."
  python3 -m venv .venv && .venv/bin/pip install -q -r requirements.txt
fi

[ $# -gt 0 ] || set -- preview
opts=(--host "$IMAP_HOST" --user "$IMAP_USER")
[ -n "${IMAP_PORT:-}" ] && opts+=(--port "$IMAP_PORT")
[ -n "${IMAP_FOLDER:-}" ] && opts+=(--folder "$IMAP_FOLDER")
[ -n "${IMAP_TRASH:-}" ] && opts+=(--trash "$IMAP_TRASH")
[ -n "$IMAP_QUERY" ] && opts+=(--query "$IMAP_QUERY")
exec .venv/bin/python imap_cleanup.py "${opts[@]}" "$@"
