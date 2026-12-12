#!/usr/bin/env bash
# Gmail cleanup over IMAP using the settings and keys in .env
#
#   ./gmail_cleanup.sh                  preview: first 50 decisions, nothing is changed
#   ./gmail_cleanup.sh preview --preview-size 200
#   ./gmail_cleanup.sh run --limit 200  move DELETE messages to Trash, stop after 200
#   ./gmail_cleanup.sh run              go through everything (Ctrl+C to stop, run again to continue)
#   ./gmail_cleanup.sh reset            forget saved progress
set -euo pipefail
cd "$(dirname "$0")"

if [ ! -f .env ]; then
  echo "Missing .env - run: cp .env.example .env   and fill in your keys"; exit 1
fi
set -a; . ./.env; set +a

[ -n "${GMAIL_USER:-}" ] || { echo "Set GMAIL_USER in .env"; exit 1; }
[ -n "${GMAIL_APP_PASSWORD:-}" ] || { echo "Set GMAIL_APP_PASSWORD in .env"; exit 1; }
if [ "${AI_PROVIDER:-}" = "openai" ] && [ -z "${AI_API_KEY:-}" ]; then
  echo "Set AI_API_KEY in .env (or AI_PROVIDER=\"none\" for rules only)"; exit 1
fi
export GMAIL_APP_PASSWORD="${GMAIL_APP_PASSWORD// /}"

if [ ! -x .venv/bin/python ]; then
  echo "Installing Python packages into .venv ..."
  python3 -m venv .venv && .venv/bin/pip install -q -r requirements.txt
fi

[ $# -gt 0 ] || set -- preview
exec .venv/bin/python gmail_imap.py --user "$GMAIL_USER" --query "${GMAIL_QUERY:-is:unread}" "$@"
