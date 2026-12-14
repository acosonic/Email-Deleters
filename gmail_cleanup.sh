#!/usr/bin/env bash
# Gmail cleanup over IMAP - kept for old habits; same as ./imap_cleanup.sh with IMAP_HOST=imap.gmail.com
cd "$(dirname "$0")" && IMAP_HOST="${IMAP_HOST:-imap.gmail.com}" exec ./imap_cleanup.sh "$@"
