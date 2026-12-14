#!/usr/bin/env python3
"""Gmail shortcut for imap_cleanup.py: the same tool with --host imap.gmail.com.

  python gmail_imap.py --user you@gmail.com preview
  python gmail_imap.py --user you@gmail.com run

See imap_cleanup.py for all options.
"""

import imap_cleanup

if __name__ == "__main__":
    imap_cleanup.main(default_host="imap.gmail.com")
