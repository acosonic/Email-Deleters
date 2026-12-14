#!/usr/bin/env python3
"""Mailbox cleanup over IMAP, with protection rules and optional AI - runs on your own machine.

Works with any IMAP server (Dovecot / Virtualmin / cPanel, Yahoo, iCloud, GMX, Zoho, Fastmail, ...).
Gmail is detected automatically (X-GM-EXT-1): then it searches with Gmail syntax (is:unread,
older_than:1y), goes through All Mail and protects messages that carry your own labels.

Whatever it decides to delete is moved to the server's Trash folder - nothing is deleted
permanently. Messages stay unread (headers and text are read with BODY.PEEK).

  python imap_cleanup.py --host mail.example.com --user me@example.com preview
  python imap_cleanup.py --host mail.example.com --user me@example.com run --no-ai
  python imap_cleanup.py --host mail.example.com --user me@example.com --folder INBOX --query 'UNSEEN BEFORE 01-Jan-2026' run
  python imap_cleanup.py --host imap.gmail.com --user you@gmail.com --query "is:unread" run

Password: from IMAP_PASSWORD (or GMAIL_APP_PASSWORD) or typed at the prompt. Gmail, Yahoo and iCloud
need an app password. AI settings: see ai_classifier.py (AI_PROVIDER, AI_MODEL, ...).
Progress is saved to a state file after every batch; Ctrl+C and run again to continue.
"""

import argparse
import email
import email.header
import email.utils
import getpass
import html
import imaplib
import json
import os
import re
import sys
import time

import ai_classifier

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_STATE = os.path.join(HERE, "imap_cleanup_state.json")
# Trash folder names tried when the server doesn't flag one with \Trash (compared case-insensitively,
# last part of the folder path only)
TRASH_NAMES = ["trash", "deleted items", "deleted messages", "deleted", "bin", "papierkorb", "corbeille",
               "papelera", "cestino", "obrisano", "obrisane poruke", "otpad", "kanta"]


# ---------------------------------------------------------------- IMAP helpers

class Mailbox:
    """An IMAP connection plus what the server can do (Gmail extensions, MOVE, UIDPLUS)."""

    def __init__(self, args, password):
        self.host = args.host
        try:
            if args.starttls:
                self.imap = imaplib.IMAP4(args.host, args.port or 143)
                self.imap.starttls()
            else:
                self.imap = imaplib.IMAP4_SSL(args.host, args.port or 993)
        except (OSError, imaplib.IMAP4.error) as e:
            sys.exit(f"Could not connect to {args.host}: {e}")
        try:
            self.imap.login(args.user, password)
        except imaplib.IMAP4.error as e:
            hint = (" Gmail, Yahoo and iCloud need an app password; Outlook.com and Microsoft 365 don't allow "
                    "password login over IMAP at all (use exchange_online.py).")
            sys.exit(f"Login to {args.host} failed: {e}.{hint}")
        caps = {c.decode().upper() if isinstance(c, bytes) else str(c).upper() for c in self.imap.capabilities}
        typ, data = self.imap.capability()
        if typ == "OK" and data and data[0]:
            caps |= set(data[0].decode().upper().split())
        self.caps = caps
        self.gmail = "X-GM-EXT-1" in caps and not args.generic
        self.can_move = "MOVE" in caps
        self.uidplus = "UIDPLUS" in caps
        self.folders = self._list()

    def _list(self):
        """[(flags, name)] for every folder on the server."""
        typ, data = self.imap.list()
        out = []
        for line in data or []:
            if line is None:
                continue
            line = line.decode("utf-8", "replace") if isinstance(line, bytes) else str(line)
            m = re.match(r'\(([^)]*)\)\s+(?:"(?:[^"\\]|\\.)*"|NIL)\s+(.*)$', line)
            if not m:
                continue
            name = m.group(2).strip()
            if name.startswith('"') and name.endswith('"'):
                name = name[1:-1].replace('\\"', '"').replace("\\\\", "\\")
            out.append((m.group(1), name))
        return out

    def special(self, flag):
        for flags, name in self.folders:
            if flag.lower() in flags.lower().split():
                return name
        return None

    def find_trash(self, wanted=None):
        names = [n for _, n in self.folders]
        if wanted:
            for n in names:
                if n.lower() == wanted.lower():
                    return n
            sys.exit(f"No folder named '{wanted}' on {self.host}. Folders: {', '.join(names)}")
        found = self.special("\\Trash")
        if found:
            return found
        for candidate in TRASH_NAMES:
            for n in names:
                if re.split(r"[./]", n)[-1].lower() == candidate:
                    return n
        sys.exit(f"Could not find the Trash folder on {self.host}. Pass it with --trash NAME. "
                 f"Folders: {', '.join(names)}")

    def source_folder(self, wanted=None):
        if wanted:
            return wanted
        if self.gmail:
            return self.special("\\All") or sys.exit("Could not find Gmail's All Mail folder.")
        return "INBOX"

    def select(self, folder, readonly=False):
        typ, data = self.imap.select(quote(folder), readonly=readonly)
        if typ != "OK":
            names = ", ".join(n for _, n in self.folders)
            sys.exit(f"Could not open folder '{folder}': {data}. Folders: {names}")
        validity = self.imap.response("UIDVALIDITY")[1]
        return validity[0].decode() if validity and validity[0] else ""

    def search(self, query):
        """UIDs matching the query, newest first. Gmail: Gmail search syntax; elsewhere: IMAP SEARCH criteria."""
        if self.gmail:
            typ, data = self.imap.uid("SEARCH", "X-GM-RAW", quote(query))
        elif query.isascii():
            typ, data = self.imap.uid("SEARCH", query)
        else:
            sys.exit("IMAP search criteria must be plain ASCII here - leave out letters like č, ć, š, ž, đ "
                     "(the protection and delete rules still match them).")
        if typ != "OK":
            sys.exit(f"Search failed for '{query}': {data}")
        uids = [int(x) for x in (data[0] or b"").split()]
        return sorted(uids, reverse=True)

    def move(self, uids, target):
        """Move messages to another folder; COPY + \\Deleted + EXPUNGE on servers without MOVE."""
        if not uids:
            return
        uid_set = ",".join(str(u) for u in uids)
        if self.can_move:
            typ, data = self.imap.uid("MOVE", uid_set, quote(target))
            if typ != "OK":
                raise RuntimeError(f"MOVE to {target} failed: {data}")
            return
        typ, data = self.imap.uid("COPY", uid_set, quote(target))
        if typ != "OK":
            raise RuntimeError(f"COPY to {target} failed: {data}")
        typ, data = self.imap.uid("STORE", uid_set, "+FLAGS.SILENT", "(\\Deleted)")
        if typ != "OK":
            raise RuntimeError(f"Marking as deleted failed: {data}")
        if self.uidplus:
            self.imap.uid("EXPUNGE", uid_set)   # removes only these messages
        else:
            self.imap.expunge()                 # old servers: removes every \\Deleted message in the folder

    def logout(self):
        try:
            self.imap.logout()
        except Exception:
            pass


def quote(name):
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def decode_header(value):
    parts = []
    for text, charset in email.header.decode_header(value or ""):
        if isinstance(text, bytes):
            try:
                text = text.decode(charset or "utf-8", "replace")
            except LookupError:
                text = text.decode("utf-8", "replace")
        parts.append(text)
    return re.sub(r"\s+", " ", "".join(parts)).strip()


def text_preview(raw, limit=300):
    """Best-effort plain text from the start of a (possibly truncated) raw message."""
    try:
        msg = email.message_from_bytes(raw)
        html_text = ""
        for part in msg.walk():
            ctype = part.get_content_type()
            if ctype not in ("text/plain", "text/html"):
                continue
            try:
                payload = part.get_payload(decode=True) or b""
            except Exception:
                continue
            text = payload.decode(part.get_content_charset() or "utf-8", "replace")
            if ctype == "text/plain" and text.strip():
                return re.sub(r"\s+", " ", text).strip()[:limit]
            if not html_text:
                html_text = html.unescape(re.sub(r"<[^>]+>", " ", re.sub(r"(?is)<(style|script).*?</\1>", " ", text)))
        return re.sub(r"\s+", " ", html_text).strip()[:limit]
    except Exception:
        return ""


def parse_fetch(data):
    """imaplib FETCH response -> {uid: {"flags", "labels", "header", "body"}}."""
    out = {}
    current = None
    for item in data:
        if isinstance(item, tuple):
            meta = item[0].decode("utf-8", "replace")
            m = re.search(r"UID (\d+)", meta)
            if m:
                uid = int(m.group(1))
                current = out.setdefault(uid, {"flags": "", "labels": "", "header": b"", "body": b""})
                fm = re.search(r"FLAGS \(([^)]*)\)", meta)
                if fm:
                    current["flags"] = fm.group(1)
                lm = re.search(r"X-GM-LABELS \((.*?)\)(?: |$)", meta)
                if lm:
                    current["labels"] = lm.group(1)
            if current is None:
                continue
            if "HEADER.FIELDS" in meta:
                current["header"] = item[1]
            elif "BODY[]" in meta:
                current["body"] = item[1]
        elif isinstance(item, bytes) and current is not None:
            # trailing ")" or further attributes after a literal
            text = item.decode("utf-8", "replace")
            fm = re.search(r"FLAGS \(([^)]*)\)", text)
            if fm:
                current["flags"] = fm.group(1)
            lm = re.search(r"X-GM-LABELS \((.*?)\)(?: |\)|$)", text)
            if lm:
                current["labels"] = lm.group(1)
    return out


def own_labels(labels):
    """Your own Gmail labels from X-GM-LABELS (system labels start with a backslash)."""
    names = re.findall(r'"((?:[^"\\]|\\.)*)"|(\S+)', labels or "")
    result = []
    for quoted, bare in names:
        name = quoted or bare
        # system labels start with a backslash; cleanup-keep / cleanup-delete come from smart_deleter.gs
        if name and not name.startswith("\\") and name.lower() not in ("cleanup-keep", "cleanup-delete"):
            result.append(name)
    return result


def fetch_batch(box, uids, read_body=True):
    parts = "UID FLAGS " + ("X-GM-LABELS " if box.gmail else "") + "BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)]"
    if read_body:
        parts += " BODY.PEEK[]<0.8000>"
    typ, data = box.imap.uid("FETCH", ",".join(str(u) for u in uids), f"({parts})")
    if typ != "OK":
        raise RuntimeError(f"FETCH failed: {data}")
    emails = []
    for uid, d in parse_fetch(data).items():
        hdr = email.message_from_bytes(d["header"] or b"")
        try:
            received = email.utils.parsedate_to_datetime(hdr.get("Date")).date().isoformat()
        except Exception:
            received = ""
        emails.append({
            "id": str(uid),
            "sender": decode_header(hdr.get("From")),
            "subject": decode_header(hdr.get("Subject")),
            "received": received,
            "has_attachments": False,
            "preview": text_preview(d["body"]) if read_body else "",
            "starred": "\\Flagged" in d["flags"],
            "own_labels": own_labels(d["labels"]),
        })
    order = {str(u): i for i, u in enumerate(uids)}
    return sorted(emails, key=lambda e: order.get(e["id"], 0))


# ---------------------------------------------------------------- state (checkpoints)

def state_key(args, folder):
    return f"{args.user}@{args.host} {folder} {args.query}"


def load_state(path, key, uidvalidity=None):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            all_state = json.load(f)
    else:
        all_state = {}
    st = all_state.get(key) or {"done": [], "kept": 0, "trashed": 0}
    if uidvalidity and st.get("uidvalidity") not in (None, uidvalidity):
        print("The server renumbered this folder (UIDVALIDITY changed) - starting over.")
        st = {"done": [], "kept": 0, "trashed": 0}
    if uidvalidity:
        st["uidvalidity"] = uidvalidity
    return all_state, st


def save_state(path, all_state, query, st):
    all_state[query] = st
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(all_state, f)
    os.replace(tmp, path)


# ---------------------------------------------------------------- main work

def decide(classifier, emails, protect_labels=True, delete_rules_only=False):
    """Starred / labeled -> KEEP, then rules and AI via the shared classifier.
    delete_rules_only: only the always-delete lists decide; everything else is KEEP and no AI is asked."""
    verdicts = {}
    rest = []
    for e in emails:
        if e["starred"]:
            verdicts[e["id"]] = {"verdict": "KEEP", "category": "protected", "reason": "starred", "source": "rule"}
        elif protect_labels and e["own_labels"]:
            verdicts[e["id"]] = {"verdict": "KEEP", "category": "protected",
                                 "reason": f"has your label {e['own_labels'][0]}", "source": "rule"}
        else:
            rest.append(e)
    if delete_rules_only:
        for e in rest:
            protected = ai_classifier.match_rules(classifier.rules, e)
            reason = None if protected else ai_classifier.match_delete_rules(classifier.rules, e)
            verdicts[e["id"]] = ({"verdict": "DELETE", "category": "always delete", "reason": reason, "source": "rule"}
                                 if reason else
                                 {"verdict": "KEEP", "category": "unchanged", "reason": protected or "no delete rule",
                                  "source": "rule"})
        return verdicts
    verdicts.update(classifier.classify(rest, progress=False))
    return verdicts


def password_for(args):
    return (os.getenv("IMAP_PASSWORD") or os.getenv("GMAIL_APP_PASSWORD")
            or getpass.getpass(f"Password for {args.user} on {args.host}: "))


def open_mailbox(args):
    box = Mailbox(args, password_for(args))
    if args.query is None:
        args.query = "is:unread" if box.gmail else "UNSEEN"
    folder = box.source_folder(args.folder)
    return box, folder


def run(args, preview=False):
    classifier = ai_classifier.Classifier.from_args(args)
    box, folder = open_mailbox(args)
    trash = box.find_trash(args.trash)
    if trash == folder:
        sys.exit("The folder to clean up is the Trash folder itself - pick another --folder.")
    validity = box.select(folder)

    print(f"Server: {args.host} ({'Gmail' if box.gmail else 'IMAP'}"
          f"{'' if box.can_move or box.gmail else ', no MOVE: copy + expunge'}) | folder: {folder} | "
          f"Mode: {classifier.describe()} | query: {args.query} | "
          f"{'PREVIEW - nothing is changed' if preview else 'DELETE -> ' + trash}")
    t0 = time.time()
    uids = box.search(args.query)
    key = state_key(args, folder)
    all_state, st = load_state(args.state, key, validity)
    done = set(st["done"])
    if getattr(args, "delete_rules_only", False):
        done = set()  # look at everything again, but only the always-delete lists decide
        print("Delete-rules-only pass: no AI, everything not on an always-delete list stays.")
    todo = [u for u in uids if u not in done]
    if preview:
        todo = todo[:args.preview_size]
    elif args.limit:
        todo = todo[:args.limit]
    remaining = len([u for u in uids if u not in done])
    total = len(done) + st["trashed"] + remaining  # includes messages already moved to Trash in earlier runs
    print(f"Found {len(uids)} messages in {time.time() - t0:.1f} s; {len(done)} done in earlier runs, "
          f"{len(todo)} to do now.")

    rows_keep, rows_del = [], []
    position = len(done) + st["trashed"]
    started = time.time()
    try:
        for i in range(0, len(todo), args.batch):
            batch_uids = todo[i:i + args.batch]
            tb = time.time()
            emails = fetch_batch(box, batch_uids, read_body=not args.no_body)
            t_read = time.time() - tb
            verdicts = decide(classifier, emails, protect_labels=not args.ignore_labels,
                              delete_rules_only=getattr(args, "delete_rules_only", False))
            t_ai = time.time() - tb - t_read

            delete_uids = []
            for e in emails:
                position += 1
                v = verdicts.get(e["id"], {"verdict": "KEEP", "source": "ai", "category": "", "reason": "no answer"})
                line = (f"[{position}/{total}] {v['verdict']:<6} ({v['source']}) {e['subject'][:70]}  "
                        f"- {e['sender'][:40]} - {v.get('category', '')}: {v.get('reason', '')}")
                if preview:
                    (rows_del if v["verdict"] == "DELETE" else rows_keep).append(line)
                else:
                    print(line)
                if v["verdict"] == "DELETE":
                    delete_uids.append(e["id"])

            if preview:
                continue

            box.move(delete_uids, trash)
            if not getattr(args, "delete_rules_only", False):
                st["done"].extend(int(e["id"]) for e in emails if e["id"] not in delete_uids)
                st["kept"] += len(emails) - len(delete_uids)
            else:
                drop = {int(u) for u in delete_uids}
                st["done"] = [u for u in st["done"] if u not in drop]
                st["kept"] -= len(delete_uids)
            st["trashed"] += len(delete_uids)
            save_state(args.state, all_state, key, st)

            elapsed = time.time() - started
            done_now = i + len(batch_uids)
            per = elapsed / done_now
            print(f"=== {position} of {total} ({100 * position / max(total, 1):.1f}%) | this batch: read {t_read:.1f} s, "
                  f"AI {t_ai:.1f} s, moved {len(delete_uids)} to Trash | {per:.2f} s/message, "
                  f"~{(len(todo) - done_now) * per / 60:.0f} min left | total trashed {st['trashed']}, kept {st['kept']}")
    except KeyboardInterrupt:
        print("\nStopped. Progress is saved - run the same command again to continue.")
    finally:
        box.logout()

    if preview:
        print(f"==================== WOULD KEEP ({len(rows_keep)}) ====================")
        print("\n".join(rows_keep))
        print(f"==================== WOULD DELETE ({len(rows_del)}) ====================")
        print("\n".join(rows_del))
        print(f"Preview of {len(rows_keep) + len(rows_del)} messages in {time.time() - t0:.1f} s. Nothing was changed.")


def mark_read(args):
    """Mark every message matching the query as read (adds the \\Seen flag); nothing is moved or deleted."""
    box, folder = open_mailbox(args)
    box.select(folder)
    uids = box.search(args.query)
    print(f"Found {len(uids)} messages in {folder} for '{args.query}'", flush=True)
    done = 0
    for i in range(0, len(uids), 500):
        chunk = uids[i:i + 500]
        typ, data = box.imap.uid("STORE", ",".join(str(u) for u in chunk), "+FLAGS.SILENT", "(\\Seen)")
        if typ != "OK":
            sys.exit(f"Marking as read failed: {data}")
        done += len(chunk)
        print(f"{done} of {len(uids)} marked as read", flush=True)
    box.logout()


def main(default_host=None):
    p = argparse.ArgumentParser(description="Mailbox cleanup over IMAP (any server; Gmail detected) "
                                            "with protection rules and optional AI")
    host = default_host or os.getenv("IMAP_HOST")
    p.add_argument("--host", default=host, required=not host,
                   help="IMAP server, e.g. mail.example.com, imap.gmail.com (or IMAP_HOST)")
    p.add_argument("--port", type=int, default=None, help="Port (default 993, or 143 with --starttls)")
    p.add_argument("--starttls", action="store_true", help="Plain connection upgraded with STARTTLS instead of SSL")
    p.add_argument("--user", required=True, help="Login / email address")
    p.add_argument("--folder", default=None,
                   help="Folder to clean up (default: INBOX; Gmail: All Mail)")
    p.add_argument("--trash", default=None,
                   help="Trash folder name (default: found automatically)")
    p.add_argument("--query", default=None,
                   help="Which messages: Gmail search syntax on Gmail (default is:unread), IMAP SEARCH criteria "
                        "elsewhere (default UNSEEN; e.g. 'UNSEEN BEFORE 01-Jan-2026', 'FROM \"shop.com\"', 'ALL')")
    p.add_argument("--generic", action="store_true", help="Don't use Gmail extensions even on Gmail")
    p.add_argument("--state", default=DEFAULT_STATE, help="Progress file (default: imap_cleanup_state.json)")
    p.add_argument("--batch", type=int, default=200, help="Messages fetched per IMAP request (default 200)")
    p.add_argument("--no-body", action="store_true", help="Don't read message text; AI sees sender + subject only")
    p.add_argument("--ignore-labels", action="store_true", help="Gmail: don't protect messages that carry your own labels")
    sub = p.add_subparsers(dest="cmd", required=True)

    pv = sub.add_parser("preview", help="Show what would be kept / deleted for the first N messages; change nothing")
    pv.add_argument("--preview-size", type=int, default=50, help="How many messages (default 50)")
    ai_classifier.add_ai_args(pv)

    r = sub.add_parser("run", help="Classify and move DELETE messages to Trash (resumable)")
    r.add_argument("--limit", type=int, default=None, help="Stop after N messages")
    r.add_argument("--delete-rules-only", action="store_true",
                   help="Re-check all matching mail against the always-delete lists only (no AI); the rest stays")
    ai_classifier.add_ai_args(r)

    sub.add_parser("mark-read", help="Mark every message matching --query as read; nothing is deleted")
    sub.add_parser("folders", help="List the folders on the server and the Trash folder that would be used")
    sub.add_parser("reset", help="Forget saved progress for this account, folder and query")

    args = p.parse_args()
    if args.cmd == "folders":
        box, folder = open_mailbox(args)
        print(f"{args.host}: {'Gmail' if box.gmail else 'IMAP'}, MOVE {'yes' if box.can_move else 'no'}, "
              f"UIDPLUS {'yes' if box.uidplus else 'no'}")
        for flags, name in box.folders:
            print(f"  {name}    {flags}")
        print(f"Cleaned up: {folder} | Trash: {box.find_trash(args.trash)} | default query: {args.query}")
        box.logout()
        return
    if args.cmd == "reset":
        box, folder = open_mailbox(args)
        box.logout()
        key = state_key(args, folder)
        all_state, _ = load_state(args.state, key)
        save_state(args.state, all_state, key, {"done": [], "kept": 0, "trashed": 0})
        print(f"Progress for {key} cleared.")
        return
    if args.cmd == "mark-read":
        mark_read(args)
        return
    run(args, preview=(args.cmd == "preview"))


if __name__ == "__main__":
    main()
