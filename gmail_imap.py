#!/usr/bin/env python3
"""Gmail cleanup over IMAP, with protection rules and optional AI - runs on your own machine.

No Apps Script time limits or daily quotas: it works through all matching mail in one go,
moving what it decides to delete to Gmail's Trash (recoverable for 30 days). Messages stay
unread (headers and text are read with BODY.PEEK).

  python gmail_imap.py --user you@gmail.com preview            # show the first 50 decisions, change nothing
  python gmail_imap.py --user you@gmail.com run                # classify everything and move DELETE to Trash
  python gmail_imap.py --user you@gmail.com run --no-ai        # rules only

Password: a Gmail app password (Google account -> Security -> 2-Step Verification -> App passwords),
from GMAIL_APP_PASSWORD or typed at the prompt. AI settings: see ai_classifier.py (AI_PROVIDER, AI_MODEL, ...).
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

IMAP_HOST = "imap.gmail.com"
FETCH_PARTS = "(UID FLAGS X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)] BODY.PEEK[]<0.{size}>)"
DEFAULT_STATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gmail_imap_state.json")


# ---------------------------------------------------------------- IMAP helpers

def connect(user, password):
    imap = imaplib.IMAP4_SSL(IMAP_HOST)
    try:
        imap.login(user, password)
    except imaplib.IMAP4.error as e:
        sys.exit(f"Gmail login failed: {e}. Use an app password "
                 "(Google account -> Security -> 2-Step Verification -> App passwords).")
    return imap


def special_folder(imap, flag):
    """Mailbox name with a special-use flag (\\All, \\Trash) - works with localized Gmail folder names."""
    typ, data = imap.list()
    for line in data or []:
        line = line.decode("utf-8", "replace") if isinstance(line, bytes) else str(line)
        if flag in line:
            m = re.search(r'"([^"]+)"\s*$', line) or re.search(r'(\S+)\s*$', line)
            if m:
                return m.group(1)
    sys.exit(f"Could not find the Gmail folder with flag {flag}.")


def quote(name):
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def search_uids(imap, query):
    """UIDs matching a Gmail search query (X-GM-RAW), newest first."""
    typ, data = imap.uid("SEARCH", "X-GM-RAW", quote(query))
    if typ != "OK":
        sys.exit(f"Gmail search failed: {data}")
    uids = [int(x) for x in (data[0] or b"").split()]
    return sorted(uids, reverse=True)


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


def fetch_batch(imap, uids, read_body=True):
    size = 8000 if read_body else 0
    parts = FETCH_PARTS.format(size=size) if read_body else \
        "(UID FLAGS X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])"
    typ, data = imap.uid("FETCH", ",".join(str(u) for u in uids), parts)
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

def load_state(path, query):
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            all_state = json.load(f)
    else:
        all_state = {}
    st = all_state.get(query) or {"done": [], "kept": 0, "trashed": 0}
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


def run(args, preview=False):
    password = os.getenv("GMAIL_APP_PASSWORD") or getpass.getpass(f"App password for {args.user}: ")
    classifier = ai_classifier.Classifier.from_args(args)
    imap = connect(args.user, password)
    all_mail = special_folder(imap, "\\All")
    trash = special_folder(imap, "\\Trash")
    imap.select(quote(all_mail))

    print(f"Mode: {classifier.describe()} | query: {args.query} | "
          f"{'PREVIEW - nothing is changed' if preview else 'DELETE -> ' + trash}")
    t0 = time.time()
    uids = search_uids(imap, args.query)
    all_state, st = load_state(args.state, args.query)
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
            emails = fetch_batch(imap, batch_uids, read_body=not args.no_body)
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

            if delete_uids:
                typ, data = imap.uid("MOVE", ",".join(delete_uids), quote(trash))
                if typ != "OK":
                    raise RuntimeError(f"MOVE to Trash failed: {data}")
            if not getattr(args, "delete_rules_only", False):
                st["done"].extend(int(e["id"]) for e in emails if e["id"] not in delete_uids)
                st["kept"] += len(emails) - len(delete_uids)
            else:
                drop = {int(u) for u in delete_uids}
                st["done"] = [u for u in st["done"] if u not in drop]
                st["kept"] -= len(delete_uids)
            st["trashed"] += len(delete_uids)
            save_state(args.state, all_state, args.query, st)

            elapsed = time.time() - started
            done_now = i + len(batch_uids)
            per = elapsed / done_now
            print(f"=== {position} of {total} ({100 * position / max(total, 1):.1f}%) | this batch: read {t_read:.1f} s, "
                  f"AI {t_ai:.1f} s, moved {len(delete_uids)} to Trash | {per:.2f} s/message, "
                  f"~{(len(todo) - done_now) * per / 60:.0f} min left | total trashed {st['trashed']}, kept {st['kept']}")
    except KeyboardInterrupt:
        print("\nStopped. Progress is saved - run the same command again to continue.")
    finally:
        try:
            imap.logout()
        except Exception:
            pass

    if preview:
        print(f"==================== WOULD KEEP ({len(rows_keep)}) ====================")
        print("\n".join(rows_keep))
        print(f"==================== WOULD DELETE ({len(rows_del)}) ====================")
        print("\n".join(rows_del))
        print(f"Preview of {len(rows_keep) + len(rows_del)} messages in {time.time() - t0:.1f} s. Nothing was changed.")


def mark_read(args):
    """Mark every message matching the query as read (adds the \\Seen flag); nothing is moved or deleted."""
    password = os.getenv("GMAIL_APP_PASSWORD") or getpass.getpass(f"App password for {args.user}: ")
    imap = connect(args.user, password)
    imap.select(quote(special_folder(imap, "\\All")))
    uids = search_uids(imap, args.query)
    print(f"Found {len(uids)} messages for '{args.query}'", flush=True)
    done = 0
    for i in range(0, len(uids), 500):
        chunk = uids[i:i + 500]
        typ, data = imap.uid("STORE", ",".join(str(u) for u in chunk), "+FLAGS.SILENT", "(\\Seen)")
        if typ != "OK":
            sys.exit(f"Marking as read failed: {data}")
        done += len(chunk)
        print(f"{done} of {len(uids)} marked as read", flush=True)
    imap.logout()


def main():
    p = argparse.ArgumentParser(description="Gmail cleanup over IMAP with protection rules and optional AI")
    p.add_argument("--user", required=True, help="Gmail address")
    p.add_argument("--query", default="is:unread", help="Gmail search query (default: is:unread)")
    p.add_argument("--state", default=DEFAULT_STATE, help="Progress file (default: gmail_imap_state.json)")
    p.add_argument("--batch", type=int, default=200, help="Messages fetched per IMAP request (default 200)")
    p.add_argument("--no-body", action="store_true", help="Don't read message text; AI sees sender + subject only")
    p.add_argument("--ignore-labels", action="store_true", help="Don't protect messages that carry your own labels")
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

    st = sub.add_parser("reset", help="Forget saved progress for this query")

    args = p.parse_args()
    if args.cmd == "reset":
        all_state, _ = load_state(args.state, args.query)
        all_state.pop(args.query, None)
        save_state(args.state, all_state, args.query, {"done": [], "kept": 0, "trashed": 0})
        print(f"Progress for '{args.query}' cleared.")
        return
    if args.cmd == "mark-read":
        mark_read(args)
        return
    run(args, preview=(args.cmd == "preview"))


if __name__ == "__main__":
    main()
