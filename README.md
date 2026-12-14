# Email Deleters — Bulk Email Deleter & Mailbox Cleanup for Gmail, Any IMAP Mailbox and Exchange

**Email Deleters** is a small set of free, open-source **bulk email deleter** and **mailbox size audit** tools for sysadmins and power users who need a fast **inbox cleanup**:

- **Gmail** — Google Apps Scripts that bulk-delete thousands of Gmail threads matching any Gmail search query: `deleter.gs` deletes everything that matches, `smart_deleter.gs` first keeps what your protection rules (and optionally AI) say to keep.
- **Any IMAP mailbox** — `imap_cleanup.py`, a Python CLI that cleans up any mailbox reachable over IMAP (Gmail, Dovecot / Virtualmin / cPanel hosting mail, Yahoo, iCloud, GMX, Zoho, Fastmail...) from your own machine: protection rules, always-delete lists, optional AI, resumable runs, Trash instead of permanent delete, and *mark as read*.
- **Exchange On-Premises (EWS)** — a Python CLI that audits mailbox folder sizes, lists the largest messages and empties folders over Exchange Web Services.
- **Exchange Online (Microsoft Graph API)** — a Python CLI that does the same for Microsoft 365 / Office 365 mailboxes, with secure device-code sign-in and no stored passwords.
- **Both Exchange tools** can also delete selectively: keep what the protection rules match, with or without an AI classifier, and review a CSV before anything is deleted.

Use it to free up mailbox quota, clear out newsletters and notifications, find which folders and attachments use the most space, or empty a huge *Deleted Items* folder that Outlook can't handle.

**New: smart cleanup with or without AI.** Editable **protection rules** (senders and keywords) make sure invoices, bank statements and other important mail survive a bulk cleanup. Use the rules on their own (no AI, nothing leaves your mailbox), or add an optional **AI email classifier** that decides KEEP or DELETE for everything the rules don't cover. Use **Claude** (Claude API) or **your own local model** (Ollama, LM Studio, vLLM, llama.cpp — any OpenAI- or Anthropic-compatible endpoint). See [Smart cleanup: protection rules and AI](#smart-cleanup-protection-rules-and-ai).

---

## Contents

- [Features](#features)
- [Prerequisites](#prerequisites)
- [Safety warnings](#safety-warnings)
- [Gmail — `deleter.gs` (Google Apps Script)](#gmail--deletergs-google-apps-script)
- [Exchange On-Premises — `exchange_ews.py` (EWS)](#exchange-on-premises--exchange_ewspy-ews)
- [Exchange Online — `exchange_online.py` (Microsoft Graph API)](#exchange-online--exchange_onlinepy-microsoft-graph-api)
- [Smart cleanup: protection rules and AI](#smart-cleanup-protection-rules-and-ai)
- [Any mailbox over IMAP — `imap_cleanup.py`](#any-mailbox-over-imap--imap_cleanuppy)
- [License](#license)

---

## Features

| Tool | Platform | Bulk delete | Folder size audit | Largest messages | Authentication |
|------|----------|:-----------:|:-----------------:|:----------------:|----------------|
| `deleter.gs` | Gmail / Google Workspace | ✅ by Gmail search query (moves to Trash) | — | — | Google account (Apps Script permissions) |
| `exchange_ews.py` | Exchange Server on-premises (EWS) | ✅ empties a folder | ✅ | ✅ | Username + password |
| `exchange_online.py` | Exchange Online / Microsoft 365 (Graph API) | ✅ empties a folder | ✅ | ✅ | MSAL device-code flow (no stored credentials) |
| `smart_deleter.gs` | Gmail / Google Workspace | ✅ rules only or rules + AI; straight to Trash (optional labels first) | — | — | Google account (+ AI endpoint key with AI) |
| `imap_cleanup.py` | Any IMAP server — Gmail (detected), Dovecot / Virtualmin / cPanel, Yahoo, iCloud, GMX, Zoho... | ✅ rules only or rules + AI, moves to Trash, resumable, no Apps Script quotas; can also mark mail as read | — | — | IMAP password or app password |
| `classify`, `delete --protect` / `--ai` | Both Exchange tools | ✅ only messages marked DELETE | — | — | as above (+ AI endpoint with AI) |

`ai_classifier.py` (shared by the Exchange tools and `imap_cleanup.py`) and `protection_rules.json` (your editable keep-list) belong to the smart cleanup features.

---

## Prerequisites

**Gmail (`deleter.gs`, `smart_deleter.gs`)**
- A Google account and access to [Google Apps Script](https://script.google.com/). Nothing to install.
- With AI: an API key for the Claude API, or your own model reachable over HTTPS.

**Python tools (`imap_cleanup.py`, `exchange_ews.py`, `exchange_online.py`)**
- Python 3.10 or newer.
- Dependencies from `requirements.txt` (`exchangelib`, `requests`, `msal`, and `anthropic` — the last one is only used with the Claude API):

```bash
git clone https://github.com/acosonic/Email-Deleters.git
cd Email-Deleters
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

- **IMAP:** the server name (e.g. `mail.example.com`, `imap.gmail.com`), the login and the password. Gmail, Yahoo and iCloud need an app password.
- **EWS:** the EWS endpoint URL of your Exchange server (usually `https://mail.example.com/EWS/Exchange.asmx`) and an account with access to the mailbox.
- **Graph API:** an app registration in Microsoft Entra ID (Azure AD) — see [Azure app setup](#azure-app-setup).
- **With AI (optional):** for the Claude API, sign in with `ant auth login` or set `ANTHROPIC_API_KEY`; for a local model, its URL (e.g. Ollama at `http://localhost:11434/v1`).

---

## Safety warnings

> **⚠️ These tools delete email in bulk. Always test first.**

- **Test your query or folder before deleting.** Paste the Gmail query into the Gmail search box, or run `audit` / `biggest` on Exchange to see exactly what will be affected.
- **IMAP (`imap_cleanup.py`):** messages are moved to the server's **Trash** folder, never deleted permanently. How long Trash keeps them depends on the server (Gmail: 30 days; many hosting servers: until you empty it). On old servers without the IMAP `MOVE` command the tool copies to Trash and then expunges the originals — if the server also lacks `UIDPLUS`, that expunge removes **every** message already marked as deleted in that folder.
- **Gmail:** threads are moved to **Trash**. Gmail permanently deletes Trash after 30 days — empty Trash yourself if you need the space back sooner, and restore from Trash if you made a mistake.
- **Exchange (both tools):** in any folder other than *Deleted Items*, messages are **moved to Deleted Items**. When you run `delete` on *Deleted Items* itself, messages are **deleted from it**:
  - `exchange_ews.py` does a **hard delete** — the messages can't be recovered from Outlook.
  - `exchange_online.py` deletes through the Graph API; messages typically go to *Recoverable Items* and are kept only as long as your retention policy allows.
- `delete` asks you to type `yes` before it starts. `--yes` skips that prompt — use it only in scripts you have already tested.
- **Smart cleanup:** without AI, everything the protection rules don't match is marked for deletion; with AI, the model can be wrong. Either way, classify first, review the `cleanup-delete` label or the verdict CSV, and only then delete. With AI, the sender, subject, date and a short text preview of every email the rules don't match are sent to the AI endpoint you configure; without AI nothing leaves your mailbox.
- `exchange_ews.py` takes the password on the command line, so it can end up in your shell history and is visible in the process list. Type it into a variable with `read -rs` to at least keep it out of history (see the example below).

---

## Gmail — `deleter.gs` (Google Apps Script)

Bulk-deletes Gmail threads matching a Gmail search query. It searches up to 500 threads at a time, moves them to Trash in batches of 100 with short random pauses (plus a longer pause every 2,000 threads) to stay within Gmail rate limits, and repeats until nothing matches.

![Gmail bulk email deleter running in the Google Apps Script editor](https://github.com/user-attachments/assets/02c6dbd3-f288-4ff8-851e-6e667b3aa15b)

**Instructions:**
1. Navigate to https://script.google.com/ and create a project
2. Copy-paste `deleter.gs` into the code editor
3. Select the `batchDeleteEmail` function and click the run button
4. Allow necessary permissions
5. Wait for the script to finish

**Configuration** (top of `deleter.gs`):

```javascript
var email_search = 'category:updates label:unread';  // any Gmail search query
var MAX_RETRIES = 3;                                   // retries after an error
```

The search query is defined in the first line — you can test it in Gmail search before running. Some example queries:

```text
category:promotions older_than:1y
from:newsletter@example.com
label:unread older_than:6m
larger:10M older_than:2y
```

Batch sizes and sleep timings are also configurable inside `processEmail()` (`batchSize`, `searchSize`, sleep durations).

`MAX_RETRIES` controls how many times the script retries on error (default: 3).

Google Apps Script stops a single run after about 6 minutes. For very large mailboxes, just run it again — it continues with whatever still matches the query.

> **Warning: this script deletes email in bulk.** Matching threads are moved to Gmail Trash, which Gmail empties permanently after 30 days.

![Gmail Apps Script execution log showing threads being moved to Trash in batches](https://github.com/user-attachments/assets/393bbffd-be63-4c57-98ed-a1a48134a502)

---

## Exchange On-Premises — `exchange_ews.py` (EWS)

Connects to an on-premises Exchange server via Exchange Web Services (EWS) using [`exchangelib`](https://github.com/ecederstrand/exchangelib). Autodiscover is not used — you pass the EWS URL directly.

**Requirements:** `pip install exchangelib` (or `pip install -r requirements.txt`)

**Global options** (all required, placed **before** the subcommand):

| Option | Description |
|--------|-------------|
| `--server` | EWS URL, e.g. `https://mail.example.com/EWS/Exchange.asmx` |
| `--username` | `DOMAIN\user` or email address |
| `--password` | Password |
| `--email` | Primary SMTP address of the mailbox |

**Subcommands:**

| Subcommand | Options | What it does |
|------------|---------|--------------|
| `audit` | `--top N`, `--skip-empty` | Lists mail folders sorted by total size, with message counts |
| `biggest` | `--folder NAME` (required), `--top N` (default 20) | Shows the largest messages in a folder: size, attachments, received date, sender, subject |
| `delete` | `--folder NAME` (required), `--yes`, `--batch-size N` (default 100), [`--verdicts FILE` \| `--protect` \| `--ai`] | Deletes all messages from a folder (the folder itself is kept), or only selected ones — see [Smart cleanup](#smart-cleanup-protection-rules-and-ai) |
| `classify` | `--folder NAME` (required), `--output FILE.csv`, `--limit N`, `--no-ai` | Writes a KEEP/DELETE CSV using protection rules (and AI); deletes nothing — see [Smart cleanup](#smart-cleanup-protection-rules-and-ai) |

`--folder` accepts a folder name (`Inbox`) or a full path as printed by `audit`. Only mail folders are scanned (calendar, contacts and tasks are skipped).

**Examples:**

```bash
# List all mail folders sorted by size
python exchange_ews.py --server https://mail.example.com/EWS/Exchange.asmx \
    --username 'DOMAIN\user' --password "$EWS_PASSWORD" --email user@example.com \
    audit [--top N] [--skip-empty]

# Show largest messages in a folder
python exchange_ews.py ... biggest --folder "Inbox" [--top 20]

# Delete all messages from a folder (folder itself is kept)
python exchange_ews.py ... delete --folder "Deleted Items" [--yes] [--batch-size 100]
```

Copy-paste version that keeps the password out of your shell history (it is still visible in the process list while the script runs):

```bash
read -rs EWS_PASSWORD && export EWS_PASSWORD

python exchange_ews.py --server https://mail.example.com/EWS/Exchange.asmx \
    --username 'DOMAIN\user' --password "$EWS_PASSWORD" --email user@example.com \
    audit --top 20 --skip-empty
```

---

## Exchange Online — `exchange_online.py` (Microsoft Graph API)

Connects to Exchange Online via the Microsoft Graph API using MSAL device-flow authentication (no stored credentials). On each run the script prints a code and a URL (`https://microsoft.com/devicelogin`); sign in there with the mailbox account.

**Requirements:** `pip install requests msal` (or `pip install -r requirements.txt`)

### Azure app setup

Register an Azure app with `Mail.ReadWrite` delegated permission and note the client ID and tenant ID:

1. In the [Microsoft Entra admin center](https://entra.microsoft.com/), go to **App registrations → New registration**.
2. Under **API permissions**, add **Microsoft Graph → Delegated → `Mail.ReadWrite`** (grant admin consent if your tenant requires it).
3. Under **Authentication**, enable **Allow public client flows** (needed for the device-code flow).
4. Copy the **Application (client) ID** and **Directory (tenant) ID**.

**Global options** (placed **before** the subcommand):

| Option | Environment variable | Description |
|--------|----------------------|-------------|
| `--tenant` | `M365_TENANT_ID` | Tenant ID, or `common` (default) |
| `--client-id` | `M365_CLIENT_ID` | Azure app (client) ID — required |

**Subcommands:**

| Subcommand | Options | What it does |
|------------|---------|--------------|
| `audit` | `--top N` | Lists all mail folders sorted by size, with scanned and server-reported message counts |
| `biggest` | `--folder NAME` (required), `--top N` (default 20) | Shows the largest messages in a folder: size, attachments, received date, sender, subject |
| `delete` | `--folder NAME` (required), `--yes`, `--batch-size N` (default 100), [`--verdicts FILE` \| `--protect` \| `--ai`] | Deletes all messages from a folder (the folder itself is kept), or only selected ones — see [Smart cleanup](#smart-cleanup-protection-rules-and-ai) |
| `classify` | `--folder NAME` (required), `--output FILE.csv`, `--limit N`, `--no-ai` | Writes a KEEP/DELETE CSV using protection rules (and AI); deletes nothing — see [Smart cleanup](#smart-cleanup-protection-rules-and-ai) |

`--folder` accepts a folder display name (`Inbox`) or a full path as printed by `audit` (`Inbox/Projects`). Folder sizes are calculated by reading every message's size, so `audit` can take a while on large mailboxes.

**Examples:**

```bash
# List all mail folders sorted by size
python exchange_online.py --tenant <tenant-id> --client-id <client-id> audit [--top N]

# Show largest messages in a folder
python exchange_online.py ... biggest --folder "Inbox" [--top 20]

# Delete all messages from a folder (folder itself is kept)
python exchange_online.py ... delete --folder "Deleted Items" [--yes] [--batch-size 100]
```

Tenant ID and client ID can also be set via environment variables `M365_TENANT_ID` and `M365_CLIENT_ID`:

```bash
export M365_TENANT_ID=00000000-0000-0000-0000-000000000000
export M365_CLIENT_ID=11111111-1111-1111-1111-111111111111

python exchange_online.py audit --top 20
python exchange_online.py biggest --folder "Inbox" --top 20
python exchange_online.py delete --folder "Deleted Items"
```

> **Warning: the delete subcommand removes email in bulk.** Run `audit` and `biggest` first.

---

## Smart cleanup: protection rules and AI

Plain bulk delete removes everything a query or folder matches, including the bill you needed. Smart cleanup adds protection rules and a review step, and works in two modes:

| Mode | What is kept | What is marked for deletion | Needs |
|------|--------------|-----------------------------|-------|
| **Rules only (no AI)** | Everything the protection rules match | Everything else | Nothing extra; no data leaves your mailbox |
| **Rules + AI** | Everything the rules match, plus what the model says to KEEP | Only what the model says to DELETE | An AI endpoint (Claude API or your local model) |

1. **Protection rules first** — senders and keywords from `protection_rules.json` (Gmail: the `PROTECTION_RULES` block in `smart_deleter.gs`), plus starred threads and threads with your own labels in Gmail. A match means **KEEP**, and the email is never sent to a model.
2. **AI classifier (optional)** — everything else goes to the model in batches of 50: sender, subject, date, attachment flag and a ~300-character text preview (never the full email). The model answers KEEP or DELETE with a category and a short reason. Missing, unclear or declined answers count as **KEEP**.
3. **You review, then delete** — Gmail gets `cleanup-keep` / `cleanup-delete` labels; Exchange gets a CSV you can edit.

### Protection rules (`protection_rules.json`)

```json
{
  "senders": ["mts", "eracun", "bancaintesa", "raiffeisen", "paypal", "anydesk billing"],
  "subject_keywords": ["racun", "faktura", "izvod", "uplatnica", "ugovor", "invoice", "receipt"],
  "body_keywords": [],
  "delete_senders": ["notifications@github.com", "redmine", "linkedin", "google.com"],
  "delete_subject_keywords": [" - task #", " - zahtev #", "backup of virtualmin"],
  "ai_instructions": "Keep everything from my clients at example.com."
}
```

- Matching is a case-insensitive substring match that ignores diacritics and reads Serbian Cyrillic as Latin, so `racun` matches *Račun*, *eRačun* and *Рачун*.
- `senders` is matched against the sender name and address, `subject_keywords` against the subject, `body_keywords` against the text preview.
- `delete_senders` / `delete_subject_keywords` are the opposite: always marked DELETE without asking the AI (saves tokens). The protection lists still win over them.
- The shipped file always deletes notifications from GitHub, Redmine (English and Serbian trackers: *Task, Bug, Feature, Support, Zahtev, Podrška, Incident, Održavanje*), SIEM alarms, Virtualmin backup reports, Hetzner traffic warnings, App Store Connect, UptimeRobot, HostedScan, Fiverr, Google (`google.com` senders), LinkedIn, Stripe notifications and Privredna komora / Akademija PKS. Remove any entry you want to keep. Bills, invoices, receipts and bank statements from these senders are still kept by the protection lists.
- `ai_instructions` is extra guidance added to the model's prompt.
- Use another file with `--rules my_rules.json`.

### Choosing the model (rules + AI mode)

| Setting | CLI option | Environment variable | Gmail (`CONFIG` or Script Property) | Default |
|---------|------------|----------------------|-------------------------------------|---------|
| AI on/off | `--no-ai` (classify), `--protect` vs `--ai` (delete) | `AI_PROVIDER=none` = off | `USE_AI`, or `AI_PROVIDER` = `none` | on |
| Provider | `--ai-provider` | `AI_PROVIDER` | `PROVIDER` / `AI_PROVIDER` | Exchange: `anthropic`; Gmail: `openai` |
| Model | `--ai-model` | `AI_MODEL` | `MODEL` / `AI_MODEL` | Exchange: `claude-opus-5-5`; Gmail: `gpt-6-luna` |
| Endpoint | `--ai-base-url` | `AI_BASE_URL` | `BASE_URL` / `AI_BASE_URL` | Exchange: Claude API; Gmail: `https://api.openai.com/v1` |
| API key | — | `AI_API_KEY` (or `ANTHROPIC_API_KEY`) | `API_KEY` / Script Property `AI_API_KEY` | — |
| Effort (Claude effort / OpenAI `reasoning_effort`) | `--ai-effort` | `AI_EFFORT` | `EFFORT` / `AI_EFFORT` | `low` |
| Context length (Ollama only) | `--ai-num-ctx` | `AI_NUM_CTX` | — | server default |
| Thinking (Ollama only) | `--ai-think` | `AI_THINK=true` | — | off |
| Batch size | `--ai-batch-size` | `AI_BATCH_SIZE` | `AI_BATCH_SIZE` | `50` |

- `anthropic` — the Claude API (`ant auth login`, or an API key from the [Claude Console](https://console.anthropic.com/)), or any Anthropic-compatible server via `--ai-base-url http://host:port` (without `/v1`).
- `openai` — the OpenAI API itself (`https://api.openai.com/v1` with your OpenAI key in `AI_API_KEY`), or any OpenAI-compatible server: LM Studio (`http://localhost:1234/v1`), vLLM, llama.cpp server.
- `ollama` (Exchange tools) — Ollama's native API (`http://localhost:11434`). Unlike Ollama's OpenAI-compatible `/v1` endpoint, it honours `--ai-num-ctx` and lets you switch thinking off (the default). Ollama's default context is small (4096), which cuts off a batch of 50 emails: use `--ai-num-ctx 16384`, or a smaller `--ai-batch-size`. Gmail can use Ollama only through the `openai` provider and `/v1`, so keep `AI_BATCH_SIZE` around 15 there.
- On the Claude API the tools use structured JSON output, the `effort` setting and the server-side refusal fallback. On the OpenAI API they use structured JSON output and `reasoning_effort`, and skip `temperature`. If a model rejects one of these parameters, the request is retried without it. On other endpoints they send a plain request and read the JSON answer from the text.
- Cost on a cloud API is roughly 150 input and 50 output tokens per email. Example for 13,000 emails: about $0.55 with Claude Haiku 5.5, $11 with Claude Sonnet 5.5, $22 with Claude Opus 5.5; OpenAI nano/mini models are in the $0.60–5 range depending on the model and its reasoning tokens. Check the provider's current prices.
- A cheaper model is usually enough for this kind of classification; a local model costs nothing per email.

### Gmail — `smart_deleter.gs`

Defaults: unread mail (`SEARCH_QUERY: 'is:unread'`), AI on, OpenAI API with `gpt-6-luna`. To start, the only thing to fill in is your OpenAI key.

1. Create a new project at https://script.google.com/ and paste in `smart_deleter.gs`.
2. Put your OpenAI API key into `CONFIG.API_KEY` at the top. Optionally change `SEARCH_QUERY`, `MODEL`, or the mode: `USE_AI: false` (rules only, no key needed). Edit `PROTECTION_RULES` if needed. For the Claude API set `PROVIDER: 'anthropic'`, `BASE_URL: ''` and e.g. `MODEL: 'claude-haiku-5-5'`.
3. **Optional — Project Settings → Script Properties:** `AI_API_KEY` instead of `CONFIG.API_KEY` (keeps the key out of the code), and `AI_MODEL`, `AI_PROVIDER`, `AI_BASE_URL`, `AI_EFFORT`. In either mode you can also set `USE_AI` (`true`/`false`) and `PROTECTION_RULES` (same JSON as `protection_rules.json`) there to change settings without editing code.
**Direct mode (default, `LABEL_FIRST: false`):** `classifyThreads` moves the threads it decides to delete straight to Trash (recoverable for 30 days) and leaves the kept ones alone — no labels, no separate delete step. Run `previewThreads` first to see what it would do. Steps 4–6 below describe the label mode (`LABEL_FIRST: true`), where nothing is deleted until you have reviewed the labels.

4. With AI, run `testModel` to check the endpoint. Run `previewThreads` to see which of the first 50 (`PREVIEW_SIZE`) matching threads would be kept and which deleted — it changes nothing. Then run `classifyThreads`. It labels threads `cleanup-keep` / `cleanup-delete` and **deletes nothing**.
5. Review `label:cleanup-delete` in Gmail. Remove that label (or add `cleanup-keep`) to anything you want to keep.
6. Run `trashDeleteLabeled`. It checks the protection rules again and moves the rest to Trash.

In rules-only mode no API key is needed and nothing is sent outside Gmail. Progress is saved after every batch (checkpoint): labels go to Gmail right away and the totals are kept in the script's properties. You can stop at any time (the **Stop** button or `stopAll`) and run the same function again later — already labeled threads are skipped. `showProgress` prints the saved totals (classified, kept, marked, trashed, tokens), `resetProgress` clears them. By default (`AUTO_CONTINUE: false`, `MAX_THREADS_PER_RUN: 200`) each run handles up to 200 threads and stops, so you check the result and run it again. With `AUTO_CONTINUE: true` both functions schedule their own continuation before the ~6-minute Apps Script limit until everything is done; `MAX_THREADS_PER_RUN: 0` removes the per-run limit. Threads that already have a label are skipped, so nothing is classified (or paid for) twice.

Gmail can also be cleaned up from your own machine, with no Apps Script limits — see [Any mailbox over IMAP](#any-mailbox-over-imap--imap_cleanuppy).

> **Local model with Gmail:** Apps Script runs on Google's servers, so `localhost` is not reachable from it. Expose your local server with a tunnel (e.g. `cloudflared tunnel --url http://localhost:11434`) and set `BASE_URL` to the tunnel URL, protected with an API key. The Exchange tools run on your machine and can use `localhost` directly.

### Exchange — `classify` and `delete --verdicts` / `--protect` / `--ai`

Both Exchange tools get the same options. Connection options go before the subcommand, as usual.

| Subcommand | Options | What it does |
|------------|---------|--------------|
| `classify` | `--folder NAME` (required), `--output FILE.csv`, `--limit N`, `--no-ai`, AI options | Verdict for each message (rules + AI, or rules only with `--no-ai`); writes a CSV and **deletes nothing** |
| `delete` | `--verdicts FILE.csv` | Deletes only rows whose `verdict` column is `DELETE` (edit the CSV first if you like) |
| `delete` | `--protect` [`--limit N`] | **No AI:** deletes everything except messages the protection rules keep |
| `delete` | `--ai` [`--limit N`] | Classifies with rules + AI, then deletes only messages marked DELETE |

`delete` always asks for confirmation unless `--yes` is given. Without `--verdicts`, `--protect` or `--ai` it deletes the whole folder, as before.

Deleted messages follow the same rules as plain `delete`: moved to *Deleted Items*, or deleted when the folder is *Deleted Items*.

```bash
# Rules only, no AI: see what would be deleted, then delete it
python exchange_online.py classify --folder "Inbox" --no-ai --output inbox_verdicts.csv
python exchange_online.py delete --folder "Inbox" --verdicts inbox_verdicts.csv

# Rules only, no AI, in one go
python exchange_online.py delete --folder "Promotions" --protect

# 1. Classify the newest 500 Inbox messages with Claude (default model)
python exchange_online.py classify --folder "Inbox" --limit 500 --output inbox_verdicts.csv

# 2. Review inbox_verdicts.csv - change DELETE to KEEP where needed - then delete only the DELETE rows
python exchange_online.py delete --folder "Inbox" --verdicts inbox_verdicts.csv

# Same with a local Ollama model, on Exchange on-premises
python exchange_ews.py --server https://mail.example.com/EWS/Exchange.asmx \
    --username 'DOMAIN\user' --password "$EWS_PASSWORD" --email user@example.com \
    classify --folder "Inbox" --ai-provider ollama --ai-base-url http://localhost:11434 \
    --ai-model qwen3:8b --ai-num-ctx 16384 --output ews_verdicts.csv

# OpenAI API
export AI_PROVIDER=openai AI_BASE_URL=https://api.openai.com/v1 AI_API_KEY=sk-... AI_MODEL=<model>
python exchange_online.py classify --folder "Inbox" --limit 100 --output inbox_verdicts.csv

# Cheaper Claude model, custom rules file, classify and delete in one go
export AI_MODEL=claude-haiku-5-5
python exchange_online.py delete --folder "Inbox" --ai --rules my_rules.json
```

Verdict CSV columns: `id, received, sender, subject, verdict, category, reason, source` (`source` is `rule` when the protection rules decided — kept, or not protected in rules-only mode — and `ai` when the model decided). Files matching `*_verdicts.csv` are git-ignored because they contain your email metadata.

## Any mailbox over IMAP — `imap_cleanup.py`

`imap_cleanup.py` cleans up **any mailbox reachable over IMAP** from your own machine: Gmail, your own mail server (Dovecot on Virtualmin, cPanel, Plesk, ISPConfig), Yahoo, iCloud, GMX, Zoho, Fastmail and others. It uses the same `protection_rules.json` (protection lists and always-delete lists) and the same AI settings as the other tools, and can use a local model. Unlike Apps Script it has no 6-minute limit or daily Gmail quota: it goes through all matching mail in one run, fetching hundreds of messages per request.

- **Nothing is deleted permanently.** `run` moves DELETE messages to the server's Trash folder, found automatically (the `\Trash` special-use flag, or a folder named *Trash*, *Deleted Items*, *Deleted Messages*, *Obrisane poruke*...). Use `--trash NAME` to pick it yourself and `folders` to see what will be used.
- **Messages stay unread** while they are classified (everything is read with `BODY.PEEK`). Flagged / starred messages are always kept.
- **Resumable:** progress is saved after every batch to `imap_cleanup_state.json`, per account, folder and query. Press Ctrl+C and run the same command again to continue.
- **Gmail is detected automatically** (`X-GM-EXT-1`): then `--query` takes Gmail search syntax (default `is:unread`), the tool goes through *All Mail* and messages with your own labels are kept. `--generic` turns that off.
- **Other servers:** `--folder` picks the folder (default `INBOX`) and `--query` takes standard IMAP SEARCH criteria (default `UNSEEN`), e.g. `ALL`, `SEEN`, `UNSEEN BEFORE 01-Jan-2026`, `FROM "newsletter@shop.com"`, `SUBJECT "report"`, `LARGER 5000000`. Keep the criteria plain ASCII; the protection and delete rules still match letters like *č* and *š*.
- `run --delete-rules-only` goes through **all** matching mail again (ignoring saved progress) and trashes only what the always-delete lists match; no AI, nothing else changes. Use it after adding entries to `delete_senders` / `delete_subject_keywords`.
- `mark-read` marks everything matching `--query` as read (`\Seen` flag) and deletes nothing — e.g. to clear the unread counter once the cleanup is done. It can't be undone automatically: the server no longer knows which messages were unread.
- **Password** comes from `IMAP_PASSWORD` (or the older `GMAIL_APP_PASSWORD`) or is typed at the prompt. Gmail, Yahoo and iCloud need an app password (Gmail: Google account → Security → 2-Step Verification → App passwords). Outlook.com and Microsoft 365 don't allow password login over IMAP — use `exchange_online.py` for them.

| Command | What it does |
|---|---|
| `folders` | Lists the server's folders, the folder that will be cleaned up, the Trash folder and whether the server supports `MOVE` |
| `preview [--preview-size N]` | Shows KEEP / DELETE for the first N (default 50) matching messages; changes nothing |
| `run [--limit N]` | Classifies and moves DELETE messages to Trash; resumable |
| `run --delete-rules-only` | Trashes only what the always-delete lists match (no AI) |
| `mark-read` | Marks everything matching `--query` as read |
| `reset` | Forgets saved progress for this account, folder and query |

```bash
# your own mail server (Virtualmin / cPanel / Dovecot), rules only
python imap_cleanup.py --host mail.example.com --user me@example.com folders
python imap_cleanup.py --host mail.example.com --user me@example.com preview --no-ai
python imap_cleanup.py --host mail.example.com --user me@example.com --query "UNSEEN BEFORE 01-Jan-2026" run --no-ai
python imap_cleanup.py --host mail.example.com --user me@example.com --folder INBOX.Newsletters --query ALL run

# Gmail (Gmail search syntax), with AI
export AI_PROVIDER=openai AI_BASE_URL=https://api.openai.com/v1 AI_API_KEY=sk-... AI_MODEL=gpt-6-luna
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com preview          # first 50 decisions, nothing changed
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com run --limit 200  # 200 messages, then stop
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com run              # everything matching is:unread
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com --query "category:promotions older_than:1y" run --no-ai
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com run --delete-rules-only
python imap_cleanup.py --host imap.gmail.com --user you@gmail.com mark-read
```

`gmail_imap.py` is the same tool with `--host imap.gmail.com` already set, so `python gmail_imap.py --user you@gmail.com run` keeps working.

**Shortcut with `.env`:** copy `.env.example` to `.env` and fill in `IMAP_HOST`, `IMAP_USER`, `IMAP_PASSWORD` and, with AI, `AI_API_KEY` (`.env` is git-ignored). Then:

```bash
./imap_cleanup.sh                        # preview
./imap_cleanup.sh folders
./imap_cleanup.sh run --limit 200
./imap_cleanup.sh run
./imap_cleanup.sh run --delete-rules-only
./imap_cleanup.sh mark-read
ENV_FILE=.env.work ./imap_cleanup.sh run # another account: one env file each (.env.* is git-ignored too)
```

The script creates `.venv` and installs the requirements on first use. Optional settings in `.env`: `IMAP_PORT`, `IMAP_FOLDER`, `IMAP_TRASH`, `IMAP_QUERY`. `./gmail_cleanup.sh` still works and is the same as `./imap_cleanup.sh` with Gmail as the default server; older `.env` files with `GMAIL_USER` / `GMAIL_APP_PASSWORD` are still read.

Other options: `--port` (default 993), `--starttls` (port 143 upgraded with STARTTLS), `--batch` (messages per request, default 200), `--no-body` (AI sees sender + subject only), `--ignore-labels` (Gmail), `--state FILE`, plus the AI options from the [model table](#choosing-the-model-rules--ai-mode) (`--no-ai`, `--ai-provider`, `--ai-model`, ...).

| Provider | `--host` | Password |
|---|---|---|
| Gmail / Google Workspace | `imap.gmail.com` | app password |
| Your own server (Virtualmin, cPanel, Plesk...) | usually `mail.yourdomain.com` | mailbox password |
| Yahoo Mail | `imap.mail.yahoo.com` | app password |
| iCloud Mail | `imap.mail.me.com` | app-specific password |
| GMX | `imap.gmx.net` | password (IMAP enabled in settings) |
| Zoho Mail | `imap.zoho.eu` / `imap.zoho.com` | password or app password |
| Fastmail | `imap.fastmail.com` | app password |
| Outlook.com / Microsoft 365 | — | no password login over IMAP: use `exchange_online.py` |

---

## License

This project is licensed under the [MIT License](LICENSE) — © Aleksandar Pavić.
