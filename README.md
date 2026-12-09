# Email Deleters — Bulk Email Deleter & Mailbox Size Audit for Gmail and Exchange

**Email Deleters** is a small set of free, open-source **bulk email deleter** and **mailbox size audit** tools for sysadmins and power users who need a fast **inbox cleanup**:

- **Gmail** — a Google Apps Script that bulk-deletes thousands of Gmail threads matching any Gmail search query.
- **Exchange On-Premises (EWS)** — a Python CLI that audits mailbox folder sizes, lists the largest messages and empties folders over Exchange Web Services.
- **Exchange Online (Microsoft Graph API)** — a Python CLI that does the same for Microsoft 365 / Office 365 mailboxes, with secure device-code sign-in and no stored passwords.

Use it to free up mailbox quota, clear out newsletters and notifications, find which folders and attachments use the most space, or empty a huge *Deleted Items* folder that Outlook can't handle.

---

## Contents

- [Features](#features)
- [Prerequisites](#prerequisites)
- [Safety warnings](#safety-warnings)
- [Gmail — `deleter.gs` (Google Apps Script)](#gmail--deletergs-google-apps-script)
- [Exchange On-Premises — `exchange_ews.py` (EWS)](#exchange-on-premises--exchange_ewspy-ews)
- [Exchange Online — `exchange_online.py` (Microsoft Graph API)](#exchange-online--exchange_onlinepy-microsoft-graph-api)
- [License](#license)

---

## Features

| Tool | Platform | Bulk delete | Folder size audit | Largest messages | Authentication |
|------|----------|:-----------:|:-----------------:|:----------------:|----------------|
| `deleter.gs` | Gmail / Google Workspace | ✅ by Gmail search query (moves to Trash) | — | — | Google account (Apps Script permissions) |
| `exchange_ews.py` | Exchange Server on-premises (EWS) | ✅ empties a folder | ✅ | ✅ | Username + password |
| `exchange_online.py` | Exchange Online / Microsoft 365 (Graph API) | ✅ empties a folder | ✅ | ✅ | MSAL device-code flow (no stored credentials) |

---

## Prerequisites

**Gmail (`deleter.gs`)**
- A Google account and access to [Google Apps Script](https://script.google.com/). Nothing to install.

**Exchange tools (`exchange_ews.py`, `exchange_online.py`)**
- Python 3.9 or newer.
- Dependencies from `requirements.txt` (`exchangelib`, `requests`, `msal`):

```bash
git clone https://github.com/acosonic/Email-Deleters.git
cd Email-Deleters
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

- **EWS:** the EWS endpoint URL of your Exchange server (usually `https://mail.example.com/EWS/Exchange.asmx`) and an account with access to the mailbox.
- **Graph API:** an app registration in Microsoft Entra ID (Azure AD) — see [Azure app setup](#azure-app-setup).

---

## Safety warnings

> **⚠️ These tools delete email in bulk. Always test first.**

- **Test your query or folder before deleting.** Paste the Gmail query into the Gmail search box, or run `audit` / `biggest` on Exchange to see exactly what will be affected.
- **Gmail:** threads are moved to **Trash**. Gmail permanently deletes Trash after 30 days — empty Trash yourself if you need the space back sooner, and restore from Trash if you made a mistake.
- **Exchange (both tools):** in any folder other than *Deleted Items*, messages are **moved to Deleted Items**. When you run `delete` on *Deleted Items* itself, messages are **deleted from it**:
  - `exchange_ews.py` does a **hard delete** — the messages can't be recovered from Outlook.
  - `exchange_online.py` deletes through the Graph API; messages typically go to *Recoverable Items* and are kept only as long as your retention policy allows.
- `delete` asks you to type `yes` before it starts. `--yes` skips that prompt — use it only in scripts you have already tested.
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
| `delete` | `--folder NAME` (required), `--yes`, `--batch-size N` (default 100) | Deletes all messages from a folder; the folder itself is kept |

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
| `delete` | `--folder NAME` (required), `--yes`, `--batch-size N` (default 100) | Deletes all messages from a folder; the folder itself is kept |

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

## License

This project is licensed under the [MIT License](LICENSE) — © Aleksandar Pavić.
