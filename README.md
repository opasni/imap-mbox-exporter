# IMAP Mail Archiver

Exports IMAP mailboxes to per-folder MBOX files using UID-based incremental sync.

## Features

- Incremental export by IMAP UID per folder
- Per-folder MBOX output files
- Crash-safe progress with per-folder state files
- Date filtering (`--since`, `--until`)
- Folder include/exclude regex filters
- Single-account mode and multi-account JSON mode
- Reads environment variables from `.env`

## Requirements

- Python 3.10+
- Package dependencies:
  - `python-dotenv`

Install dependencies:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install python-dotenv
```

## Configuration via .env

Create a `.env` file in the project root.

Single-account example:

```env
IMAP_HOST=imap.your-provider.tld
IMAP_USER=info@example.com
IMAP_PASS=your-password
```

Multi-account example (JSON file path):

```env
IMAP_HOST=imap.your-provider.tld
IMAP_ACCOUNTS=./accounts.json
```

## Accounts JSON Format

When using `IMAP_ACCOUNTS` or `--accounts`, provide a JSON array like this:

```json
[
  {
    "name": "info",
    "username": "info@example.com",
    "password": "secret-1"
  },
  {
    "name": "sales",
    "username": "sales@example.com",
    "password": "secret-2"
  }
]
```

Required keys per account:

- `name`
- `username`
- `password`

## Usage

### 1. Single account from .env

```bash
python3 imap_mbox_export.py --out ./archive
```

### 2. Single account with CLI args

```bash
python3 imap_mbox_export.py \
  --host imap.your-provider.tld \
  --user info@example.com \
  --password 'your-password' \
  --out ./archive
```

### 3. Multi-account via .env (`IMAP_ACCOUNTS`)

```bash
python3 imap_mbox_export.py --out ./archive
```

In this mode, output is grouped per account name:

- `./archive/<account-name>/<folder>.mbox`
- `./archive/<account-name>/state.json`

### 4. Multi-account via CLI

```bash
python3 imap_mbox_export.py \
  --host imap.your-provider.tld \
  --accounts ./accounts.json \
  --out ./archive
```

## Useful Options

- `--port 993` IMAP SSL port
- `--state <path>` custom state file path
- `--timeout <seconds>` socket timeout
- `--include-folder <regex>` include only matching folders (repeatable)
- `--exclude-folder <regex>` exclude matching folders (repeatable)
- `--skip-noselect` skip folders flagged `\\Noselect`
- `--since YYYY-MM-DD` include messages on/after date
- `--until YYYY-MM-DD` include messages before date
- `--chunk-size <n>` fetch batch size (default: 50)
- `--max-messages <n>` limit per folder
- `--dry-run` print actions without writing files
- `--verbose` verbose logs

## Notes

- If a folder's IMAP `UIDVALIDITY` changes, the script resets that folder's incremental cursor (`max_uid`) automatically.
- For reliability, state is saved after each folder export.
- If an IMAP abort occurs, the script reconnects once and retries the folder.
