#!/usr/bin/env python3
"""
IMAP → per-folder MBOX exporter (incremental, UID-based).

Key points:
- Uses IMAP UIDs (more stable than message sequence numbers). [3](https://runebook.dev/en/docs/python/library/imaplib/imaplib.IMAP4.fetch)
- Writes to mailbox.mbox with lock/unlock to reduce corruption risk. [2](https://docs.python.org/3/library/mailbox.html)
- Stores state in JSON (uidvalidity + max_uid per folder).
"""

from __future__ import annotations

import argparse
import calendar
import email
import imaplib
import json
import os
import re
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime
from email.policy import default as email_policy
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

import mailbox
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# -----------------------------
# Helpers / parsing
# -----------------------------

LIST_RE = re.compile(r'^\((?P<flags>[^)]*)\)\s+"(?P<delim>[^"]+)"\s+(?P<name>.+)$')


def log(msg: str, verbose: bool = False) -> None:
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"{ts} {msg}", file=sys.stderr if verbose else sys.stdout)


def safe_filename(name: str) -> str:
    # Keep it readable and filesystem-safe
    name = name.strip().strip('"')
    name = re.sub(r"[^\w.\-]+", "_", name, flags=re.UNICODE)
    return name.strip("_") or "INBOX"


def parse_list_line(raw: bytes) -> Tuple[str, str, str]:
    """
    Parse a single IMAP LIST response line.

    Note: imaplib returns raw bytes and parsing can be fiddly. [4](https://runebook.dev/en/docs/python/library/imaplib/imaplib.IMAP4.list)
    """
    s = raw.decode("utf-8", errors="replace").strip()
    m = LIST_RE.match(s)
    if not m:
        # Fallback: take last token as name
        # Example: ... "/" "INBOX"
        parts = s.rsplit(" ", 1)
        name = parts[-1].strip().strip('"')
        flags = ""
        delim = "/"
        return flags, delim, name
    flags = m.group("flags")
    delim = m.group("delim")
    name = m.group("name").strip()
    # name may be quoted or literal; strip outer quotes if present
    if name.startswith('"') and name.endswith('"'):
        name = name[1:-1]
    return flags, delim, name


def imap_date(d: date) -> str:
    # IMAP date format: 01-Jan-2026 (English month abbreviations)
    # Use calendar month abbreviation to avoid locale issues
    mon = calendar.month_abbr[d.month]
    return f"{d.day:02d}-{mon}-{d.year}"


def compile_folder_filters(
    includes: List[str], excludes: List[str]
) -> Tuple[List[re.Pattern], List[re.Pattern]]:
    inc = [re.compile(p) for p in includes] if includes else []
    exc = [re.compile(p) for p in excludes] if excludes else []
    return inc, exc


def folder_allowed(folder: str, inc: List[re.Pattern], exc: List[re.Pattern]) -> bool:
    if inc and not any(p.search(folder) for p in inc):
        return False
    if exc and any(p.search(folder) for p in exc):
        return False
    return True


# -----------------------------
# State
# -----------------------------


@dataclass
class FolderState:
    uidvalidity: Optional[int] = None
    max_uid: int = 0  # highest UID exported


@dataclass
class State:
    folders: Dict[str, FolderState]


def load_state(path: Path) -> State:
    if not path.exists():
        return State(folders={})
    data = json.loads(path.read_text(encoding="utf-8"))
    folders: Dict[str, FolderState] = {}
    for folder, fs in data.get("folders", {}).items():
        folders[folder] = FolderState(
            uidvalidity=fs.get("uidvalidity"),
            max_uid=int(fs.get("max_uid", 0)),
        )
    return State(folders=folders)


def save_state(path: Path, state: State) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    data = {
        "saved_at": datetime.utcnow().isoformat() + "Z",
        "folders": {
            folder: {"uidvalidity": fs.uidvalidity, "max_uid": fs.max_uid}
            for folder, fs in state.folders.items()
        },
    }
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")


# -----------------------------
# IMAP operations
# -----------------------------


def connect(
    host: str,
    port: int,
    user: str,
    password: str,
    timeout: Optional[float],
    verbose: bool,
) -> imaplib.IMAP4:
    # IMAP4_SSL is the standard SSL client. [1](https://docs.python.org/3/library/imaplib.html)
    if timeout is not None:
        imaplib.IMAP4_SSL._create_socket = staticmethod(  # type: ignore[attr-defined]
            lambda self, timeout=timeout: imaplib.IMAP4._create_socket(self, timeout=timeout)  # type: ignore
        )
    M = imaplib.IMAP4_SSL(host, port)
    typ, _ = M.login(user, password)
    if typ != "OK":
        raise RuntimeError("IMAP login failed")
    log("[ok] connected", verbose)
    return M


def list_folders(M: imaplib.IMAP4, verbose: bool) -> List[Tuple[str, str]]:
    typ, data = M.list()
    if typ != "OK" or data is None:
        raise RuntimeError("IMAP LIST failed")
    out: List[Tuple[str, str]] = []
    for line in data:
        if not line:
            continue
        # imaplib may return bytes, tuple, or memoryview
        if isinstance(line, (bytes, bytearray, memoryview)):
            raw = bytes(line)
        elif isinstance(line, tuple) and isinstance(
            line[0], (bytes, bytearray, memoryview)
        ):
            raw = bytes(line[0])
        else:
            continue  # skip unknown types
        flags, _, name = parse_list_line(raw)
        out.append((flags, name))
    log(f"[ok] listed {len(out)} folders", verbose)
    return out


def select_folder(M: imaplib.IMAP4, folder: str, verbose: bool) -> None:
    typ, _ = M.select(f'"{folder}"', readonly=True)
    if typ != "OK":
        raise RuntimeError(f"Cannot select folder: {folder}")
    log(f"[ok] selected: {folder}", verbose)


def get_uidvalidity(M: imaplib.IMAP4) -> Optional[int]:
    # After SELECT, server may return UIDVALIDITY in response codes.
    # imaplib exposes it in M.response('UIDVALIDITY') on some servers,
    # but it’s not guaranteed. We'll try best-effort.
    try:
        typ, vals = M.response("UIDVALIDITY")
        if typ == "OK" and vals and vals:
            return int(vals[0])
    except Exception:
        pass
    return None


def build_search_criteria(since: Optional[date], until: Optional[date]) -> List[str]:
    crit: List[str] = ["ALL"]
    if since:
        crit += ["SINCE", imap_date(since)]
    if until:
        # IMAP BEFORE is strictly earlier than date
        crit += ["BEFORE", imap_date(until)]
    return crit


def uid_search(M: imaplib.IMAP4, criteria: List[str]) -> List[int]:
    # Using UID SEARCH gives UIDs back. [3](https://runebook.dev/en/docs/python/library/imaplib/imaplib.IMAP4.fetch)
    typ, data = M.uid("search", *criteria)
    if typ != "OK" or not data or not data[0]:
        return []
    return [int(x) for x in data[0].split()]


def uid_fetch_rfc822(M: imaplib.IMAP4, uid: int) -> Optional[bytes]:
    typ, data = M.uid("fetch", str(uid), "(RFC822)")
    if typ != "OK" or not data:
        return None
    # fetch response structures can vary; commonly data[0][1] is the raw bytes. [5](https://stackoverflow.com/questions/2230037/how-to-fetch-an-email-body-using-imaplib-in-python)
    first = data[0]
    if isinstance(first, tuple) and len(first) >= 2:
        return first[1]
    return None


# -----------------------------
# Export logic
# -----------------------------


def export_folder(
    M: imaplib.IMAP4,
    folder: str,
    out_dir: Path,
    state: State,
    since: Optional[date],
    until: Optional[date],
    chunk_size: int,
    max_messages: Optional[int],
    dry_run: bool,
    verbose: bool,
) -> None:
    select_folder(M, folder, verbose)
    uidvalidity = get_uidvalidity(M)

    fs = state.folders.get(folder) or FolderState()
    # If UIDVALIDITY changed, our stored max_uid may be meaningless.
    # In that case, reset incremental baseline (best-effort).
    if (
        fs.uidvalidity is not None
        and uidvalidity is not None
        and fs.uidvalidity != uidvalidity
    ):
        log(
            f"[warn] UIDVALIDITY changed for {folder}; resetting max_uid (was {fs.max_uid})",
            verbose,
        )
        fs.max_uid = 0
    fs.uidvalidity = uidvalidity

    criteria = build_search_criteria(since, until)
    uids = uid_search(M, criteria)
    if not uids:
        log(f"[skip] {folder}: no messages matching criteria", verbose)
        state.folders[folder] = fs
        return

    # Incremental: only export UIDs greater than stored max_uid
    uids = [u for u in uids if u > fs.max_uid]
    if not uids:
        log(f"[skip] {folder}: nothing new (max_uid={fs.max_uid})", verbose)
        state.folders[folder] = fs
        return

    if max_messages is not None:
        uids = uids[:max_messages]

    mbox_path = out_dir / f"{safe_filename(folder)}.mbox"
    out_dir.mkdir(parents=True, exist_ok=True)

    log(f"[run] {folder}: exporting {len(uids)} message(s) → {mbox_path}", verbose)

    if dry_run:
        # Don't touch files or state
        return

    mbox = mailbox.mbox(mbox_path)
    # mailbox docs: lock before modifying single-file formats. [2](https://docs.python.org/3/library/mailbox.html)
    mbox.lock()
    try:
        exported = 0
        # Fetch in small batches (IMAP servers sometimes dislike huge fetches)
        for i in range(0, len(uids), chunk_size):
            batch = uids[i : i + chunk_size]
            for uid in batch:
                raw = uid_fetch_rfc822(M, uid)
                if raw is None:
                    log(f"[warn] {folder}: failed to fetch uid={uid}", verbose)
                    continue

                # Parse into email.message.Message, preserving full content
                msg = email.message_from_bytes(raw, policy=email_policy)

                mbox.add(msg)
                exported += 1

                # Update max_uid progressively so we can resume after crashes
                if uid > fs.max_uid:
                    fs.max_uid = uid

            mbox.flush()
            # Persist state periodically
            state.folders[folder] = fs

        log(f"[ok] {folder}: exported {exported} (new max_uid={fs.max_uid})", verbose)

    finally:
        mbox.unlock()
        mbox.close()
        state.folders[folder] = fs


def main() -> int:
    ap = argparse.ArgumentParser(
        prog="imap_mbox_export.py",
        description=(
            "Export IMAP folders to per-folder MBOX files "
            "(incremental UID-based, supports single and multi-account mode)."
        ),
    )
    ap.add_argument(
        "--host",
        default=None,
        help="IMAP host (or set IMAP_HOST in .env)",
    )
    ap.add_argument(
        "--port", type=int, default=993, help="IMAP SSL port (default: 993)"
    )
    ap.add_argument(
        "--user",
        default=None,
        help="IMAP username/email (or set IMAP_USER in .env)",
    )
    ap.add_argument(
        "--password",
        default=None,
        help="IMAP password (or set IMAP_PASS in .env)",
    )
    ap.add_argument(
        "--accounts",
        default=None,
        help=(
            "Path to accounts JSON file with name/username/password entries "
            "(or set IMAP_ACCOUNTS in .env)"
        ),
    )
    ap.add_argument(
        "--out",
        default="./imap-archive",
        help="Output directory (default: ./imap-archive)",
    )
    ap.add_argument(
        "--state", default=None, help="State JSON path (default: <out>/state.json)"
    )
    ap.add_argument(
        "--timeout", type=float, default=None, help="Socket timeout seconds (optional)"
    )
    ap.add_argument(
        "--include-folder",
        action="append",
        default=[],
        help="Regex; only include matching folders (repeatable)",
    )
    ap.add_argument(
        "--exclude-folder",
        action="append",
        default=[],
        help="Regex; exclude matching folders (repeatable)",
    )
    ap.add_argument(
        "--skip-noselect",
        action="store_true",
        help="Skip folders flagged as \\Noselect",
    )
    ap.add_argument(
        "--since",
        default=None,
        help="Date lower bound (YYYY-MM-DD), mapped to IMAP SINCE",
    )
    ap.add_argument(
        "--until",
        default=None,
        help="Date upper bound (YYYY-MM-DD), mapped to IMAP BEFORE",
    )
    ap.add_argument(
        "--chunk-size", type=int, default=50, help="Fetch batch size (default: 50)"
    )
    ap.add_argument(
        "--max-messages",
        type=int,
        default=None,
        help="Limit messages per folder (optional)",
    )
    ap.add_argument(
        "--dry-run",
        action="store_true",
        help="Show what would be exported without writing files",
    )
    ap.add_argument("--verbose", action="store_true", help="Verbose logging")

    args = ap.parse_args()

    host = args.host or os.getenv("IMAP_HOST")
    if not host:
        print("ERROR: provide --host or set IMAP_HOST", file=sys.stderr)
        return 2

    accounts_fp = args.accounts or os.getenv("IMAP_ACCOUNTS")
    accounts = None
    if accounts_fp:
        with open(accounts_fp, encoding="utf-8") as f:
            accounts = json.load(f)
        if not isinstance(accounts, list):
            print(
                "ERROR: accounts JSON must be a list of account objects",
                file=sys.stderr,
            )
            return 2
        for i, acc in enumerate(accounts):
            if not isinstance(acc, dict):
                print(f"ERROR: accounts[{i}] must be an object", file=sys.stderr)
                return 2
            missing = [k for k in ("name", "username", "password") if k not in acc]
            if missing:
                print(
                    f"ERROR: accounts[{i}] missing key(s): {', '.join(missing)}",
                    file=sys.stderr,
                )
                return 2

    user = args.user or os.getenv("IMAP_USER")
    if not user and not accounts:
        print("ERROR: provide --user or set IMAP_USER", file=sys.stderr)
        return 2

    password = args.password or os.getenv("IMAP_PASS")
    if not password and not accounts:
        # Avoid prompting to keep script non-interactive by default
        print("ERROR: provide --password or set IMAP_PASS", file=sys.stderr)
        return 2

    if not accounts:
        # Defensive: ensure user/password are not None
        if not user or not password:
            print(
                "ERROR: provide --user/--password or set IMAP_USER/IMAP_PASS",
                file=sys.stderr,
            )
            return 2
        accounts = [
            {"name": str(user), "username": str(user), "password": str(password)}
        ]

    for acc in accounts:
        if not acc or not all(k in acc for k in ("name", "username", "password")):
            print(
                f"ERROR: account entry missing required keys (name, username, password): {acc}",
                file=sys.stderr,
            )
            continue
        print(f"\n=== Processing account: {acc['name']} ({acc['username']}) ===\n")
        user = str(acc["username"])
        password = str(acc["password"])
        out_dir = Path(str(args.out), str(acc["name"]))
        state_path = Path(args.state) if args.state else (out_dir / "state.json")

        since = datetime.strptime(args.since, "%Y-%m-%d").date() if args.since else None
        until = datetime.strptime(args.until, "%Y-%m-%d").date() if args.until else None

        inc, exc = compile_folder_filters(args.include_folder, args.exclude_folder)

        state = load_state(state_path)

        M = None
        try:
            M = connect(
                str(host), args.port, user, password, args.timeout, args.verbose
            )

            folders = list_folders(M, args.verbose)
            for flags, folder in folders:
                if args.skip_noselect and "\\Noselect" in flags:
                    log(f"[skip] {folder}: flagged \\Noselect", args.verbose)
                    continue

                if not folder_allowed(folder, inc, exc):
                    log(f"[skip] {folder}: filtered", args.verbose)
                    continue

                try:
                    export_folder(
                        M=M,
                        folder=folder,
                        out_dir=out_dir,
                        state=state,
                        since=since,
                        until=until,
                        chunk_size=max(1, args.chunk_size),
                        max_messages=args.max_messages,
                        dry_run=args.dry_run,
                        verbose=args.verbose,
                    )
                    # Save state after each folder for resilience
                    if not args.dry_run:
                        save_state(state_path, state)
                except imaplib.IMAP4.abort:
                    # Server dropped us; try one reconnect attempt
                    log("[warn] IMAP abort; reconnecting once…", args.verbose)
                    try:
                        if M:
                            try:
                                M.logout()
                            except Exception:
                                pass
                        time.sleep(1)
                        M = connect(
                            str(host),
                            args.port,
                            user,
                            password,
                            args.timeout,
                            args.verbose,
                        )
                        # retry folder once
                        export_folder(
                            M=M,
                            folder=folder,
                            out_dir=out_dir,
                            state=state,
                            since=since,
                            until=until,
                            chunk_size=max(1, args.chunk_size),
                            max_messages=args.max_messages,
                            dry_run=args.dry_run,
                            verbose=args.verbose,
                        )
                        if not args.dry_run:
                            save_state(state_path, state)
                    except Exception as e:
                        log(f"[error] reconnect failed for {folder}: {e}", True)
                except Exception as e:
                    log(f"[error] {folder}: {e}", True)

            log("[done] export complete", args.verbose)

        finally:
            if M:
                try:
                    M.logout()
                except Exception:
                    pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
