#!/usr/bin/env python3
"""Extract unique contacts (email + optional first/last name) from a folder of
scraped Outlook messages and write them to a CSV that can be imported into
Google Sheets.

Usage:
    python extract_contacts.py <input_folder> [-o contacts.csv]

Supported message formats (auto-detected by extension):
    .eml    - RFC 822 messages (parsed with stdlib `email`)
    .msg    - Outlook binary messages (requires `pip install extract-msg`)
    .json   - JSON file or directory of JSON files. Recognized shapes:
              {"from": "...", "to": [...], "cc": [...], "bcc": [...]}
              {"headers": {"From": "...", "To": "..."}}
              or any nested dict/list - all string values are scanned for emails.
    .txt /  - Treated as plain text. Header lines (From:, To:, Cc:, Bcc:,
    .html     Reply-To:) are parsed for "Name <email>" pairs; the rest of
              the body is regex-scanned for bare addresses.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from email import message_from_binary_file, message_from_string, policy
from email.utils import getaddresses
from pathlib import Path

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
HEADER_FIELDS = ("from", "to", "cc", "bcc", "reply-to", "sender")
HEADER_LINE_RE = re.compile(
    r"^(From|To|Cc|Bcc|Reply-To|Sender):\s*(.+)$",
    re.IGNORECASE | re.MULTILINE,
)


def split_name(display_name: str) -> tuple[str, str]:
    """Best-effort split of a display name into (first, last).

    Handles "Last, First", quoted names, and falls back to first-token /
    everything-else. Returns ("", "") if nothing useful is present.
    """
    name = (display_name or "").strip().strip('"').strip("'")
    if not name or "@" in name:
        return "", ""
    if "," in name:
        last, _, first = name.partition(",")
        return first.strip(), last.strip()
    parts = name.split()
    if len(parts) == 1:
        return parts[0], ""
    return parts[0], " ".join(parts[1:])


def add_contact(contacts: dict, email: str, name: str = "") -> None:
    """Insert or upgrade a contact entry. Existing names are not overwritten
    with empty ones, but a previously-empty name will be filled in if a later
    occurrence has one."""
    if not email:
        return
    key = email.strip().lower()
    if not EMAIL_RE.fullmatch(key):
        return
    first, last = split_name(name)
    existing = contacts.get(key)
    if existing is None:
        contacts[key] = {"email": key, "first_name": first, "last_name": last}
        return
    if first and not existing["first_name"]:
        existing["first_name"] = first
    if last and not existing["last_name"]:
        existing["last_name"] = last


def harvest_addresses(raw_value: str, contacts: dict) -> None:
    """Parse a header value (possibly containing many addresses) and add each."""
    if not raw_value:
        return
    for name, addr in getaddresses([raw_value]):
        if addr:
            add_contact(contacts, addr, name)


def harvest_bare_emails(text: str, contacts: dict) -> None:
    for match in EMAIL_RE.findall(text or ""):
        add_contact(contacts, match)


def process_eml(path: Path, contacts: dict) -> None:
    with path.open("rb") as fh:
        msg = message_from_binary_file(fh, policy=policy.default)
    for field in HEADER_FIELDS:
        for value in msg.get_all(field, []):
            harvest_addresses(value, contacts)
    # Body may include forwarded/quoted addresses worth capturing.
    for part in msg.walk():
        if part.get_content_maintype() != "text":
            continue
        try:
            payload = part.get_content()
        except (LookupError, ValueError):
            payload = part.get_payload(decode=True)
            if isinstance(payload, bytes):
                payload = payload.decode("utf-8", errors="replace")
        if isinstance(payload, str):
            harvest_bare_emails(payload, contacts)


def process_msg(path: Path, contacts: dict) -> None:
    try:
        import extract_msg  # type: ignore
    except ImportError:
        print(
            f"  skipping {path.name}: install `extract-msg` to parse .msg files",
            file=sys.stderr,
        )
        return
    msg = extract_msg.Message(str(path))
    try:
        for value in (msg.sender, msg.to, msg.cc, msg.bcc):
            harvest_addresses(value or "", contacts)
        if msg.body:
            harvest_bare_emails(msg.body, contacts)
    finally:
        msg.close()


def process_json(path: Path, contacts: dict) -> None:
    try:
        data = json.loads(path.read_text(encoding="utf-8", errors="replace"))
    except json.JSONDecodeError as exc:
        print(f"  skipping {path.name}: invalid JSON ({exc})", file=sys.stderr)
        return
    walk_json(data, contacts)


def walk_json(node, contacts: dict) -> None:
    if isinstance(node, dict):
        for key, value in node.items():
            key_lower = str(key).lower()
            if key_lower in HEADER_FIELDS or key_lower in {
                "from_address",
                "to_address",
                "recipients",
                "sender_email",
                "torecipients",
                "ccrecipients",
                "bccrecipients",
                "replytorecipients",
            }:
                if isinstance(value, str):
                    harvest_addresses(value, contacts)
                elif isinstance(value, list):
                    for item in value:
                        if isinstance(item, str):
                            harvest_addresses(item, contacts)
                        elif isinstance(item, dict):
                            email = item.get("email") or item.get("address") or ""
                            name = item.get("name") or item.get("displayName") or ""
                            nested = item.get("emailAddress")
                            if not email and isinstance(nested, dict):
                                email = nested.get("address") or nested.get("email") or ""
                                name = name or nested.get("name") or nested.get("displayName") or ""
                            if email:
                                add_contact(contacts, email, name)
                            else:
                                walk_json(item, contacts)
                elif isinstance(value, dict):
                    email = value.get("email") or value.get("address") or ""
                    name = value.get("name") or value.get("displayName") or ""
                    nested = value.get("emailAddress")
                    if not email and isinstance(nested, dict):
                        email = nested.get("address") or nested.get("email") or ""
                        name = name or nested.get("name") or nested.get("displayName") or ""
                    if email:
                        add_contact(contacts, email, name)
                    else:
                        walk_json(value, contacts)
            else:
                walk_json(value, contacts)
    elif isinstance(node, list):
        for item in node:
            walk_json(item, contacts)
    elif isinstance(node, str):
        harvest_bare_emails(node, contacts)


def process_text(path: Path, contacts: dict) -> None:
    text = path.read_text(encoding="utf-8", errors="replace")
    # If it looks like a raw RFC 822 dump, hand it to the email parser first.
    if re.match(r"^(From|To|Subject|Date):", text, re.IGNORECASE | re.MULTILINE):
        msg = message_from_string(text)
        for field in HEADER_FIELDS:
            for value in msg.get_all(field, []):
                harvest_addresses(value, contacts)
    # Always scan header-like lines and bare addresses in the body.
    for match in HEADER_LINE_RE.finditer(text):
        harvest_addresses(match.group(2), contacts)
    harvest_bare_emails(text, contacts)


HANDLERS = {
    ".eml": process_eml,
    ".msg": process_msg,
    ".json": process_json,
    ".txt": process_text,
    ".html": process_text,
    ".htm": process_text,
}


def iter_message_files(root: Path):
    for path in root.rglob("*"):
        if path.is_file() and path.suffix.lower() in HANDLERS:
            yield path


def write_csv(contacts: dict, out_path: Path) -> None:
    rows = sorted(contacts.values(), key=lambda r: r["email"])
    with out_path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(["Email", "First Name", "Last Name"])
        for row in rows:
            writer.writerow([row["email"], row["first_name"], row["last_name"]])


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("folder", help="Folder containing scraped messages")
    parser.add_argument(
        "-o",
        "--output",
        default="contacts.csv",
        help="Output CSV path (default: contacts.csv)",
    )
    args = parser.parse_args(argv)

    root = Path(args.folder).expanduser().resolve()
    if not root.is_dir():
        parser.error(f"{root} is not a directory")

    contacts: dict = {}
    files = list(iter_message_files(root))
    if not files:
        print(f"No supported message files found under {root}", file=sys.stderr)
        return 1

    for path in files:
        handler = HANDLERS[path.suffix.lower()]
        try:
            handler(path, contacts)
        except Exception as exc:  # noqa: BLE001
            print(f"  error processing {path}: {exc}", file=sys.stderr)

    out_path = Path(args.output).expanduser().resolve()
    write_csv(contacts, out_path)
    print(
        f"Scanned {len(files)} files, wrote {len(contacts)} unique contacts to {out_path}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
