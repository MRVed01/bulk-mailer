#!/usr/bin/env python3
"""Bulk email sender with strict Excel (.xlsx) / CSV row binding and audit logging."""

from __future__ import annotations

import argparse
import csv
import html
import mimetypes
import os
import re
import smtplib
import ssl
import sys
import time
from datetime import datetime, timezone
from email.message import EmailMessage
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set, Tuple

from extractor import (
    RecipientRecord,
    export_clean_csv,
    export_issues_csv,
    extract_recipients,
    list_excel_sheets,
    print_extraction_summary,
)

VAR_RE = re.compile(r"\{\{\s*([a-zA-Z0-9_]+)\s*\}\}")
LOG_HEADERS = [
    "timestamp",
    "sheet",
    "row_number",
    "row_hash",
    "email",
    "name",
    "subject",
    "status",
    "detail",
]


def load_dotenv(path: Path) -> None:
    """Load simple KEY=VALUE pairs from a .env file into os.environ (without overwriting)."""
    if not path.is_file():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
            value = value[1:-1]
        os.environ.setdefault(key, value)


def sanitize_header(value: str) -> str:
    """Prevent SMTP header injection by stripping CR/LF characters."""
    return value.replace("\r", " ").replace("\n", " ").strip()


def find_template_vars(*templates: Optional[str]) -> Set[str]:
    """Return all {{variable}} names referenced across the given templates."""
    found: Set[str] = set()
    for tpl in templates:
        if tpl:
            found.update(VAR_RE.findall(tpl))
    return found


def render_template(
    template: str,
    variables: Dict[str, str],
    escape_html: bool = False,
) -> str:
    """Replace {{var}} placeholders using exact row values (optionally HTML-escaped)."""
    def _replace(match: re.Match[str]) -> str:
        key = match.group(1)
        if key not in variables:
            return match.group(0)
        val = variables[key]
        return html.escape(val, quote=True) if escape_html else val

    return VAR_RE.sub(_replace, template)


def load_suppression_list(path: Optional[Path]) -> Set[str]:
    """Load lowercase emails to skip from a plain-text file (one email per line)."""
    if not path or not path.is_file():
        return set()
    emails: Set[str] = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        entry = line.strip().lower()
        if entry and not entry.startswith("#"):
            emails.add(entry)
    return emails


def load_sent_log(log_path: Path) -> Dict[str, str]:
    """Return {lowercase_email: row_hash} for all rows logged as 'sent'."""
    if not log_path.is_file():
        return {}
    sent: Dict[str, str] = {}
    with log_path.open("r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            if row.get("status") == "sent" and row.get("email"):
                sent[row["email"].strip().lower()] = (row.get("row_hash") or "").strip()
    return sent


def append_log(
    log_path: Path,
    record: RecipientRecord,
    subject: str,
    status: str,
    detail: str = "",
) -> None:
    """Append an audited send attempt record to the CSV log."""
    file_exists = log_path.is_file()
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(LOG_HEADERS)
        writer.writerow([
            datetime.now(timezone.utc).isoformat(timespec="seconds"),
            record.sheet,
            record.row_number,
            record.row_hash,
            record.email,
            record.name,
            sanitize_header(subject),
            status,
            detail,
        ])


def build_message(
    sender: str,
    sender_name: Optional[str],
    recipient: str,
    subject: str,
    text_body: str,
    html_body: Optional[str],
    reply_to: Optional[str],
    unsubscribe_url: Optional[str],
    attachments: List[Tuple[str, bytes, str, str]],
) -> EmailMessage:
    """Construct an EmailMessage with optional HTML alternative and attachments."""
    msg = EmailMessage()
    clean_sender = sanitize_header(sender)
    clean_sender_name = sanitize_header(sender_name) if sender_name else None
    msg["From"] = f"{clean_sender_name} <{clean_sender}>" if clean_sender_name else clean_sender
    msg["To"] = sanitize_header(recipient)
    msg["Subject"] = sanitize_header(subject)
    if reply_to:
        msg["Reply-To"] = sanitize_header(reply_to)
    if unsubscribe_url:
        msg["List-Unsubscribe"] = f"<{sanitize_header(unsubscribe_url)}>"

    msg.set_content(text_body)
    if html_body:
        msg.add_alternative(html_body, subtype="html")

    for filename, data, maintype, subtype in attachments:
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)

    return msg


def load_attachments(paths: Iterable[str]) -> List[Tuple[str, bytes, str, str]]:
    """Read attachment files and detect MIME types."""
    loaded: List[Tuple[str, bytes, str, str]] = []
    for raw_path in paths:
        p = Path(raw_path)
        if not p.is_file():
            raise FileNotFoundError(f"Attachment not found: {p}")
        ctype, encoding = mimetypes.guess_type(str(p))
        if ctype is None or encoding is not None:
            ctype = "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        loaded.append((p.name, p.read_bytes(), maintype, subtype))
    return loaded


def connect_smtp(
    host: str,
    port: int,
    username: str,
    password: str,
    use_ssl: bool,
    timeout: int = 30,
) -> smtplib.SMTP:
    """Open and authenticate an SMTP connection (SSL or STARTTLS)."""
    context = ssl.create_default_context()
    if use_ssl:
        server: smtplib.SMTP = smtplib.SMTP_SSL(host, port, timeout=timeout, context=context)
    else:
        server = smtplib.SMTP(host, port, timeout=timeout)
        server.ehlo()
        server.starttls(context=context)
        server.ehlo()
    if username and password:
        server.login(username, password)
    return server


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Send personalized bulk emails from Excel (.xlsx) or CSV via SMTP."
    )
    source = parser.add_mutually_exclusive_group(required=False)
    source.add_argument("--excel", help="Path to Excel (.xlsx) database file.")
    source.add_argument("--csv", help="Path to CSV database file.")

    parser.add_argument("--list-sheets", action="store_true", help="List sheets in --excel and exit.")
    parser.add_argument("--sheet", help="Excel sheet name to extract (default: first sheet).")
    parser.add_argument("--header-row", type=int, help="1-based Excel header row number.")
    parser.add_argument(
        "--email-column", help="Email column name or Excel letter (auto-detected if omitted)."
    )
    parser.add_argument(
        "--name-column", help="Name column name or Excel letter (auto-detected if omitted)."
    )
    parser.add_argument(
        "--default-name",
        help="Fallback value for {{name}} when a row's name cell is blank.",
    )
    parser.add_argument(
        "--skip-missing-name",
        action="store_true",
        help="Skip recipients whose {{name}} is empty when templates use {{name}}.",
    )
    parser.add_argument(
        "--allow-conflicts",
        action="store_true",
        help="Allow duplicate emails with different names (keeps first row).",
    )
    parser.add_argument("--export-clean", help="Export validated snapshot to CSV before sending.")
    parser.add_argument("--export-issues", help="Export extraction issues report to CSV.")

    parser.add_argument("--subject", help="Email subject (supports {{var}} placeholders).")
    parser.add_argument("--text", help="Path to plain-text body template.")
    parser.add_argument("--html", help="Optional path to HTML body template.")
    parser.add_argument(
        "--attach", action="append", default=[], help="File path to attach (repeatable)."
    )
    parser.add_argument("--suppression", help="Path to suppression/unsubscribe email list.")
    parser.add_argument(
        "--log", default="sent_log.csv", help="Path to audited send log CSV (default: sent_log.csv)."
    )
    parser.add_argument(
        "--resume", action="store_true", help="Skip recipients already logged as 'sent' in --log."
    )
    parser.add_argument(
        "--delay", type=float, default=1.5, help="Seconds to wait between emails (default: 1.5)."
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=50,
        help="Reconnect and pause after this many emails (default: 50).",
    )
    parser.add_argument(
        "--batch-pause",
        type=float,
        default=10.0,
        help="Seconds to pause between batches (default: 10.0).",
    )
    parser.add_argument(
        "--retries", type=int, default=2, help="Retries per recipient on transient errors (default: 2)."
    )
    parser.add_argument("--limit", type=int, help="Maximum number of emails to send in this run.")
    parser.add_argument(
        "--dry-run", action="store_true", help="Preview extracted & rendered emails without sending."
    )
    parser.add_argument(
        "--check-smtp", action="store_true", help="Verify SMTP credentials and exit without sending."
    )
    parser.add_argument(
        "--yes", action="store_true", help="Skip interactive confirmation before live sending."
    )
    parser.add_argument("--env", default=".env", help="Path to .env config file (default: .env).")
    return parser.parse_args()


def _validate_smtp_env() -> Tuple[str, int, str, str, bool, str, Optional[str], Optional[str], Optional[str]]:
    smtp_host = os.getenv("SMTP_HOST", "").strip()
    smtp_port = int(os.getenv("SMTP_PORT", "587").strip())
    smtp_user = os.getenv("SMTP_USER", "").strip()
    smtp_pass = os.getenv("SMTP_PASS", "").strip()
    smtp_ssl = os.getenv("SMTP_USE_SSL", "false").strip().lower() in ("1", "true", "yes")
    sender_email = os.getenv("SENDER_EMAIL", smtp_user).strip()
    sender_name = os.getenv("SENDER_NAME", "").strip() or None
    reply_to = os.getenv("REPLY_TO", "").strip() or None
    unsubscribe_url_tpl = os.getenv("UNSUBSCRIBE_URL", "").strip() or None
    return (
        smtp_host,
        smtp_port,
        smtp_user,
        smtp_pass,
        smtp_ssl,
        sender_email,
        sender_name,
        reply_to,
        unsubscribe_url_tpl,
    )


def main() -> int:
    args = parse_args()
    load_dotenv(Path(args.env))

    (
        smtp_host,
        smtp_port,
        smtp_user,
        smtp_pass,
        smtp_ssl,
        sender_email,
        sender_name,
        reply_to,
        unsubscribe_url_tpl,
    ) = _validate_smtp_env()

    if args.check_smtp:
        if not smtp_host or not sender_email:
            print("Error: SMTP_HOST and SENDER_EMAIL must be set in .env.", file=sys.stderr)
            return 1
        try:
            srv = connect_smtp(smtp_host, smtp_port, smtp_user, smtp_pass, smtp_ssl)
            srv.quit()
            print(f"SMTP check OK: connected and authenticated to {smtp_host}:{smtp_port} as {sender_email}.")
            return 0
        except Exception as exc:
            print(f"SMTP check FAILED: {exc}", file=sys.stderr)
            return 1

    db_path_str = args.excel or args.csv
    if not db_path_str:
        print("Error: Provide --excel <file.xlsx> or --csv <file.csv> (or --check-smtp).", file=sys.stderr)
        return 1
    db_path = Path(db_path_str)

    if args.list_sheets:
        for idx, name in enumerate(list_excel_sheets(db_path), start=1):
            print(f"{idx}. {name}")
        return 0

    if not args.subject or not args.text:
        print("Error: --subject and --text are required.", file=sys.stderr)
        return 1

    if not args.dry_run and (not smtp_host or not sender_email):
        print("Error: Missing SMTP_HOST or SENDER_EMAIL in .env.", file=sys.stderr)
        print("Copy .env.example to .env and fill in your SMTP credentials.", file=sys.stderr)
        return 1

    text_template = Path(args.text).read_text(encoding="utf-8")
    html_template = Path(args.html).read_text(encoding="utf-8") if args.html else None
    attachments = load_attachments(args.attach)

    # Extract with strict Excel cell-coordinate binding
    extraction = extract_recipients(
        path=db_path,
        sheet_name=args.sheet,
        header_row=args.header_row,
        email_column=args.email_column,
        name_column=args.name_column,
        allow_conflicts=args.allow_conflicts,
    )
    print_extraction_summary(extraction, sample_count=5)

    if args.export_clean:
        export_clean_csv(extraction, Path(args.export_clean))
        print(f"Exported clean snapshot -> {args.export_clean}")
    if args.export_issues:
        export_issues_csv(extraction, Path(args.export_issues))
        print(f"Exported issues report -> {args.export_issues}")

    # Hard stop on conflicting duplicate emails (same email, different names)
    conflicts = [iss for iss in extraction.issues if iss.kind == "CONFLICT"]
    if conflicts and not args.allow_conflicts:
        print(
            f"\nBLOCKED: Found {len(conflicts)} CONFLICT issue(s) where the same email maps to different names. "
            "Fix them in your Excel sheet or pass --allow-conflicts to override.",
            file=sys.stderr,
        )
        return 2

    # Pre-flight check: ensure every {{var}} referenced in templates exists in the database
    required_vars = find_template_vars(args.subject, text_template, html_template, unsubscribe_url_tpl)
    available_vars = set(extraction.headers) | {"email", "name"}
    missing_vars = sorted(v for v in required_vars if v not in available_vars)
    if missing_vars:
        print(
            f"\nERROR: Template references unknown variable(s): {', '.join('{{' + v + '}}' for v in missing_vars)}\n"
            f"Available variables from database: {', '.join('{{' + h + '}}' for h in sorted(available_vars))}",
            file=sys.stderr,
        )
        return 1

    uses_name = "name" in required_vars
    suppressed = load_suppression_list(Path(args.suppression) if args.suppression else None)
    log_path = Path(args.log)
    already_sent = load_sent_log(log_path) if args.resume else {}

    queue: List[RecipientRecord] = []
    skipped = 0

    for rec in extraction.records:
        if rec.email in suppressed:
            print(f"[SKIP] Suppressed (row {rec.row_number}): {rec.email}")
            skipped += 1
            continue
        if rec.email in already_sent:
            prev_hash = already_sent[rec.email]
            if prev_hash and prev_hash != rec.row_hash:
                print(
                    f"[WARN] Row hash changed since prior send for {rec.email} "
                    f"(was {prev_hash}, now {rec.row_hash}) — skipping due to --resume."
                )
            else:
                print(f"[SKIP] Already sent (resume, row {rec.row_number}): {rec.email}")
            skipped += 1
            continue
        if uses_name and not rec.name:
            if args.skip_missing_name:
                print(f"[SKIP] Missing {{{{name}}}} (row {rec.row_number}): {rec.email}")
                skipped += 1
                continue
            if args.default_name is not None:
                fields_copy = dict(rec.fields)
                fields_copy["name"] = args.default_name
                rec = RecipientRecord(
                    sheet=rec.sheet,
                    row_number=rec.row_number,
                    email=rec.email,
                    name=args.default_name,
                    fields=fields_copy,
                    row_hash=rec.row_hash,
                )
        queue.append(rec)

    if args.limit is not None:
        queue = queue[: max(args.limit, 0)]

    print(f"\nReady to process {len(queue)} recipient(s) ({skipped} skipped).")
    if not queue:
        return 0

    if args.dry_run:
        print("\n--- DRY RUN PREVIEW (zero emails sent) ---")
        for i, rec in enumerate(queue, start=1):
            subject = render_template(args.subject, rec.fields)
            text_body = render_template(text_template, rec.fields)
            unresolved = VAR_RE.findall(subject + "\n" + text_body)
            status = f"UNRESOLVED={unresolved}" if unresolved else "OK"
            first_line = text_body.strip().splitlines()[0] if text_body.strip() else ""
            print(
                f"[{i}/{len(queue)}] row {rec.row_number:>4} [{rec.row_hash}] | "
                f"To: {rec.email} | Name: {rec.name!r} | Subject: {subject} | "
                f"Body[0]: {first_line[:60]} | {status}"
            )
        print("--- END DRY RUN ---")
        return 0

    if not args.yes:
        reply = input(
            f"\nSend {len(queue)} email(s) from '{sender_email}' using sheet '{extraction.sheet_name}'? [y/N]: "
        ).strip().lower()
        if reply not in ("y", "yes"):
            print("Aborted by user. No emails sent.")
            return 0

    server: Optional[smtplib.SMTP] = None
    sent_count = 0
    failed_count = 0

    try:
        for i, rec in enumerate(queue, start=1):
            subject = render_template(args.subject, rec.fields)
            text_body = render_template(text_template, rec.fields)
            html_body = render_template(html_template, rec.fields, escape_html=True) if html_template else None
            unsub_url = render_template(unsubscribe_url_tpl, rec.fields) if unsubscribe_url_tpl else None

            # Final safety guard: never send literal {{placeholders}}
            leftover = VAR_RE.findall(subject + "\n" + text_body + "\n" + (html_body or ""))
            if leftover:
                detail = f"Unresolved placeholder(s): {sorted(set(leftover))}"
                failed_count += 1
                append_log(log_path, rec, subject, "failed", detail)
                print(
                    f"[{i}/{len(queue)}] BLOCKED row {rec.row_number} -> {rec.email} ({detail})",
                    file=sys.stderr,
                )
                continue

            msg = build_message(
                sender=sender_email,
                sender_name=sender_name,
                recipient=rec.email,
                subject=subject,
                text_body=text_body,
                html_body=html_body,
                reply_to=reply_to,
                unsubscribe_url=unsub_url,
                attachments=attachments,
            )

            delivered = False
            last_error = ""

            for attempt in range(1, args.retries + 2):
                try:
                    if server is None:
                        server = connect_smtp(
                            smtp_host, smtp_port, smtp_user, smtp_pass, smtp_ssl
                        )
                    server.send_message(msg)
                    delivered = True
                    break
                except (smtplib.SMTPServerDisconnected, smtplib.SMTPConnectError, OSError) as exc:
                    last_error = str(exc)
                    server = None
                    if attempt <= args.retries:
                        wait = 2 ** attempt
                        print(f"[RETRY {attempt}] row {rec.row_number} {rec.email}: {last_error} ({wait}s)")
                        time.sleep(wait)
                except smtplib.SMTPException as exc:
                    last_error = str(exc)
                    if attempt <= args.retries:
                        wait = 2 ** attempt
                        print(f"[RETRY {attempt}] row {rec.row_number} {rec.email}: {last_error} ({wait}s)")
                        time.sleep(wait)
                    else:
                        break

            if delivered:
                sent_count += 1
                append_log(log_path, rec, subject, "sent")
                print(f"[{i}/{len(queue)}] SENT row {rec.row_number:>4} [{rec.row_hash}] -> {rec.email} ({rec.name})")
            else:
                failed_count += 1
                append_log(log_path, rec, subject, "failed", last_error)
                print(
                    f"[{i}/{len(queue)}] FAILED row {rec.row_number:>4} -> {rec.email} ({last_error})",
                    file=sys.stderr,
                )

            if i < len(queue):
                if args.batch_size > 0 and i % args.batch_size == 0:
                    print(f"Batch complete. Pausing {args.batch_pause}s and resetting SMTP connection...")
                    if server is not None:
                        try:
                            server.quit()
                        except smtplib.SMTPException:
                            pass
                        server = None
                    time.sleep(args.batch_pause)
                elif args.delay > 0:
                    time.sleep(args.delay)
    except KeyboardInterrupt:
        print("\nInterrupted by user. Progress saved to log; re-run with --resume.")
    finally:
        if server is not None:
            try:
                server.quit()
            except smtplib.SMTPException:
                pass

    print(f"\nDone. Sent: {sent_count}, Failed: {failed_count}, Skipped: {skipped}")
    print(f"Audit log: {log_path}")
    return 0 if failed_count == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
