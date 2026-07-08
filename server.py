#!/usr/bin/env python3
"""
iCloud Mail MCP Server

Provides tools to read and send emails from an Apple iCloud Mail account
(addresses ending in @icloud.com, @me.com, @mac.com) using IMAP for reading
and SMTP for sending.

Setup:
    1. Generate an Apple app-specific password at appleid.apple.com
       → Sign-In and Security → App-Specific Passwords
    2. Set environment variables:
       ICLOUD_EMAIL=your@me.com
       ICLOUD_APP_PASSWORD=xxxx-xxxx-xxxx-xxxx
    3. Run: python server.py
"""

import os
import json
import imaplib
import smtplib
import asyncio
import email as email_lib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.header import decode_header
from typing import Optional, List
from pydantic import BaseModel, Field, ConfigDict
from mcp.server.fastmcp import FastMCP

# ── Server ────────────────────────────────────────────────────────────────────

mcp = FastMCP("icloud_mail_mcp")

# ── Configuration ─────────────────────────────────────────────────────────────

ICLOUD_EMAIL = os.environ.get("ICLOUD_EMAIL", "")
ICLOUD_APP_PASSWORD = os.environ.get("ICLOUD_APP_PASSWORD", "")
IMAP_HOST = "imap.mail.me.com"
IMAP_PORT = 993
SMTP_HOST = "smtp.mail.me.com"
SMTP_PORT = 587

# ── Shared Utilities ──────────────────────────────────────────────────────────

def _require_credentials() -> None:
    """Raise if credentials are not configured."""
    if not ICLOUD_EMAIL or not ICLOUD_APP_PASSWORD:
        raise ValueError(
            "Missing credentials. Set ICLOUD_EMAIL and ICLOUD_APP_PASSWORD "
            "environment variables. Generate an app-specific password at "
            "appleid.apple.com → Sign-In and Security → App-Specific Passwords."
        )


def _get_imap_connection(readonly: bool = True) -> imaplib.IMAP4_SSL:
    """Create and return an authenticated IMAP4_SSL connection."""
    _require_credentials()
    conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
    conn.login(ICLOUD_EMAIL, ICLOUD_APP_PASSWORD)
    return conn


def _decode_header_value(value: str) -> str:
    """Decode a potentially encoded email header value to a plain string."""
    if not value:
        return ""
    parts = decode_header(value)
    result = []
    for raw, charset in parts:
        if isinstance(raw, bytes):
            result.append(raw.decode(charset or "utf-8", errors="replace"))
        else:
            result.append(str(raw))
    return "".join(result)


def _parse_full_email(raw: bytes) -> dict:
    """Parse a full RFC822 email into a structured dict."""
    msg = email_lib.message_from_bytes(raw)
    body_text = ""
    body_html = ""

    if msg.is_multipart():
        for part in msg.walk():
            ct = part.get_content_type()
            disp = str(part.get("Content-Disposition", ""))
            if "attachment" in disp:
                continue
            payload = part.get_payload(decode=True)
            if not payload:
                continue
            charset = part.get_content_charset() or "utf-8"
            if ct == "text/plain" and not body_text:
                body_text = payload.decode(charset, errors="replace")
            elif ct == "text/html" and not body_html:
                body_html = payload.decode(charset, errors="replace")
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            charset = msg.get_content_charset() or "utf-8"
            body_text = payload.decode(charset, errors="replace")

    has_attachments = any(
        "attachment" in str(p.get("Content-Disposition", ""))
        for p in (msg.walk() if msg.is_multipart() else [])
    )

    return {
        "message_id": msg.get("Message-ID", ""),
        "subject": _decode_header_value(msg.get("Subject", "")),
        "from": _decode_header_value(msg.get("From", "")),
        "to": _decode_header_value(msg.get("To", "")),
        "cc": _decode_header_value(msg.get("Cc", "")),
        "date": msg.get("Date", ""),
        "body": body_text.strip() or body_html.strip(),
        "has_attachments": has_attachments,
    }


def _parse_email_headers(raw_headers: bytes, flags_str: str) -> dict:
    """Parse just the headers of an email for list views."""
    msg = email_lib.message_from_bytes(raw_headers)
    return {
        "subject": _decode_header_value(msg.get("Subject", "")),
        "from": _decode_header_value(msg.get("From", "")),
        "to": _decode_header_value(msg.get("To", "")),
        "date": msg.get("Date", ""),
        "message_id": msg.get("Message-ID", ""),
        "is_read": "\\Seen" in flags_str,
    }


def _handle_imap_error(e: Exception) -> str:
    """Return a human-readable error string for IMAP exceptions."""
    if isinstance(e, imaplib.IMAP4.error):
        msg = str(e)
        if "AUTHENTICATIONFAILED" in msg or "Invalid credentials" in msg:
            return (
                "Error: Authentication failed. Check that ICLOUD_EMAIL is correct "
                "and ICLOUD_APP_PASSWORD is a valid app-specific password "
                "(not your Apple ID password). Generate one at "
                "appleid.apple.com → Sign-In and Security → App-Specific Passwords."
            )
        return f"Error: IMAP error — {msg}"
    if isinstance(e, ValueError):
        return f"Error: {e}"
    return f"Error: {type(e).__name__} — {e}"

# ── Sync implementations (run in thread pool) ─────────────────────────────────

def _sync_list_mailboxes() -> List[str]:
    conn = _get_imap_connection()
    try:
        _, data = conn.list()
        result = []
        for item in data:
            if not item:
                continue
            decoded = item.decode() if isinstance(item, bytes) else item
            # Format: (\HasNoChildren) "/" "INBOX"  or  (\HasNoChildren) "/" Drafts
            parts = decoded.split('" "')
            if len(parts) < 2:
                parts = decoded.split('" ')
            if len(parts) >= 2:
                name = parts[-1].strip().strip('"')
                result.append(name)
        return sorted(result)
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _sync_get_emails(folder: str, limit: int, offset: int, unread_only: bool) -> dict:
    conn = _get_imap_connection(readonly=True)
    try:
        status, _ = conn.select(f'"{folder}"', readonly=True)
        if status != "OK":
            return {"error": f"Could not open folder '{folder}'. Use icloud_list_mailboxes to see available folders."}

        criteria = "UNSEEN" if unread_only else "ALL"
        status, data = conn.search(None, criteria)
        if status != "OK":
            return {"error": "Search failed"}

        all_uids = data[0].split() if data[0] else []
        total = len(all_uids)
        page = list(reversed(all_uids))[offset: offset + limit]

        emails = []
        for uid in page:
            status, msg_data = conn.fetch(uid, "(FLAGS BODY.PEEK[HEADER])")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            flags_str = msg_data[0][0].decode() if isinstance(msg_data[0][0], bytes) else str(msg_data[0][0])
            raw_headers = msg_data[0][1]
            parsed = _parse_email_headers(raw_headers, flags_str)
            parsed["uid"] = uid.decode()
            emails.append(parsed)

        return {
            "folder": folder,
            "total": total,
            "count": len(emails),
            "offset": offset,
            "has_more": total > offset + limit,
            "next_offset": offset + limit if total > offset + limit else None,
            "emails": emails,
        }
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _sync_search_emails(query: str, folder: str, limit: int) -> dict:
    conn = _get_imap_connection(readonly=True)
    try:
        status, _ = conn.select(f'"{folder}"', readonly=True)
        if status != "OK":
            return {"error": f"Could not open folder '{folder}'."}

        # Search across subject, from, and body
        found_uids: set = set()
        safe_query = query.replace('"', "'")
        for criterion in [f'SUBJECT "{safe_query}"', f'FROM "{safe_query}"', f'TEXT "{safe_query}"']:
            try:
                s, d = conn.search(None, criterion)
                if s == "OK" and d[0]:
                    found_uids.update(d[0].split())
            except Exception:
                pass

        sorted_uids = sorted(found_uids, key=lambda x: int(x), reverse=True)[:limit]

        emails = []
        for uid in sorted_uids:
            status, msg_data = conn.fetch(uid, "(FLAGS BODY.PEEK[HEADER])")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            flags_str = msg_data[0][0].decode() if isinstance(msg_data[0][0], bytes) else str(msg_data[0][0])
            raw_headers = msg_data[0][1]
            parsed = _parse_email_headers(raw_headers, flags_str)
            parsed["uid"] = uid.decode() if isinstance(uid, bytes) else str(uid)
            emails.append(parsed)

        return {
            "query": query,
            "folder": folder,
            "total_matches": len(found_uids),
            "count": len(emails),
            "emails": emails,
        }
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _sync_get_email(uid: str, folder: str) -> dict:
    conn = _get_imap_connection(readonly=True)
    try:
        status, _ = conn.select(f'"{folder}"', readonly=True)
        if status != "OK":
            return {"error": f"Could not open folder '{folder}'."}

        status, msg_data = conn.fetch(uid.encode(), "(RFC822)")
        if status != "OK" or not msg_data or not msg_data[0]:
            return {"error": f"Email UID {uid} not found in '{folder}'."}

        parsed = _parse_full_email(msg_data[0][1])
        parsed["uid"] = uid
        parsed["folder"] = folder
        return parsed
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _sync_send_email(
    to: List[str], subject: str, body: str,
    cc: List[str], html_body: Optional[str]
) -> dict:
    _require_credentials()

    if html_body:
        msg = MIMEMultipart("alternative")
        msg.attach(MIMEText(body, "plain", "utf-8"))
        msg.attach(MIMEText(html_body, "html", "utf-8"))
    else:
        msg = MIMEText(body, "plain", "utf-8")

    msg["From"] = ICLOUD_EMAIL
    msg["To"] = ", ".join(to)
    msg["Subject"] = subject
    if cc:
        msg["Cc"] = ", ".join(cc)

    recipients = to + cc
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(ICLOUD_EMAIL, ICLOUD_APP_PASSWORD)
        server.sendmail(ICLOUD_EMAIL, recipients, msg.as_string())

    return {"success": True, "from": ICLOUD_EMAIL, "to": to, "cc": cc, "subject": subject}


def _sync_delete_email(uid: str, folder: str) -> dict:
    conn = _get_imap_connection(readonly=False)
    try:
        status, _ = conn.select(f'"{folder}"')
        if status != "OK":
            return {"error": f"Could not open folder '{folder}'."}

        # Try IMAP MOVE to Deleted Messages first (iCloud supports RFC 6851)
        try:
            status, _ = conn.uid("MOVE", uid.encode(), '"Deleted Messages"')
            if status == "OK":
                return {"success": True, "uid": uid, "moved_to": "Deleted Messages"}
        except Exception:
            pass

        # Fallback: mark as deleted and expunge
        conn.store(uid.encode(), "+FLAGS", "\\Deleted")
        conn.expunge()
        return {"success": True, "uid": uid, "action": "expunged"}
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _sync_move_email(uid: str, from_folder: str, to_folder: str) -> dict:
    conn = _get_imap_connection(readonly=False)
    try:
        status, _ = conn.select(f'"{from_folder}"')
        if status != "OK":
            return {"error": f"Could not open folder '{from_folder}'."}

        # Try MOVE command first
        try:
            status, _ = conn.uid("MOVE", uid.encode(), f'"{to_folder}"')
            if status == "OK":
                return {"success": True, "uid": uid, "from": from_folder, "to": to_folder}
        except Exception:
            pass

        # Fallback: COPY then delete
        status, _ = conn.copy(uid.encode(), f'"{to_folder}"')
        if status != "OK":
            return {"error": f"Could not copy email to '{to_folder}'. Check the folder name with icloud_list_mailboxes."}
        conn.store(uid.encode(), "+FLAGS", "\\Deleted")
        conn.expunge()
        return {"success": True, "uid": uid, "from": from_folder, "to": to_folder}
    finally:
        try:
            conn.logout()
        except Exception:
            pass

# ── Pydantic Input Models ─────────────────────────────────────────────────────

class GetEmailsInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    folder: str = Field(
        default="INBOX",
        description="Mailbox folder name (e.g. 'INBOX', 'Sent Messages', 'Drafts'). "
                    "Use icloud_list_mailboxes to see all available folders.",
    )
    limit: int = Field(
        default=20,
        description="Number of emails to return (1–50). Most recent first.",
        ge=1, le=50,
    )
    offset: int = Field(
        default=0,
        description="Skip this many emails for pagination.",
        ge=0,
    )
    unread_only: bool = Field(
        default=False,
        description="Return only unread emails when true.",
    )


class SearchEmailsInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    query: str = Field(
        ...,
        description="Text to search for in subject, sender, or body.",
        min_length=1, max_length=200,
    )
    folder: str = Field(
        default="INBOX",
        description="Folder to search in.",
    )
    limit: int = Field(
        default=20,
        description="Maximum number of results to return.",
        ge=1, le=50,
    )


class GetEmailInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    uid: str = Field(
        ...,
        description="Email UID from icloud_get_emails or icloud_search_emails.",
        min_length=1,
    )
    folder: str = Field(
        default="INBOX",
        description="Folder the email lives in.",
    )


class SendEmailInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    to: List[str] = Field(
        ...,
        description="Recipient email addresses.",
        min_length=1,
    )
    subject: str = Field(
        ...,
        description="Email subject line.",
        min_length=1, max_length=500,
    )
    body: str = Field(
        ...,
        description="Plain-text email body.",
        min_length=1,
    )
    cc: List[str] = Field(
        default_factory=list,
        description="CC recipients (optional).",
    )
    html_body: Optional[str] = Field(
        default=None,
        description="Optional HTML version of the body for rich formatting.",
    )


class DeleteEmailInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    uid: str = Field(
        ...,
        description="UID of the email to delete.",
        min_length=1,
    )
    folder: str = Field(
        default="INBOX",
        description="Folder containing the email.",
    )


class MoveEmailInput(BaseModel):
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    uid: str = Field(
        ...,
        description="UID of the email to move.",
        min_length=1,
    )
    from_folder: str = Field(
        ...,
        description="Source folder name.",
        min_length=1,
    )
    to_folder: str = Field(
        ...,
        description="Destination folder name. Use icloud_list_mailboxes to see options.",
        min_length=1,
    )

# ── MCP Tools ─────────────────────────────────────────────────────────────────

@mcp.tool(
    name="icloud_list_mailboxes",
    annotations={
        "title": "List iCloud Mail Folders",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": True,
    },
)
async def icloud_list_mailboxes() -> str:
    """List all mailbox folders in the iCloud Mail account.

    Returns a sorted list of folder names. Common folders include:
    INBOX, Sent Messages, Drafts, Deleted Messages, Junk, Archive.
    Use these names with other icloud_* tools.

    Returns:
        str: JSON with {"mailboxes": [...], "count": int}
        or "Error: <message>" on failure.
    """
    try:
        mailboxes = await asyncio.to_thread(_sync_list_mailboxes)
        return json.dumps({"mailboxes": mailboxes, "count": len(mailboxes)}, indent=2)
    except Exception as e:
        return _handle_imap_error(e)


@mcp.tool(
    name="icloud_get_emails",
    annotations={
        "title": "List Emails in iCloud Mail Folder",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": True,
    },
)
async def icloud_get_emails(params: GetEmailsInput) -> str:
    """List emails from an iCloud Mail folder, most recent first.

    Returns email headers (subject, from, date, read status) with UIDs.
    Use the 'uid' from results with icloud_get_email to read the full body.

    Args:
        params.folder: Folder name (default: INBOX)
        params.limit: Emails per page, 1–50 (default: 20)
        params.offset: Pagination offset (default: 0)
        params.unread_only: Only return unread emails (default: false)

    Returns:
        str: JSON with {total, count, offset, has_more, next_offset, emails:[...]}
    """
    try:
        result = await asyncio.to_thread(
            _sync_get_emails,
            params.folder, params.limit, params.offset, params.unread_only,
        )
        if "error" in result:
            return f"Error: {result['error']}"
        return json.dumps(result, indent=2, ensure_ascii=False)
    except Exception as e:
        return _handle_imap_error(e)


@mcp.tool(
    name="icloud_search_emails",
    annotations={
        "title": "Search iCloud Mail",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": True,
    },
)
async def icloud_search_emails(params: SearchEmailsInput) -> str:
    """Search iCloud Mail by subject, sender address, or body text.

    Searches across subject, from address, and body content. Returns
    matching emails with UIDs for use with icloud_get_email.

    Args:
        params.query: Text to search for
        params.folder: Folder to search (default: INBOX)
        params.limit: Max results (default: 20)

    Returns:
        str: JSON with {query, folder, total_matches, count, emails:[...]}
    """
    try:
        result = await asyncio.to_thread(
            _sync_search_emails,
            params.query, params.folder, params.limit,
        )
        if "error" in result:
            return f"Error: {result['error']}"
        return json.dumps(result, indent=2, ensure_ascii=False)
    except Exception as e:
        return _handle_imap_error(e)


@mcp.tool(
    name="icloud_get_email",
    annotations={
        "title": "Get Full Email Content",
        "readOnlyHint": True,
        "destructiveHint": False,
        "idempotentHint": True,
        "openWorldHint": True,
    },
)
async def icloud_get_email(params: GetEmailInput) -> str:
    """Get the complete content of a specific email by its UID.

    Returns the full email including body text. Obtain UIDs from
    icloud_get_emails or icloud_search_emails.

    Args:
        params.uid: Email UID string
        params.folder: Folder the email is in (default: INBOX)

    Returns:
        str: JSON with {uid, folder, subject, from, to, cc, date, body, has_attachments}
    """
    try:
        result = await asyncio.to_thread(
            _sync_get_email, params.uid, params.folder,
        )
        if "error" in result:
            return f"Error: {result['error']}"
        return json.dumps(result, indent=2, ensure_ascii=False)
    except Exception as e:
        return _handle_imap_error(e)


@mcp.tool(
    name="icloud_send_email",
    annotations={
        "title": "Send Email via iCloud Mail",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": True,
    },
)
async def icloud_send_email(params: SendEmailInput) -> str:
    """Send an email from the configured iCloud Mail account via SMTP.

    Sends from the ICLOUD_EMAIL account. Supports plain text and optional
    HTML body for rich formatting.

    Args:
        params.to: List of recipient email addresses
        params.subject: Email subject
        params.body: Plain-text body (required even when html_body is provided)
        params.cc: Optional CC addresses
        params.html_body: Optional HTML body for rich formatting

    Returns:
        str: JSON with {success, from, to, cc, subject} on success,
             or "Error: <message>" on failure.
    """
    try:
        result = await asyncio.to_thread(
            _sync_send_email,
            params.to, params.subject, params.body,
            params.cc or [], params.html_body,
        )
        return json.dumps(result, indent=2)
    except smtplib.SMTPAuthenticationError:
        return (
            "Error: SMTP authentication failed. Verify ICLOUD_EMAIL and "
            "ICLOUD_APP_PASSWORD. The app-specific password must be generated at "
            "appleid.apple.com → Sign-In and Security → App-Specific Passwords."
        )
    except Exception as e:
        return f"Error sending email: {type(e).__name__} — {e}"


@mcp.tool(
    name="icloud_delete_email",
    annotations={
        "title": "Delete iCloud Mail Email",
        "readOnlyHint": False,
        "destructiveHint": True,
        "idempotentHint": False,
        "openWorldHint": True,
    },
)
async def icloud_delete_email(params: DeleteEmailInput) -> str:
    """Move an email to Deleted Messages (Trash).

    Moves the specified email to the Deleted Messages folder. This is
    reversible from iCloud Mail's Deleted Messages folder.

    Args:
        params.uid: Email UID to delete
        params.folder: Source folder (default: INBOX)

    Returns:
        str: JSON with {success, uid} on success, or "Error: <message>".
    """
    try:
        result = await asyncio.to_thread(
            _sync_delete_email, params.uid, params.folder,
        )
        if "error" in result:
            return f"Error: {result['error']}"
        return json.dumps(result, indent=2)
    except Exception as e:
        return _handle_imap_error(e)


@mcp.tool(
    name="icloud_move_email",
    annotations={
        "title": "Move iCloud Mail Email",
        "readOnlyHint": False,
        "destructiveHint": False,
        "idempotentHint": False,
        "openWorldHint": True,
    },
)
async def icloud_move_email(params: MoveEmailInput) -> str:
    """Move an email from one folder to another.

    Use icloud_list_mailboxes to find valid folder names.

    Args:
        params.uid: Email UID to move
        params.from_folder: Source folder name
        params.to_folder: Destination folder name

    Returns:
        str: JSON with {success, uid, from, to} on success, or "Error: <message>".
    """
    try:
        result = await asyncio.to_thread(
            _sync_move_email, params.uid, params.from_folder, params.to_folder,
        )
        if "error" in result:
            return f"Error: {result['error']}"
        return json.dumps(result, indent=2)
    except Exception as e:
        return _handle_imap_error(e)


# ── Entry Point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if os.environ.get("MCP_TRANSPORT") == "http":
        port = int(os.environ.get("PORT", 8000))
        mcp.run(transport="streamable-http", host="0.0.0.0", port=port)
    else:
        mcp.run(transport="stdio")
