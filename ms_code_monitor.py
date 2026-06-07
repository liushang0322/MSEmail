#!/usr/bin/env python3
"""Poll authorized Hotmail/Outlook mailboxes and print verification codes.

The tool does not bypass Microsoft authentication. Each mailbox must already
have a valid OAuth client_id + refresh_token in accounts.json. After that, you
can pass only the mailbox address at runtime and the script will reuse the saved
token to read recent messages.
"""

import argparse
import email
import html
import imaplib
import json
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from email.header import decode_header
from email.utils import getaddresses, parseaddr, parsedate_to_datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen


LIVE_TOKEN_URL = "https://login.live.com/oauth20_token.srf"
ENTRA_COMMON_TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
ENTRA_CONSUMERS_TOKEN_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
GRAPH_API_ORIGIN = "https://graph.microsoft.com"
OUTLOOK_API_ORIGIN = "https://outlook.office.com"
GRAPH_SCOPES = "offline_access https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/User.Read"
GRAPH_DEFAULT_SCOPE = "https://graph.microsoft.com/.default"
IMAP_HOST = "outlook.office365.com"
IMAP_PORT = 993
REQUEST_TIMEOUT_SECONDS = 20

TOKEN_ENDPOINTS = {
    "live": {
        "url": LIVE_TOKEN_URL,
        "extra_data": {},
    },
    "entra-consumers-delegated": {
        "url": ENTRA_CONSUMERS_TOKEN_URL,
        "extra_data": {"scope": GRAPH_SCOPES},
    },
    "entra-common-delegated": {
        "url": ENTRA_COMMON_TOKEN_URL,
        "extra_data": {"scope": GRAPH_SCOPES},
    },
    "entra-common-default": {
        "url": ENTRA_COMMON_TOKEN_URL,
        "extra_data": {"scope": GRAPH_DEFAULT_SCOPE},
    },
    "entra-common-outlook": {
        "url": ENTRA_COMMON_TOKEN_URL,
        "extra_data": {},
    },
}

TRANSPORT_STRATEGIES = {
    "graph": ["entra-common-delegated", "entra-consumers-delegated", "entra-common-default"],
    "outlook": ["entra-common-outlook", "entra-common-delegated"],
    "imap": ["live", "entra-consumers-delegated", "entra-common-delegated"],
}


def utc_now_iso():
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def current_timestamp_ms():
    return int(time.time() * 1000)


def log(message, quiet=False):
    if not quiet:
        print(f"[{datetime.now().strftime('%H:%M:%S')}] {message}", flush=True)


def compact_text(value, limit=500):
    text = str(value or "").replace("\r", " ").replace("\n", " ").strip()
    text = re.sub(r"\s+", " ", text)
    return text[:limit]


def normalize_email(value):
    return str(value or "").strip().lower()


def split_values(raw_values):
    values = []
    for raw in raw_values or []:
        values.extend(part.strip() for part in re.split(r"[,;\s]+", str(raw or "")) if part.strip())
    return values


def split_emails(raw_values):
    emails = []
    seen = set()
    for item in split_values(raw_values):
        normalized = normalize_email(item)
        if not normalized or "@" not in normalized or normalized in seen:
            continue
        seen.add(normalized)
        emails.append(normalized)
    return emails


def parse_account_line(line):
    raw = str(line or "").strip()
    if not raw or raw.startswith("#"):
        return None
    parts = raw.split("----", 3)
    if len(parts) != 4:
        raise ValueError("expected email----password----clientId----refreshToken")
    email_addr, password, client_id, refresh_token = [part.strip() for part in parts]
    if not email_addr or "@" not in email_addr:
        raise ValueError("invalid email in account line")
    if not client_id or not refresh_token:
        raise ValueError("missing clientId or refreshToken in account line")
    return {
        "id": email_addr,
        "email": email_addr,
        "password": password,
        "clientId": client_id,
        "refreshToken": refresh_token,
        "enabled": True,
    }


def parse_account_lines(text):
    accounts = []
    errors = []
    for line_number, line in enumerate(str(text or "").splitlines(), start=1):
        raw = line.strip()
        if not raw or raw.startswith("#"):
            continue
        try:
            account = parse_account_line(raw)
        except ValueError as exc:
            errors.append(f"line {line_number}: {exc}")
            continue
        if account:
            accounts.append(account)
    return accounts, errors


def load_account_lines_file(path):
    file_path = Path(path)
    if not file_path.exists():
        raise RuntimeError(f"account lines file not found: {file_path}")
    accounts, errors = parse_account_lines(file_path.read_text(encoding="utf-8"))
    if errors:
        raise RuntimeError("invalid account line file: " + " | ".join(errors[:5]))
    if not accounts:
        raise RuntimeError(f"no account lines found in {file_path}")
    return accounts


def prompt_emails():
    print("Enter one or more Hotmail/Outlook addresses. Separate with comma, space, or newline.")
    print("Submit an empty line to start polling.")
    lines = []
    while True:
        try:
            line = input("email> ").strip()
        except EOFError:
            break
        if not line:
            break
        lines.append(line)
    return split_emails(lines)


def decode_text_bytes(payload, charset=None):
    raw = payload or b""
    candidates = [str(charset or "").strip(), "utf-8", "gb18030", "latin-1"]
    for candidate in candidates:
        if not candidate or candidate.lower() in {"unknown", "unknown-8bit", "x-unknown"}:
            continue
        try:
            return raw.decode(candidate, errors="ignore")
        except LookupError:
            continue
    return raw.decode("utf-8", errors="ignore")


def decode_mime_header(value):
    if not value:
        return ""
    parts = []
    for chunk, charset in decode_header(value):
        if isinstance(chunk, bytes):
            parts.append(decode_text_bytes(chunk, charset))
        else:
            parts.append(str(chunk))
    return "".join(parts).strip()


def strip_html(value):
    text = html.unescape(str(value or ""))
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", text)
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def parse_message_timestamp(raw_date):
    if not raw_date:
        return 0
    try:
        parsed = parsedate_to_datetime(raw_date)
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return int(parsed.timestamp() * 1000)
    except Exception:
        return 0


def parse_iso_timestamp(raw_value):
    value = str(raw_value or "").strip()
    if not value:
        return 0
    try:
        return int(datetime.fromisoformat(value.replace("Z", "+00:00")).timestamp() * 1000)
    except Exception:
        return 0


def timestamp_to_iso(timestamp_ms):
    if not timestamp_ms:
        return ""
    return datetime.fromtimestamp(timestamp_ms / 1000, tz=timezone.utc).isoformat().replace("+00:00", "Z")


def extract_text_part(message):
    if message.is_multipart():
        fallback_html = ""
        for part in message.walk():
            if part.get_content_maintype() == "multipart":
                continue
            if "attachment" in str(part.get("Content-Disposition") or "").lower():
                continue
            payload = part.get_payload(decode=True) or b""
            charset = part.get_content_charset() or "utf-8"
            text = decode_text_bytes(payload, charset).strip()
            if part.get_content_type() == "text/plain" and text:
                return text
            if part.get_content_type() == "text/html" and text and not fallback_html:
                fallback_html = strip_html(text)
        return fallback_html

    payload = message.get_payload(decode=True) or b""
    charset = message.get_content_charset() or "utf-8"
    text = decode_text_bytes(payload, charset).strip()
    if message.get_content_type() == "text/html":
        return strip_html(text)
    return text


def parse_recipients_from_headers(message):
    values = []
    for header in ("To", "Cc", "Delivered-To", "X-Original-To", "Envelope-To"):
        raw_value = message.get(header)
        if raw_value:
            values.append(decode_mime_header(raw_value))
    return normalize_recipients(getaddresses(values))


def normalize_recipients(items):
    recipients = []
    seen = set()
    for item in items or []:
        if isinstance(item, tuple):
            name, address = item
        elif isinstance(item, dict):
            email_address = item.get("emailAddress") or item.get("EmailAddress") or {}
            name = email_address.get("name") or email_address.get("Name") or ""
            address = email_address.get("address") or email_address.get("Address") or ""
        else:
            name, address = parseaddr(str(item or ""))
        normalized_address = normalize_email(address)
        if not normalized_address or normalized_address in seen:
            continue
        seen.add(normalized_address)
        recipients.append({"address": normalized_address, "name": str(name or "").strip()})
    return recipients


def get_message_body_content(message):
    body = message.get("body") or {}
    if isinstance(body, dict):
        return str(body.get("content") or "").strip()
    return str(body or "").strip()


def message_sender_address(message):
    sender = message.get("from") or {}
    email_address = sender.get("emailAddress") if isinstance(sender, dict) else {}
    return normalize_email((email_address or {}).get("address"))


def message_recipients(message):
    return [normalize_email(item.get("address")) for item in message.get("toRecipients") or [] if item.get("address")]


def message_fingerprint(message):
    parts = [
        str(message.get("id") or ""),
        str(message.get("internetMessageId") or ""),
        str(message.get("receivedTimestamp") or ""),
        message_sender_address(message),
        str(message.get("subject") or ""),
    ]
    if parts[0] or parts[1]:
        return "|".join(parts[:2])
    return "|".join(parts)


def post_form(url, data):
    encoded = urlencode(data).encode("utf-8")
    request = Request(url, data=encoded, headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urlopen(request, timeout=REQUEST_TIMEOUT_SECONDS) as response:
        return json.loads(response.read().decode("utf-8"))


def get_json(url, headers=None):
    request = Request(url, headers=headers or {})
    with urlopen(request, timeout=REQUEST_TIMEOUT_SECONDS) as response:
        return json.loads(response.read().decode("utf-8"))


def try_refresh_access_token(endpoint_name, client_id, refresh_token):
    endpoint = TOKEN_ENDPOINTS[endpoint_name]
    request_data = {
        "client_id": client_id,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token",
        **endpoint["extra_data"],
    }
    try:
        payload = post_form(endpoint["url"], request_data)
    except HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        return False, f"{endpoint_name} HTTP {getattr(exc, 'code', '')}: {compact_text(detail or exc)}", None
    except URLError as exc:
        return False, f"{endpoint_name}: {compact_text(exc)}", None

    access_token = str(payload.get("access_token") or "").strip()
    if not access_token:
        detail = payload.get("error_description") or payload.get("error") or json.dumps(payload, ensure_ascii=False)
        return False, f"{endpoint_name}: {compact_text(detail)}", None

    return True, "", {
        "access_token": access_token,
        "next_refresh_token": str(payload.get("refresh_token") or "").strip(),
        "token_strategy": endpoint_name,
    }


def refresh_access_token(account, strategy_names):
    client_id = str(account.get("clientId") or "").strip()
    refresh_token = str(account.get("refreshToken") or "").strip()
    if not client_id or not refresh_token:
        raise RuntimeError(f"Account {account.get('email') or account.get('id')} is missing clientId/refreshToken")

    errors = []
    for endpoint_name in strategy_names:
        ok, error, payload = try_refresh_access_token(endpoint_name, client_id, refresh_token)
        if ok:
            return payload
        errors.append(error)
    raise RuntimeError("token refresh failed: " + " | ".join(errors))


def build_xoauth2(email_addr, access_token):
    return f"user={email_addr}\x01auth=Bearer {access_token}\x01\x01".encode("utf-8")


def open_imap_mailbox(email_addr, access_token):
    client = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=REQUEST_TIMEOUT_SECONDS)
    client.authenticate("XOAUTH2", lambda _: build_xoauth2(email_addr, access_token))
    return client


def mailbox_candidates(mailbox):
    normalized = str(mailbox or "INBOX").strip().lower()
    if normalized in {"junk", "junk email", "junk e-mail", "junkemail"}:
        return ["Junk", "Junk Email", "Junk E-Mail"]
    return ["INBOX"]


def normalize_mailbox_label(mailbox):
    normalized = str(mailbox or "INBOX").strip().lower()
    if normalized in {"junk", "junk email", "junk e-mail", "junkemail"}:
        return "Junk"
    return "INBOX"


def normalize_mailbox_id(mailbox):
    normalized = str(mailbox or "INBOX").strip().lower()
    if normalized in {"junk", "junk email", "junk e-mail", "junkemail"}:
        return "junkemail"
    return "inbox"


def select_imap_mailbox(client, mailbox):
    for candidate in mailbox_candidates(mailbox):
        status, _ = client.select(candidate)
        if status == "OK":
            return candidate
    raise RuntimeError(f"mailbox not found: {mailbox}")


def normalize_imap_message(message_id, raw_bytes, mailbox):
    parsed = email.message_from_bytes(raw_bytes)
    sender_name, sender_addr = parseaddr(parsed.get("From", ""))
    subject = decode_mime_header(parsed.get("Subject", ""))
    body = extract_text_part(parsed)
    timestamp_ms = parse_message_timestamp(parsed.get("Date"))
    return {
        "id": str(message_id),
        "internetMessageId": str(parsed.get("Message-ID") or "").strip(),
        "mailbox": normalize_mailbox_label(mailbox),
        "subject": subject,
        "from": {"emailAddress": {"address": sender_addr.strip(), "name": sender_name.strip()}},
        "toRecipients": parse_recipients_from_headers(parsed),
        "bodyPreview": body[:500],
        "body": {"content": body},
        "receivedDateTime": timestamp_to_iso(timestamp_ms),
        "receivedTimestamp": timestamp_ms,
    }


def fetch_imap_mailbox_messages(account, access_token, mailbox="INBOX", top=10):
    client = None
    try:
        client = open_imap_mailbox(account["email"], access_token)
        select_imap_mailbox(client, mailbox)
        status, data = client.search(None, "ALL")
        if status != "OK" or not data or not data[0]:
            return []

        message_ids = data[0].split()
        selected_ids = list(reversed(message_ids[-max(1, min(int(top or 10), 50)):]))
        messages = []
        for message_id in selected_ids:
            fetch_status, fetch_data = client.fetch(message_id, "(RFC822)")
            if fetch_status != "OK" or not fetch_data:
                continue
            raw_bytes = b""
            for item in fetch_data:
                if isinstance(item, tuple) and len(item) >= 2:
                    raw_bytes = item[1]
                    break
            if raw_bytes:
                messages.append(normalize_imap_message(message_id.decode("utf-8", errors="ignore"), raw_bytes, mailbox))
        return messages
    finally:
        if client is not None:
            try:
                client.logout()
            except Exception:
                pass


def normalize_graph_message(message, mailbox):
    sender = message.get("from") or {}
    email_address = sender.get("emailAddress") if isinstance(sender, dict) else {}
    body = message.get("body") if isinstance(message.get("body"), dict) else {}
    body_content = body.get("content") or ""
    if str(body.get("contentType") or "").lower() == "html":
        body_content = strip_html(body_content)
    received = str(message.get("receivedDateTime") or "").strip()
    return {
        "id": str(message.get("id") or "").strip(),
        "internetMessageId": str(message.get("internetMessageId") or "").strip(),
        "mailbox": normalize_mailbox_label(mailbox),
        "subject": str(message.get("subject") or "").strip(),
        "from": {
            "emailAddress": {
                "address": str((email_address or {}).get("address") or "").strip(),
                "name": str((email_address or {}).get("name") or "").strip(),
            }
        },
        "toRecipients": normalize_recipients(message.get("toRecipients") or []),
        "bodyPreview": str(message.get("bodyPreview") or "").strip(),
        "body": {"content": str(body_content or "").strip()},
        "receivedDateTime": received,
        "receivedTimestamp": parse_iso_timestamp(received),
    }


def normalize_outlook_message(message, mailbox):
    sender = message.get("From") or message.get("from") or {}
    email_address = sender.get("EmailAddress") if isinstance(sender, dict) else {}
    if isinstance(sender, dict) and not email_address:
        email_address = sender.get("emailAddress") or {}
    body = message.get("Body") or message.get("body") or {}
    if isinstance(body, dict):
        body_content = body.get("Content") or body.get("content") or ""
        body_type = body.get("ContentType") or body.get("contentType") or ""
    else:
        body_content = ""
        body_type = ""
    if str(body_type).lower() == "html":
        body_content = strip_html(body_content)
    received = str(message.get("ReceivedDateTime") or message.get("receivedDateTime") or "").strip()
    return {
        "id": str(message.get("Id") or message.get("id") or "").strip(),
        "internetMessageId": str(message.get("InternetMessageId") or message.get("internetMessageId") or "").strip(),
        "mailbox": normalize_mailbox_label(mailbox),
        "subject": str(message.get("Subject") or message.get("subject") or "").strip(),
        "from": {
            "emailAddress": {
                "address": str((email_address or {}).get("Address") or (email_address or {}).get("address") or "").strip(),
                "name": str((email_address or {}).get("Name") or (email_address or {}).get("name") or "").strip(),
            }
        },
        "toRecipients": normalize_recipients(message.get("ToRecipients") or message.get("toRecipients") or []),
        "bodyPreview": str(message.get("BodyPreview") or message.get("bodyPreview") or "").strip(),
        "body": {"content": str(body_content or "").strip()},
        "receivedDateTime": received,
        "receivedTimestamp": parse_iso_timestamp(received),
    }


def fetch_graph_mailbox_messages(access_token, mailbox="INBOX", top=10):
    mailbox_id = normalize_mailbox_id(mailbox)
    query = urlencode({
        "$top": max(1, min(int(top or 10), 50)),
        "$select": "id,internetMessageId,subject,from,toRecipients,bodyPreview,body,receivedDateTime",
        "$orderby": "receivedDateTime desc",
    })
    url = f"{GRAPH_API_ORIGIN}/v1.0/me/mailFolders/{mailbox_id}/messages?{query}"
    try:
        payload = get_json(url, headers={"Accept": "application/json", "Authorization": f"Bearer {access_token}"})
    except HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Graph request failed: {compact_text(detail or exc)}") from exc
    except URLError as exc:
        raise RuntimeError(f"Graph request failed: {compact_text(exc)}") from exc
    return [normalize_graph_message(item, mailbox) for item in payload.get("value") or []]


def fetch_outlook_mailbox_messages(access_token, mailbox="INBOX", top=10):
    mailbox_id = normalize_mailbox_id(mailbox)
    query = urlencode({
        "$top": max(1, min(int(top or 10), 50)),
        "$select": "Id,InternetMessageId,Subject,From,ToRecipients,BodyPreview,Body,ReceivedDateTime",
        "$orderby": "ReceivedDateTime desc",
    })
    url = f"{OUTLOOK_API_ORIGIN}/api/v2.0/me/mailfolders/{mailbox_id}/messages?{query}"
    try:
        payload = get_json(url, headers={"Accept": "application/json", "Authorization": f"Bearer {access_token}"})
    except HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Outlook API request failed: {compact_text(detail or exc)}") from exc
    except URLError as exc:
        raise RuntimeError(f"Outlook API request failed: {compact_text(exc)}") from exc
    return [normalize_outlook_message(item, mailbox) for item in payload.get("value") or []]


def collect_messages_with_transport(account, mailboxes, top, transport):
    token_payload = refresh_access_token(account, TRANSPORT_STRATEGIES[transport])
    access_token = token_payload["access_token"]
    messages = []
    for mailbox in mailboxes:
        if transport == "graph":
            messages.extend(fetch_graph_mailbox_messages(access_token, mailbox=mailbox, top=top))
        elif transport == "outlook":
            messages.extend(fetch_outlook_mailbox_messages(access_token, mailbox=mailbox, top=top))
        elif transport == "imap":
            messages.extend(fetch_imap_mailbox_messages(account, access_token, mailbox=mailbox, top=top))
        else:
            raise RuntimeError(f"unsupported transport: {transport}")
    messages.sort(key=lambda item: int(item.get("receivedTimestamp") or 0), reverse=True)
    return {
        "transport": transport,
        "tokenStrategy": token_payload.get("token_strategy") or "",
        "nextRefreshToken": token_payload.get("next_refresh_token") or "",
        "messages": messages,
    }


def collect_messages(account, mailboxes, top, transport="auto"):
    transports = ["graph", "outlook", "imap"] if transport == "auto" else [transport]
    errors = []
    for item in transports:
        try:
            return collect_messages_with_transport(account, mailboxes, top, item)
        except Exception as exc:
            errors.append(f"{item}: {compact_text(exc)}")
    raise RuntimeError("message collection failed: " + " | ".join(errors))


def find_account_list_container(config_data):
    if isinstance(config_data, list):
        return config_data, "root"
    if not isinstance(config_data, dict):
        return [], ""
    for key in ("accounts", "hotmailAccounts", "hotmail_accounts"):
        if isinstance(config_data.get(key), list):
            return config_data[key], key
    state = config_data.get("state")
    if isinstance(state, dict):
        for key in ("hotmailAccounts", "accounts"):
            if isinstance(state.get(key), list):
                return state[key], f"state.{key}"
    return [], ""


def normalize_account(raw_account):
    if not isinstance(raw_account, dict):
        return None
    email_addr = str(
        raw_account.get("email")
        or raw_account.get("mail")
        or raw_account.get("address")
        or raw_account.get("username")
        or ""
    ).strip()
    client_id = str(raw_account.get("clientId") or raw_account.get("client_id") or raw_account.get("clientID") or "").strip()
    refresh_token = str(raw_account.get("refreshToken") or raw_account.get("refresh_token") or raw_account.get("refresh") or "").strip()
    aliases = []
    for key in ("registrationAliasEmail", "aliasEmail", "alias", "emailAlias"):
        value = raw_account.get(key)
        if value:
            aliases.append(str(value).strip())
    for key in ("aliases", "registrationAliasEmails", "emailAliases"):
        value = raw_account.get(key)
        if isinstance(value, list):
            aliases.extend(str(item).strip() for item in value if str(item).strip())
        elif isinstance(value, dict):
            aliases.extend(str(item.get("email") or item.get("address") or "").strip() for item in value.values() if isinstance(item, dict))
    if not email_addr:
        return None
    return {
        "id": str(raw_account.get("id") or email_addr).strip(),
        "email": email_addr,
        "emailKey": normalize_email(email_addr),
        "password": str(raw_account.get("password") or ""),
        "clientId": client_id,
        "refreshToken": refresh_token,
        "aliases": [normalize_email(item) for item in aliases if normalize_email(item)],
        "enabled": raw_account.get("enabled") is not False,
        "raw": raw_account,
    }


def load_accounts(path):
    config_path = Path(path)
    if not config_path.exists():
        raise RuntimeError(f"accounts file not found: {config_path}")
    config_data = json.loads(config_path.read_text(encoding="utf-8"))
    raw_accounts, container_name = find_account_list_container(config_data)
    accounts = []
    for raw_account in raw_accounts:
        account = normalize_account(raw_account)
        if account and account["enabled"]:
            accounts.append(account)
    if not accounts:
        raise RuntimeError(f"no usable accounts found in {config_path}; expected accounts/hotmailAccounts list")
    return config_data, accounts, container_name


def set_account_refresh_token(account, next_refresh_token):
    token = str(next_refresh_token or "").strip()
    if not token or token == account.get("refreshToken"):
        return False
    account["refreshToken"] = token
    raw = account.get("raw")
    if isinstance(raw, dict):
        if "refresh_token" in raw and "refreshToken" not in raw:
            raw["refresh_token"] = token
        else:
            raw["refreshToken"] = token
    return True


def save_accounts_config(path, config_data):
    config_path = Path(path)
    tmp_path = config_path.with_suffix(config_path.suffix + ".tmp")
    tmp_path.write_text(json.dumps(config_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp_path.replace(config_path)


def account_match_emails(account):
    values = [account.get("emailKey")]
    values.extend(account.get("aliases") or [])
    return {normalize_email(item) for item in values if normalize_email(item)}


def is_plus_alias_for_account(target_email, account_email):
    target = normalize_email(target_email)
    base = normalize_email(account_email)
    if "@" not in target or "@" not in base:
        return False
    target_local, target_domain = target.rsplit("@", 1)
    base_local, base_domain = base.rsplit("@", 1)
    return target_domain == base_domain and target_local.startswith(base_local + "+")


def find_account_for_email(accounts, target_email):
    target = normalize_email(target_email)
    for account in accounts:
        if target in account_match_emails(account):
            return account
    for account in accounts:
        if is_plus_alias_for_account(target, account.get("email")):
            return account
    return None


def normalize_code_lengths(raw_value):
    lengths = []
    for item in split_values([raw_value or "6"]):
        try:
            value = int(item)
        except ValueError:
            continue
        if 3 <= value <= 12 and value not in lengths:
            lengths.append(value)
    return lengths or [6]


def build_code_patterns(lengths, custom_patterns=None):
    digit_group = "|".join(rf"\d{{{length}}}" for length in sorted(set(lengths), reverse=True))
    bounded_digits = rf"({digit_group})"
    patterns = []
    for raw_pattern in custom_patterns or []:
        if raw_pattern:
            patterns.append((raw_pattern, re.IGNORECASE | re.MULTILINE | re.DOTALL))
    patterns.extend([
        (rf"(?:验证码|驗證碼|校验码|校驗碼|动态码|安全代码|代碼|代码)[^0-9]{{0,30}}{bounded_digits}", re.IGNORECASE),
        (rf"(?:verification|security|login|sign[- ]?in|one[- ]?time|passcode|otp|auth(?:entication)?|code)[^0-9]{{0,50}}{bounded_digits}", re.IGNORECASE),
        (rf"{bounded_digits}[^0-9]{{0,30}}(?:验证码|驗證碼|校验码|校驗碼|security code|verification code|login code|otp)", re.IGNORECASE),
    ])
    for length in lengths:
        patterns.append((rf"\b(\d{{{length}}})\b", re.IGNORECASE))
    return patterns


def extract_code(text, patterns):
    source = str(text or "")
    for pattern, flags in patterns:
        try:
            match = re.search(pattern, source, flags=flags)
        except re.error:
            continue
        if not match:
            continue
        if match.lastindex:
            for group_index in range(1, match.lastindex + 1):
                candidate = str(match.group(group_index) or "").strip()
                if candidate:
                    return candidate
        candidate = str(match.group(0) or "").strip()
        if candidate:
            return candidate
    return ""


def message_combined_text(message):
    return " ".join([
        str(message.get("subject") or ""),
        str(message.get("bodyPreview") or ""),
        get_message_body_content(message),
        message_sender_address(message),
    ])


def contains_any(text, filters):
    haystack = str(text or "").lower()
    needles = [str(item or "").strip().lower() for item in filters or [] if str(item or "").strip()]
    return not needles or any(item in haystack for item in needles)


def message_matches_filters(message, target_email, account_email, args):
    sender = message_sender_address(message)
    subject = str(message.get("subject") or "")
    combined = message_combined_text(message)
    if not contains_any(sender, args.sender):
        return False
    if not contains_any(subject, args.subject):
        return False
    if not contains_any(combined, args.keyword):
        return False

    recipients = message_recipients(message)
    target = normalize_email(target_email)
    account = normalize_email(account_email)
    if args.strict_recipient and target not in recipients:
        return False
    if recipients and target != account and target not in recipients:
        return False
    return True


def scan_messages_for_codes(messages, target_email, account, args, seen_messages, seen_codes, since_timestamp_ms, patterns):
    events = []
    for message in sorted(messages, key=lambda item: int(item.get("receivedTimestamp") or 0), reverse=True):
        timestamp_ms = int(message.get("receivedTimestamp") or 0)
        if since_timestamp_ms and timestamp_ms and timestamp_ms < since_timestamp_ms:
            continue
        if not message_matches_filters(message, target_email, account.get("email"), args):
            continue

        fingerprint = message_fingerprint(message)
        if fingerprint in seen_messages:
            continue

        code = extract_code(message_combined_text(message), patterns)
        seen_messages.add(fingerprint)
        if not code:
            continue

        code_key = f"{normalize_email(target_email)}|{code}|{fingerprint}"
        if code_key in seen_codes:
            continue
        seen_codes.add(code_key)
        events.append({
            "foundAt": utc_now_iso(),
            "targetEmail": normalize_email(target_email),
            "accountEmail": account.get("email") or "",
            "code": code,
            "transportMailbox": message.get("mailbox") or "",
            "messageId": message.get("id") or "",
            "internetMessageId": message.get("internetMessageId") or "",
            "from": message_sender_address(message),
            "toRecipients": message_recipients(message),
            "subject": str(message.get("subject") or ""),
            "bodyPreview": str(message.get("bodyPreview") or "")[:300],
            "receivedDateTime": message.get("receivedDateTime") or "",
            "receivedTimestamp": timestamp_ms,
        })
    return events


def append_events(output_path, events):
    if not events:
        return
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as handle:
        for event in events:
            handle.write(json.dumps(event, ensure_ascii=False) + "\n")


def poll_target(target_email, account, args, patterns, since_timestamp_ms, seen_messages, seen_codes):
    result = collect_messages(account, args.mailboxes, args.top, transport=args.transport)
    events = scan_messages_for_codes(
        result["messages"],
        target_email,
        account,
        args,
        seen_messages,
        seen_codes,
        since_timestamp_ms,
        patterns,
    )
    return result, events


def run_self_test():
    patterns = build_code_patterns([4, 6, 8])
    samples = {
        "您的验证码为：123456，10分钟内有效。": "123456",
        "Your verification code is 987654.": "987654",
        "Use 4567 as your login code.": "4567",
        "Security code: 11223344": "11223344",
    }
    for text, expected in samples.items():
        actual = extract_code(text, patterns)
        if actual != expected:
            raise AssertionError(f"extract_code failed: expected={expected} actual={actual} text={text}")

    account = normalize_account({
        "email": "user@outlook.com",
        "clientId": "client",
        "refreshToken": "refresh",
    })
    if not is_plus_alias_for_account("user+tag@outlook.com", account["email"]):
        raise AssertionError("plus alias matching failed")
    if is_plus_alias_for_account("other+tag@outlook.com", account["email"]):
        raise AssertionError("plus alias mismatch failed")
    parsed = parse_account_line("user@hotmail.com----pass----client-id----refresh-token-with----inside")
    if parsed["refreshToken"] != "refresh-token-with----inside":
        raise AssertionError("account line parsing failed")
    print("self-test passed", flush=True)


def parse_args(argv=None):
    parser = argparse.ArgumentParser(description="Poll authorized Hotmail/Outlook accounts and extract verification codes.")
    parser.add_argument("email_args", nargs="*", help="Email addresses to monitor.")
    parser.add_argument("--emails", default="", help="Comma/space/newline separated email addresses to monitor.")
    parser.add_argument("--account-lines", default="", help="Accounts in email----password----clientId----refreshToken format, one per line.")
    parser.add_argument("--account-lines-file", default="", help="Text file with one email----password----clientId----refreshToken account per line.")
    parser.add_argument("--accounts", default="accounts.json", help="Path to accounts JSON. Defaults to accounts.json.")
    parser.add_argument("--output", default="codes.jsonl", help="Append found codes to this JSONL file.")
    parser.add_argument("--interval", type=float, default=5.0, help="Polling interval in seconds.")
    parser.add_argument("--timeout", type=float, default=0.0, help="Stop after N seconds. 0 means no timeout.")
    parser.add_argument("--once", action="store_true", help="Poll once and exit.")
    parser.add_argument("--exit-after-all", action="store_true", help="Exit after each target email has at least one code.")
    parser.add_argument("--mailboxes", default="INBOX,Junk", help="Comma separated mailboxes. Defaults to INBOX,Junk.")
    parser.add_argument("--top", type=int, default=10, help="Fetch this many newest messages per mailbox.")
    parser.add_argument("--transport", choices=["auto", "graph", "outlook", "imap"], default="auto", help="Mailbox access method.")
    parser.add_argument("--workers", type=int, default=4, help="Concurrent mailbox checks.")
    parser.add_argument("--sender", action="append", default=[], help="Require sender address to contain this text. Repeatable.")
    parser.add_argument("--subject", action="append", default=[], help="Require subject to contain this text. Repeatable.")
    parser.add_argument("--keyword", action="append", default=[], help="Require message text to contain this text. Repeatable.")
    parser.add_argument("--pattern", action="append", default=[], help="Custom regex for extracting a code. First capture group wins. Repeatable.")
    parser.add_argument("--code-lengths", default="6", help="Accepted numeric code lengths, e.g. 4,6,8. Defaults to 6.")
    parser.add_argument("--include-existing", action="store_true", help="Also scan existing recent messages instead of only new messages.")
    parser.add_argument("--since-minutes", type=float, default=0.0, help="When not using --include-existing, include messages newer than N minutes before start.")
    parser.add_argument("--grace-seconds", type=float, default=30.0, help="Default startup grace window for new-message mode.")
    parser.add_argument("--strict-recipient", action="store_true", help="Require the target address to appear in recipients.")
    parser.add_argument("--no-save-refresh-token", action="store_true", help="Do not write rotated refresh tokens back to accounts JSON.")
    parser.add_argument("--self-test", action="store_true", help="Run local extraction tests and exit.")
    parser.add_argument("--quiet", action="store_true", help="Only print found codes and errors.")
    args = parser.parse_args(argv)
    args.mailboxes = [normalize_mailbox_label(item) for item in split_values([args.mailboxes])] or ["INBOX", "Junk"]
    args.top = max(1, min(int(args.top or 10), 50))
    args.workers = max(1, min(int(args.workers or 1), 16))
    return args


def resolve_targets(args, accounts):
    emails = split_emails([args.emails, *args.email_args])
    if not emails:
        emails = prompt_emails()
    if not emails:
        raise RuntimeError("no email addresses provided")

    monitors = []
    missing = []
    for target in emails:
        account = find_account_for_email(accounts, target)
        if not account:
            missing.append(target)
            continue
        monitors.append({"targetEmail": target, "account": account})
    if missing:
        raise RuntimeError("missing account config for: " + ", ".join(missing))
    return monitors


def load_accounts_from_sources(args):
    raw_accounts = []
    if getattr(args, "account_lines", ""):
        accounts, errors = parse_account_lines(args.account_lines)
        if errors:
            raise RuntimeError("invalid --account-lines: " + " | ".join(errors[:5]))
        raw_accounts.extend(accounts)
    if getattr(args, "account_lines_file", ""):
        raw_accounts.extend(load_account_lines_file(args.account_lines_file))

    if raw_accounts:
        accounts = []
        for raw_account in raw_accounts:
            account = normalize_account(raw_account)
            if account and account["enabled"]:
                accounts.append(account)
        if not accounts:
            raise RuntimeError("no usable accounts in account line input")
        return None, accounts, "account-lines"

    return load_accounts(args.accounts)


def print_event(event):
    subject = compact_text(event.get("subject"), 120)
    sender = event.get("from") or "unknown"
    print(
        f"[CODE] target={event['targetEmail']} code={event['code']} "
        f"from={sender} received={event.get('receivedDateTime') or 'unknown'} subject={subject}",
        flush=True,
    )


def main(argv=None):
    args = parse_args(argv)
    if args.self_test:
        run_self_test()
        return 0

    config_data, accounts, container_name = load_accounts_from_sources(args)
    if (args.account_lines or args.account_lines_file) and not args.emails and not args.email_args:
        args.emails = ",".join(account["email"] for account in accounts)
    monitors = resolve_targets(args, accounts)
    lengths = normalize_code_lengths(args.code_lengths)
    patterns = build_code_patterns(lengths, args.pattern)

    started_ms = current_timestamp_ms()
    if args.include_existing:
        since_timestamp_ms = 0
    elif args.since_minutes > 0:
        since_timestamp_ms = started_ms - int(args.since_minutes * 60 * 1000)
    else:
        since_timestamp_ms = started_ms - int(max(0, args.grace_seconds) * 1000)

    source_label = args.accounts if config_data is not None else container_name
    log(f"loaded {len(accounts)} accounts from {source_label} ({container_name})", args.quiet)
    log(f"monitoring {len(monitors)} target(s): {', '.join(item['targetEmail'] for item in monitors)}", args.quiet)
    log(f"mailboxes={','.join(args.mailboxes)} transport={args.transport} interval={args.interval}s", args.quiet)
    if since_timestamp_ms:
        log(f"ignoring messages older than {timestamp_to_iso(since_timestamp_ms)}", args.quiet)

    seen_messages_by_target = {item["targetEmail"]: set() for item in monitors}
    seen_codes = set()
    found_targets = set()
    deadline = time.monotonic() + args.timeout if args.timeout and args.timeout > 0 else None

    try:
        while True:
            changed_tokens = False
            all_events = []
            active_monitors = [item for item in monitors if not (args.exit_after_all and item["targetEmail"] in found_targets)]
            if not active_monitors:
                break

            max_workers = min(args.workers, len(active_monitors))
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = {
                    executor.submit(
                        poll_target,
                        item["targetEmail"],
                        item["account"],
                        args,
                        patterns,
                        since_timestamp_ms,
                        seen_messages_by_target[item["targetEmail"]],
                        seen_codes,
                    ): item
                    for item in active_monitors
                }
                for future in as_completed(futures):
                    monitor = futures[future]
                    target = monitor["targetEmail"]
                    account = monitor["account"]
                    try:
                        result, events = future.result()
                    except Exception as exc:
                        print(f"[ERROR] target={target} account={account.get('email')} error={compact_text(exc)}", file=sys.stderr, flush=True)
                        continue

                    if not args.no_save_refresh_token and set_account_refresh_token(account, result.get("nextRefreshToken")):
                        changed_tokens = True
                    for event in events:
                        found_targets.add(event["targetEmail"])
                        print_event(event)
                    all_events.extend(events)
                    log(
                        f"checked target={target} account={account.get('email')} transport={result.get('transport')} messages={len(result.get('messages') or [])} codes={len(events)}",
                        args.quiet,
                    )

            if changed_tokens and config_data is not None:
                save_accounts_config(args.accounts, config_data)
                log("saved rotated refresh token(s) to accounts file", args.quiet)
            append_events(args.output, all_events)

            if args.once or (args.exit_after_all and len(found_targets) >= len(monitors)):
                break
            if deadline and time.monotonic() >= deadline:
                log("timeout reached", args.quiet)
                break
            sleep_seconds = max(0.5, float(args.interval or 5.0))
            if deadline:
                sleep_seconds = min(sleep_seconds, max(0.0, deadline - time.monotonic()))
            time.sleep(sleep_seconds)
    except KeyboardInterrupt:
        log("stopped by user", args.quiet)

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"[FATAL] {exc}", file=sys.stderr)
        raise SystemExit(1)
