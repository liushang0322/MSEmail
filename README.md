# Hotmail/Outlook Code Monitor

This project polls authorized Hotmail/Outlook mailboxes and extracts numeric verification codes from new mail.

It cannot read a mailbox from only an email address. Microsoft still requires authorization. The recommended input format is one account per line: `email----password----clientId----refreshToken`.

## Setup

1. Start the web UI.
2. Paste one or more account lines in this exact format: `email----password----clientId----refreshToken`.
3. Optional: set `HTTP_PROXY` and `HTTPS_PROXY` if Microsoft APIs need a local proxy.

`accounts.json` is still supported for CLI/backward compatibility, including the `hotmailAccounts` shape used by `D:\AI\gptfreeregister`.

## Web UI

Start the local browser UI:

```bat
start-web.bat
```

Or run it directly:

```powershell
python web_monitor.py
```

It opens `http://127.0.0.1:8765/`. Paste one account per line, adjust filters if needed, then click `开始监控` or `检查一次`.

Example line:

```text
user@hotmail.com----password----client-id----refresh-token
```

The web page sends account lines only to the local backend running on your machine. The backend uses them in memory, polls mailboxes, and returns found codes. The page preview hides password/token values.

## CLI Usage

Poll one mailbox until stopped:

```powershell
python ms_code_monitor.py user@hotmail.com
```

Poll accounts from four-part lines without `accounts.json`:

```powershell
python ms_code_monitor.py --account-lines-file accounts.txt --exit-after-all --timeout 300
```

Poll multiple mailboxes and exit after all have a code:

```powershell
python ms_code_monitor.py --emails "a@hotmail.com,b@outlook.com" --exit-after-all --timeout 300
```

Use the Windows launcher:

```bat
start-monitor.bat --emails "a@hotmail.com,b@outlook.com"
```

Useful options:

```text
--interval 5              Poll every 5 seconds
--timeout 300             Stop after 300 seconds
--once                    Check once and exit
--mailboxes INBOX,Junk    Search inbox and junk mail
--sender account          Filter sender address
--subject OpenAI          Filter subject text
--keyword verification    Filter full message text
--code-lengths 4,6,8      Accept 4/6/8 digit codes
--include-existing        Also scan older messages
--transport imap          Force graph/outlook/imap instead of auto
```

Found codes are printed to the terminal and appended to `codes.jsonl`.

## Notes

The script tries Microsoft Graph, Outlook REST, then IMAP XOAUTH2. When Microsoft rotates a refresh token, the new token is written back to `accounts.json` unless `--no-save-refresh-token` is used.
