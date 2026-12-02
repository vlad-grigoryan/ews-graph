"""A typical exchangelib script: app-only OAuth as in the exchangelib docs, then a short inbox report.

inbox_report_ewsgraph.py is the same file with one line changed, the import. Run both and compare:

    .venv/bin/python examples/inbox_report_exchangelib.py     # EWS, works until EWS is switched off
    .venv/bin/python examples/inbox_report_ewsgraph.py        # Microsoft Graph

Reads only, nothing is sent or changed. Settings come from .env.live in the project root (or the file
given as the first argument): EWSGRAPH_TENANT_ID, EWSGRAPH_CLIENT_ID, EWSGRAPH_CLIENT_SECRET,
EWSGRAPH_MAILBOX. No value is printed.
"""

import sys
import time
from pathlib import Path

from exchangelib import IMPERSONATION, OAUTH2, Account, Configuration, Identity, OAuth2Credentials, Q


def read_settings(path):
    settings = {}
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        if "=" in line and not line.lstrip().startswith("#"):
            key, value = line.split("=", 1)
            settings[key.strip()] = value.strip().strip("'\"")
    return settings


env = read_settings(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).resolve().parents[1] / ".env.live")
MAILBOX = env["EWSGRAPH_MAILBOX"]

started = time.monotonic()
credentials = OAuth2Credentials(
    client_id=env["EWSGRAPH_CLIENT_ID"],
    client_secret=env["EWSGRAPH_CLIENT_SECRET"],
    tenant_id=env["EWSGRAPH_TENANT_ID"],
    identity=Identity(primary_smtp_address=MAILBOX),
)
config = Configuration(server="outlook.office365.com", credentials=credentials, auth_type=OAUTH2)
account = Account(primary_smtp_address=MAILBOX, config=config, autodiscover=False, access_type=IMPERSONATION)

inbox = account.inbox
print("messages in the inbox:", inbox.all().count())
print("unread:", inbox.filter(is_read=False).count())
print("important or unread:", inbox.filter(Q(importance="High") | Q(is_read=False)).count())

print("\n5 newest (* = unread):")
for msg in inbox.all().order_by("-datetime_received")[:5]:
    unread = " " if msg.is_read else "*"
    print(f"  {unread} {msg.datetime_received:%Y-%m-%d %H:%M}  {msg.sender.email_address}  {msg.subject}")

print("\nwith attachments:")
for msg in inbox.filter(has_attachments=True).order_by("-datetime_received")[:10]:
    files = ", ".join(f"{a.name} ({a.size} bytes)" for a in msg.attachments)
    print(f"  {msg.subject}: {files}")

print(f"\ntook {time.monotonic() - started:.1f} s")
