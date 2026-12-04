"""Prints one saved message from the inbox folder, as the client would receive it."""
import sys
from email import message_from_bytes, policy
from pathlib import Path

wanted = sys.argv[1]
for path in sorted(Path("inbox").glob("*.eml")):
    msg = message_from_bytes(path.read_bytes(), policy=policy.default)
    if wanted in msg["Subject"]:
        print(f"From:    {msg['From']}")
        print(f"To:      {msg['To']}")
        print(f"Subject: {msg['Subject']}")
        print()
        print(msg.get_content().replace("\r\n", "\n").rstrip())
        break
else:
    sys.exit(f"No message for {wanted}")
