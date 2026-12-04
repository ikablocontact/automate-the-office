"""A mail server for tests. It listens on this PC only (127.0.0.1) and saves every message to the inbox folder.
Nothing is ever delivered anywhere else. Stop it with Ctrl+C."""
import time
from email import message_from_bytes
from pathlib import Path

from aiosmtpd.controller import Controller

HOST, PORT = "127.0.0.1", 8025
INBOX = Path("inbox")


class SaveToInbox:
    count = 0

    async def handle_DATA(self, server, session, envelope):
        SaveToInbox.count += 1
        n, to = SaveToInbox.count, envelope.rcpt_tos[0]
        msg = message_from_bytes(envelope.content)
        INBOX.mkdir(exist_ok=True)
        (INBOX / f"{n:02d}_{to}.eml").write_bytes(envelope.content)
        print(f"{n:02d}  {to:<30} {msg['Subject']}", flush=True)
        return "250 Message saved to the inbox folder"


if __name__ == "__main__":
    controller = Controller(SaveToInbox(), hostname=HOST, port=PORT)
    controller.start()
    print(f"Test mail server on {HOST}:{PORT} (this PC only, nothing leaves it)", flush=True)
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        controller.stop()
