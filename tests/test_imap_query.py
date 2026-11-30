import sys
import types
import unittest
from datetime import datetime, timezone
from email.message import EmailMessage
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
pkg = types.ModuleType("mail_notify")
pkg.__path__ = [str(ROOT)]
sys.modules.setdefault("mail_notify", pkg)

from mail_notify import imap_client  # noqa: E402


class FakeConnection:
    def __init__(self, raw_message: bytes):
        self.raw_message = raw_message
        self.fetched_uids = []
        self.logged_out = False

    def uid(self, command, *args):
        if command == "search":
            return "OK", [b"1 2 3 4 5"]
        if command == "fetch":
            self.fetched_uids.append(args[0])
            return "OK", [(b"1", self.raw_message)]
        raise AssertionError(f"unexpected command: {command}")

    def logout(self):
        self.logged_out = True


def sample_message() -> bytes:
    message = EmailMessage()
    message["Subject"] = "Test subject"
    message["From"] = "Sender <sender@example.com>"
    message["Date"] = "Mon, 30 Nov 2026 12:00:00 +0000"
    message.set_content("Hello from the test message.")
    return message.as_bytes()


class ImapQuerySinceTests(unittest.TestCase):
    def test_limit_and_timeout_are_forwarded(self):
        connection = FakeConnection(sample_message())
        account = {"imap_server": "imap.example.com", "email": "user@example.com"}

        with patch.object(imap_client, "_connect", return_value=connection) as connect:
            results = imap_client.imap_query_since(
                account,
                datetime(2026, 11, 1, tzinfo=timezone.utc),
                max_body_len=300,
                limit=2,
                timeout=12,
            )

        connect.assert_called_once_with(account, timeout=12)
        self.assertEqual(connection.fetched_uids, [b"4", b"5"])
        self.assertEqual(len(results), 2)
        self.assertTrue(connection.logged_out)


if __name__ == "__main__":
    unittest.main()
