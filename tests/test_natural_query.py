import asyncio
import json
import sys
import types
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]


def install_astrbot_stub():
    astrbot = types.ModuleType("astrbot")
    astrbot.__path__ = []
    api = types.ModuleType("astrbot.api")
    api.AstrBotConfig = dict
    api.logger = types.SimpleNamespace(
        info=lambda *args, **kwargs: None,
        warning=lambda *args, **kwargs: None,
        error=lambda *args, **kwargs: None,
    )

    event_mod = types.ModuleType("astrbot.api.event")

    class AstrMessageEvent:
        def __init__(self, sender_id):
            self.sender_id = sender_id

        def get_sender_id(self):
            return self.sender_id

    class MessageChain:
        pass

    class Filter:
        @staticmethod
        def command(*args, **kwargs):
            return lambda fn: fn

        @staticmethod
        def llm_tool(*args, **kwargs):
            return lambda fn: fn

    event_mod.AstrMessageEvent = AstrMessageEvent
    event_mod.MessageChain = MessageChain
    event_mod.filter = Filter

    star_mod = types.ModuleType("astrbot.api.star")

    class Context:
        pass

    class Star:
        def __init__(self, context):
            self.context = context

    star_mod.Context = Context
    star_mod.Star = Star
    star_mod.register = lambda *args, **kwargs: lambda cls: cls

    sys.modules.update(
        {
            "astrbot": astrbot,
            "astrbot.api": api,
            "astrbot.api.event": event_mod,
            "astrbot.api.star": star_mod,
        }
    )


install_astrbot_stub()
pkg = types.ModuleType("mail_notify")
pkg.__path__ = [str(ROOT)]
sys.modules.setdefault("mail_notify", pkg)

from mail_notify import main as mail_main  # noqa: E402


class FakeEvent:
    def __init__(self, sender_id):
        self.sender_id = sender_id

    def get_sender_id(self):
        return self.sender_id


def make_plugin():
    plugin = mail_main.MailNotifyPlugin.__new__(mail_main.MailNotifyPlugin)
    plugin.config = {
        "admin_uids": ["1"],
        "mail_accounts": [
            {
                "name": "测试邮箱",
                "email": "user@example.com",
                "imap_server": "imap.example.com",
            }
        ],
        "natural_query_default_days": 3,
        "natural_query_max_emails": 10,
        "natural_query_body_chars": 300,
        "natural_query_timeout_seconds": 20,
        "natural_query_fallback_days": 1,
        "display_timezone": "Asia/Shanghai",
    }
    return plugin


def sample_mail():
    return {
        "uid": 1,
        "subject": "Test subject",
        "from_name": "Sender",
        "from_addr": "sender@example.com",
        "date": "2026-12-01 12:00",
        "date_raw": "2026-12-01T12:00:00+08:00",
        "body": "Hello",
    }


class NaturalQueryTests(unittest.TestCase):
    def test_timeout_falls_back_to_configured_days(self):
        plugin = make_plugin()
        with patch.object(
            mail_main,
            "imap_query_since",
            side_effect=[TimeoutError("read timed out"), [sample_mail()]],
        ) as query:
            result = asyncio.run(
                plugin.llm_mail_query_natural(FakeEvent("1"), query="", days=7)
            )

        payload = json.loads(result)
        self.assertEqual(payload["requested_days"], 7)
        self.assertEqual(payload["effective_days"], 1)
        self.assertEqual(len(payload["emails"]), 1)
        self.assertEqual(query.call_count, 2)

    def test_non_admin_is_denied_before_query(self):
        plugin = make_plugin()
        with patch.object(mail_main, "imap_query_since") as query:
            result = asyncio.run(
                plugin.llm_mail_query_natural(FakeEvent("2"), query="", days=3)
            )

        self.assertIn("无权限", result)
        query.assert_not_called()


if __name__ == "__main__":
    unittest.main()
