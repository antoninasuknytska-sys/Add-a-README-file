import io
import json
import sys
import types
import unittest
from datetime import datetime, timezone
from unittest import mock

import unread_messages
from unread_messages import (Message, demo_source, get_all_unread, meta_source,
                             sources_from_env, telegram_source)


class GetAllUnreadTest(unittest.TestCase):
    def test_merges_sources_newest_first(self):
        result = get_all_unread([demo_source])
        self.assertEqual(len(result), 3)
        dates = [m.received for m in result]
        self.assertEqual(dates, sorted(dates, reverse=True))

    def test_broken_source_does_not_hide_others(self):
        def broken():
            raise ConnectionError("немає мережі")

        extra = Message("Viber", "Іра", "Привіт", datetime(2026, 1, 1, tzinfo=timezone.utc))
        with mock.patch("sys.stderr", io.StringIO()):
            result = get_all_unread([broken, lambda: [extra]])
        self.assertEqual(result, [extra])

    def test_no_sources(self):
        self.assertEqual(get_all_unread([]), [])


class SourcesFromEnvTest(unittest.TestCase):
    def test_nothing_configured(self):
        self.assertEqual(sources_from_env({}), [])

    def test_all_configured(self):
        env = {"IMAP_USER": "a@gmail.com", "IMAP_PASSWORD": "x",
               "TELEGRAM_API_ID": "123", "TELEGRAM_API_HASH": "abc",
               "META_PAGE_ID": "42", "META_PAGE_TOKEN": "t"}
        names = [s.__name__ for s in sources_from_env(env)]
        self.assertEqual(names, ["Gmail (a@gmail.com)", "Telegram", "Facebook", "Instagram"])


class MetaSourceTest(unittest.TestCase):
    def test_only_unread_conversations_and_paging(self):
        pages = [
            {"data": [
                {"unread_count": 2, "updated_time": "2026-12-01T10:00:00+0000",
                 "snippet": "Привіт!", "senders": {"data": [
                     {"id": "42", "name": "Моя сторінка"}, {"id": "7", "name": "Оля"}]}},
                {"unread_count": 0, "updated_time": "2026-12-01T09:00:00+0000",
                 "snippet": "старе", "senders": {"data": []}},
             ], "paging": {"next": "https://graph.facebook.com/next"}},
            {"data": [
                {"unread_count": 1, "updated_time": "2026-12-02T08:00:00+0000",
                 "senders": {"data": [{"id": "9", "username": "ira_ph"}]}},
            ]},
        ]
        responses = iter(io.BytesIO(json.dumps(p).encode()) for p in pages)
        with mock.patch.object(unread_messages.urllib.request, "urlopen",
                               side_effect=lambda *a, **k: next(responses)) as urlopen:
            result = meta_source("42", "t", "instagram")()
        self.assertEqual(urlopen.call_count, 2)
        self.assertIn("platform=instagram", urlopen.call_args_list[0].args[0])
        self.assertEqual([(m.source, m.sender) for m in result],
                         [("Instagram", "Оля"), ("Instagram", "ira_ph")])
        self.assertTrue(result[0].subject.startswith("Привіт!"))


class TelegramSourceTest(unittest.TestCase):
    def test_reads_unread_from_non_archived_chats(self):
        date = datetime(2026, 12, 3, tzinfo=timezone.utc)
        dialogs = [
            types.SimpleNamespace(name="Мама", unread_count=2, archived=False, entity="mama"),
            types.SimpleNamespace(name="Тихий чат", unread_count=0, archived=False, entity="q"),
            types.SimpleNamespace(name="Архів", unread_count=5, archived=True, entity="a"),
        ]
        msgs = {"mama": [types.SimpleNamespace(message="Ти де?", date=date),
                         types.SimpleNamespace(message="", date=date)]}

        class FakeClient:
            def __init__(self, *args):
                pass
            def __enter__(self):
                return self
            def __exit__(self, *exc):
                return False
            def iter_dialogs(self):
                return dialogs
            def iter_messages(self, entity, limit):
                return msgs[entity][:limit]

        fake = types.ModuleType("telethon.sync")
        fake.TelegramClient = FakeClient
        with mock.patch.dict(sys.modules, {"telethon": types.ModuleType("telethon"),
                                           "telethon.sync": fake}):
            result = telegram_source(1, "h")()
        self.assertEqual([(m.sender, m.subject) for m in result],
                         [("Мама", "Ти де?"), ("Мама", "(медіа)")])


if __name__ == "__main__":
    unittest.main()
