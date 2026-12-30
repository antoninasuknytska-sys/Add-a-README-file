"""Збирає всі непрочитані повідомлення з різних джерел в одному місці.

Використання:
    python unread_messages.py          # усі джерела, для яких задано налаштування
    python unread_messages.py --demo   # демо-дані, без акаунтів

Кожне джерело вмикається, коли задано його змінні середовища:

  Gmail (або інша пошта з IMAP):
    IMAP_USER=you@gmail.com
    IMAP_PASSWORD=<пароль застосунку Google>
    IMAP_HOST=imap.gmail.com                 (необов'язково, це значення за замовчуванням)

  Telegram (ваш особистий акаунт; потрібно: pip install telethon):
    TELEGRAM_API_ID=<число з my.telegram.org>
    TELEGRAM_API_HASH=<рядок з my.telegram.org>
    Під час першого запуску Telegram попросить номер телефону й код.

  Facebook Messenger та Instagram Direct — лише для сторінки Facebook
  і пов'язаного бізнес-/автор-акаунта Instagram (Meta не дає доступу
  до особистих повідомлень):
    META_PAGE_ID=<ID сторінки>
    META_PAGE_TOKEN=<токен доступу сторінки>

  WhatsApp: офіційного способу читати повідомлення особистого акаунта немає.
"""

from __future__ import annotations

import argparse
import email
import imaplib
import json
import os
import urllib.parse
import urllib.request
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from email.header import decode_header, make_header
from email.utils import parsedate_to_datetime
from typing import Callable, Iterable, List

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


@dataclass
class Message:
    source: str      # звідки повідомлення (Gmail, Telegram, ...)
    sender: str
    subject: str     # тема або початок тексту
    received: datetime


# Джерело — будь-яка функція без аргументів, що повертає непрочитані повідомлення.
Source = Callable[[], Iterable[Message]]


def get_all_unread(sources: Iterable[Source]) -> List[Message]:
    """Головна функція: збирає непрочитані з усіх джерел, найновіші — першими.

    Якщо одне джерело недоступне, решта все одно показуються.
    """
    messages: List[Message] = []
    for source in sources:
        try:
            messages.extend(source())
        except Exception as exc:  # одне зламане джерело не має ламати все
            name = getattr(source, "__name__", repr(source))
            print(f"⚠️  Не вдалося отримати повідомлення з {name}: {exc}", file=sys.stderr)
    return sorted(messages, key=lambda m: m.received, reverse=True)


# ---------- Джерела ----------

def imap_source(host: str, user: str, password: str, folder: str = "INBOX",
                label: str = "Gmail") -> Source:
    """Непрочитані листи з будь-якої пошти з IMAP (Gmail, Ukr.net, Outlook...)."""

    def _decode(value: str | None) -> str:
        return str(make_header(decode_header(value))) if value else ""

    def fetch() -> List[Message]:
        result = []
        with imaplib.IMAP4_SSL(host) as conn:
            conn.login(user, password)
            conn.select(folder, readonly=True)  # readonly: листи лишаються непрочитаними
            _, data = conn.search(None, "UNSEEN")
            for num in data[0].split():
                _, msg_data = conn.fetch(num, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])")
                msg = email.message_from_bytes(msg_data[0][1])
                try:
                    received = parsedate_to_datetime(msg["Date"])
                except (TypeError, ValueError):
                    received = datetime.now(timezone.utc)
                if received.tzinfo is None:
                    received = received.replace(tzinfo=timezone.utc)
                result.append(Message(label, _decode(msg["From"]),
                                      _decode(msg["Subject"]) or "(без теми)", received))
        return result

    fetch.__name__ = f"{label} ({user})"
    return fetch


def telegram_source(api_id: int, api_hash: str, per_chat_limit: int = 20,
                    session_file: str = "telegram_unread") -> Source:
    """Непрочитані повідомлення з чатів, груп і каналів Telegram.

    Повідомлення лише читаються і не позначаються як прочитані.
    Сесія зберігається у файлі <session_file>.session — тримайте його в таємниці.
    """

    def fetch() -> List[Message]:
        try:
            from telethon.sync import TelegramClient
        except ImportError:
            raise RuntimeError("встановіть бібліотеку: pip install telethon") from None

        result = []
        with TelegramClient(session_file, api_id, api_hash) as client:
            for dialog in client.iter_dialogs():
                if dialog.unread_count <= 0 or dialog.archived:
                    continue
                limit = min(dialog.unread_count, per_chat_limit)
                for msg in client.iter_messages(dialog.entity, limit=limit):
                    text = (msg.message or "").strip() or "(медіа)"
                    result.append(Message("Telegram", dialog.name, text[:200], msg.date))
        return result

    fetch.__name__ = "Telegram"
    return fetch


def meta_source(page_id: str, page_token: str, platform: str,
                api_version: str = "v21.0") -> Source:
    """Непрочитані розмови сторінки Facebook (platform="messenger")
    або пов'язаного бізнес-акаунта Instagram (platform="instagram")."""
    label = "Instagram" if platform == "instagram" else "Facebook"

    def fetch() -> List[Message]:
        query = urllib.parse.urlencode({
            "platform": platform,
            "fields": "unread_count,updated_time,snippet,senders",
            "access_token": page_token,
        })
        url = f"https://graph.facebook.com/{api_version}/{page_id}/conversations?{query}"
        result = []
        while url:
            with urllib.request.urlopen(url, timeout=30) as resp:
                data = json.load(resp)
            for conv in data.get("data", []):
                unread = conv.get("unread_count", 0)
                if not unread:
                    continue
                senders = [s.get("name") or s.get("username") or "?"
                           for s in conv.get("senders", {}).get("data", [])
                           if s.get("id") != page_id]
                received = datetime.strptime(conv["updated_time"], "%Y-%m-%dT%H:%M:%S%z")
                text = conv.get("snippet") or "(без тексту)"
                result.append(Message(label, ", ".join(senders) or "?",
                                      f"{text[:200]}  ({unread} непрочит.)", received))
            url = data.get("paging", {}).get("next")
        return result

    fetch.__name__ = label
    return fetch


def sources_from_env(env=os.environ) -> List[Source]:
    """Вмикає кожне джерело, для якого задано змінні середовища."""
    sources: List[Source] = []
    if env.get("IMAP_USER") and env.get("IMAP_PASSWORD"):
        sources.append(imap_source(env.get("IMAP_HOST", "imap.gmail.com"),
                                   env["IMAP_USER"], env["IMAP_PASSWORD"]))
    if env.get("TELEGRAM_API_ID") and env.get("TELEGRAM_API_HASH"):
        sources.append(telegram_source(int(env["TELEGRAM_API_ID"]), env["TELEGRAM_API_HASH"]))
    if env.get("META_PAGE_ID") and env.get("META_PAGE_TOKEN"):
        for platform in ("messenger", "instagram"):
            sources.append(meta_source(env["META_PAGE_ID"], env["META_PAGE_TOKEN"], platform))
    return sources


def demo_source() -> List[Message]:
    """Приклад даних, щоб побачити, як це виглядає без підключення акаунтів."""
    utc = timezone.utc
    return [
        Message("Gmail", "Оля <olya@example.com>", "Фото з фотосесії готові!",
                datetime(2026, 11, 17, 9, 30, tzinfo=utc)),
        Message("Telegram", "Мама", "Ти сьогодні прийдеш на вечерю?",
                datetime(2026, 11, 17, 11, 5, tzinfo=utc)),
        Message("Instagram", "Андрій", "Глянь, будь ласка, нові фото",
                datetime(2026, 11, 16, 18, 42, tzinfo=utc)),
    ]


# ---------- Вивід ----------

def print_unread(messages: List[Message]) -> None:
    if not messages:
        print("🎉 Непрочитаних повідомлень немає!")
        return
    print(f"📬 Непрочитаних повідомлень: {len(messages)}\n")
    for m in messages:
        when = m.received.astimezone().strftime("%d.%m %H:%M")
        print(f"[{m.source}] {when}  {m.sender}\n    {m.subject}\n")


def main() -> None:
    parser = argparse.ArgumentParser(description="Усі непрочитані повідомлення в одному місці")
    parser.add_argument("--demo", action="store_true", help="показати демо-дані")
    args = parser.parse_args()

    sources = [demo_source] if args.demo else sources_from_env()
    if not sources:
        sys.exit("Жодне джерело не налаштовано. Див. опис на початку файлу "
                 "або запустіть з --demo.")

    print_unread(get_all_unread(sources))

if __name__ == "__main__":
    main()
