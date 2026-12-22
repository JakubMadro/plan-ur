"""Porównuje poprzedni i nowy kalendarz grupy i wysyła listę zmian na Telegram.

Użycie:
    python notify_changes.py GRUPA STARY.ics NOWY.ics
    python notify_changes.py GRUPA --test      # wysyła wiadomość próbną

Konfiguracja (zmienne środowiskowe, w GitHub Actions ustawiane jako sekrety):
    TELEGRAM_BOT_TOKEN       token bota od @BotFather
    TELEGRAM_CHAT_ID_<GRUPA> czat, który dostaje zmiany danej grupy, np. TELEGRAM_CHAT_ID_6

Bez tych zmiennych zmiany są tylko wypisywane w logu.
"""
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request
from collections import Counter
from datetime import datetime
from zoneinfo import ZoneInfo

from icalendar import Calendar

TELEGRAM_API = os.environ.get("TELEGRAM_API", "https://api.telegram.org")
MESSAGE_LIMIT = 4000  # Telegram przyjmuje do 4096 znaków
MAX_CHANGES = 40  # przy nowym semestrze zmienia się wszystko - nie zasypujemy czatu
MAX_MOVE_DAYS = 14  # dalsze przesunięcie pokazujemy jako osobne usunięcie i dodanie
DAYS = ["pon.", "wt.", "śr.", "czw.", "pt.", "sob.", "niedz."]


def load_events(path):
    """Zwraca Counter zajęć (początek, koniec, opis) z pliku ICS."""
    with open(path, "rb") as f:
        cal = Calendar.from_ical(f.read())
    events = Counter()
    for ev in cal.walk("VEVENT"):
        lines = str(ev.get("description", "")).split("\n")
        # Same różnice w odstępach nie są zmianą planu.
        text = ", ".join(" ".join(line.split()) for line in lines if line.strip())
        events[(ev.decoded("dtstart"), ev.decoded("dtend"), text)] += 1
    return events


def subject(text):
    """Nazwa przedmiotu bez numeru zajęć, prowadzącego i sali: 'Chemia C13 Dr K. Baran' -> 'chemia'."""
    name = re.split(r"\s+(?:[a-z]{1,2}\s?\d|\d|gr\b|dr\b|prof\b|lek\b|mgr\b|sala\b)|,", text.casefold())[0]
    return name.strip()


def _pair(removed, added, matches):
    """Łączy usunięte zajęcia z dodanymi, zaczynając od najbliższych w czasie."""
    candidates = sorted(
        (abs(old[0] - new[0]), i, j)
        for i, old in enumerate(removed)
        for j, new in enumerate(added)
        if matches(old, new)
    )
    used_old, used_new, pairs = set(), set(), []
    for _, i, j in candidates:
        if i not in used_old and j not in used_new:
            used_old.add(i)
            used_new.add(j)
            pairs.append((removed[i], added[j]))
    removed[:] = [e for i, e in enumerate(removed) if i not in used_old]
    added[:] = [e for j, e in enumerate(added) if j not in used_new]
    return pairs


def find_changes(old, new, today):
    """Zwraca posortowaną listę par (przed, po); None oznacza zajęcia dodane lub usunięte."""
    removed = sorted((old - new).elements())
    added = sorted((new - old).elements())

    def near(a, b):
        return abs((a[0].date() - b[0].date()).days) <= MAX_MOVE_DAYS

    changes = _pair(removed, added, lambda a, b: a[2] == b[2] and near(a, b))
    changes += _pair(removed, added, lambda a, b: a[0].date() == b[0].date() and subject(a[2]) == subject(b[2]))
    changes += _pair(removed, added, lambda a, b: subject(a[2]) == subject(b[2]) and near(a, b))
    changes += [(e, None) for e in removed] + [(None, e) for e in added]

    # Zmiany dotyczące wyłącznie przeszłości nikogo już nie interesują.
    changes = [c for c in changes if any(e and e[0].date() >= today for e in c)]
    return sorted(changes, key=lambda c: min(e[0] for e in c if e))


def _when(event):
    start, end, _ = event
    return f"{DAYS[start.weekday()]} {start:%d.%m}, {start:%H:%M}-{end:%H:%M}"


def format_change(before, after):
    if before is None:
        return f"➕ Dodano: {after[2]}\n{_when(after)}"
    if after is None:
        return f"❌ Usunięto: {before[2]}\n{_when(before)}"
    lines = [f"✏️ Zmieniono: {after[2]}"]
    if before[2] != after[2]:
        lines.append(f"Wcześniej: {before[2]}")
    if before[:2] != after[:2]:
        lines.append(f"{_when(before)} → {_when(after)}")
    else:
        lines.append(_when(after))
    return "\n".join(lines)


def build_messages(group, changes):
    """Składa zmiany w wiadomości mieszczące się w limicie Telegrama."""
    parts = [f"📅 Zmiany w planie zajęć, grupa {group} ({len(changes)})"]
    parts += [format_change(*c)[:MESSAGE_LIMIT] for c in changes[:MAX_CHANGES]]
    if len(changes) > MAX_CHANGES:
        parts.append(f"…i jeszcze {len(changes) - MAX_CHANGES}. Całość jest w kalendarzu.")

    messages = [parts[0]]
    for part in parts[1:]:
        if len(messages[-1]) + len(part) + 2 > MESSAGE_LIMIT:
            messages.append(part)
        else:
            messages[-1] += "\n\n" + part
    return messages


def send_telegram(token, chat_id, text, attempts=3, delay=5):
    request = urllib.request.Request(
        f"{TELEGRAM_API}/bot{token}/sendMessage",
        data=json.dumps({"chat_id": chat_id, "text": text}).encode(),
        headers={"Content-Type": "application/json"},
    )
    for attempt in range(1, attempts + 1):
        try:
            with urllib.request.urlopen(request, timeout=30):
                return
        except urllib.error.HTTPError as e:
            error = f"HTTP {e.code}: {e.read().decode(errors='replace')}"
            retry = e.code == 429 or e.code >= 500
        except OSError as e:
            error, retry = str(e), True
        if not retry or attempt == attempts:
            raise RuntimeError(f"Telegram nie przyjął wiadomości ({error})")
        time.sleep(delay * attempt)


def main(argv):
    group, args = argv[0], argv[1:]
    if args == ["--test"]:
        messages = [f"✅ Powiadomienia działają. Dam znać, gdy zmieni się plan grupy {group}."]
    else:
        old_path, new_path = args
        if not os.path.exists(old_path):
            print(f"Grupa {group}: brak poprzedniego kalendarza, nie ma z czym porównać.")
            return 0
        old, new = load_events(old_path), load_events(new_path)
        if old and not new:
            messages = [
                f"⚠️ Nowy plan grupy {group} jest pusty. Prawdopodobnie UR zmienił układ pliku, "
                "sprawdź plan na stronie uczelni."
            ]
        else:
            changes = find_changes(old, new, datetime.now(ZoneInfo("Europe/Warsaw")).date())
            if not changes:
                print(f"Grupa {group}: bez zmian w planie.")
                return 0
            messages = build_messages(group, changes)

    print("\n\n".join(messages))
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    chat_id = os.environ.get(f"TELEGRAM_CHAT_ID_{group}")
    if not token or not chat_id:
        print(f"Grupa {group}: brak TELEGRAM_BOT_TOKEN lub TELEGRAM_CHAT_ID_{group}, nie wysyłam.")
        return 0
    try:
        for message in messages:
            send_telegram(token, chat_id, message)
    except RuntimeError as e:
        print(f"::error::Grupa {group}: {e}")
        return 1
    print(f"Grupa {group}: wysłano powiadomienie na Telegram.")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
