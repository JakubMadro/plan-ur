import json
import os
import sys
import threading
from collections import Counter
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import notify_changes as nc
from generate_calendar import generate_ics

TODAY = date(2026, 12, 1)


def ev(day, start, end, text):
    return (datetime(2026, 12, day, *start), datetime(2026, 12, day, *end), text)


CHEMIA = ev(23, (10, 45), (13, 0), "Chemia C13 Dr K. Baran, A4 404")
WYKLAD = ev(10, (8, 15), (9, 45), "Chemia ogólna i medyczna, Wykład 1, G4 - AULA- 101")


def test_no_changes():
    assert nc.find_changes(Counter([CHEMIA]), Counter([CHEMIA]), TODAY) == []


def test_moved_class_is_one_change():
    moved = ev(22, (9, 45), (12, 0), CHEMIA[2])
    changes = nc.find_changes(Counter([CHEMIA, WYKLAD]), Counter([moved, WYKLAD]), TODAY)
    assert changes == [(CHEMIA, moved)]
    assert "śr. 23.12, 10:45-13:00 → wt. 22.12, 09:45-12:00" in nc.format_change(*changes[0])


def test_room_change_shows_old_and_new():
    new = (*WYKLAD[:2], "Chemia ogólna i medyczna, Wykład 1, A1 Mała aula")
    changes = nc.find_changes(Counter([WYKLAD]), Counter([new]), TODAY)
    assert changes == [(WYKLAD, new)]
    text = nc.format_change(*changes[0])
    assert "A1 Mała aula" in text and "Wcześniej: " + WYKLAD[2] in text


def test_different_subjects_are_added_and_removed():
    assert nc.find_changes(Counter([CHEMIA]), Counter([WYKLAD]), TODAY) == [(None, WYKLAD), (CHEMIA, None)]


def test_past_changes_are_skipped():
    assert nc.find_changes(Counter([WYKLAD]), Counter(), date(2026, 12, 11)) == []


def test_messages_fit_telegram_limit():
    changes = [(None, ev(5, (8, 0), (9, 0), f"Zajęcia {i} " + "x" * 300)) for i in range(60)]
    messages = nc.build_messages("6", changes)
    assert len(messages) > 1
    assert all(len(m) <= nc.MESSAGE_LIMIT for m in messages)
    assert "jeszcze 20" in messages[-1]


@pytest.fixture
def telegram(monkeypatch):
    """Lokalny zamiennik API Telegrama; `statuses` to kolejne kody odpowiedzi."""
    received, statuses = [], []

    class Handler(BaseHTTPRequestHandler):
        def do_POST(self):
            body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            received.append((self.path, body))
            self.send_response(statuses.pop(0) if statuses else 200)
            self.end_headers()
            self.wfile.write(b"{}")

        def log_message(self, *args):
            pass

    server = HTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    monkeypatch.setenv("no_proxy", "127.0.0.1")
    monkeypatch.setattr(nc, "TELEGRAM_API", f"http://127.0.0.1:{server.server_port}")
    monkeypatch.setattr(nc.time, "sleep", lambda s: None)
    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", "TOKEN")
    monkeypatch.setenv("TELEGRAM_CHAT_ID_6", "42")
    monkeypatch.delenv("TELEGRAM_CHAT_ID_13", raising=False)
    yield received, statuses
    server.shutdown()
    server.server_close()


@pytest.fixture
def ics(tmp_path):
    def make(name, *texts):
        path = tmp_path / name
        start, end = datetime(2099, 1, 5, 8), datetime(2099, 1, 5, 9)
        generate_ics([{"start": start, "end": end, "text": t} for t in texts], path)
        return str(path)

    return make


def test_sends_to_group_chat(telegram, ics):
    received, statuses = telegram
    statuses.append(500)  # pierwsza próba pada, druga przechodzi
    assert nc.main(["6", ics("a.ics", "Anatomia\nsala 1"), ics("b.ics", "Anatomia\nsala 2")]) == 0
    assert len(received) == 2
    path, body = received[-1]
    assert path == "/botTOKEN/sendMessage"
    assert body["chat_id"] == "42"
    assert "Anatomia, sala 2" in body["text"]


def test_nothing_sent_without_chat_or_changes(telegram, ics):
    received, _ = telegram
    a, b = ics("a.ics", "Anatomia   C1"), ics("b.ics", "Anatomia C1")
    assert nc.main(["6", a, b]) == 0  # różnią się tylko odstępami
    assert nc.main(["13", a, ics("c.ics", "Chemia")]) == 0
    assert nc.main(["6", "nie_ma.ics", b]) == 0
    assert received == []


def test_empty_plan_sends_warning(telegram, ics):
    assert nc.main(["6", ics("a.ics", "Anatomia"), ics("b.ics")]) == 0
    assert "pusty" in telegram[0][0][1]["text"]


def test_rejected_message_fails_without_leaking_token(telegram, capsys):
    telegram[1].append(401)
    assert nc.main(["6", "--test"]) == 1
    out = capsys.readouterr().out
    assert "HTTP 401" in out and "TOKEN" not in out
