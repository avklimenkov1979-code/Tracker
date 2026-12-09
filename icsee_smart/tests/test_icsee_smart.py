import socket
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import icsee_smart as m  # noqa: E402


def test_alert_gate_needs_confirmation_and_cooldown():
    g = m.AlertGate(confirm=2, window=3, cooldown=60)
    assert not g.update(True, 0)        # один кадр — ещё не тревога
    assert g.update(True, 1)            # второй подряд — тревога
    assert not g.update(True, 2)        # пауза 60 с
    assert not g.update(False, 70)
    assert g.update(True, 71)           # пауза прошла, 2 из 3 кадров с человеком


def test_rtsp_candidates_escape_password():
    urls = m.rtsp_candidates("192.168.1.5", "admin", "p@ss&1")
    assert urls[0].startswith("rtsp://192.168.1.5:554/user=admin&password=p%40ss%261&")
    assert "rtsp://admin:p%40ss%261@192.168.1.5:554/stream0" in urls


def test_hide_password():
    assert "s3cr" not in m.hide_password("rtsp://1.2.3.4:554/user=admin&password=s3cr&channel=1")
    assert m.hide_password("rtsp://admin:s3cr@1.2.3.4:554/stream0") == "rtsp://admin:***@1.2.3.4:554/stream0"


def test_find_cameras_by_icsee_port():
    s = socket.socket()
    s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        s.bind(("127.0.0.1", m.ICSEE_PORT))
    except OSError:
        return  # порт занят — пропускаем
    s.listen()
    try:
        assert "127.0.0.1" in m.find_cameras("127.0.0.9")
    finally:
        s.close()
