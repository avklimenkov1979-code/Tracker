#!/usr/bin/env python3
"""Умные камеры iCSee: нейросеть ищет людей и шлёт фото в Telegram.

Первый запуск — мастер настройки: сам находит камеры iCSee в домашней сети,
подбирает адрес видеопотока, подключает Telegram-бота. Дальше программа
следит за камерами и присылает снимок, когда в кадре появляется человек.

Команды боту в Telegram:
  /foto  — прислать снимки со всех камер сейчас
  /pause — не присылать тревоги
  /go    — снова присылать тревоги
  /status — состояние камер
"""
from __future__ import annotations

import argparse
import concurrent.futures
import ipaddress
import json
import os
import socket
import sys
import threading
import time
from collections import deque
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

# OpenCV читает RTSP через ffmpeg: TCP надёжнее UDP по Wi-Fi, таймаут 5 с.
os.environ.setdefault(
    "OPENCV_FFMPEG_CAPTURE_OPTIONS", "rtsp_transport;tcp|timeout;5000000"
)

HERE = Path(__file__).resolve().parent
CONFIG_PATH = HERE / "config.json"

ICSEE_PORT = 34567  # служебный порт камер Xiongmai/iCSee
RTSP_PORT = 554

DEFAULTS = {
    "confidence": 0.5,        # уверенность нейросети, что это человек
    "min_box_share": 0.003,   # человек меньше этой доли кадра — игнор (далеко)
    "cooldown_seconds": 60,   # не чаще раза в минуту с одной камеры
    "check_every_seconds": 0.5,
    "confirm_frames": 2,      # человек должен быть на 2 из 3 последних проверок
}

# Варианты адреса потока у разных прошивок iCSee. {u}, {p} — логин и пароль.
RTSP_TEMPLATES = [
    "rtsp://{ip}:554/user={u}&password={p}&channel=1&stream=0.sdp?real_stream",
    "rtsp://{ip}:554/user={u}_password={p}_channel=1_stream=0.sdp?real_stream",
    "rtsp://{u}:{p}@{ip}:554/stream0",
    "rtsp://{u}:{p}@{ip}:554/stream1",
]


def log(msg: str) -> None:
    print(f"[{datetime.now():%H:%M:%S}] {msg}", flush=True)


# ---------------------------------------------------------------- сеть

def local_ip() -> str | None:
    """IP этого компьютера в домашней сети (без отправки пакетов)."""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except OSError:
        return None
    finally:
        s.close()


def port_open(ip: str, port: int, timeout: float = 0.6) -> bool:
    try:
        with socket.create_connection((ip, port), timeout=timeout):
            return True
    except OSError:
        return False


def find_cameras(my_ip: str | None = None) -> list[str]:
    """Ищет в сети /24 устройства с открытым портом iCSee (34567)."""
    my_ip = my_ip or local_ip()
    if not my_ip:
        return []
    net = ipaddress.ip_network(f"{my_ip}/24", strict=False)
    hosts = [str(h) for h in net.hosts() if str(h) != my_ip]
    with concurrent.futures.ThreadPoolExecutor(max_workers=64) as pool:
        found = pool.map(lambda h: h if port_open(h, ICSEE_PORT) else None, hosts)
    return sorted((h for h in found if h), key=lambda h: ipaddress.ip_address(h))


def rtsp_candidates(ip: str, user: str, password: str) -> list[str]:
    u, p = quote(user, safe=""), quote(password, safe="")
    return [t.format(ip=ip, u=u, p=p) for t in RTSP_TEMPLATES]


def hide_password(url: str) -> str:
    out = url
    for marker in ("password=",):
        if marker in out:
            start = out.index(marker) + len(marker)
            end = start
            while end < len(out) and out[end] not in "&_":
                end += 1
            out = out[:start] + "***" + out[end:]
    if "://" in out and "@" in out.split("://", 1)[1].split("/", 1)[0]:
        scheme, rest = out.split("://", 1)
        creds, tail = rest.split("@", 1)
        user = creds.split(":", 1)[0]
        out = f"{scheme}://{user}:***@{tail}"
    return out


def try_stream(url: str):
    """Открывает поток и читает кадр. Возвращает кадр или None."""
    import cv2

    cap = cv2.VideoCapture(url, cv2.CAP_FFMPEG)
    try:
        if not cap.isOpened():
            return None
        for _ in range(10):
            ok, frame = cap.read()
            if ok and frame is not None:
                return frame
        return None
    finally:
        cap.release()


def find_stream(ip: str, user: str, password: str) -> str | None:
    for url in rtsp_candidates(ip, user, password):
        log(f"  пробую {hide_password(url)}")
        if try_stream(url) is not None:
            return url
    return None


# ---------------------------------------------------------------- Telegram

class Telegram:
    def __init__(self, token: str, chat_id: int | str | None = None):
        self.token = token
        self.chat_id = chat_id
        self.base = f"https://api.telegram.org/bot{token}/"

    def call(self, method: str, timeout: float = 30, **kwargs):
        import requests

        r = requests.post(self.base + method, timeout=timeout, **kwargs)
        data = r.json()
        if not data.get("ok"):
            raise RuntimeError(data.get("description", f"HTTP {r.status_code}"))
        return data["result"]

    def bot_name(self) -> str:
        return self.call("getMe")["username"]

    def wait_for_chat(self, seconds: int = 180) -> int | None:
        """Ждёт, пока пользователь напишет боту, и возвращает chat id."""
        offset = None
        deadline = time.time() + seconds
        while time.time() < deadline:
            params = {"timeout": 20}
            if offset:
                params["offset"] = offset
            for upd in self.call("getUpdates", timeout=30, data=params):
                offset = upd["update_id"] + 1
                msg = upd.get("message") or upd.get("channel_post")
                if msg:
                    self.call("getUpdates", data={"offset": offset, "timeout": 0})
                    return msg["chat"]["id"]
        return None

    def send_text(self, text: str) -> None:
        self.call("sendMessage", data={"chat_id": self.chat_id, "text": text})

    def send_photo(self, jpeg: bytes, caption: str) -> None:
        self.call(
            "sendPhoto",
            timeout=60,
            data={"chat_id": self.chat_id, "caption": caption},
            files={"photo": ("photo.jpg", jpeg, "image/jpeg")},
        )


# ---------------------------------------------------------------- камеры

class CameraReader(threading.Thread):
    """Держит соединение с камерой и хранит самый свежий кадр."""

    def __init__(self, name: str, url: str):
        super().__init__(daemon=True)
        self.name, self.url = name, url
        self._frame = None
        self._frame_time = 0.0
        self._lock = threading.Lock()
        self.online = False

    def run(self) -> None:
        import cv2

        delay = 2
        while True:
            cap = cv2.VideoCapture(self.url, cv2.CAP_FFMPEG)
            if not cap.isOpened():
                if self.online or delay == 2:
                    log(f"{self.name}: нет связи, повторю через {delay} с")
                self.online = False
                cap.release()
                time.sleep(delay)
                delay = min(delay * 2, 60)
                continue
            log(f"{self.name}: подключена")
            self.online, delay = True, 2
            fails = 0
            while fails < 50:
                ok, frame = cap.read()
                if not ok or frame is None:
                    fails += 1
                    time.sleep(0.1)
                    continue
                fails = 0
                with self._lock:
                    self._frame, self._frame_time = frame, time.time()
            cap.release()
            self.online = False
            log(f"{self.name}: поток прервался, переподключаюсь")

    def latest(self, max_age: float = 5.0):
        with self._lock:
            if self._frame is None or time.time() - self._frame_time > max_age:
                return None
            return self._frame.copy()


class PersonDetector:
    def __init__(self, confidence: float, min_box_share: float):
        from ultralytics import YOLO

        log("Загружаю нейросеть (первый раз скачается ~6 МБ)…")
        self.model = YOLO("yolo11n.pt")  # скачается в папку программы
        self.conf = confidence
        self.min_share = min_box_share

    def people(self, frame) -> list[tuple[int, int, int, int, float]]:
        h, w = frame.shape[:2]
        res = self.model.predict(frame, classes=[0], conf=self.conf, verbose=False)[0]
        out = []
        for box, conf in zip(res.boxes.xyxy.tolist(), res.boxes.conf.tolist()):
            x1, y1, x2, y2 = (int(v) for v in box)
            if (x2 - x1) * (y2 - y1) >= self.min_share * w * h:
                out.append((x1, y1, x2, y2, float(conf)))
        return out


def draw_people(frame, people):
    import cv2

    for x1, y1, x2, y2, conf in people:
        cv2.rectangle(frame, (x1, y1), (x2, y2), (0, 0, 255), 3)
        cv2.putText(frame, f"{conf:.0%}", (x1, max(20, y1 - 8)),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.8, (0, 0, 255), 2)
    return frame


def to_jpeg(frame, max_width: int = 1600) -> bytes:
    import cv2

    h, w = frame.shape[:2]
    if w > max_width:
        frame = cv2.resize(frame, (max_width, int(h * max_width / w)))
    ok, buf = cv2.imencode(".jpg", frame, [cv2.IMWRITE_JPEG_QUALITY, 85])
    return buf.tobytes()


class AlertGate:
    """Решает, пора ли слать тревогу: подтверждение по кадрам + пауза."""

    def __init__(self, confirm: int, window: int, cooldown: float):
        self.confirm, self.cooldown = confirm, cooldown
        self.history: deque[bool] = deque(maxlen=window)
        self.last_alert = -1e9

    def update(self, seen: bool, now: float) -> bool:
        self.history.append(seen)
        if not seen or sum(self.history) < self.confirm:
            return False
        if now - self.last_alert < self.cooldown:
            return False
        self.last_alert = now
        return True


# ---------------------------------------------------------------- работа

class App:
    def __init__(self, cfg: dict):
        self.cfg = {**DEFAULTS, **cfg}
        self.tg = Telegram(cfg["telegram_token"], cfg["telegram_chat_id"])
        self.cams = [CameraReader(c["name"], c["url"]) for c in cfg["cameras"]]
        self.paused = False

    def send_async(self, fn, *args) -> None:
        def run():
            try:
                fn(*args)
            except Exception as e:  # сеть может пропадать — не падаем
                log(f"Telegram: ошибка отправки: {e}")
        threading.Thread(target=run, daemon=True).start()

    def commands_loop(self) -> None:
        offset = None
        while True:
            try:
                params = {"timeout": 25}
                if offset:
                    params["offset"] = offset
                for upd in self.tg.call("getUpdates", timeout=35, data=params):
                    offset = upd["update_id"] + 1
                    msg = upd.get("message") or {}
                    if str(msg.get("chat", {}).get("id")) != str(self.tg.chat_id):
                        continue
                    self.handle_command((msg.get("text") or "").strip().lower())
            except Exception as e:
                log(f"Telegram: нет связи ({e}), повторю")
                time.sleep(10)

    def handle_command(self, text: str) -> None:
        cmd = text.split("@")[0]
        if cmd in ("/foto", "/photo", "/snap", "фото"):
            for cam in self.cams:
                frame = cam.latest()
                if frame is None:
                    self.send_async(self.tg.send_text, f"{cam.name}: нет картинки")
                else:
                    self.send_async(self.tg.send_photo, to_jpeg(frame),
                                    f"📷 {cam.name}, {datetime.now():%H:%M:%S}")
        elif cmd in ("/pause", "пауза"):
            self.paused = True
            self.send_async(self.tg.send_text, "⏸ Тревоги на паузе. /go — включить.")
        elif cmd in ("/go", "/resume", "старт"):
            self.paused = False
            self.send_async(self.tg.send_text, "▶️ Тревоги включены.")
        elif cmd in ("/status", "статус", "/start", "/help"):
            lines = [f"{'🟢' if c.online else '🔴'} {c.name}" for c in self.cams]
            lines.append("⏸ пауза" if self.paused else "▶️ слежу за людьми")
            lines.append("\n/foto — снимки сейчас\n/pause — пауза\n/go — включить")
            self.send_async(self.tg.send_text, "\n".join(lines))

    def run(self) -> None:
        detector = PersonDetector(self.cfg["confidence"], self.cfg["min_box_share"])
        gates = {
            c.name: AlertGate(self.cfg["confirm_frames"], 3, self.cfg["cooldown_seconds"])
            for c in self.cams
        }
        for cam in self.cams:
            cam.start()
        threading.Thread(target=self.commands_loop, daemon=True).start()
        self.send_async(self.tg.send_text,
                        f"✅ Слежу за камерами: {', '.join(c.name for c in self.cams)}.\n"
                        "/foto — снимки сейчас, /pause — пауза, /status — состояние")
        log("Работаю. Чтобы остановить — закройте окно или нажмите Ctrl+C.")

        step = self.cfg["check_every_seconds"]
        while True:
            started = time.time()
            for cam in self.cams:
                frame = cam.latest()
                if frame is None:
                    continue
                people = detector.people(frame)
                if gates[cam.name].update(bool(people), time.time()) and not self.paused:
                    best = max(p[4] for p in people)
                    log(f"{cam.name}: человек ({best:.0%}) — отправляю в Telegram")
                    caption = (f"🚶 {cam.name}: человек, "
                               f"{datetime.now():%d.%m %H:%M:%S}")
                    self.send_async(self.tg.send_photo,
                                    to_jpeg(draw_people(frame, people)), caption)
            time.sleep(max(0.0, step - (time.time() - started)))


# ---------------------------------------------------------------- мастер

def ask(prompt: str, default: str = "") -> str:
    hint = f" [{default}]" if default else ""
    answer = input(f"{prompt}{hint}: ").strip()
    return answer or default


def setup_wizard() -> dict:
    print("\n=== Настройка умных камер iCSee ===\n")

    # 1. Камеры
    print("Ищу камеры iCSee в домашней сети…")
    print("(если Mac спросит «Разрешить поиск устройств в локальной сети» — "
          "нажмите «Разрешить»)")
    ips = find_cameras()
    if ips:
        print(f"Нашёл: {', '.join(ips)}")
    else:
        print("Автоматически не нашёл. Посмотрите IP в приложении iCSee: "
              "камера → ⚙ Настройки → Сведения об устройстве.")
    extra = ask("Добавить IP вручную (через запятую) или Enter, чтобы продолжить")
    ips += [x.strip() for x in extra.replace(" ", ",").split(",") if x.strip()]
    if not ips:
        sys.exit("Нет ни одной камеры. Проверьте, что Mac в той же Wi-Fi сети.")

    user = ask("Логин камер", "admin")
    password = ask("Пароль камер из iCSee (Enter, если пароля нет)")

    cameras = []
    for ip in ips:
        print(f"\nКамера {ip}:")
        url = find_stream(ip, user, password)
        if not url:
            print("  ✗ Не открылась. Проверьте пароль; камеру пропускаю.")
            continue
        name = ask("  ✓ Работает! Название камеры", f"Камера {len(cameras) + 1}")
        cameras.append({"name": name, "url": url})
    if not cameras:
        sys.exit("Ни одна камера не открылась. Чаще всего неверный пароль — "
                 "запустите ещё раз.")

    # 2. Telegram
    print("\nТеперь Telegram-бот, куда будут приходить фото:")
    print("  1) В Telegram откройте @BotFather, отправьте /newbot,")
    print("     придумайте имя — он пришлёт токен вида 123456:ABC-DEF…")
    while True:
        token = ask("  Вставьте токен").strip()
        tg = Telegram(token)
        try:
            name = tg.bot_name()
            break
        except Exception as e:
            print(f"  Токен не подошёл ({e}). Попробуйте ещё раз.")
    print(f"  2) Откройте бота @{name} в Telegram и нажмите «Старт» "
          "(или напишите ему что угодно). Жду…")
    chat_id = tg.wait_for_chat()
    if chat_id is None:
        sys.exit("Не дождался сообщения боту. Запустите настройку ещё раз.")
    tg.chat_id = chat_id
    tg.send_text("✅ Бот подключён. Сюда будут приходить фото людей с камер.")
    print("  ✓ Бот подключён, проверьте Telegram.")

    cfg = {"telegram_token": token, "telegram_chat_id": chat_id,
           "cameras": cameras, **DEFAULTS}
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), "utf-8")
    os.chmod(CONFIG_PATH, 0o600)
    print(f"\nНастройки сохранены в {CONFIG_PATH}\n")
    return cfg


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--setup", action="store_true", help="заново пройти настройку")
    parser.add_argument("--find", action="store_true", help="только найти камеры в сети")
    args = parser.parse_args()
    os.chdir(HERE)

    if args.find:
        ips = find_cameras()
        print("\n".join(ips) if ips else "Камеры iCSee не найдены")
        return
    if args.setup or not CONFIG_PATH.exists():
        cfg = setup_wizard()
    else:
        cfg = json.loads(CONFIG_PATH.read_text("utf-8"))
    try:
        App(cfg).run()
    except KeyboardInterrupt:
        log("Остановлено.")


if __name__ == "__main__":
    main()
