#!/bin/bash
# Запуск умных камер iCSee на Mac. Двойной щелчок — и всё работает.
cd "$(dirname "$0")" || exit 1
echo "=== Умные камеры iCSee ==="

PY=""
for c in python3.13 python3.12 python3.11 python3.10 python3; do
  if command -v "$c" >/dev/null 2>&1; then PY="$(command -v "$c")"; break; fi
done
if [ -z "$PY" ] || { [ "$PY" = /usr/bin/python3 ] && ! xcode-select -p >/dev/null 2>&1; }; then
  echo "Нужен Python. Сейчас откроется окно установки «Инструментов командной строки» —"
  echo "нажмите «Установить», дождитесь конца и запустите эту программу снова."
  xcode-select --install 2>/dev/null
  read -r -p "Нажмите Enter, чтобы закрыть…"
  exit 1
fi

if [ ! -x .venv/bin/python ]; then
  echo "Первый запуск: устанавливаю нейросеть и библиотеки (5–10 минут, ~1 ГБ)…"
  "$PY" -m venv .venv || { read -r -p "Ошибка. Enter — закрыть"; exit 1; }
fi

STAMP=".venv/.installed-$(cksum < requirements.txt | cut -d' ' -f1)"
if [ ! -f "$STAMP" ]; then
  .venv/bin/python -m pip install --quiet --upgrade pip
  EXTRA=()
  if [ "$(uname -m)" = "x86_64" ]; then
    # Mac на Intel: новых сборок PyTorch для него нет — берём последние совместимые
    EXTRA=("torch==2.2.2" "torchvision==0.17.2" "numpy<2" "opencv-python<4.12")
  fi
  if .venv/bin/python -m pip install --quiet -r requirements.txt "${EXTRA[@]}"; then
    rm -f .venv/.installed-*; touch "$STAMP"
  else
    echo "Не удалось установить библиотеки. Проверьте интернет и запустите снова."
    read -r -p "Enter — закрыть"; exit 1
  fi
fi

# caffeinate не даёт Mac уснуть, пока программа работает
caffeinate -i .venv/bin/python icsee_smart.py "$@"
read -r -p "Программа остановлена. Enter — закрыть окно…"
