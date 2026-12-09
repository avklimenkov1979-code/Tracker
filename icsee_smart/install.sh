#!/bin/bash
# Установка умных камер iCSee на Mac одной командой:
#   curl -fsSL https://raw.githubusercontent.com/avklimenkov1979-code/Tracker/claude/tender-pascal-itaagz/icsee_smart/install.sh | bash
set -e
REF="${ICSEE_REF:-claude/tender-pascal-itaagz}"
BASE="https://raw.githubusercontent.com/avklimenkov1979-code/Tracker/$REF/icsee_smart"
DIR="$HOME/icsee_smart"

mkdir -p "$DIR"
for f in icsee_smart.py requirements.txt start.command; do
  curl -fsSL "$BASE/$f" -o "$DIR/$f"
done
chmod +x "$DIR/start.command"

# Значок на рабочем столе для следующих запусков
SHORTCUT="$HOME/Desktop/Камеры iCSee.command"
printf '#!/bin/bash\nexec "$HOME/icsee_smart/start.command" "$@"\n' > "$SHORTCUT"
chmod +x "$SHORTCUT"

echo "Установлено в $DIR. Значок «Камеры iCSee» — на рабочем столе."
# stdin сейчас занят этим скриптом — мастеру настройки нужна клавиатура
exec "$DIR/start.command" < /dev/tty
