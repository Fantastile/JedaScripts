#!/bin/bash
# Проверка живости веб-дашборда (см. jeda-reports-web.service) и автовосстановление
# при зависании — по мотивам инцидента 24-25.08.2026, когда единственный gunicorn-
# воркер завис на оборванном соединении и сайт не отвечал больше суток, пока это
# не заметили руками.
#
# Не использует sudo/systemctl (у пользователя mike нет прав на них без пароля) —
# вместо этого убивает gunicorn-процессы напрямую (они и так принадлежат mike),
# а поднимает их обратно уже сам systemd за счет Restart=always в unit-файле.
#
# Ставится в cron пользователя mike, например каждые 5 минут:
#   */5 * * * * /home/mike/JedaScripts/web_dashboard/healthcheck.sh >> /home/mike/JedaScripts/logs/healthcheck.log 2>&1

set -u

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ENV_FILE="$SCRIPT_DIR/.env"
LOG_PREFIX="[$(date '+%Y-%m-%d %H:%M:%S')]"

if [ -f "$ENV_FILE" ]; then
    BASIC_AUTH_USER=$(grep -m1 '^BASIC_AUTH_USER=' "$ENV_FILE" | cut -d= -f2-)
    BASIC_AUTH_PASSWORD=$(grep -m1 '^BASIC_AUTH_PASSWORD=' "$ENV_FILE" | cut -d= -f2-)
    WEB_PORT=$(grep -m1 '^WEB_PORT=' "$ENV_FILE" | cut -d= -f2-)
fi
WEB_PORT="${WEB_PORT:-9000}"

http_code=$(curl -s -o /dev/null -w "%{http_code}" -u "${BASIC_AUTH_USER}:${BASIC_AUTH_PASSWORD}" \
    -m 10 "http://127.0.0.1:${WEB_PORT}/" 2>/dev/null)

if [ "$http_code" = "200" ]; then
    exit 0
fi

echo "$LOG_PREFIX Дашборд не отвечает (код: ${http_code:-нет ответа}) — перезапускаю..."

# Убиваем все gunicorn-процессы этого приложения (master + воркеры) — путь в
# командной строке уникален для этого сервиса, других gunicorn на сервере нет.
pids=$(pgrep -f "JedaScripts/web_dashboard/venv/bin/gunicorn")
if [ -n "$pids" ]; then
    echo "$LOG_PREFIX Останавливаю зависшие процессы: $pids"
    kill -9 $pids
else
    echo "$LOG_PREFIX Процессы gunicorn не найдены (уже упали?) — просто ждем перезапуска systemd"
fi

# systemd (Restart=always в jeda-reports-web.service) сам поднимет сервис заново
# в течение RestartSec=5 секунд — тут ничего дополнительно запускать не нужно.
sleep 8

http_code_after=$(curl -s -o /dev/null -w "%{http_code}" -u "${BASIC_AUTH_USER}:${BASIC_AUTH_PASSWORD}" \
    -m 10 "http://127.0.0.1:${WEB_PORT}/" 2>/dev/null)

if [ "$http_code_after" = "200" ]; then
    echo "$LOG_PREFIX Восстановлено, дашборд снова отвечает."
else
    echo "$LOG_PREFIX [!!!] После перезапуска дашборд все еще не отвечает (код: ${http_code_after:-нет ответа}) — нужна ручная проверка."
fi
