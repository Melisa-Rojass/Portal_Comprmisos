#!/usr/bin/env bash
# Enciende el Portal de compromisos SAO6 en Linux (servidor).
# Las actas se leen de /mnt/gerencia (misma información que Z:\GERENCIA\PRIVADA\Comites_reuniones en Windows).
set -e
cd "$(dirname "$0")"
export PYTHONDONTWRITEBYTECODE=1
PY="${PYTHON:-python3}"

if [ ! -d /mnt/gerencia ]; then
  echo "OJO: /mnt/gerencia no está montada. Monta la carpeta compartida antes de encender el portal." >&2
fi
"$PY" -c "import django, openpyxl" 2>/dev/null || "$PY" -m pip install --user "django>=4.2,<6" openpyxl
"$PY" manage.py migrate --noinput -v 0
"$PY" manage.py importar_json
exec "$PY" manage.py iniciar
