#!/usr/bin/env bash
# Быстрый старт проекта «SNKR STREET».
# Создаёт окружение, ставит зависимости, создаёт базу и печатает демо-доступ.
set -e

PY=${PYTHON:-python3}

echo "==> Создаю виртуальное окружение .venv"
$PY -m venv .venv
# shellcheck disable=SC1091
source .venv/bin/activate 2>/dev/null || source .venv/Scripts/activate

echo "==> Устанавливаю зависимости"
pip install -q -r requirements.txt

echo "==> Создаю базу данных SQLite и демо-данные"
python create_db.py

echo "==> Готово. Запуск: python app.py"
echo "    Тесты:        pytest"
