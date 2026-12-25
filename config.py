# -*- coding: utf-8 -*-
"""
Конфигурация приложения: настройки читаются из окружения.

Берём из .env (не коммитится) или из переменных среды; образец — .env.example.
"""
import os

from dotenv import load_dotenv

# подхватываем .env, если он есть
load_dotenv()

# ключ для подписи сессионной cookie
SECRET_KEY = os.environ.get("SECRET_KEY", "dev-secret-change-me")

# админ
ADMIN_EMAIL = os.environ.get("ADMIN_EMAIL", "admin@example.com")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "change-me")

# путь к файлу базы Microsoft Access
DB_PATH = os.environ.get(
    "DB_PATH",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "МагазинКроссовок.mdb"),
)
