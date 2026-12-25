# -*- coding: utf-8 -*-
"""
Общие фикстуры pytest (Microsoft Access).

База для тестов — КОПИЯ боевого .mdb во временной папке (tmp_path):
тесты не портят рабочие данные и не зависят от них.
"""
import os
import shutil
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import create_db as cd  # TABLES и демо-пароли


@pytest.fixture()
def temp_db(tmp_path, monkeypatch):
    """Создать временную .mdb (сборкой) и переключить db.DB_PATH на неё."""
    db_file = str(tmp_path / "test.mdb")
    from db_builder import build_database, write_schema_version
    build_database(db_file, cd.TABLES)
    write_schema_version(db_file)

    import db
    monkeypatch.setattr(db, "DB_PATH", db_file)
    monkeypatch.setattr(db, "CONN_STR",
                        "Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=%s;" % db_file)
    yield db_file


@pytest.fixture()
def client(temp_db, monkeypatch):
    """Flask-клиент поверх временной базы."""
    import app as appmod
    appmod.app.config["TESTING"] = True
    monkeypatch.setattr(appmod.db, "DB_PATH", temp_db)
    monkeypatch.setattr(appmod.db, "CONN_STR",
                        "Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=%s;" % temp_db)
    return appmod.app.test_client()
