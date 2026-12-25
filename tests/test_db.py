# -*- coding: utf-8 -*-
"""
Тесты слоя доступа к данным (db.py, Microsoft Access).

По тесту на каждую SQL-конструкцию: JOIN, GROUP BY/HAVING, топ-N (TOP N),
коррелированный подзапрос — плюс транзакции, движение склада, UNIQUE-индекс,
валидация (аналог CHECK) и хеширование пароля. На временной .mdb (фикстура).
"""
import pytest


def test_catalog_join(temp_db):
    """LEFT JOIN Товар+Бренд: каталог непустой, у товара есть бренд."""
    import db
    catalog = db.get_catalog()
    assert len(catalog) >= 10
    assert all(row.get("brand") for row in catalog)


def test_summary_aggregates(temp_db):
    """COUNT/SUM/AVG/MIN/MAX: сводка корректна."""
    import db
    s = db.analytics_summary()
    assert s["total_orders"] == 8
    assert s["total_revenue"] > 0
    assert s["min_check"] <= s["avg_check"] <= s["max_check"]


def test_top_products_limit(temp_db):
    """Топ-N (TOP N): не больше limit строк, отсортировано по убыванию."""
    import db
    top = db.analytics_top_products(3)
    assert len(top) <= 3
    rev = [t["revenue"] for t in top]
    assert rev == sorted(rev, reverse=True)


def test_group_by_having_brand(temp_db):
    """GROUP BY + HAVING: выручка по брендам, только положительная."""
    import db
    rows = db.analytics_by_brand()
    assert len(rows) > 0
    assert all(r["revenue"] > 0 for r in rows)


def test_correlated_subquery_top_buyers(temp_db):
    """Коррелированный подзапрос: покупатели с суммой выше средней."""
    import db
    buyers = db.analytics_top_buyers(10)
    assert len(buyers) >= 1


def test_order_transaction_and_stock(temp_db):
    """Транзакция + движение склада: заказ уменьшает остаток, отмена возвращает."""
    import db
    before = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                       one=True)["Остаток"]
    oid = db.create_order(1, 1, 2, "Карта")
    after = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                      one=True)["Остаток"]
    assert after == before - 2
    db.cancel_order(oid)
    restored = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                         one=True)["Остаток"]
    assert restored == before


def test_stock_validation_check(temp_db):
    """Валидация (аналог CHECK): заказ больше остатка отклоняется."""
    import db
    with pytest.raises(ValueError):
        db.create_order(1, 1, 99999, "Карта")


def test_password_hashed_and_auth(temp_db):
    """Пароль хранится хешем; вход по верному, отказ по неверному."""
    import db, create_db
    row = db._fetch("SELECT [Пароль] FROM [Покупатель] WHERE [Почта] = ?",
                    ("wizi-banike39@mail.ru",), one=True)
    assert row["Пароль"] != create_db.BUYER_PASSWORD
    assert db.authenticate_buyer("wizi-banike39@mail.ru", create_db.BUYER_PASSWORD)
    assert db.authenticate_buyer("wizi-banike39@mail.ru", "wrong") is None


def test_unique_pochta(temp_db):
    """UNIQUE-индекс почты: дубликат почты не вставляется."""
    import db
    with pytest.raises(Exception):
        conn = db._connect()
        cur = conn.cursor()
        cur.execute("INSERT INTO [Покупатель] ([ФИО],[Почта],[Пароль]) "
                    "VALUES (?,?,?)", ("Дубль", "wizi-banike39@mail.ru", "x"))
        conn.commit()
        conn.close()


def test_integrity_no_mismatch(temp_db):
    """Проверка целостности: в согласованных данных расхождений нет."""
    import db
    assert db.check_order_integrity() == []


def test_analytics_cache(temp_db):
    """Кэш аналитики: после refresh сводка читается из кэша."""
    import db
    db.refresh_analytics_cache()
    cached = db.get_cached_summary()
    assert cached["cached"] is True
    assert "Выручка" in cached["data"]
