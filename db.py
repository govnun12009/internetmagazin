# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина кроссовок «SNKR STREET».

СУБД — Microsoft Access (файл МагазинКроссовок.mdb) через pyodbc.
Весь SQL приложения тут; в app.py SQL нет.

Особенности Access: CHECK в DDL отсутствует (значения проверяем в коде),
UNIQUE/индексы ставятся через CREATE [UNIQUE] INDEX, UPDATE не применяется
на курсоре после SELECT, а 3+ JOIN требуют скобок.
"""
import os
import pyodbc

from werkzeug.security import generate_password_hash, check_password_hash

import config

DB_PATH = config.DB_PATH
# драйверу нужен полный путь к .mdb, поэтому относительный разворачиваем
if not os.path.isabs(DB_PATH):
    DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), DB_PATH)
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    return pyodbc.connect(CONN_STR)


def _fetch(sql, params=(), one=False):
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    cols = [d[0] for d in cur.description]
    rows = [dict(zip(cols, r)) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return (rows[0] if rows else None) if one else rows


# --- справочники и витрина ---

def get_product_prices():
    rows = _fetch("SELECT [КодТовара], [Цена] FROM [Товар]")
    return {int(r["КодТовара"]): float(r["Цена"]) for r in rows}


def get_catalog():
    # LEFT JOIN: товар без бренда тоже должен попасть в каталог
    sql = """
        SELECT t.[КодТовара] AS [code], t.[Название] AS [name],
               t.[Категория] AS [category], t.[Размер] AS [size],
               t.[Цена] AS [price], t.[Остаток] AS [stock],
               b.[Название] AS [brand]
        FROM [Товар] t
        LEFT JOIN [Бренд] b ON t.[КодБренда] = b.[КодБренда]
        ORDER BY t.[КодТовара]
    """
    rows = _fetch(sql)
    for r in rows:
        r["brand"] = r["brand"] or "—"
    return rows


def get_all_orders():
    # журнал заказов с ФИО покупателя (INNER JOIN)
    sql = """
        SELECT z.[НомерЗаказа] AS [id], p.[ФИО] AS [buyer_name],
               z.[ДатаЗаказа] AS [order_date], z.[СпособОплаты] AS [payment],
               z.[СуммаЗаказа] AS [total_price], z.[СтатусЗаказа] AS [status]
        FROM [Заказ] z
        INNER JOIN [Покупатель] p ON z.[КодПокупателя] = p.[КодПокупателя]
        ORDER BY z.[НомерЗаказа]
    """
    return _fetch(sql)


def get_order_items(order_id):
    sql = """
        SELECT pos.[КодПозиции] AS [position_id], t.[Название] AS [product_name],
               t.[Категория] AS [category], pos.[Количество] AS [quantity],
               pos.[ЦенаПозиции] AS [position_price]
        FROM [ПозицияЗаказа] pos
        INNER JOIN [Товар] t ON pos.[КодТовара] = t.[КодТовара]
        WHERE pos.[НомерЗаказа] = ?
        ORDER BY pos.[КодПозиции]
    """
    return _fetch(sql, (int(order_id),))


def get_buyer_id_by_email(email):
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row["КодПокупателя"]) if row else None


def get_buyer_orders(buyer_id):
    # заказы покупателя; состав каждого подтягиваем по одному
    rows = _fetch("SELECT [НомерЗаказа] AS [id], [ДатаЗаказа] AS [order_date], "
                  "[СпособОплаты] AS [payment], [СуммаЗаказа] AS [total_price], "
                  "[СтатусЗаказа] AS [status] FROM [Заказ] "
                  "WHERE [КодПокупателя] = ? ORDER BY [ДатаЗаказа] DESC",
                  (int(buyer_id),))
    for r in rows:
        r["composition"] = get_order_items(r["id"])
    return rows


# --- вход и регистрация ---

def authenticate_buyer(email, password):
    # пароль в базе — хеш, сверяем через check_password_hash
    row = _fetch("SELECT [КодПокупателя], [ФИО], [Пароль] FROM [Покупатель] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row or not check_password_hash(str(row["Пароль"] or ""), str(password)):
        return None
    return (int(row["КодПокупателя"]), str(row["ФИО"]))


def register_buyer(fio, email, password, phone, birthday):
    if not fio or not email or not password:
        raise ValueError("ФИО, почта и пароль обязательны")
    email = str(email).strip()
    if "@" not in email:
        raise ValueError("Некорректный адрес почты")
    conn = _connect()
    cur = conn.cursor()
    cur.execute("INSERT INTO [Покупатель] ([ФИО], [Почта], [Пароль], [Телефон], "
                "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
                (str(fio), email, generate_password_hash(str(password)),
                 str(phone), birthday))
    conn.commit()
    cur.close()
    conn.close()


# --- заказ: транзакция и склад ---

def create_order(buyer_id, product_id, quantity, pay_method):
    """
    Заказ, позиция и списание склада — одной транзакцией.

    Цену и остаток берём из базы, а не от клиента. Проверки (цена > 0,
    количество > 0, остаток достаточен) заменяют собой CHECK, которого в
    Access нет. Склад двигаем отдельным курсором.
    """
    product = _fetch("SELECT [Цена], [Остаток] FROM [Товар] WHERE [КодТовара] = ?",
                     (int(product_id),), one=True)
    if not product:
        raise ValueError("Товар не найден")
    price = float(product["Цена"])
    stock = int(product["Остаток"] or 0)
    quantity = int(quantity)

    if price <= 0:
        raise ValueError("Некорректная цена товара")
    if quantity <= 0:
        raise ValueError("Количество должно быть больше нуля")
    if quantity > stock:
        raise ValueError("Недостаточно товара на складе (доступно: %d)" % stock)

    total = price * quantity
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("INSERT INTO [Заказ] ([КодПокупателя], [ДатаЗаказа], "
                    "[СпособОплаты], [СуммаЗаказа], [СтатусЗаказа]) "
                    "VALUES (?, Date(), ?, ?, ?)",
                    (int(buyer_id), str(pay_method), total, "Оплачен"))
        conn.commit()
        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])
        cur.execute("INSERT INTO [ПозицияЗаказа] ([НомерЗаказа], [КодТовара], "
                    "[Количество], [ЦенаПозиции]) VALUES (?, ?, ?, ?)",
                    (order_id, int(product_id), quantity, total))
        # отдельный курсор — Access не любит UPDATE после SELECT
        cur2 = conn.cursor()
        cur2.execute("UPDATE [Товар] SET [Остаток] = [Остаток] - ? WHERE [КодТовара] = ?",
                     (quantity, int(product_id)))
        cur2.close()
        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def cancel_order(order_id):
    # возвращаем товары на склад и удаляем заказ
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT [КодТовара], [Количество] FROM [ПозицияЗаказа] "
                    "WHERE [НомерЗаказа] = ?", (int(order_id),))
        items = cur.fetchall()
        cur2 = conn.cursor()
        for code, qty in items:
            cur2.execute("UPDATE [Товар] SET [Остаток] = [Остаток] + ? "
                         "WHERE [КодТовара] = ?", (int(qty or 0), int(code)))
        cur2.close()
        cur.execute("DELETE FROM [ПозицияЗаказа] WHERE [НомерЗаказа] = ?", (int(order_id),))
        cur.execute("DELETE FROM [Заказ] WHERE [НомерЗаказа] = ?", (int(order_id),))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# --- аналитика ---

def analytics_summary():
    row = _fetch("SELECT COUNT(*), SUM([СуммаЗаказа]), AVG([СуммаЗаказа]), "
                 "MIN([СуммаЗаказа]), MAX([СуммаЗаказа]) FROM [Заказ]", one=True)
    vals = list(row.values())
    return {"total_orders": int(vals[0] or 0), "total_revenue": float(vals[1] or 0),
            "avg_check": float(vals[2] or 0), "min_check": float(vals[3] or 0),
            "max_check": float(vals[4] or 0)}


def analytics_top_products(limit=5):
    # топ-N по выручке (в Access вместо LIMIT — TOP N)
    sql = f"""
        SELECT TOP {int(limit)} t.[Название] AS [product],
               t.[Категория] AS [category],
               SUM(p.[Количество]) AS [sold],
               SUM(p.[ЦенаПозиции]) AS [revenue]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Название], t.[Категория]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    return _fetch(sql)


def analytics_by_brand():
    # join трёх таблиц + GROUP BY ... HAVING
    sql = """
        SELECT b.[Название] AS [brand], COUNT(p.[КодПозиции]) AS [positions],
               SUM(p.[Количество]) AS [sold], SUM(p.[ЦенаПозиции]) AS [revenue]
        FROM ([Бренд] b
            INNER JOIN [Товар] t ON b.[КодБренда] = t.[КодБренда])
            INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY b.[Название]
        HAVING SUM(p.[ЦенаПозиции]) > 0
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    return _fetch(sql)


def analytics_by_category():
    sql = """
        SELECT t.[Категория] AS [category], SUM(p.[Количество]) AS [sold],
               SUM(p.[ЦенаПозиции]) AS [revenue]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Категория]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    return _fetch(sql)


def analytics_top_buyers(limit=5):
    # покупатели с суммой выше средней — подзапрос в HAVING
    sql = f"""
        SELECT TOP {int(limit)} p.[ФИО] AS [buyer],
               COUNT(z.[НомерЗаказа]) AS [orders], SUM(z.[СуммаЗаказа]) AS [total]
        FROM [Покупатель] p
        INNER JOIN [Заказ] z ON p.[КодПокупателя] = z.[КодПокупателя]
        GROUP BY p.[ФИО]
        HAVING SUM(z.[СуммаЗаказа]) > (SELECT AVG([СуммаЗаказа]) FROM [Заказ])
        ORDER BY SUM(z.[СуммаЗаказа]) DESC
    """
    return _fetch(sql)


def analytics_payment_methods():
    return _fetch("""
        SELECT [СпособОплаты] AS [method], COUNT(*) AS [count],
               SUM([СуммаЗаказа]) AS [total]
        FROM [Заказ] GROUP BY [СпособОплаты] ORDER BY COUNT(*) DESC""")


def analytics_low_stock(threshold=20):
    sql = """
        SELECT t.[Название] AS [name], b.[Название] AS [brand],
               t.[Размер] AS [size], t.[Остаток] AS [stock]
        FROM ([Товар] t LEFT JOIN [Бренд] b ON t.[КодБренда] = b.[КодБренда])
        WHERE t.[Остаток] < ?
        ORDER BY t.[Остаток]
    """
    rows = _fetch(sql, (int(threshold),))
    for r in rows:
        r["brand"] = r["brand"] or "—"
    return rows


def analytics_stock_value():
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Товар]", one=True)
    return float(list(row.values())[0] or 0)


def analytics_stock_movement():
    sql = """
        SELECT t.[Название] AS [name], t.[Остаток] AS [stock],
               SUM(p.[Количество]) AS [sold], SUM(p.[ЦенаПозиции]) AS [revenue]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Название], t.[Остаток]
        ORDER BY SUM(p.[Количество]) DESC
    """
    return _fetch(sql)


def check_order_integrity():
    # заказы, где сумма не сошлась с суммой позиций
    return _fetch("""
        SELECT z.[НомерЗаказа] AS [id], z.[СуммаЗаказа] AS [order_sum],
               (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                WHERE p.[НомерЗаказа] = z.[НомерЗаказа]) AS [items_sum]
        FROM [Заказ] z
        WHERE z.[СуммаЗаказа] <> (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                                  WHERE p.[НомерЗаказа] = z.[НомерЗаказа])""")


def get_schema_version():
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": row["Версия"], "created": row["ДатаСоздания"]}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


# --- кэш сводки аналитики ---

def _ensure_cache_table():
    conn = _connect()
    cur = conn.cursor()
    try:
        cur.execute("SELECT TOP 1 [Показатель] FROM [_AnalyticsCache]")
    except Exception:
        conn.rollback()
        cur.execute("CREATE TABLE [_AnalyticsCache] ([Показатель] TEXT(64), "
                    "[Значение] CURRENCY, [Обновлено] DATETIME)")
        conn.commit()
    cur.close()
    conn.close()


def refresh_analytics_cache():
    # пересчитываем сводку и кладём в кэш
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_products(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаказов", s["total_orders"]),
                      ("Выручка", s["total_revenue"]),
                      ("СреднийЧек", s["avg_check"]),
                      ("ТопТоварВыручка", top[0]["revenue"] if top else 0)]:
        cur.execute("INSERT INTO [_AnalyticsCache] ([Показатель],[Значение],[Обновлено]) "
                    "VALUES (?,?,Now())", (name, float(val)))
    conn.commit()
    cur.close()
    conn.close()
    return {"refreshed": True}


def get_cached_summary():
    _ensure_cache_table()
    rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] FROM [_AnalyticsCache]")
    if not rows:
        refresh_analytics_cache()
        rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] FROM [_AnalyticsCache]")
    data = {str(r["Показатель"]): float(r["Значение"] or 0) for r in rows}
    updated = str(rows[0]["Обновлено"]) if rows else ""
    return {"data": data, "updated": updated, "cached": True}
