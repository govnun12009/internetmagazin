# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина кроссовок «SNKR STREET».

Здесь собраны ВСЕ SQL-запросы приложения к СУБД Microsoft Access
(файл МагазинКроссовок.mdb). База содержит пять таблиц:

    Покупатель (КодПокупателя, ФИО, Почта, Пароль, Телефон, ДатаРождения)
    Бренд      (КодБренда, Название, Страна, Описание)
    Товар      (КодТовара, КодБренда, Название, Категория, Размер, Цена, Остаток)
    Заказ      (НомерЗаказа, КодПокупателя, ДатаЗаказа, СпособОплаты,
                СуммаЗаказа, СтатусЗаказа)
    ПозицияЗаказа (КодПозиции, НомерЗаказа, КодТовара, Количество, ЦенаПозиции)

Модуль демонстрирует основные возможности SQL:
  - простые параметризованные выборки (WHERE ... = ?);
  - многотабличные соединения (INNER/LEFT JOIN);
  - агрегатные функции (COUNT, SUM, AVG, MIN, MAX);
  - группировки (GROUP BY ... HAVING ... ORDER BY);
  - топ-N выборки (в Access — TOP N в списке SELECT);
  - подзапросы и коррелированные подзапросы в скобках;
  - многошаговые операции с транзакцией (заказ + позиция заказа).

Приложение (app.py) не содержит SQL: оно вызывает функции этого модуля.
Так разделяются «что хранится в БД» (здесь) и «как это показывается»
(шаблоны Jinja2).
"""
import os
import pyodbc

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "МагазинКроссовок.mdb")
# Строка подключения к Access через ODBC-драйвер
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    """Открыть соединение с базой Access."""
    return pyodbc.connect(CONN_STR)


def _fetch(sql, params=(), one=False):
    """Выполнить SELECT и вернуть список строк (или одну строку)."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return (rows[0] if rows else None) if one else rows


def _fmt_date(value):
    """Дата из СУБД в вид ДД.ММ.ГГГГ (пустая строка, если даты нет)."""
    return value.strftime('%d.%m.%Y') if value else ""


def _fmt_money(value):
    """Сумма в вид «12 990.00 ₽»."""
    return f"{float(value or 0):,.2f} ₽"


# ---------------------------------------------------------------------------
# Выборки для витрины и формы заказа
# ---------------------------------------------------------------------------

def get_product_prices():
    """
    Цены товаров: словарь {код товара: цена}.

    Простая выборка из одной таблицы. Используется при оформлении заказа,
    чтобы сумма считалась по актуальной цене из СУБД, а не по данным клиента.
    """
    rows = _fetch("SELECT [КодТовара], [Цена] FROM [Товар]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_catalog():
    """
    Каталог товаров для витрины.

    Демонстрирует LEFT JOIN таблиц [Товар] и [Бренд]: код бренда
    заменяется его названием прямо в СУБД (LEFT — товар без бренда
    всё равно попадёт в каталог).
    """
    sql = """
        SELECT t.[КодТовара], t.[Название], t.[Категория], t.[Размер],
               t.[Цена], t.[Остаток], b.[Название] AS [Бренд]
        FROM [Товар] t
        LEFT JOIN [Бренд] b ON t.[КодБренда] = b.[КодБренда]
        ORDER BY t.[КодТовара]
    """
    rows = _fetch(sql)
    return [{
        "code": int(r[0]),
        "name": str(r[1]),
        "category": str(r[2]),
        "size": str(r[3]),
        "price": float(r[4]) if r[4] is not None else 0.0,
        "stock": int(r[5]) if r[5] is not None else 0,
        "brand": str(r[6]) if r[6] is not None else "—",
    } for r in rows]


# ---------------------------------------------------------------------------
# Сложные выборки: заказы и их состав
# ---------------------------------------------------------------------------

def get_all_orders():
    """
    Журнал всех заказов магазина.

    Демонстрирует INNER JOIN двух таблиц ([Заказ] + [Покупатель]):
    код покупателя заменяется его ФИО прямо в СУБД.
    """
    sql = """
        SELECT z.[НомерЗаказа], k.[ФИО], z.[ДатаЗаказа], z.[СпособОплаты],
               z.[СуммаЗаказа], z.[СтатусЗаказа]
        FROM [Заказ] z
        INNER JOIN [Покупатель] k ON z.[КодПокупателя] = k.[КодПокупателя]
        ORDER BY z.[НомерЗаказа]
    """
    rows = _fetch(sql)
    return [{
        "id": str(r[0]),
        "buyer_name": str(r[1]),
        "order_date": _fmt_date(r[2]),
        "payment": str(r[3] or ''),
        "total_price": _fmt_money(r[4]),
        "status": str(r[5] or ''),
    } for r in rows]


def get_order_items(order_id):
    """
    СОСТАВ одного заказа: какие товары и в каком количестве куплены.

    Демонстрирует INNER JOIN таблиц [ПозицияЗаказа] + [Товар] с фильтром
    по параметру (?): коды товаров заменяются названиями прямо в СУБД.
    Результат используется для раскрытия состава заказа в личном кабинете.
    """
    sql = """
        SELECT p.[КодПозиции], t.[Название], t.[Категория], t.[Размер],
               p.[Количество], p.[ЦенаПозиции]
        FROM [ПозицияЗаказа] p
        INNER JOIN [Товар] t ON p.[КодТовара] = t.[КодТовара]
        WHERE p.[НомерЗаказа] = ?
        ORDER BY p.[КодПозиции]
    """
    rows = _fetch(sql, (int(order_id),))
    return [{
        "position_id": int(r[0]),
        "product_name": str(r[1]),
        "category": str(r[2]),
        "size": str(r[3]),
        "quantity": int(r[4] or 0),
        "position_price": _fmt_money(r[5]),
    } for r in rows]


def get_buyer_id_by_email(email):
    """Найти код покупателя по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_buyer_orders(buyer_id):
    """
    Заказы конкретного покупателя ВМЕСТЕ с составом каждого заказа.

    Основной запрос — параметризованная выборка из [Заказ]; для каждого
    заказа отдельным запросом (get_order_items) подтягивается его состав.
    Так в личном кабинете видно не только сумму, но и что именно куплено.
    """
    sql = """
        SELECT [НомерЗаказа], [ДатаЗаказа], [СпособОплаты],
               [СуммаЗаказа], [СтатусЗаказа]
        FROM [Заказ]
        WHERE [КодПокупателя] = ?
        ORDER BY [ДатаЗаказа] DESC
    """
    rows = _fetch(sql, (int(buyer_id),))
    orders = []
    for r in rows:
        order_id = int(r[0])
        orders.append({
            "id": str(order_id),
            "order_date": _fmt_date(r[1]),
            "payment": str(r[2] or ''),
            "total_price": _fmt_money(r[3]),
            "status": str(r[4] or ''),
            "composition": get_order_items(order_id),
        })
    return orders


# ---------------------------------------------------------------------------
# Авторизация и регистрация покупателя
# ---------------------------------------------------------------------------

def authenticate_buyer(email, password):
    """Проверка учётных данных покупателя. Возвращает (код, ФИО) или None."""
    row = _fetch("SELECT [КодПокупателя], [ФИО] FROM [Покупатель] "
                 "WHERE [Почта] = ? AND [Пароль] = ?",
                 (str(email), str(password)), one=True)
    return (int(row[0]), str(row[1])) if row else None


def register_buyer(fio, email, password, phone, birthday):
    """Добавить нового покупателя (INSERT с параметрами)."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute("INSERT INTO [Покупатель] ([ФИО], [Почта], [Пароль], [Телефон], "
                "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
                (str(fio), str(email), str(password), str(phone), birthday))
    conn.commit()
    cur.close()
    conn.close()


# ---------------------------------------------------------------------------
# Оформление заказа (две таблицы в одной транзакции)
# ---------------------------------------------------------------------------

def create_order(buyer_id, product_id, quantity, pay_method):
    """
    Создать заказ и его позицию в ОДНОЙ транзакции.

    Порядок действий:
      1) сумма считается в СУБД по цене товара: SUM([Цена]) — читаем цену
         из [Товар] по коду (клиенту доверять сумму нельзя);
      2) INSERT в [Заказ];
      3) получаем номер созданного заказа (MAX по покупателю);
      4) INSERT в [ПозицияЗаказа] с суммой = цена товара × количество;
      5) commit() — фиксируем ОБЕ вставки сразу. Если на любом шаге
         произойдёт ошибка, транзакция не будет зафиксирована и в базе
         не останется «заказа без позиций».
    """
    price_row = _fetch("SELECT [Цена] FROM [Товар] WHERE [КодТовара] = ?",
                       (int(product_id),), one=True)
    if not price_row or price_row[0] is None:
        return None

    unit_price = float(price_row[0])
    total_sum = unit_price * int(quantity)

    conn = _connect()
    try:
        cur = conn.cursor()
        # 1) Сам заказ
        cur.execute("""
            INSERT INTO [Заказ]
            ([КодПокупателя], [ДатаЗаказа], [СпособОплаты], [СуммаЗаказа], [СтатусЗаказа])
            VALUES (?, Date(), ?, ?, ?)
        """, (int(buyer_id), str(pay_method), total_sum, 'Оплачен'))

        # 2) Номер только что созданного заказа этого покупателя
        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])

        # 3) Позиция заказа: количество и цена позиции = цена товара × количество
        cur.execute("""
            INSERT INTO [ПозицияЗаказа]
            ([НомерЗаказа], [КодТовара], [Количество], [ЦенаПозиции])
            VALUES (?, ?, ?, ?)
        """, (order_id, int(product_id), int(quantity), total_sum))

        # 4) Фиксируем обе вставки одной транзакцией
        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# АНАЛИТИКА: агрегаты, группировки, топ-N и подзапросы
# ---------------------------------------------------------------------------

def analytics_summary():
    """
    Общие показатели магазина одним запросом с агрегатными функциями:
    количество заказов, общая выручка, средний чек, минимальная и
    максимальная сумма заказа.
    """
    row = _fetch("""
        SELECT COUNT(*), SUM([СуммаЗаказа]), AVG([СуммаЗаказа]),
               MIN([СуммаЗаказа]), MAX([СуммаЗаказа])
        FROM [Заказ]
    """, one=True)
    return {
        "total_orders": int(row[0] or 0),
        "total_revenue": float(row[1] or 0),
        "avg_check": float(row[2] or 0),
        "min_check": float(row[3] or 0),
        "max_check": float(row[4] or 0),
    }


def analytics_top_products(limit=5):
    """
    ТОП товаров по выручке: сколько штук продано и на какую сумму.

    Демонстрирует GROUP BY по товару + агрегаты SUM/COUNT + сортировку
    и ограничение вывода. В Access вместо LIMIT используется TOP N
    в списке SELECT.
    """
    sql = f"""
        SELECT TOP {int(limit)} t.[Название],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Название]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"product": str(r[0]), "sold": int(r[1] or 0),
             "revenue": float(r[2] or 0)} for r in rows]


def analytics_by_brand():
    """
    Выручка по брендам.

    Демонстрирует соединение ТРЁХ таблиц ([Бренд] + [Товар] +
    [ПозицияЗаказа]) и GROUP BY по названию бренда: продажи товаров
    «свёртываются» до уровня бренда.
    """
    sql = """
        SELECT b.[Название], COUNT(p.[НомерЗаказа]) AS [Позиций],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM (([Бренд] b
            INNER JOIN [Товар] t ON b.[КодБренда] = t.[КодБренда])
            INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара])
        GROUP BY b.[Название]
        HAVING SUM(p.[ЦенаПозиции]) > 0
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"brand": str(r[0]), "positions": int(r[1] or 0),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_category():
    """
    Выручка по категориям товаров (кроссовки, худи, шапки, кепки, футболки).

    Демонстрирует GROUP BY по текстовому полю [Товар].[Категория]
    с агрегатами и сортировкой по убыванию выручки.
    """
    sql = """
        SELECT t.[Категория], SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Категория]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"category": str(r[0]), "sold": int(r[1] or 0),
             "revenue": float(r[2] or 0)} for r in rows]


def analytics_top_buyers(limit=5):
    """
    Самые активные покупатели по сумме заказов.

    Демонстрирует GROUP BY по покупателю и КОРРЕЛИРОВАННЫЙ ПОДЗАПРОС
    в скобках: в выборку попадают только те покупатели, чья сумма заказов
    выше средней по магазину (подзапрос считается по [Заказ]).
    """
    sql = f"""
        SELECT TOP {int(limit)} k.[ФИО], COUNT(z.[НомерЗаказа]) AS [Заказов],
               SUM(z.[СуммаЗаказа]) AS [Сумма]
        FROM [Покупатель] k
        INNER JOIN [Заказ] z ON k.[КодПокупателя] = z.[КодПокупателя]
        GROUP BY k.[ФИО]
        HAVING SUM(z.[СуммаЗаказа]) > (SELECT AVG([СуммаЗаказа]) FROM [Заказ])
        ORDER BY SUM(z.[СуммаЗаказа]) DESC
    """
    rows = _fetch(sql)
    return [{"buyer": str(r[0]), "orders": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_payment_methods():
    """
    Распределение заказов по способам оплаты.

    Демонстрирует GROUP BY по строковому полю + COUNT + SUM:
    видно, каким способом оплаты чаще платят и на какую сумму.
    """
    sql = """
        SELECT [СпособОплаты], COUNT(*) AS [Заказов], SUM([СуммаЗаказа]) AS [Сумма]
        FROM [Заказ]
        GROUP BY [СпособОплаты]
        ORDER BY COUNT(*) DESC
    """
    rows = _fetch(sql)
    return [{"method": str(r[0] or '—'), "count": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_low_stock(threshold=20):
    """
    Товары с остатком ниже порога (складская аналитика).

    WHERE + ORDER BY — простая, но полезная выборка для магазина:
    показывает позиции, которые пора пополнять.
    """
    sql = """
        SELECT t.[Название], b.[Название] AS [Бренд], t.[Размер], t.[Остаток]
        FROM [Товар] t
        LEFT JOIN [Бренд] b ON t.[КодБренда] = b.[КодБренда]
        WHERE t.[Остаток] < ?
        ORDER BY t.[Остаток]
    """
    rows = _fetch(sql, (int(threshold),))
    return [{"name": str(r[0]), "brand": str(r[1] or '—'),
             "size": str(r[2]), "stock": int(r[3] or 0)} for r in rows]


def analytics_avg_items_per_order():
    """
    Среднее число позиций в заказе.

    Коррелированный подзапрос: среднее от COUNT позиций по каждому заказу.
    """
    sql = """
        SELECT AVG([cnt]) FROM (
            SELECT COUNT(*) AS [cnt]
            FROM [ПозицияЗаказа]
            GROUP BY [НомерЗаказа]
        )
    """
    row = _fetch(sql, one=True)
    return float(row[0] or 0) if row else 0.0


def analytics_stock_value():
    """
    Стоимость товарных остатков на складе (цена × остаток, всего).

    Агрегат SUM по вычисляемому выражению.
    """
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Товар]", one=True)
    return float(row[0] or 0) if row else 0.0
