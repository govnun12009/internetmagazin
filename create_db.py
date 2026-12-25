# -*- coding: utf-8 -*-
"""
Создание базы Microsoft Access для магазина «SNKR STREET».

Запуск: python create_db.py
На выходе: файл МагазинКроссовок.mdb с таблицами, индексами и демо-данными.
Пароли генерируются случайно и печатаются в консоль — в репозитории их нет.
"""
import os
import secrets
import string
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from db_builder import (
    build_database, write_schema_version, dump_schema,
    counter, text, integer, currency, datetime_,
)
from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "МагазинКроссовок.mdb")


def random_password(n=10):
    # случайный пароль для демо-доступов
    alphabet = string.ascii_letters + string.digits
    return "".join(secrets.choice(alphabet) for _ in range(n))


BUYER_PASSWORD = random_password()
ADMIN_PASSWORD = random_password()
BUYER_HASH = generate_password_hash(BUYER_PASSWORD)

# В Access CHECK в DDL нет, поэтому целостность значений держим на валидации в db.py
TABLES = [
    {
        "name": "Покупатель",
        "columns": [counter("КодПокупателя"), text("ФИО"), text("Почта"),
                    text("Пароль"), text("Телефон"), datetime_("ДатаРождения")],
        "primary_key": "КодПокупателя",
        "indexes": [{"columns": ["Почта"], "unique": True, "name": "uq_pochta"}],
        "rows": [
            ("Тимофеев Демьян Маркович", "wizi-banike39@mail.ru", BUYER_HASH,
             "+7 (912) 341-22-10", "1997-05-14 00:00:00"),
            ("Зайцев Матвей Савельевич", "goc-ubapayu23@mail.ru", BUYER_HASH,
             "+7 (923) 118-90-77", "1995-11-03 00:00:00"),
            ("Чумакова Ева Александровна", "kibite_wobe20@mail.ru", BUYER_HASH,
             "+7 (905) 774-31-55", "2000-02-27 00:00:00"),
            ("Абрамов Максим Максимович", "papifet-uya95@mail.ru", BUYER_HASH,
             "+7 (916) 502-66-84", "1993-09-18 00:00:00"),
            ("Орлов Егор Иванович", "jecet_ejihu55@mail.ru", BUYER_HASH,
             "+7 (964) 887-12-39", "1996-12-01 00:00:00"),
            ("Ершов Семён Маркович", "caluzo-buhu86@mail.ru", BUYER_HASH,
             "+7 (999) 233-45-61", "1999-03-09 00:00:00"),
            ("Егорова Валерия Львовна", "hive-koyago7@mail.ru", BUYER_HASH,
             "+7 (926) 401-78-23", "1998-06-25 00:00:00"),
            ("Харитонов Георгий Кириллович", "lapavas_uta91@mail.ru", BUYER_HASH,
             "+7 (903) 665-90-14", "1994-08-30 00:00:00"),
        ],
    },
    {
        "name": "Бренд",
        "columns": [counter("КодБренда"), text("Название"), text("Страна"),
                    text("Описание")],
        "primary_key": "КодБренда",
        "indexes": [{"columns": ["Название"], "unique": True, "name": "uq_brand"}],
        "rows": [
            ("Nike", "США", "Мировой лидер спортивной обуви"),
            ("Adidas", "Германия", "Спортивная обувь и уличная мода"),
            ("New Balance", "США", "Классические беговые и lifestyle-модели"),
            ("Puma", "Германия", "Спортивный стиль и коллаборации"),
            ("Jordan", "США", "Легендарная линейка баскетбольной обуви"),
            ("Vans", "США", "Скейтерская обувь и уличная классика"),
        ],
    },
    {
        "name": "Товар",
        "columns": [counter("КодТовара"), integer("КодБренда"), text("Название"),
                    text("Категория"), text("Размер"), currency("Цена"),
                    integer("Остаток")],
        "primary_key": "КодТовара",
        "foreign_keys": [{"column": "КодБренда", "ref_table": "Бренд",
                          "ref_column": "КодБренда"}],
        "indexes": [{"columns": ["КодБренда"], "name": "ix_tovar_brand"},
                    {"columns": ["Категория"], "name": "ix_tovar_category"}],
        "rows": [
            (1, "Nike Air Force 1 '07", "Кроссовки", "42", 12990.0, 25),
            (1, "Nike Air Max 90", "Кроссовки", "43", 15990.0, 18),
            (5, "Jordan 1 Mid", "Кроссовки", "44", 18990.0, 12),
            (2, "Adidas Superstar", "Кроссовки", "41", 9990.0, 30),
            (2, "Adidas Forum Low", "Кроссовки", "42", 11490.0, 20),
            (3, "New Balance 574", "Кроссовки", "43", 10990.0, 22),
            (4, "Puma Suede Classic", "Кроссовки", "42", 8490.0, 15),
            (6, "Vans Old Skool", "Кроссовки", "41", 7990.0, 28),
            (1, "Nike Tech Fleece Hoodie", "Худи", "L", 10990.0, 14),
            (2, "Adidas Originals Tee", "Футболка", "M", 3490.0, 40),
            (6, "Vans Beanie", "Шапка", "One", 2490.0, 33),
            (3, "New Balance Cap", "Кепка", "One", 2990.0, 26),
        ],
    },
    {
        "name": "Заказ",
        "columns": [counter("НомерЗаказа"), integer("КодПокупателя"),
                    datetime_("ДатаЗаказа"), text("СпособОплаты"),
                    currency("СуммаЗаказа"), text("СтатусЗаказа")],
        "primary_key": "НомерЗаказа",
        "foreign_keys": [{"column": "КодПокупателя", "ref_table": "Покупатель",
                          "ref_column": "КодПокупателя"}],
        "indexes": [{"columns": ["КодПокупателя"], "name": "ix_order_buyer"},
                    {"columns": ["ДатаЗаказа"], "name": "ix_order_date"}],
        "rows": [
            (1, "2026-05-10 00:00:00", "Карта", 25980.0, "Оплачен"),
            (2, "2026-05-12 00:00:00", "Наличные", 9990.0, "Оплачен"),
            (3, "2026-06-01 00:00:00", "Карта", 18990.0, "Доставлен"),
            (4, "2026-06-15 00:00:00", "СБП", 22480.0, "Оплачен"),
            (5, "2026-07-02 00:00:00", "Карта", 6480.0, "Доставлен"),
            (1, "2026-08-05 00:00:00", "Наличные", 10480.0, "Оплачен"),
            (6, "2026-08-20 00:00:00", "Карта", 21980.0, "Доставлен"),
            (7, "2026-09-01 00:00:00", "СБП", 14480.0, "Оплачен"),
        ],
    },
    {
        "name": "ПозицияЗаказа",
        "columns": [counter("КодПозиции"), integer("НомерЗаказа"),
                    integer("КодТовара"), integer("Количество"),
                    currency("ЦенаПозиции")],
        "primary_key": "КодПозиции",
        "foreign_keys": [
            {"column": "НомерЗаказа", "ref_table": "Заказ", "ref_column": "НомерЗаказа"},
            {"column": "КодТовара", "ref_table": "Товар", "ref_column": "КодТовара"},
        ],
        "indexes": [{"columns": ["НомерЗаказа"], "name": "ix_item_order"},
                    {"columns": ["КодТовара"], "name": "ix_item_product"}],
        "rows": [
            (1, 1, 2, 25980.0), (2, 4, 1, 9990.0), (3, 3, 1, 18990.0),
            (4, 9, 1, 10990.0), (4, 5, 1, 11490.0), (5, 10, 1, 3490.0),
            (5, 12, 1, 2990.0), (6, 11, 1, 2490.0), (6, 8, 1, 7990.0),
            (7, 3, 1, 18990.0), (7, 12, 1, 2990.0), (8, 6, 1, 10990.0),
            (8, 10, 1, 3490.0),
        ],
    },
]


if __name__ == "__main__":
    build_database(DB_PATH, TABLES)
    write_schema_version(DB_PATH)
    dump_schema(DB_PATH, os.path.join(BASE_DIR, "schema_report.txt"))

    print("База создана:", DB_PATH)
    print("-" * 50)
    print("ДЕМО-ДОСТУПЫ (сохраните, больше не покажутся):")
    print("  Покупатель : wizi-banike39@mail.ru /", BUYER_PASSWORD)
    print("  Админ      : admin@snkrstreet.ru   /", ADMIN_PASSWORD)
    print("-" * 50)

    # конфиг пишем в .env, он не коммитится
    env_path = os.path.join(BASE_DIR, ".env")
    with open(env_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("# Локальная конфигурация (не коммитится). Сгенерировано create_db.py\n")
        f.write("SECRET_KEY=" + secrets.token_hex(16) + "\n")
        f.write("ADMIN_EMAIL=admin@snkrstreet.ru\n")
        f.write("ADMIN_PASSWORD=" + ADMIN_PASSWORD + "\n")
        f.write("DB_PATH=МагазинКроссовок.mdb\n")
    print("Конфигурация записана в .env (не коммитится)")
