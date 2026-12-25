-- ============================================================================
-- SNKR STREET — эталонная схема БД (PostgreSQL)
--
-- Проект работает на Microsoft Access (файл МагазинКроссовок.mdb), но эта
-- схема показывает, как та же модель выглядела бы в продакшн-СУБД.
-- Access не поддерживает CHECK/UNIQUE в SQL-конструкторе и не имеет
-- серверного планировщика, поэтому здесь собраны ограничения, которых
-- не хватает в Access-версии: CHECK, UNIQUE, явные индексы, SERIAL.
--
-- Версия схемы: 1.0.0
-- ============================================================================

-- Покупатели
CREATE TABLE Покупатель (
    КодПокупателя  SERIAL        PRIMARY KEY,
    ФИО            VARCHAR(255)  NOT NULL,
    Почта          VARCHAR(255)  NOT NULL UNIQUE,           -- уникальность
    Пароль         VARCHAR(255)  NOT NULL,                  -- хранится ХЕШ
    Телефон        VARCHAR(32),
    ДатаРождения   DATE,
    CONSTRAINT chk_возраст CHECK (ДатаРождения < CURRENT_DATE)
);

-- Бренды
CREATE TABLE Бренд (
    КодБренда  SERIAL       PRIMARY KEY,
    Название   VARCHAR(100) NOT NULL UNIQUE,
    Страна     VARCHAR(100),
    Описание   VARCHAR(500)
);

-- Товары
CREATE TABLE Товар (
    КодТовара   SERIAL        PRIMARY KEY,
    КодБренда   INTEGER       NOT NULL REFERENCES Бренд(КодБренда),
    Название    VARCHAR(255)  NOT NULL,
    Категория   VARCHAR(100),
    Размер      VARCHAR(16),
    Цена        NUMERIC(12,2) NOT NULL CHECK (Цена > 0),        -- CHECK
    Остаток     INTEGER       NOT NULL CHECK (Остаток >= 0)     -- CHECK
);

-- Заказы
CREATE TABLE Заказ (
    НомерЗаказа     SERIAL        PRIMARY KEY,
    КодПокупателя   INTEGER       NOT NULL REFERENCES Покупатель(КодПокупателя),
    ДатаЗаказа      DATE          NOT NULL DEFAULT CURRENT_DATE,
    СпособОплаты    VARCHAR(50),
    СуммаЗаказа     NUMERIC(12,2) NOT NULL CHECK (СуммаЗаказа >= 0),  -- CHECK
    СтатусЗаказа    VARCHAR(50)
);

-- Позиции заказа (состав)
CREATE TABLE ПозицияЗаказа (
    КодПозиции   SERIAL        PRIMARY KEY,
    НомерЗаказа  INTEGER       NOT NULL REFERENCES Заказ(НомерЗаказа) ON DELETE CASCADE,
    КодТовара    INTEGER       NOT NULL REFERENCES Товар(КодТовара),
    Количество   INTEGER       NOT NULL CHECK (Количество > 0),       -- CHECK
    ЦенаПозиции  NUMERIC(12,2) NOT NULL CHECK (ЦенаПозиции >= 0)      -- CHECK
);

-- Индексы по FK-полям (PostgreSQL сам создаёт не все)
CREATE INDEX ix_order_buyer   ON Заказ(КодПокупателя);
CREATE INDEX ix_order_date    ON Заказ(ДатаЗаказа);
CREATE INDEX ix_item_order    ON ПозицияЗаказа(НомерЗаказа);
CREATE INDEX ix_item_product  ON ПозицияЗаказа(КодТовара);
CREATE INDEX ix_tovar_brand   ON Товар(КодБренда);
CREATE INDEX ix_tovar_category ON Товар(Категория);

-- ============================================================================
-- Что даёт эталон против Access-версии:
--   • CHECK-ограничения (Цена>0, Остаток>=0, Количество>0) — реально в схеме;
--   • UNIQUE (Почта, Название бренда) — на уровне БД;
--   • SERIAL/IDENTITY вместо COUNTER и NUMERIC вместо CURRENCY;
--   • ON DELETE CASCADE для состава заказа;
--   • серверные транзакции, права пользователей БД, репликация и бэкапы.
-- ============================================================================
