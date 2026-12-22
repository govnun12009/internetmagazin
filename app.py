# -*- coding: utf-8 -*-
"""
Веб-приложение магазина кроссовок и уличной одежды «SNKR STREET».

Реализует:
  - регистрацию и авторизацию покупателей;
  - оформление заказа с автоматическим расчётом суммы по цене товара;
  - личный кабинет покупателя со списком его заказов И их составом;
  - панель администратора со всеми заказами магазина;
  - страницу аналитики с отчётами по данным СУБД.

Вся работа с СУБД вынесена в модуль db.py (слой доступа к данным).
Данные хранятся в СУБД Microsoft Access (файл МагазинКроссовок.mdb).
"""
from flask import Flask, render_template, request, jsonify, session, redirect, url_for
from datetime import datetime

import db

app = Flask(__name__)
# Секретный ключ для подписи сессионных cookie (в учебном проекте условный)
app.secret_key = "sneaker_shop_snkr_street_secret_123"

# Логин и пароль администратора магазина (задаются условно, не в БД)
ADMIN_EMAIL = "admin@snkrstreet.ru"
ADMIN_PASSWORD = "admin777"


@app.route('/')
def index():
    """Главная страница: витрина каталога, форма заказа и личный кабинет."""
    if 'user_role' not in session:
        session['user_role'] = 'guest'
        session['user_name'] = 'Гость'

    catalog = db.get_catalog()
    user_orders = []

    # Для авторизованного покупателя подтягиваем только его заказы ВМЕСТЕ
    # с составом (get_buyer_orders внутри вызывает get_order_items).
    if session.get('user_role') == 'buyer_auth':
        buyer_id = db.get_buyer_id_by_email(session.get('user_email', ''))
        if buyer_id is not None:
            user_orders = db.get_buyer_orders(buyer_id)

    return render_template("index.html",
                           catalog=catalog,
                           user_orders=user_orders,
                           current_user=session.get('user_name'),
                           user_role=session.get('user_role'))


@app.route('/api/login', methods=['POST'])
def login_user():
    """Авторизация покупателя или администратора."""
    try:
        data = request.json
        email = data.get('email', '').strip()
        password = data.get('password', '').strip()

        # Сначала проверяем администратора (данные условные, вне БД)
        if email == ADMIN_EMAIL and password == ADMIN_PASSWORD:
            session['user_role'] = 'admin'
            session['user_name'] = 'Администратор'
            session['user_email'] = email
            return jsonify({"status": "success", "role": "admin", "redirect": "/admin"}), 200

        # Затем ищем покупателя в базе
        buyer = db.authenticate_buyer(email, password)
        if buyer:
            session['user_role'] = 'buyer_auth'
            session['user_name'] = buyer[1] or "Покупатель"
            session['user_email'] = str(email)
            return jsonify({"status": "success", "role": "buyer_auth",
                            "name": session['user_name']}), 200
        return jsonify({"status": "error", "message": "Неверная почта или пароль!"}), 401
    except Exception as e:
        return jsonify({"status": "error", "message": "Ошибка базы данных."}), 500


@app.route('/admin')
def admin_panel():
    """Панель администратора: журнал заказов (доступ только роли admin)."""
    if session.get('user_role') != 'admin':
        return "<script>alert('Доступ заблокирован!'); window.location.href='/';</script>", 403
    return render_template("admin.html", rows=db.get_all_orders())


@app.route('/analytics')
def analytics_page():
    """
    Аналитическая страница: отчёты, построенные на SQL-запросах
    (агрегаты, группировки, топ-N, подзапросы). Доступ только роли admin.
    """
    if session.get('user_role') != 'admin':
        return "<script>alert('Доступ заблокирован!'); window.location.href='/';</script>", 403
    return render_template("analytics.html",
                           summary=db.analytics_summary(),
                           top_products=db.analytics_top_products(),
                           by_brand=db.analytics_by_brand(),
                           by_category=db.analytics_by_category(),
                           top_buyers=db.analytics_top_buyers(),
                           payments=db.analytics_payment_methods(),
                           low_stock=db.analytics_low_stock(20),
                           avg_items=db.analytics_avg_items_per_order(),
                           stock_value=db.analytics_stock_value())


@app.route('/logout')
def logout():
    """Выход из аккаунта: очистка сессии."""
    session.clear()
    return redirect(url_for('index'))


@app.route('/api/register', methods=['POST'])
def register_buyer():
    """Регистрация нового покупателя магазина."""
    try:
        data = request.json
        fio = data.get('fio')
        email = data.get('email')
        password = data.get('password')
        phone = data.get('phone')
        birthday_raw = data.get('birthday')
        birthday = datetime.strptime(birthday_raw, "%Y-%m-%d").date() if birthday_raw else None

        db.register_buyer(fio, email, password, phone, birthday)

        session['user_role'] = 'buyer_auth'
        session['user_name'] = fio
        session['user_email'] = email
        return jsonify({"status": "success"}), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/api/order', methods=['POST'])
def add_order():
    """
    Оформление заказа: создаётся запись в [Заказ] и связанная позиция
    в [ПозицияЗаказа] (в одной транзакции). Сумма рассчитывается по цене
    товара из СУБД, а не по данным, присланным клиентом.
    """
    try:
        # Заказ доступен только авторизованному покупателю
        if 'user_role' not in session or session.get('user_role') == 'guest':
            return jsonify({"status": "error", "message": "Необходимо войти в аккаунт!"}), 401

        data = request.json
        product_id = int(data.get('productId', 1))
        quantity = int(data.get('quantity', 1))

        if quantity <= 0:
            return jsonify({"status": "error", "message": "Количество должно быть больше нуля!"}), 400

        buyer_id = db.get_buyer_id_by_email(session.get('user_email', ''))
        if buyer_id is None:
            return jsonify({"status": "error", "message": "Пользователь не найден!"}), 404

        # Сумма и позиция формируются внутри db.create_order по цене из СУБД
        order_id = db.create_order(buyer_id, product_id, quantity, data.get('payMethod'))
        if order_id is None:
            return jsonify({"status": "error", "message": "Товар не найден!"}), 404

        return jsonify({"status": "success",
                        "message": "Заказ успешно оформлен!"}), 200
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5004)
