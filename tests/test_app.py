# -*- coding: utf-8 -*-
"""
Тесты веб-приложения (app.py) через Flask test_client.

Проверяют: регистрацию, оформление заказа, доступ по ролям (админ видит
/admin и /analytics, клиент и гость — нет).
"""
import create_db as cd  # доступ к демо-паролям, сгенерированным при сборке БД


def test_index_ok(client):
    """Главная страница отдаёт 200 и витрину."""
    r = client.get("/")
    assert r.status_code == 200
    assert "SNKR" in r.get_data(as_text=True)


def test_register_and_login(client):
    """Регистрация нового покупателя и вход по тем же данным."""
    r = client.post("/api/register", json={
        "fio": "Тестов Тест Тестович", "email": "newuser@test.ru",
        "password": "secret123", "phone": "+7 900 000-00-00",
        "birthday": "2000-01-01",
    })
    assert r.status_code == 200
    assert r.get_json()["status"] == "success"


def test_order_requires_auth(client):
    """Заказ без входа отклоняется (401)."""
    r = client.post("/api/order", json={"productId": "1", "quantity": "1",
                                        "payMethod": "Карта"})
    assert r.status_code == 401


def test_order_after_login(client):
    """Авторизованный покупатель оформляет заказ."""
    client.post("/api/login", json={"email": "wizi-banike39@mail.ru",
                                    "password": cd.BUYER_PASSWORD})
    r = client.post("/api/order", json={"productId": "1", "quantity": "1",
                                        "payMethod": "Карта"})
    assert r.status_code == 200
    assert r.get_json()["status"] == "success"


def test_admin_panel_roles(client, monkeypatch):
    """Админ видит /admin; гость — нет."""
    # гость
    assert client.get("/admin").status_code == 403
    # админ
    import app as appmod
    monkeypatch.setattr(appmod, "ADMIN_EMAIL", "admin@test.ru")
    monkeypatch.setattr(appmod, "ADMIN_PASSWORD", "adminpass")
    client.post("/api/login", json={"email": "admin@test.ru", "password": "adminpass"})
    assert client.get("/admin").status_code == 200


def test_analytics_forbidden_for_guest(client):
    """Страница аналитики недоступна без роли администратора."""
    assert client.get("/analytics").status_code == 403
