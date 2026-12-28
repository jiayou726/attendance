import re
from decimal import Decimal
from io import BytesIO

import pytest
from openpyxl import load_workbook

from services.month_board import light
from app import create_app
from extensions import db
from models import KitchenRecipe


@pytest.fixture()
def app(tmp_path):
    db_path = tmp_path / "ai_menu_ui.db"
    app = create_app({
        "TESTING": True,
        "SECRET_KEY": "test-only-secret",
        "SQLALCHEMY_DATABASE_URI": f"sqlite:///{db_path}",
        "AUTO_CREATE_DB": True,
        "KITCHEN_CSRF_ENABLED": False,
        "ADMIN_MGR_PASSWORD": "test-password",
        "PRODUCTION": False,
    })
    yield app
    with app.app_context():
        db.session.remove()
        db.drop_all()


@pytest.fixture()
def client(app):
    return app.test_client()


ROOT = "/admin/order-tool"


def create_board(client):
    url = ROOT + "/ai-menu"
    html = client.get(url).get_data(as_text=True)
    token = re.search(r'data-token="([^"]+)"', html)[1]
    headers = {"X-Board": token}
    response = client.post(url + "/month", headers=headers,
                           data={"month": "2027-01", "name": "測試菜單"})
    assert response.status_code == 200
    return response.json, headers


def test_recipe_inline_actions(app, client):
    with app.app_context():
        recipe = KitchenRecipe(name="測試主菜", category="主菜", active=True)
        db.session.add(recipe)
        db.session.commit()
        url = f"{ROOT}/recipes/{recipe.id}"
    headers = {"Accept": "application/json"}
    data = {"confirm_delete": "1"}
    assert client.post(url + "/delete", data=data, headers=headers).status_code == 409
    for active in (False, False, True, False):
        result = client.post(url + "/toggle", data={"active": str(int(active))}, headers=headers)
        assert result.json == {"active": active}
    assert client.post(url + "/delete", data=data, headers=headers).json["deleted"] == int(url.split("/")[-1])
    assert client.get(url).status_code == 404


@pytest.mark.parametrize("category", ["主菜", "副菜"])
def test_cost_thresholds(category):
    for price, expected in zip(["4.99","5","10","15","20","25"], "bwgyrp"):
        rows = [("肉", Decimal(price), Decimal(100), Decimal(100), "g", "manual")]
        assert light(category, "測試菜", rows)[0] == expected
        assert light(category, "測試菜", rows, {"cost_w"})[0] == "w"
    assert light(category, "測試菜", [])[0] == "u"


def test_month_swap_and_export(app, client):
    board, headers = create_board(client)
    with app.app_context():
        recipe = KitchenRecipe(name="新副菜", category="副菜", active=True)
        db.session.add(recipe)
        db.session.commit()
        rid = recipe.id
    client.post(f"{ROOT}/recipes/{rid}/menu-settings", data={"cost":"p"})
    payload = {k: board[k] for k in ("id", "body", "revision")}
    day = min(payload["body"]["days"])
    row = payload["body"]["days"][day]
    assert len(row) == 14
    row[6] = str(rid)
    api = ROOT + "/ai-menu/month"
    saved = client.put(api, json=payload, headers=headers)
    assert saved.status_code == 200
    params = {"id":board["id"], "revision":saved.json["revision"], "scope":"master"}
    response = client.get(api + ".xlsx", query_string=params)
    assert response.status_code == 200
    sheet = load_workbook(BytesIO(response.data)).active
    assert sheet.max_column == 16
    assert sheet["I4"].value == "新副菜"
    assert sheet["I4"].fill.fgColor.rgb.endswith("E6D3FF")
