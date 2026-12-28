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


def test_school_template_and_combined_export(app, client):
    from models import KitchenSchool
    with app.app_context():
        school = KitchenSchool(name="測試高中", active=True)
        db.session.add(school)
        db.session.commit()
        sid = str(school.id)
    board, headers = create_board(client)
    api = ROOT + "/ai-menu/month"
    body = board["body"]
    first, second = sorted(body["days"])[:2]
    body["off"] = [second]
    body["picks"][sid] = {first:[10]}
    saved = client.put(api, json={k:board[k] for k in ("id","body","revision")}, headers=headers)
    for scope in (sid, "all"):
        params = {"id":board["id"], "revision":saved.json["revision"], "scope":scope}
        result = client.get(api+".xlsx", query_string=params)
        book = load_workbook(BytesIO(result.data))
        if scope == "all":
            assert book.worksheets[0].title == "每日菜單排程"
        sheet = next(s for s in book if s.title.endswith("測試高中"))
        assert "測試高中116年1月菜單" in sheet["A1"].value
        assert sheet["H3"].value == board["foods"][body["days"][first][10]]["n"]
        assert sheet["J3"].value is None and sheet["P3"].value is None
        assert sheet["C3"].font.sz == 36 and sheet["C4"].font.sz == 20
        assert sheet.column_dimensions["D"].width == 40.5
        assert sheet.sheet_view.zoomScale == 50
        assert sheet.max_row == 6 + 2*(len(body["days"])-1)


def test_school_extra_columns_and_shifted_formula():
    from types import SimpleNamespace
    from services.school_sheet import school_book, school_sheet
    from services.month_board import SLOTS
    book, template = school_book()
    sheet = book.create_sheet("測試")
    ids = list(map(str, range(14)))
    day = "2027-01-04"
    body = dict(days={day:ids}, picks={"1":{day:[0,2,3,6,7,8,9,10,12]}}, off=[])
    school_sheet(sheet, template, SimpleNamespace(month="2027-01"), body,
                 SimpleNamespace(id=1,name="測試"), SLOTS,
                 {k:{"n":"菜"+k} for k in ids}, {"3":"白米/煮"},
                 {k:({"grains":1},70) for k in ids})
    assert sheet["E3"].value == "菜3" and sheet["E4"].value == "白米/煮"
    assert sheet["I3"].value == "菜9"
    assert "D2:E2" in sheet.merged_cells and "F2:I2" in sheet.merged_cells
    assert sheet["L3"].value == 9 and "L3*70" in sheet["Q3"].value
    assert sheet["R3"].value is None and "$R$7" in sheet.print_area
