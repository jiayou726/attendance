import json
import re
from app import create_app


def test_month_board_creation_with_kitchen_csrf(tmp_path):
    app = create_app({
        "TESTING": True, "SECRET_KEY": "test-only", "AUTO_CREATE_DB": True,
        "KITCHEN_CSRF_ENABLED": True, "KITCHEN_ACCESS_PASSWORD": "",
        "SQLALCHEMY_DATABASE_URI": f"sqlite:///{tmp_path / 'board.db'}",
        "PRODUCTION": False,
    })
    client = app.test_client()
    url = "/admin/order-tool/ai-menu"
    html = client.get(url).get_data(as_text=True)
    csrf = re.search(r'data-csrf="([^"]+)"', html)[1]
    token = re.search(r'data-token="([^"]+)"', html)[1]
    headers = {"X-Board": token, "Referer": "http://localhost" + url}
    form = {"month":"2027-01", "name":"1月菜單"}
    api = url + "/month"
    assert client.post(api, json=form, headers=headers).status_code == 302
    form["_csrf_token"] = csrf
    assert client.post(api, data=form).status_code == 403
    r = client.post(api, data=form, headers=headers)
    assert r.status_code == 200 and r.is_json
    assert client.post(api, data=form, headers=headers).json["id"] == r.json["id"]
    payload = {key:r.json[key] for key in ("id","body","revision")}
    assert client.put(api, json=payload, headers=headers).status_code == 200
    assert client.put(api, json=payload, headers=headers).status_code == 409

    second = client.post(api, data={**form, "month":"2027-02"}, headers=headers).json
    html = client.get(url).get_data(as_text=True)
    assert '<select id="boards"' not in html
    records = json.loads(re.search(r'id="boardData">(.+?)</script>', html)[1])
    assert [item["id"] for item in records] == [second["id"], r.json["id"]]
    delete = dict(records[1], action="delete", confirm_delete="1", _csrf_token=csrf)
    assert client.post(api, data=delete).status_code == 403
    assert client.post(api, data={**delete, "confirm_delete":"0"}, headers=headers).status_code == 400
    assert client.post(api, data={**delete, "revision":1}, headers=headers).status_code == 409
    assert client.post(api, data={**delete, "month":"2027-02"}, headers=headers).status_code == 409
    assert client.post(api, data=delete, headers=headers).json == {"deleted":r.json["id"]}
    assert client.get(api, query_string={"id":r.json["id"]}).status_code == 404
    assert client.get(api, query_string={"id":second["id"]}).status_code == 200
    assert client.post(api, data=delete, headers=headers).status_code == 409
    after = client.get(url).get_data(as_text=True)
    remaining = json.loads(re.search(r'id="boardData">(.+?)</script>', after)[1])
    assert remaining == [records[0]]
