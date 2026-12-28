from io import BytesIO
import json
from openpyxl import load_workbook
from app import create_app
from services.month_board import Board, R, KitchenSchool, db


def test_formats_rice_recipe_and_excel(tmp_path):
    app=create_app(dict(SECRET_KEY="test", TESTING=True, PRODUCTION=False,
                        AUTO_CREATE_DB=True, KITCHEN_CSRF_ENABLED=True,
                        SQLALCHEMY_DATABASE_URI=f"sqlite:///{tmp_path / 'menu.db'}"))
    with app.app_context():
        db.session.add(KitchenSchool(name="測試學校"))
        for name in ("糙米飯","地瓜飯","白米飯"):
            db.session.add(R(name=name,active=True,category="主食"))
        db.session.add(R(name="豬肉片",active=True,category="主菜"))
        db.session.commit()
    c=app.test_client()
    base="/admin/order-tool/ai-menu"
    api=base+"/month"
    c.get(base)
    with c.session_transaction() as sess:
        csrf=sess["_kitchen_csrf"]
        h={"X-Board":sess["month_token"]}
    def create(month):
        return c.post(api,headers=h,data={"_csrf_token":csrf,"name":"月菜單","month":month}).json
    data=create("2027-01")
    body=data["body"]
    sid=data["schools"][0]["id"]
    day=min(body["days"])
    for row in body["days"].values():
        assert data["foods"][row[0]]["n"]=="白米飯"
        assert len(set(row[:2]))==2 and len(row)==14
    body.pop("formats")
    body["picks"]={sid:{day:[1]}}
    with app.app_context():
        db.session.get(Board,data["id"]).body=json.dumps(body)
        db.session.commit()
    body["formats"]={sid:[0,5]}
    assert c.put(api,headers=h,json={"id":data["id"],"revision":1,"body":body}).status_code==200
    assert create("2027-02")["body"]["formats"]==body["formats"]
    rid=body["days"][day][5]
    response=c.post(f"/admin/order-tool/recipes/{rid}/menu-settings",
                    data={"_csrf_token":csrf,"cost":"r","traits":"pork"})
    assert response.status_code==302
    url=api+".xlsx?id="+str(data["id"])+"&revision=2"
    book=load_workbook(BytesIO(c.get(url).data))
    assert len(book.sheetnames)==2
    assert book.worksheets[0]["H4"].fill.fgColor.rgb.endswith("FFCDC6")
    assert book.worksheets[1]["C3"].value==book.worksheets[0]["D4"].value
    assert book.worksheets[1]["D3"].value is None
    assert book.worksheets[1]["C4"].value is None  # No ingredients in this fixture
    single=load_workbook(BytesIO(c.get(url+"&scope="+sid).data))
    assert len(single.sheetnames)==1
    assert c.get(url.replace("revision=2","revision=1")).status_code==409


def test_legacy_copy_and_weekdays(tmp_path):
    from datetime import date
    from services.month_board import LEGACY, HEADINGS
    app=create_app(dict(SECRET_KEY="test", TESTING=True, PRODUCTION=False,
                        AUTO_CREATE_DB=True, KITCHEN_CSRF_ENABLED=True,
                        SQLALCHEMY_DATABASE_URI=f"sqlite:///{tmp_path / 'old.db'}"))
    with app.app_context():
        for cat,names in {"主食":["白米飯","地瓜飯"],"主菜":["滷豬排","麻油雞","紅燒肉","豬柳"],
                          "青菜":["產銷履歷蔬菜","季節蔬菜","有機蔬菜"],
                          "副菜":["青豆","紅豆","豆腐","海帶"]}.items():
            for n in names:
                db.session.add(R(name=n,category=cat,active=True))
        db.session.flush()
        old=dict(days={"2027-01-01":["1"]+[""]*(len(LEGACY)-1)},off=[],double=[],colors={},
                 picks={"1":{"2027-01-01":[0]}},formats={"1":[0,4,7,10,11,15,17]})
        db.session.add(Board(month="2027-01",name="舊",body=json.dumps(old)))
        db.session.commit()
    client=app.test_client()
    root="/admin/order-tool/ai-menu"
    client.get(root)
    with client.session_transaction() as sess:
        csrf=sess["_kitchen_csrf"]
        h={"X-Board":sess["month_token"]}
    url=root+"/month"
    assert client.get(url+"?id=1").json["slots"]==LEGACY
    data=client.post(url,headers=h,data={"_csrf_token":csrf,"source":1,"month":"2027-01","name":"新"}).json
    assert data["body"]["formats"]["1"]==[0,3,4,6,7,10,13]
    assert data["body"]["picks"]=={}
    assert client.get(url+"?id=1").json["body"]==old
    for day,row in data["body"]["days"].items():
        foods=data["foods"]
        assert len(row)==14
        assert [foods[k]["shape"] for k in row[2:6]]==["大塊肉","一般","一般","散塊肉"]
        assert len(set(row[6:10]))==4
        assert foods[row[10]]["n"]==["產銷履歷蔬菜","有機蔬菜","季節蔬菜","有機蔬菜","有機蔬菜"][date.fromisoformat(day).weekday()]
    for i,width in [(1,20),(2,16)]:
        book=load_workbook(BytesIO(client.get(url+f".xlsx?id={i}&revision=1&scope=master").data))
        assert book.active.max_column==width
        if i==2:
            assert [x.value for x in book.active[3]][2:]==HEADINGS
