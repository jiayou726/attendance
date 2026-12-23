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
        assert len(set(row[:3]))==3
    body.pop("formats")
    body["picks"]={sid:{day:[1]}}
    with app.app_context():
        db.session.get(Board,data["id"]).body=json.dumps(body)
        db.session.commit()
    body["formats"]={sid:[0,3]}
    assert c.put(api,headers=h,json={"id":data["id"],"revision":1,"body":body}).status_code==200
    assert create("2027-02")["body"]["formats"]==body["formats"]
    rid=body["days"][day][3]
    response=c.post(f"/admin/order-tool/recipes/{rid}/menu-settings",
                    data={"_csrf_token":csrf,"cost":"r","traits":"pork"})
    assert response.status_code==302
    url=api+".xlsx?id="+str(data["id"])+"&revision=2"
    book=load_workbook(BytesIO(c.get(url).data))
    assert len(book.sheetnames)==2
    assert book.worksheets[0]["F4"].fill.fgColor.rgb.endswith("FFCDC6")
    assert book.worksheets[1]["C4"].value==book.worksheets[0]["D4"].value
    assert book.worksheets[1]["D4"].value is None
    single=load_workbook(BytesIO(c.get(url+"&scope="+sid).data))
    assert len(single.sheetnames)==1
    assert c.get(url.replace("revision=2","revision=1")).status_code==409
