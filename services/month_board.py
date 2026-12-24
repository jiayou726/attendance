"""User-created monthly menu drafts. No scheduled jobs."""
import calendar, json, re, secrets
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from random import SystemRandom
from flask import abort, jsonify, render_template, request, session
from sqlalchemy import literal, literal_column
from sqlalchemy.exc import IntegrityError
from extensions import db
from services.menu_traits import infer, overrides, APPLY, SHAPES, OPTIONS, FIELDS
from models import KitchenRecipe as R, KitchenIngredient as I, KitchenRecipeIngredient as L, KitchenSchool
from ai_models import KitchenRecipeTag as T

LIGHTS = json.loads(Path(__file__).with_name("month_lights.json").read_text(encoding="utf8"))
SLOTS = "飯飯飯主主主主主主蔬副副副副副青湯甜"
CATS = {"主食":"飯", "主菜":"主", "副菜":"副", "青菜":"青", "湯品":"湯"}

class Board(db.Model):
    __tablename__ = "kitchen_month_board"
    id = db.Column(db.Integer, primary_key=True)
    month = db.Column(db.String(7), nullable=False, index=True)
    name = db.Column(db.String(80), nullable=False)
    revision = db.Column(db.Integer, nullable=False, default=1)
    body = db.Column(db.Text, nullable=False)
    __table_args__ = (db.UniqueConstraint("month","name"),)


def protein(name, tags, parts):
    manual = "".join(v for k,v in zip(("pork","chicken","fish","beef"),"豬雞魚牛") if k in tags)
    def match(s):
        return "".join(k for k,pattern in (
            ("豬","豬|里肌|梅花肉|排骨|五花肉|扣肉"), ("雞","雞(?!蛋|粉|精|湯|油)|翅小腿|棒腿|骨腿"),
            ("魚","魚(?!露|板|漿)|鯛|鱈|鯖|鮭|虱目"), ("牛","牛肉|牛腩|牛排")
        ) if re.search(pattern,s))
    return manual or match(name) or match(" ".join(parts)) or "?"


def light(cat, name, rows, tags=()):
    if cat not in ("主菜","副菜"):
        return ["",""]
    for c in "ryg":
        if "cost_"+c in tags:
            return [c,"配方指定"]
    if rows and all(p and p>0 and u and u>0 and q and q>0 and base
                    and status in ("manual","estimated") for _,p,u,q,base,status in rows):
        amount = sum(p*q/u for _,p,u,q,_,_ in rows).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        low, high = (15,20) if cat=="主菜" else (4,5)
        return ["r" if amount>=high else "y" if amount>=low else "g", f"估算 {amount}元/份"]
    color = LIGHTS.get(cat+name)
    if color:
        return [color,"樣板參考"]
    # Only unambiguous examples from the workbook. Never imply a calculated price.
    rules = (("調理豬排|檸檬雞翅", "r"), ("無骨雞排|鯰魚|大成炸雞翅", "y"),
             ("鹹酥雞|豬肉片|豬柳|豬肉丁|雞胸丁|三節翅", "g")) if cat=="主菜" else (
             ("水煮蛋|番茄炒蛋|蕃茄炒蛋|焗烤洋芋|豆包絲|雞堡","r"),
             ("蒸蛋|焗烤花椰|白干絲|獅子頭|花枝捲|蘿蔔糕|雞柳條","y"),
             ("菜脯炒蛋|紅蘿蔔炒蛋|玉米炒蛋|洋蔥炒蛋|滑蛋南瓜|炒高麗菜|炒花椰|海帶芽|海帶絲|炒豆芽","g"))
    matches={c for pattern,c in rules if re.search(pattern,name)}
    if len(matches)==1 and name not in ("三杯魚丁","五香滷腿排","蒲燒雕魚110P"):
        return [matches.pop(),"品項推估"]
    return ["u","待確認"]


def recipe_settings(recipe):
    tags={t.tag for t in recipe.tags}
    rows=[(i.name,i.unit_price,i.grams_per_purchase_unit,x.grams_per_person,i.base_unit,x.quantity_status)
          for x in recipe.ingredients for i in [x.ingredient] if i]
    code,source=light(recipe.category,recipe.name,rows,tags)
    label={"r":"🔴 高","y":"🟡 中","g":"🟢 低","u":"⚪ 待確認","":""}[code]
    missing=[n for n,p,u,q,base,status in rows if not p or p<=0 or not u or u<=0 or not q or q<=0 or status=="pending"]
    auto,values,prep=infer(recipe.category,recipe.name,rows,tags)
    saved=overrides(tags)
    if "cost" in APPLY.get(recipe.category,""):
        auto["cost"]=light(recipe.category,recipe.name,rows)[0]
        values["cost"]=code
    state="已確認" if "menu_checked" in tags else "待補" if not rows or any(not v or v=="u" for v in values.values()) else "自動判斷"
    return dict(label=label,source=source,missing=missing,auto=auto,values=values,
                saved=saved,state=state,prep=prep,cat=recipe.category)

def editor_data():
    return dict(fields=FIELDS,options=OPTIONS,shapes=SHAPES,apply=APPLY)


def catalog():
    parts, tags = defaultdict(list), defaultdict(set)
    for rid, tag in db.session.query(T.recipe_id,T.tag):
        tags[rid].add(tag)
    for rid,*part in db.session.query(L.recipe_id,I.name,I.unit_price,I.grams_per_purchase_unit,
                                      L.grams_per_person,I.base_unit,L.quantity_status).join(
                                      I,I.id==L.ingredient_id).join(R,R.id==L.recipe_id).filter(R.active.is_(True)):
        parts[rid].append(part)
    diet = literal_column("diet_type") if db.session.get_bind().dialect.name=="postgresql" and not session.get("kitchen_practice") else literal("")
    result = {}
    for rid,name,cat,kind in db.session.query(R.id,R.name,R.category,diet).filter(R.active.is_(True)).order_by(R.name):
        slot = CATS.get(cat)
        if not slot:
            continue
        if slot=="主" and (kind=="vegetarian" or "vegetarian" in tags[rid]):
            slot="蔬"
        _,v,prep=infer(cat,name,parts[rid],tags[rid])
        if slot=="湯" and v.get("shape")=="甜湯":
            slot="甜"
        result[str(rid)] = dict(n=name,k=slot,l=light(cat,name,parts[rid],tags[rid]),
            m=(v["food"] if v["food"] in ("豬","雞","魚","牛","鴨","海鮮") else "?") if slot=="主" else "",
            f=v.get("cook")=="炸",prep=prep,**v)
    return result


def generate(month, foods, history):
    pools = defaultdict(list)
    for key,item in foods.items():
        pools[item["k"]].append(key)
    rng = SystemRandom()
    for pool in pools.values():
        rng.shuffle(pool)
        pool.sort(key=lambda x:x in history)
    rice = next((x for n in ("白飯","白米飯","香Q白飯") for x in pools["飯"] if foods[x]["n"].strip()==n), None)
    days, last, previous = {}, {}, {}
    y,m = map(int,month.split("-"))
    for d in range(1,calendar.monthrange(y,m)[1]+1):
        day = date(y,m,d)
        if day.weekday()>=5:
            continue
        row = []
        for j,k in enumerate(SLOTS):
            if j==0 and rice:
                row.append(rice)
                continue
            pool = pools[k]
            want = "豬雞魚雞豬"[(day.weekday()+j-4)%5]
            used=[foods[x] for x in row if x]
            side_types={item.get("food") for item in used if item["k"]=="副"}
            proteins={item.get("m") for item in used if item["k"]=="主"}
            red=sum(item["l"][0]=="r" for item in used)
            def score(x):
                item = foods[x]
                if k=="青":
                    return int(("產銷" if day.weekday() in (0,2) else "有機") not in item["n"])
                shape=item.get("shape")
                # Prefer a compatible pair of choices, without assigning a school meal.
                pair=(j==6 and shape!="大塊肉") or (j==7 and shape!="散塊肉")
                return (int(day.weekday()==0 and item.get("prep",False)),
                        int(pair and day.weekday() in (1,3)),
                        int(len(days)-last.get(x,-100)<5),
                        int(k=="主" and bool(set(item["m"]) & set(previous.get(j,"")))),
                        int(k=="主" and j in (4,5) and item["m"]!=want),
                        int(k=="主" and j in (4,5,8) and item["m"] in proteins),
                        int(k=="副" and (not item.get("food") or item.get("food") in side_types)),
                        int(red>=2 and item["l"][0]=="r"),
                        int(item.get("f",False) or item.get("semi") in ("豆魚蛋肉類","全穀類")),
                        int(x in last),int(x in history))
            pick = min((x for x in pool if x not in row
                        and not (day.weekday()==0 and foods[x].get("cook") in ("炸","烤"))
                        and not (day.weekday()==2 and foods[x].get("shape")=="特餐")),
                       key=score,default="")
            row.append(pick)
            if pick:
                last[pick]=len(days)
                previous[j]=foods[pick]["m"]
        days[day.isoformat()]=row
    return dict(days=days, picks={}, off=[], colors={}, double=[], formats={})


def valid(body, old):
    if not isinstance(body,dict) or set(body)!=set(old):
        return False
    formats=body.get("formats",{})
    if not isinstance(formats,dict):
        return False
    for key,indices in formats.items():
        if not key.isdecimal() or not isinstance(indices,list) or not all(type(i)==int and 0<=i<len(SLOTS) for i in indices) or len(indices)!=len(set(indices)):
            return False
    days,picks,off,colors,double = (body[k] for k in ("days","picks","off","colors","double"))
    if not all(isinstance(x,dict) for x in (days,picks,colors)) or not isinstance(off,list) or not isinstance(double,list):
        return False
    if days.keys()!=old["days"].keys() or not all(isinstance(d,str) and d in days for d in off):
        return False
    if not all(isinstance(s,str) and s.isdecimal() for s in double):
        return False
    if not all(k.isdecimal() and v in ("g","y","r") for k,v in colors.items()):
        return False
    for row in days.values():
        if not isinstance(row,list) or len(row)!=len(SLOTS) or not all(isinstance(x,str) and (not x or x.isdecimal()) for x in row):
            return False
        if len(set(row)-{""})!=sum(bool(x) for x in row):
            return False
    for school,choices in picks.items():
        if not school.isdecimal() or not isinstance(choices,dict):
            return False
        for d,indexes in choices.items():
            if d not in days or not isinstance(indexes,list) or not all(type(i)==int and 0<=i<len(SLOTS) and days[d][i] for i in indexes):
                return False
            if len(set(indexes))!=len(indexes):
                return False
    return True


def page():
    token = session.setdefault("month_token",secrets.token_urlsafe(24))
    boards = db.session.query(Board.id,Board.name,Board.month).order_by(Board.id.desc()).limit(120).all()
    return render_template("kitchen/month_board.html",boards=boards,token=token,
                           today=datetime.now(timezone(timedelta(hours=8))).date().isoformat())


def api():
    data={}
    if request.method!="GET":
        if not session.get("month_token") or request.headers.get("X-Board")!=session["month_token"]:
            abort(403)
        if (request.content_length or 0)>256000:
            abort(413)
        # The shared order blueprint checks request.form on POST.
        data=request.form.to_dict() if request.method=="POST" else request.get_json()
        if not isinstance(data,dict):
            abort(400)
    if request.method=="PUT":
        if type(data.get("id"))!=int:
            abort(400)
        board=db.session.get(Board,data["id"])
        if not board:
            abort(404)
        old=json.loads(board.body)
        new=data.get("body")
        if isinstance(new,dict) and "formats" in new:
            old.setdefault("formats",{})
        if not valid(new,old):
            abort(400)
        changed=[(i,x) for d,row in new["days"].items() for i,x in enumerate(row) if x and x!=old["days"][d][i]]
        if changed:
            foods=catalog()
            if any(foods.get(x,{}).get("k")!=SLOTS[i] for i,x in changed):
                abort(400)
        rev=data.get("revision")
        if type(rev)!=int or Board.query.filter_by(id=board.id,revision=rev).update(
                {"revision":rev+1,"body":json.dumps(new,sort_keys=True)},synchronize_session=False)!=1:
            abort(409)
        db.session.commit()
        return jsonify(revision=rev+1)
    if request.method=="POST":
        name=str(data.get("name","")).strip()
        month=str(data.get("month",""))
        if not name or len(name)>80 or not re.fullmatch(r"20\d\d-(0[1-9]|1[012])",month):
            abort(400)
        board=Board.query.filter_by(name=name,month=month).first()
    else:
        board=db.session.get(Board,request.args.get("id",type=int) or 0)
        if not board:
            abort(404)
        month=board.month
    foods=catalog()
    schools=[dict(id=str(i),name=n) for i,n in db.session.query(KitchenSchool.id,KitchenSchool.name)
             .filter(KitchenSchool.active.is_(True)).order_by(KitchenSchool.id)]
    recent=db.session.query(Board.body).filter(Board.month<month).order_by(Board.month.desc(),Board.id.desc()).limit(3).all()
    prior=[json.loads(x[0]) for x in recent]
    if not board:
        history={x for b in prior for row in b["days"].values() for x in row}
        body=generate(month,foods,history)
        for prior_board in prior:
            for school,fmt in prior_board.get("formats",{}).items():
                body["formats"].setdefault(school,fmt)
        board=Board(name=name,month=month,body=json.dumps(body))
        db.session.add(board)
        try:
            db.session.flush()
        except IntegrityError:
            db.session.rollback()
            abort(409)
    prev={}
    for b in prior:
        for s,choices in b["picks"].items():
            for d in sorted(choices,reverse=True):
                if d not in b["off"] and choices[d]:
                    prev.setdefault(s,[b["days"][d][j] for j in choices[d] if SLOTS[j]=="主"])
                    break
    response=jsonify(id=board.id,name=board.name,month=board.month,revision=board.revision,
                     body=json.loads(board.body),foods=foods,schools=schools,prev=prev)
    db.session.commit()
    return response
