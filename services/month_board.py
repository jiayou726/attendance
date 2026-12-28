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
LEGACY = "飯飯飯主主主主主主蔬副副副副副青湯甜"
SLOTS = "飯飯主主主主副副副副青蔬湯甜"
HEADINGS = "主食一 主食二 塊主菜 一般主菜一 一般主菜二 副主菜（散裝肉） 副菜一 副菜二 副菜三 副菜四 青菜 蔬食 湯品 甜湯".split()
MAIN = {2:"大塊肉",3:"一般",4:"一般",5:"散塊肉"}
GREENS = ("產銷","有機","季節","有機","有機")


def layout(body):
    return LEGACY if len(next(iter(body["days"].values())))==len(LEGACY) else SLOTS


def add_greens(foods):
    # Leading zeros are reserved for display-only placeholders, never recipe IDs.
    for i,(key,name) in enumerate((("產銷","產銷履歷蔬菜"),("有機","有機蔬菜"),("季節","季節蔬菜"))):
        foods["000"+str(i)]=dict(n=name,k="青",l=["",""],m="",f=False,placeholder=True)


def green_id(foods,day):
    key=GREENS[day.weekday()]
    return next((x for x,f in foods.items() if f["k"]=="青" and key in f["n"]),"")


def allowed(index,item):
    return item.get("k")==SLOTS[index] and (index not in MAIN or item.get("shape")==MAIN[index])


def translate_format(indices):
    mapping={0:0,1:1,2:1,3:2,4:3,5:4,6:3,7:4,8:5,9:11,10:6,11:7,12:8,13:9,14:9,15:10,16:12,17:13}
    return list(dict.fromkeys(mapping[i] for i in indices))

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
    for c in "prygw":
        if "cost_"+c in tags:
            return [c,"配方指定"]
    if rows and all(p and p>0 and u and u>0 and q and q>0 and base
                    and status in ("manual","estimated") for _,p,u,q,base,status in rows):
        amount = sum(p*q/u for _,p,u,q,_,_ in rows).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        bands = ((25,"p"),(20,"r"),(15,"y"),(10,"g"),(5,"w"))
        return [next((code for floor,code in bands if amount>=floor), "b"), f"估算 {amount}元/份"]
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
    label={"p":"🟣 超高","w":"⚪ 稍低","b":"未滿 5 元","r":"🔴 高","y":"🟡 中","g":"🟢 低","u":"❔ 待確認","":""}[code]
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
    add_greens(result)
    return result


def generate(month, foods, history):
    foods=foods.copy()
    add_greens(foods)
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
            if k=="青":
                row.append(green_id(foods,day))
                continue
            pool = pools[k]
            want = "豬雞魚雞豬"[(day.weekday()+j-3)%5]
            used=[foods[x] for x in row if x]
            side_types={item.get("food") for item in used if item["k"]=="副"}
            proteins={item.get("m") for item in used if item["k"]=="主"}
            red=sum(item["l"][0] in ("r","p") for item in used)
            def score(x):
                item = foods[x]
                return (int(day.weekday()==0 and item.get("prep",False)),
                        int(len(days)-last.get(x,-100)<5),
                        int(k=="主" and bool(set(item["m"]) & set(previous.get(j,"")))),
                        int(k=="主" and j in (3,4) and item["m"]!=want),
                        int(k=="主" and j in (3,4,5) and item["m"] in proteins),
                        int(k=="副" and (not item.get("food") or item.get("food") in side_types)),
                        int(red>=2 and item["l"][0] in ("r","p")),
                        int(item.get("f",False) or item.get("semi") in ("豆魚蛋肉類","全穀類")),
                        int(x in last),int(x in history))
            pick = min((x for x in pool if x not in row and allowed(j,foods[x])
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
    width=len(layout(old))
    formats=body.get("formats",{})
    if not isinstance(formats,dict):
        return False
    for key,indices in formats.items():
        if not key.isdecimal() or not isinstance(indices,list) or not all(type(i)==int and 0<=i<width for i in indices) or len(indices)!=len(set(indices)):
            return False
    days,picks,off,colors,double = (body[k] for k in ("days","picks","off","colors","double"))
    if not all(isinstance(x,dict) for x in (days,picks,colors)) or not isinstance(off,list) or not isinstance(double,list):
        return False
    if days.keys()!=old["days"].keys() or not all(isinstance(d,str) and d in days for d in off):
        return False
    if not all(isinstance(s,str) and s.isdecimal() for s in double):
        return False
    if not all(k.isdecimal() and v in ("w","g","y","r","p") for k,v in colors.items()):
        return False
    for row in days.values():
        if not isinstance(row,list) or len(row)!=width or not all(isinstance(x,str) and (not x or x.isdecimal()) for x in row):
            return False
        if len(set(row)-{""})!=sum(bool(x) for x in row):
            return False
    for school,choices in picks.items():
        if not school.isdecimal() or not isinstance(choices,dict):
            return False
        for d,indexes in choices.items():
            if d not in days or not isinstance(indexes,list) or not all(type(i)==int and 0<=i<width and days[d][i] for i in indexes):
                return False
            if len(set(indexes))!=len(indexes):
                return False
    return True


def page():
    token = session.setdefault("month_token",secrets.token_urlsafe(24))
    boards = [dict(id=b.id, name=b.name, month=b.month, revision=b.revision)
              for b in db.session.query(Board.id, Board.name, Board.month, Board.revision)
              .order_by(Board.month.desc(), Board.id.desc())]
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
    if request.method == "POST" and data.get("action") == "delete":
        ident = request.form.get("id", type=int)
        revision = request.form.get("revision", type=int)
        if not ident or not revision or data.get("confirm_delete") != "1":
            return jsonify(error="未確認刪除，菜單已保留。"), 400
        removed = Board.query.filter_by(id=ident, revision=revision, month=data.get("month"),
                                        name=data.get("name")).delete(synchronize_session=False)
        if removed != 1:
            db.session.rollback()
            abort(409)
        db.session.commit()
        return jsonify(deleted=ident)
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
        version=layout(old)
        if version==SLOTS and any(row[10]!=old["days"][d][10] for d,row in new["days"].items()):
            abort(400)
        changed=[(i,x) for d,row in new["days"].items() for i,x in enumerate(row) if x and x!=old["days"][d][i]]
        if changed:
            foods=catalog()
            if any((foods.get(x,{}).get("k")!=LEGACY[i] if version==LEGACY else not allowed(i,foods.get(x,{}))) for i,x in changed):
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
        source_id=request.form.get("source",type=int)
        if source_id:
            source=db.session.get(Board,source_id)
            if not source or source.month!=month:
                abort(400)
            source_body=json.loads(source.body)
            body["off"]=list(source_body["off"])
            prior.insert(0,source_body)
        for prior_board in prior:
            for school,fmt in prior_board.get("formats",{}).items():
                body["formats"].setdefault(school,translate_format(fmt) if layout(prior_board)==LEGACY else fmt)
        if source_id:
            prior.pop(0)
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
                    prev.setdefault(s,[b["days"][d][j] for j in choices[d] if layout(b)[j]=="主"])
                    break
    loaded=json.loads(board.body)
    response=jsonify(slots=layout(loaded),labels=HEADINGS if layout(loaded)==SLOTS else None,
                     mainShapes=MAIN,id=board.id,name=board.name,month=board.month,revision=board.revision,
                     body=loaded,foods=foods,schools=schools,prev=prev)
    db.session.commit()
    return response
