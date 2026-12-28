"""AI 菜單：正式草稿、換菜/鎖定/分數、公版 Excel，以及完整練習沙盒。"""
from __future__ import annotations
import json,re,secrets
from collections import defaultdict
from datetime import date,datetime,timedelta
from io import BytesIO
from types import SimpleNamespace
from flask import abort,current_app,flash,redirect,render_template,request,send_file,session,url_for
from openpyxl import Workbook
from openpyxl.styles import Alignment,Font
from sqlalchemy.orm import joinedload
from blueprints.order_tool import _commit,_date,_decimal,_int,order_bp
from extensions import db
from models import KitchenIngredient,KitchenMenuPlan,KitchenMenuPlanItem,KitchenRecipe,KitchenRecipeIngredient
from ai_models import KitchenMealProfile,KitchenMenuDraft,KitchenMenuDraftItem
from services import meal_profiles as profile_service, recipe_tags as tag_service
from services.ai_menu_engine import CATEGORY_ORDER,DEFAULT_STRUCTURE,STRUCTURE_LIMITS,RuleFeasibilityError,Rules,build_structure,candidate_allowed,describe_rules,generate,hard_rule_violations,rebuild,replacement_options,service_dates,variant_violations
from services.nutrition import recipe_nutrition
from services.nutrition_sources import STATUS_ESTIMATED,STATUS_MATCHED,match_ingredient_name
from services.practice_database import (
    PracticeAccountError,
    activate_account,
    clear_practice_session,
    login_or_create_account,
)
WEEKDAY="一二三四五六日"
PRACTICE_USER="practice"

def _practice_ok():
    return bool(session.get("kitchen_practice"))

def _default_range():
    today=date.today(); start=(today.replace(day=1)+timedelta(days=32)).replace(day=1); end=(start+timedelta(days=32)).replace(day=1)-timedelta(days=1); return start,end

def _seed_profiles():
    if _practice_ok():
        return
    if profile_service.seed_profiles(db.session):db.session.commit()

def _readonly_profiles():
    rows=profile_service.active_profiles()
    if rows:return rows
    return [SimpleNamespace(id=code,code=code,name=name,kcal_min=kmin,kcal_max=kmax,source_document=doc,source_version=ver,note=note,kcal_label=f"{kmin}～{kmax} kcal") for code,name,kmin,kmax,_,doc,ver,_,note in profile_service.PROFILE_SEEDS]

def _practice_profile(raw):
    for p in _readonly_profiles():
        if str(p.id)==str(raw) or p.code==raw:return p

def _parse_rules(form):
    return Rules.from_dict({"recipe_repeat_days":form.get("recipe_repeat_days"),"main_repeat_days":form.get("main_repeat_days"),"fish_per_week_min":form.get("fish_per_week_min"),"fried_per_week_max":form.get("fried_per_week_max"),"sweet_soup_per_week_max":form.get("sweet_soup_per_week_max"),"prefer_kcal_in_range":form.get("prefer_kcal_in_range")=="1","exclude_incomplete_nutrition":form.get("exclude_incomplete_nutrition")=="1"})

def _recipe_ingredients(ids):
    if not ids:return {}
    rows=(KitchenRecipe.query.options(joinedload(KitchenRecipe.ingredients).joinedload(KitchenRecipeIngredient.ingredient)).filter(KitchenRecipe.id.in_(ids)).all()); out={}
    for r in rows:
        parts=[]
        for x in r.ingredients or ():
            if not x.ingredient:continue
            try:a=f"{float(x.grams_per_person):g}" if x.grams_per_person is not None else ""
            except Exception:a=str(x.grams_per_person or "")
            parts.append(f"{x.ingredient.name}{(' '+a+(x.ingredient.base_unit or 'g')) if a else ''}")
        out[r.id]="、".join(parts) if parts else "尚未建立配方"
    return out

def _view_rows(result,draft=None):
    ing=_recipe_ingredients({rid for rid in result.assignment.values() if rid}); locks={}
    if draft:locks={(x.service_date,x.category,x.slot_index):x.locked for x in draft.items}
    rows=[]
    for i,d in enumerate(result.dates):
        cells=[]
        for c in CATEGORY_ORDER:
            for s in range(1,result.structure.get(c,0)+1):
                cand=result.recipe_at(i,c,s); cells.append({"category":c,"slot_index":s,"recipe_id":cand.id if cand else None,"name":cand.name if cand else "","kcal":cand.kcal if cand else None,"ingredients":ing.get(cand.id,"") if cand else "","tags":sorted(cand.tags) if cand else [],"locked":locks.get((d,c,s),False)})
        rep=result.days[d]; rows.append({"service_date":d,"weekday":WEEKDAY[d.weekday()],"cells":cells,"kcal":rep.kcal,"warnings":rep.warnings,"ok_messages":rep.ok_messages,"day_locked":bool(cells) and all(x["locked"] for x in cells)})
    return rows

def _headers(structure):
    return [c if structure[c]==1 else f"{c}{s}" for c in CATEGORY_ORDER for s in range(1,structure.get(c,0)+1)]

def _draft_result(draft):
    metadata=json.loads(draft.rules_json or "{}");variant=metadata.get("_meal_variant","legacy")
    structure=build_structure(json.loads(draft.structure_json or "{}")); rules=Rules.from_dict(metadata); dates=service_dates(draft.start_date,draft.end_date,draft.include_weekends); index={d:i for i,d in enumerate(dates)}; assignment={}
    for x in draft.items:
        if x.service_date in index:assignment[(index[x.service_date],x.category,x.slot_index)]=x.recipe_id
    p=draft.profile; return rebuild(dates,structure,rules,assignment,int(p.kcal_min) if p and p.kcal_min is not None else None,int(p.kcal_max) if p and p.kcal_max is not None else None,variant)

def _draft_metadata(draft):
    try:return json.loads(draft.rules_json or "{}")
    except (TypeError,ValueError):return {}

def _paired_draft(draft):
    pair_key=_draft_metadata(draft).get("_pair_key")
    if not pair_key:return None
    for row in KitchenMenuDraft.query.filter(KitchenMenuDraft.id!=draft.id).order_by(KitchenMenuDraft.id.desc()).limit(50):
        if _draft_metadata(row).get("_pair_key")==pair_key:return row
    return None

def _save_result(draft,result,keep_locked=False):
    existing={(x.service_date,x.category,x.slot_index):x for x in draft.items}; wanted=set()
    for key,rid in result.assignment.items():
        i,c,s=key; d=result.dates[i]; k=(d,c,s); wanted.add(k); row=existing.get(k)
        if row and keep_locked and row.locked:continue
        if not row:row=KitchenMenuDraftItem(draft_id=draft.id,service_date=d,category=c,slot_index=s);db.session.add(row)
        row.recipe_id=rid;row.sort_order=CATEGORY_ORDER.index(c)*10+s
    for k,row in existing.items():
        if k not in wanted and not (keep_locked and row.locked):db.session.delete(row)

def _settings(form,profile):
    start=_date(form.get("start_date"));end=_date(form.get("end_date"))
    if not profile:return None,"請先選擇供餐對象。"
    if not start or not end or end<start:return None,"請填寫正確的排菜起訖日期。"
    if (end-start).days>92:return None,"一次最多排 3 個月。"
    structure=build_structure({c:form.get(f"structure_{c}") for c in CATEGORY_ORDER})
    if not sum(structure.values()):return None,"每日至少要有一道菜。"
    return (start,end,structure,_parse_rules(form),form.get("include_weekends")=="1"),None

from services import month_board

@order_bp.get("/ai-menu")
def ai_menu():
    return month_board.page()

@order_bp.route("/ai-menu/month",methods=["GET","POST","PUT"])
def ai_month():
    return month_board.api()

@order_bp.route("/ai-menu/practice/login",methods=["GET","POST"])
def ai_menu_practice_login():
    error=""
    if request.method=="POST":
        if not current_app.config.get("PRACTICE_ACCOUNTS_ENABLED", True):
            error="練習帳號目前尚未開放。"
            return render_template("kitchen/ai_menu_practice_login.html",error=error)
        try:
            account,created=login_or_create_account(request.form.get("name", ""))
        except PracticeAccountError as exc:
            error=str(exc)
        except Exception:
            current_app.logger.exception("Failed to enter kitchen practice account")
            error="練習帳號開啟失敗，請聯絡管理者。"
        else:
            activate_account(account)
            flash(f"{'已建立' if created else '已登入'} {account['display_name']} 的練習帳號。","success")
            return redirect(url_for("practice_order_tool.index"))
    return render_template("kitchen/ai_menu_practice_login.html",error=error)

@order_bp.get("/ai-menu/practice/logout")
def ai_menu_practice_logout():
    clear_practice_session()
    return redirect(url_for("practice_order_tool.ai_menu_practice_login"))

@order_bp.get("/ai-menu/practice")
def ai_menu_practice():
    if not _practice_ok():return redirect(url_for("order_tool.ai_menu_practice_login"))
    return redirect(url_for("order_tool.index"))

@order_bp.post("/ai-menu/practice/generate")
def ai_menu_practice_generate():
    if not _practice_ok():return redirect(url_for("order_tool.ai_menu_practice_login"))
    return redirect(url_for("order_tool.ai_menu"),code=303)

def _nutrition_view(ing):
    if ing.kcal_per_100g is not None:return {"kcal":ing.kcal_per_100g,"source":ing.nutrition_source or "人工輸入","food_name":ing.nutrition_food_name or "","code":ing.nutrition_code or "","status":"人工確認" if ing.nutrition_verified else "已設定","note":ing.nutrition_note or ""}
    m=match_ingredient_name(ing.name);return {"kcal":m.kcal_per_100g,"source":m.source_label,"food_name":m.food.name if m.food else ("團膳預設代表值" if m.status==STATUS_ESTIMATED else ""),"code":m.food.code if m.food else "","status":"TFDA 對應" if m.status==STATUS_MATCHED else ("估算值" if m.status==STATUS_ESTIMATED else "待確認"),"note":m.note}

@order_bp.app_template_global(name="ingredient_nutrition")
def ingredient_nutrition(ing):return _nutrition_view(ing)

@order_bp.post("/ingredients/<int:ingredient_id>/nutrition")
def ingredient_nutrition_update(ingredient_id):
    ing=db.session.get(KitchenIngredient,ingredient_id)
    if not ing:abort(404)
    raw=(request.form.get("kcal_per_100g") or "").strip()
    try:kcal=None if not raw else float(raw)
    except ValueError:flash("熱量格式不正確。","error");return redirect(url_for("order_tool.ingredients",edit=ingredient_id))
    ing.kcal_per_100g=kcal;ing.nutrition_source=(request.form.get("nutrition_source") or "").strip() or None;ing.nutrition_food_name=(request.form.get("nutrition_food_name") or "").strip() or None;ing.nutrition_note=(request.form.get("nutrition_note") or "").strip() or None;ing.nutrition_verified=request.form.get("nutrition_verified")=="1";ing.nutrition_status="verified" if ing.nutrition_verified else ("matched" if kcal is not None else "pending");db.session.commit();flash("食材熱量資料已更新。","success");return redirect(url_for("order_tool.ingredients",edit=ingredient_id))

@order_bp.get("/recipe-tags")
def recipe_tags():
    return redirect(url_for("order_tool.recipes"))


@order_bp.post("/recipes/<int:recipe_id>/menu-settings")
def recipe_menu_settings(recipe_id):
    recipe=db.session.get(KitchenRecipe,recipe_id)
    if not recipe:
        abort(404)
    allowed={"pork","chicken","fish","beef","fried","sweet_soup","egg","tofu","curry","dark_vegetable"}
    wanted=set(request.form.getlist("traits")) & allowed
    cost=request.form.get("cost","")
    if cost not in ("","w","g","y","r","p"):
        abort(400)
    if cost and recipe.category in ("主菜","副菜"):
        wanted.add("cost_"+cost)
    existing={t.tag:t for t in recipe.tags}
    for tag,row in existing.items():
        if (tag in allowed or tag in ("cost_r","cost_y","cost_g","cost_p","cost_w")) and tag not in wanted:
            db.session.delete(row)
    for tag in wanted-existing.keys():
        db.session.add(month_board.T(recipe_id=recipe.id,tag=tag,source="manual"))
    return _commit("配方設定已儲存，重新開啟月菜單即可更新。","order_tool.recipe_detail",recipe_id=recipe.id)


@order_bp.get("/ai-menu/month.xlsx")
def month_excel():
    from services.month_export import download
    return download()


@order_bp.post("/recipes/menu-batch")
def recipe_menu_batch():
    from sqlalchemy.orm import selectinload
    from services.menu_traits import APPLY, OPTIONS, SHAPES, FIELDS
    try:
        changes=json.loads(request.form.get("changes",""))
    except ValueError:
        abort(400)
    if not isinstance(changes,dict) or not 1<=len(changes)<=100 or not all(re.fullmatch("[0-9]{1,9}",x) for x in changes):
        abort(400)
    recipes=(KitchenRecipe.query.options(selectinload(KitchenRecipe.tags))
             .filter(KitchenRecipe.id.in_([int(x) for x in changes])).order_by(KitchenRecipe.id).with_for_update().all())
    if len(recipes)!=len(changes):
        abort(409)
    for recipe in recipes:
        change=changes[str(recipe.id)]
        if not isinstance(change,dict):
            abort(400)
        old={row.tag:row for row in recipe.tags}
        if change.get("before")!=month_board.overrides(old) or change.get("original")!=recipe.category:
            abort(409)
        category=change.get("cat")
        values=change.get("values")
        if not isinstance(category,str) or category not in APPLY or not isinstance(values,dict):
            abort(400)
        desired=set()
        for k,v in values.items():
            if k not in APPLY[category].split() or not isinstance(v,str):
                abort(400)
            if v:
                if v not in (SHAPES[category] if k=="shape" else OPTIONS[k]):
                    abort(400)
                desired.add(k+"_"+v)
        if change.get("checked") is True:
            desired.add("menu_checked")
        for key,row in old.items():
            if (key=="menu_checked" or any(key.startswith(k+"_") for k in FIELDS)) and key not in desired:
                db.session.delete(row)
        for tag in desired-old.keys():
            db.session.add(month_board.T(recipe_id=recipe.id,tag=tag,source="manual"))
        recipe.category=category
    db.session.commit()
    return {"saved":len(recipes)}
