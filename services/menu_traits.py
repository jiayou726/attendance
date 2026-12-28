"""Shared, bounded recipe inference; store only explicit overrides."""
import re
from functools import lru_cache

FIELDS = {"food":"食材類型","shape":"菜色型態","cook":"烹調方式","semi":"半成品","cost":"成本燈號"}
OPTIONS = {
    "food":"豬 雞 魚 牛 海鮮 鴨 蛋 豆製品 白菜類 瓜果 根莖 海帶 蔬菜 米 麵 水果 豆奶 其他".split(),
    "cook":"炒 炸 烤 蒸 滷 燒 燉 煮 涼拌 其他".split(),
    "semi":"非半成品 全穀類 豆魚蛋肉類".split(),
    "cost":["w","g","y","r","p"],
}
SHAPES = {"主食":["一般","特餐"],"主菜":["大塊肉","散塊肉","一般"],"湯品":["一般","甜湯"]}
APPLY = {"主菜":"food shape cook semi cost","副菜":"food cook semi cost",
         "主食":"food shape cook semi","湯品":"food shape cook semi",
         "青菜":"food cook","點心":"food semi","其他":"food cook semi"}
MEATS={"pork":"豬","chicken":"雞","fish":"魚","beef":"牛"}
TYPES=[
 ("豆製品","豆干|豆乾|豆腐|豆皮|豆包|豆腸|百頁|干絲|素雞|麵腸"),
 ("蛋","炒蛋|蒸蛋|滷蛋|煎蛋|滑蛋|雞蛋|蛋花|蛋餅"),
 ("海鮮","海鮮|花枝|蝦|魷魚|透抽|蛤蜊"),
 ("魚","魚(?!露|板|漿)|鯛|鱈|鯖|鮭|虱目"),
 ("雞","雞(?!蛋|粉|精|湯|油)|翅小腿|棒腿|骨腿"),
 ("豬","豬|里肌|梅花肉|排骨|五花肉|扣肉"),("牛","牛肉|牛腩|牛排"),("鴨","鴨"),
 ("海帶","海帶|海茸|藻|海結"),("白菜類","高麗菜|花椰|白菜|豆芽"),
 ("瓜果","冬瓜|蒲瓜|絲瓜|黃瓜|佛手瓜|蘿蔔|結頭菜"),
 ("根莖","馬鈴薯|洋芋|南瓜|豆薯|地瓜"),("蔬菜","菜|青江|四季豆|菠菜|芥藍"),
 ("米","飯|米|粥"),("麵","麵|義大利麵"),("豆奶","豆奶|豆漿"),("水果","水果|蘋果|香蕉|橘子")]
PROCESSED=[("豆魚蛋肉類","海鮮排|培根|火腿|雞塊|雞柳條|麵輪|麵筋泡|豆皮|貢丸"),
           ("全穀類","香酥玉米餅|蘿蔔糕|甜不辣|甜條|豬血糕|包子")]
def first(rules,text):
    return next((label for label,p in rules if re.search(p,text)),"")

def overrides(tags):
    return {k:t[len(k)+1:] for k in FIELDS for t in tags if t.startswith(k+"_")}

@lru_cache(maxsize=4096)
def classify(cat,name,ingredients,tags):
    saved=overrides(tags)
    food=next((v for t,v in MEATS.items() if t in tags),"")
    if cat=="主食":
        food=first([("麵","麵|米粉|粄條"),("米","米|飯|粥")],name) or food
    if not food and cat=="主菜":
        food=first([item for item in TYPES if item[0] in ("豬","雞","魚","牛","鴨","海鮮")],name)
    if not food:
        food=first(TYPES,name) or next((first(TYPES,x) for x in ingredients if first(TYPES,x)),"")
    shape="一般"
    if cat=="主食" and re.search("炒飯|炒麵|燴飯|乾麵|義大利|米粉|丼|肉燥飯|滷肉飯|油飯|咖哩飯",name):
        shape="特餐"
    if cat=="主菜":
        if re.search("虱目魚排|蒲燒[鯛雕]魚",name):
            shape="一般"
        elif re.search("雞排|豬排|大排|雞腿(?!丁|肉|塊)|腿排|里肌排|雞翅",name):
            shape="大塊肉"
        elif re.search("丁|肉片|肉絲|絞肉|肉塊|豬柳|雞柳|肉末|肉燥|肉條|三杯雞|糖醋肉",name):
            shape="散塊肉"
        else:
            shape="一般"
    if cat=="湯品" and ("sweet_soup" in tags or re.search("甜湯|紅豆湯|綠豆湯|西米露|芋圓|燒仙草",name)):
        shape="甜湯"
    cook="炸" if "fried" in tags or re.search("炸|香酥|鹹酥",name) else next((x for x in "烤蒸滷燉炒燒煮" if x in name),"")
    if not cook and cat=="湯品":
        cook="煮"
    if not cook and "涼拌" in name:
        cook="涼拌"
    semi=first(PROCESSED," ".join((name,)+ingredients))
    if not semi and ingredients and not re.search("調理|加工|丸|排|獅子頭|黑輪|餅|香腸"," ".join((name,)+ingredients)):
        semi="非半成品"
    if not food and cat=="青菜":
        food="蔬菜"
    guess=dict(food=food,shape=shape,cook=cook,semi=semi)
    applicable=APPLY.get(cat,APPLY["其他"]).split()
    auto={k:guess[k] for k in applicable if k!="cost"}
    values={k:saved.get(k,v) for k,v in auto.items()}
    prep=bool(re.search("泡發|醃製|醃漬|乾香菇|乾木耳|乾海帶|筍乾"," ".join((name,)+ingredients)))
    return auto,values,prep


def infer(cat,name,rows,tags):
    names=tuple(r[0] for r in sorted(rows,key=lambda x:x[3] or 0,reverse=True))
    return classify(cat,name,names,frozenset(tags))

