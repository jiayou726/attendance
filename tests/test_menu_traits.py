from datetime import date
from services.menu_traits import classify
from services.month_board import generate


def test_recipe_hints_and_saved_preferences():
    def infer(name,tags=()):
        return classify("主菜",name,(),frozenset(tags))[1]
    for name in ("虱目魚排","蒲燒鯛魚"):
        assert infer(name)["shape"]!="大塊肉"
    assert infer("香酥雞排")["cook"]=="炸"
    assert infer("京醬豬柳")["shape"]=="散塊肉"
    assert infer("香酥雞排",("cook_蒸","food_魚"))["cook"]=="蒸"
    assert infer("香酥雞排",("cook_蒸","food_魚"))["food"]=="魚"
    assert infer("海鮮排")["semi"]=="豆魚蛋肉類"


def test_monday_and_wednesday_candidates():
    foods={}
    for i,(kind,cook,shape) in enumerate([
        ("主","炸","大塊肉"),("主","烤","大塊肉"),("主","炒","散塊肉"),
        ("飯","炒","特餐"),("飯","蒸","一般")]):
        foods[str(i)]=dict(n=str(i),k=kind,l=["",""],cook=cook,shape=shape,m="雞")
    for d,ids in generate("2027-01",foods,set())["days"].items():
        if date.fromisoformat(d).weekday()==0:
            assert "0" not in ids and "1" not in ids and "2" in ids
        if date.fromisoformat(d).weekday()==2:
            assert "3" not in ids

