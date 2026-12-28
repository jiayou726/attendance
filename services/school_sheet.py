"""School-facing monthly menu, using a data-free copy of the 振聲 layout."""
from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as letter

TEMPLATE = Path(__file__).with_name("school_layout.xlsx")


def school_book():
    book = load_workbook(TEMPLATE)
    template = book.active
    book.remove(template)
    return book, template


def text(cell, value):
    cell.value = value
    cell.data_type = "s"


def nutrition(sheet, row, start, keys, portions):
    from services.food_servings import finalize_day_servings, merge_recipe_servings

    entries = [portions.get(key) for key in keys]
    if entries and all(entries):
        base = merge_recipe_servings(values for values, _ in entries)
        values = finalize_day_servings(base, sum(kcal for _, kcal in entries))
        if not values["dairy"]:
            for offset, group in enumerate(("grains", "protein", "vegetable", "oil", "fruit")):
                sheet.cell(row, start + offset).value = values[group]
    refs = [f"{letter(start+i)}{row}" for i in range(5)]
    formula = "+".join(f"{ref}*{factor}" for ref, factor in zip(refs, (70,75,25,45,60)))
    sheet.cell(row, start+5).value = f'=IF(COUNT({refs[0]}:{refs[3]})<4,"",{formula})'


def school_sheet(sheet, template, board, body, school, slots, foods, details, portions):
    choices = body["picks"].get(str(school.id), {})
    days = []
    mains, sides = 1, 3
    for day, ids in sorted(body["days"].items()):
        if day in body["off"]:
            continue
        groups = {k: [] for k in "飯主副青湯"}
        for i in sorted(choices.get(day, [])):
            kind = {"蔬":"主", "甜":"湯"}.get(slots[i], slots[i])
            groups[kind].append(ids[i])
        mains = max(mains, len(groups["主"]))
        sides = max(sides, len(groups["副"]))
        days.append((date.fromisoformat(day), groups))

    # Source column numbers. Only main and side sections expand.
    cols = [1,2,3] + [4]*mains + [5,6,7] + [7]*(sides-3) + list(range(8,17))
    end = len(cols)
    start = end-6
    for j, src in enumerate(cols, 1):
        sheet.column_dimensions[letter(j)].width = template.column_dimensions[letter(src)].width

    def line(row, source):
        sheet.row_dimensions[row].height = template.row_dimensions[source].height
        for j, src in enumerate(cols, 1):
            original = template.cell(source, src)
            cell = sheet.cell(row, j)
            cell._style = copy(original._style)  # same workbook style table
            cell.value = original.value

    def merge(row, left, right, bottom=None):
        sheet.merge_cells(start_row=row, end_row=bottom or row,
                          start_column=left, end_column=right)

    year, month = map(int, board.month.split("-"))
    roc = year-1911
    line(1, 1)
    line(2, 2)
    merge(1, 1, end)
    sheet["A1"] = f"廣豐食品有限公司                           {school.name}{roc}年{month}月菜單                        "
    if mains > 1:
        merge(2, 4, 3+mains)
    merge(2, 4+mains, 3+mains+sides)
    sheet.cell(2, start).comment = Comment("份數為配方估算，資料不足或含乳品時請人工核算。", "廣豐")
    for n, (day, groups) in enumerate(days):
        row = 3+2*n
        line(row, min(row, 41))
        line(row+1, min(row+1, 42))
        sheet.cell(row, 1).value = day if n else f"{month}/{day.day}"
        sheet.cell(row, 2).value = "一二三四五六日"[day.weekday()]
        for j in range(start, end+1):
            merge(row, j, j, row+1)
        keys = [k for group in groups.values() for k in group]
        if not keys:
            continue
        blocks = [(3, groups["飯"]), (start-2, groups["青"]), (start-1, groups["湯"])]
        for offset, kind in ((4, "主"), (4+mains, "副")):
            blocks.extend((offset+i, [k]) for i,k in enumerate(groups[kind]))
        for j, items in blocks:
            if items:
                text(sheet.cell(row,j), "、".join(foods.get(k, {}).get("n", "已停用") for k in items))
                text(sheet.cell(row+1,j), "；".join(details.get(k,"") for k in items))
        nutrition(sheet, row, start, keys, portions)

    footer = 3+2*len(days)
    for i in range(4):
        line(footer+i, 43+i)
        merge(footer+i, 1, end-1 if i == 0 else end)
    sheet.cell(footer+3,1).value = f"{roc}    年    {month}月份    午餐秘書:             單位主管:               校長: "
    sheet.cell(footer+1,1).comment = Comment("請依實際原料人工核對並加粗過敏原，確認三章一Q與肉品來源後再發送。", "廣豐")
    sheet.sheet_view.zoomScale = 50
    sheet.page_margins = copy(template.page_margins)
    sheet.print_options = copy(template.print_options)
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.scale = 27
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = sheet.page_setup.fitToHeight = 1
    sheet.print_area = f"A1:{letter(end)}{footer+2}"
