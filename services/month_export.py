"""Export a saved revision of a monthly menu; no state changes."""
import json
import re
from datetime import date
from io import BytesIO
from flask import abort, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from services.month_board import Board, KitchenSchool, catalog, db, layout, LEGACY, HEADINGS as NEW_HEADINGS

HEADINGS = "主食一 主食二 主食三 便當／燴主菜 主菜一／國小 主菜二／國中 主菜三 主菜四 主菜五 蔬食日 副菜一 副菜二 副菜三 副菜四 副菜五 青菜 湯品 甜湯".split()
SHADES = {"p":"E6D3FF","w":"FFFFFF","r":"FFCDC6","y":"FFE99A","g":"D4EFC6","u":"E4E9EC"}
GROUPS = [("主食",range(3)),("主菜",range(3,10)),("副菜",range(10,15)),("青菜",[15]),("湯品",[16]),("甜湯",[17])]


def write(sheet, row, col, value, color, bold=False, white=False):
    cell=sheet.cell(row,col)
    cell.value=re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]","",str(value))
    cell.data_type="s"
    cell.fill=PatternFill("solid",fgColor=color)
    cell.font=Font(name="Microsoft JhengHei",size=14 if row==1 else 11,bold=bold,color="FFFFFF" if white else "173A36")
    cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)


def render(sheet, board, body, foods, school=None):
    master=school is None
    title="月總菜單" if master else school.name
    old=layout(body)==LEGACY
    groups=GROUPS if old else [("主食",[0,1]),("塊主菜",[2]),("一般主菜",[3,4]),("副主菜（散裝肉）",[5]),("副菜",range(6,10)),("青菜",[10]),("蔬食",[11]),("湯品",[12]),("甜湯",[13])]
    headers=["日期","星期"]+((HEADINGS if old else NEW_HEADINGS) if master else [n for n,_ in groups]+["狀態"])
    end=get_column_letter(len(headers))
    sheet.sheet_view.showGridLines=False
    sheet.freeze_panes="C4"
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.page_setup.orientation="landscape"
    sheet.page_setup.paperSize="8" if master else "9"
    sheet.page_setup.fitToWidth=1
    sheet.page_setup.fitToHeight=1
    sheet.print_title_rows="1:3"
    for i,label in enumerate(headers,1):
        sheet.column_dimensions[get_column_letter(i)].width=9 if i<=2 else (17 if master else 23)
        write(sheet,3,i,label,"28675D",True,True)
    sheet.merge_cells("A1:"+end+"1")
    write(sheet,1,1,f"{board.month}    {board.name}    ｜    {title}","143F39",True,True)
    sheet.merge_cells("A2:"+end+"2")
    note="成本參考　白 ≥5 稍低　綠 ≥10 低　黃 ≥15 中　紅 ≥20 高　紫 ≥25 超高　灰：待確認　｜　含配方指定、估算及樣板推估" if master else "依學校實際勾選匯出，空白欄位表示未選該類菜色。"
    write(sheet,2,1,note,"E6F2EC")
    for i,h in enumerate((32,24,30),1):
        sheet.row_dimensions[i].height=h
    for row,(day,ids) in enumerate(sorted(body["days"].items()),4):
        bg="F1F7F5" if row%2 else "FFFFFF"
        write(sheet,row,1,day[5:].replace("-","/"),bg,True)
        write(sheet,row,2,"一二三四五六日"[date.fromisoformat(day).weekday()],bg)
        sheet.row_dimensions[row].height=36
        if day in body["off"]:
            sheet.merge_cells(f"C{row}:{end}{row}")
            write(sheet,row,3,"停餐","E4E9EC")
            continue
        def name(i):
            return foods.get(ids[i],{}).get("n","已停用" if ids[i] else "")
        if master:
            for i,key in enumerate(ids):
                code=foods.get(key,{}).get("l",[""])[0]
                write(sheet,row,i+3,name(i),SHADES.get(code,bg))
        else:
            picks=body["picks"].get(str(school.id),{}).get(day,[])
            for j,(_,indices) in enumerate(groups,3):
                values=[name(i) for i in indices if i in picks]
                write(sheet,row,j,"\n".join(values),bg)
                sheet.row_dimensions[row].height=max(sheet.row_dimensions[row].height,22*len(values))
            write(sheet,row,len(headers),"已選" if picks else "空白日",bg)
    sheet.print_area=f"A1:{end}{3+len(body['days'])}"


def download():
    board=db.session.get(Board,request.args.get("id",type=int) or 0)
    if not board:
        abort(404)
    if board.revision!=request.args.get("revision",type=int):
        abort(409)
    mode=request.args.get("scope","all")
    schools=KitchenSchool.query.filter_by(active=True).order_by(KitchenSchool.id).all()
    if mode not in ("all","master"):
        schools=[s for s in schools if str(s.id)==mode]
        if not schools:
            abort(404)
    book=Workbook()
    book.remove(book.active)
    body=json.loads(board.body)
    foods=catalog()
    if mode in ("master","all"):
        render(book.create_sheet("每日菜單排程"),board,body,foods)
    if mode!="master":
        for i,school in enumerate(schools,1):
            tab=re.sub(r"[\[\]:*?/\\]","_",school.name)[:26].strip("'")
            render(book.create_sheet(f"{i:02} {tab}"),board,body,foods,school)
    stream=BytesIO()
    book.save(stream)
    stream.seek(0)
    suffix={"all":"總表及各校","master":"總表"}.get(mode)
    if not suffix:
        suffix=schools[0].name
    filename=re.sub(r'[\\/:*?"<>|\x00-\x1f]',"_",f"{board.month}_{board.name}_{suffix}.xlsx")
    return send_file(stream,as_attachment=True,download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

