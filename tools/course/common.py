"""課程共用：產生課程 JSON 的小工具函式、虛擬範例資料。

課程主題參考《Excel 入門到完整學習》的章節安排與 Excel 教學影片播放清單的主題；
講解文字、示範與題目全部自己用繁體中文（台灣用語）原創撰寫，不抄書。格式說明見 docs/課程格式.md。

題目「步驟」的判斷方式（js/excel/task.js、check.js）：
  * check：狀態條件，做到了就算這一步完成（不管學員用滑鼠、鍵盤或右鍵選單哪種方法）→ 優先用這個
  * play：自動示範（假游標）與自動試做用的動作清單；必須能真的做到 check
  * where：位置提示（同一步錯第 2 次才給）；hint：觀念提示（錯第 3 次才給）
  * wrong：常見錯誤與專屬提示 [{"do": "click", "t": "rb:italic", "say": "…"}] 或 [{"ev": "sort", "t": "col:B", "say": "…"}]
"""

BOOK = "Excel 入門到完整學習"


def S(say, do=None, t=None, **kw):
    """一個步驟。"""
    d = {"say": say}
    if do:
        d["do"] = do
    if t:
        d["t"] = t
    d.update(kw)
    return d


def E(h, p, mark=None, setup=None):
    """一段講解；mark＝畫面上用紅框指出的目標代號，setup＝那個畫面的情境。"""
    d = {"h": h, "p": p}
    if mark:
        d["show"] = {"mark": mark, "setup": setup or {"scene": "excel"}}
    return d


def X(id, title, prompt, steps, hints, params=None, setup=None, **kw):
    """一個題目範本（參數組合 × 範本 = 很多種題目變化）。"""
    d = {"id": id, "title": title, "prompt": prompt, "setup": setup or {"scene": "excel"}, "steps": steps, "hints": hints, "params": params or {}}
    d.update(kw)
    return d


def Q(q, right, *wrong, why=""):
    """觀念選擇題：第一個選項是正確答案（出題時會打亂順序）。"""
    return {"q": q, "opts": [right] + list(wrong), "why": why}


def L(id, title, minutes, ch, goals, explain, exercises, choices, strict=False):
    d = {"id": id, "title": title, "minutes": minutes, "source": BOOK + " " + ch + "（主題參考）", "goals": goals,
         "explain": explain, "exercises": exercises, "choices": choices}
    if strict:
        d["strict"] = True
    return d


# ---------------------------------------------------------------------- 常用步驟
def cells_of(rng):
    a, _, b = rng.partition(":")
    return a, (b or a)


def sel(rng, say=None, **kw):
    """選取範圍（單一儲存格＝按一下；範圍＝拖曳）。"""
    a, b = cells_of(rng)
    one = a == b and "{{" not in rng
    return S(say or ("按一下儲存格 " + a if one else "選取 " + rng), check={"sel": rng}, play=[{"do": "select", "t": "cell:" + rng}], **kw)


def typ(cell, text, check=None, say=None, **kw):
    """在儲存格輸入（自動示範會先點選、打字、按 Enter）。check 預設為「內容等於 text」。"""
    if check is None:
        check = {"cells": {cell: {"v": text}}}
    return S(say or ("在 " + cell + " 輸入「" + str(text) + "」"), check=check, play=[{"do": "type", "t": "cell:" + cell, "text": str(text)}], **kw)


def tab(k):
    return {"do": "click", "t": "tab:" + k}


def click(t):
    return {"do": "click", "t": t}


def key(k):
    return {"do": "key", "keys": k}


def setv(t, v):
    return {"do": "set", "t": t, "value": v}


def write(t, text):
    return {"do": "type", "t": t, "text": str(text)}


def book(sheets, **kw):
    """情境：已開好的活頁簿。sheets 可以是 [(名稱, 資料), …] 或完整的工作表 dict。"""
    sh = []
    for s in sheets:
        if isinstance(s, (dict, str)):
            sh.append(s)
        else:
            sh.append({"name": s[0], "data": s[1]})
    d = {"scene": "excel", "sheets": sh}
    d.update(kw)
    return d


# ---------------------------------------------------------------------- 虛擬範例資料（全部虛構）
SALES = {"name": "業績", "data": [
    ["業務員", "地區", "一月", "二月", "三月", "合計"],
    ["王小明", "北區", 120, 135, 128, None], ["李美華", "南區", 98, 110, 121, None], ["陳大同", "北區", 150, 142, 160, None],
    ["林佳穎", "中區", 87, 95, 102, None], ["張家豪", "南區", 132, 128, 140, None], ["黃怡君", "中區", 110, 118, 99, None]]}
SALES2 = {"name": "門市", "data": [
    ["門市", "區域", "一月", "二月", "三月", "合計"],
    ["信義店", "台北", 320, 298, 345, None], ["西屯店", "台中", 256, 270, 249, None], ["左營店", "高雄", 289, 301, 312, None],
    ["竹北店", "新竹", 198, 215, 230, None], ["板橋店", "新北", 275, 260, 288, None], ["東區店", "台南", 210, 199, 225, None]]}
SALES3 = {"name": "訂單", "data": [
    ["產品", "類別", "一月", "二月", "三月", "合計"],
    ["鮮奶茶", "飲料", 420, 455, 470, None], ["蛋餅", "早餐", 380, 362, 401, None], ["鐵板麵", "早餐", 210, 238, 225, None],
    ["美式咖啡", "飲料", 300, 312, 335, None], ["蘿蔔糕", "點心", 150, 166, 172, None], ["薯餅", "點心", 260, 248, 270, None]]}
SALES_SETS = [SALES, SALES2, SALES3]

HOME = {"name": "一月", "data": [
    ["日期", "類別", "項目", "收入", "支出"],
    ["2026/1/3", "薪資", "一月薪水", 52000, None], ["2026/1/5", "飲食", "超市採買", None, 1850], ["2026/1/8", "居家", "水電費", None, 2300],
    ["2026/1/12", "交通", "加油", None, 1200], ["2026/1/15", "飲食", "聚餐", None, 1680], ["2026/1/20", "其他", "二手拍賣", 1500, None],
    ["2026/1/26", "居家", "網路費", None, 999]]}

SCORE = {"name": "成績", "data": [
    ["座號", "姓名", "國文", "英文", "數學", "總分", "平均"],
    [1, "陳小安", 88, 92, 79, None, None], [2, "林大維", 72, 65, 90, None, None], [3, "黃思妤", 95, 89, 93, None, None],
    [4, "吳承恩", 60, 58, 71, None, None], [5, "劉雅婷", 83, 97, 85, None, None], [6, "蔡明哲", 77, 80, 66, None, None]]}
SCORE2 = {"name": "考試", "data": [
    ["編號", "學員", "電腦", "會計", "英文", "總分", "平均"],
    [101, "周志明", 91, 78, 84, None, None], [102, "許雅雯", 68, 88, 72, None, None], [103, "鄭家瑋", 55, 61, 70, None, None],
    [104, "謝欣怡", 87, 93, 90, None, None], [105, "郭俊宏", 79, 70, 58, None, None], [106, "洪靜宜", 96, 85, 88, None, None]]}
SCORE_SETS = [SCORE, SCORE2]

STOCK = {"name": "庫存", "data": [
    ["品號", "品名", "類別", "單價", "庫存量", "金額"],
    ["P001", "原子筆", "文具", 15, 320, None], ["P002", "筆記本", "文具", 45, 150, None], ["P003", "滑鼠", "電腦", 390, 42, None],
    ["P004", "隨身碟", "電腦", 260, 65, None], ["P005", "便利貼", "文具", 30, 210, None], ["P006", "鍵盤", "電腦", 650, 18, None],
    ["P007", "膠帶", "文具", 25, 180, None]]}

PRICE = {"name": "價目", "data": [
    ["代號", "品名", "單價"],
    ["A01", "拿鐵", 65], ["A02", "美式", 50], ["A03", "卡布奇諾", 70], ["B01", "可頌", 45], ["B02", "貝果", 55], ["B03", "鬆餅", 80]]}

STAFF = {"name": "員工", "data": [
    ["員編", "姓名", "部門", "到職日", "月薪"],
    ["E01", "王志明", "業務部", "2019/3/1", 42000], ["E02", "陳淑芬", "會計部", "2015/7/15", 48000], ["E03", "林冠宇", "業務部", "2022/9/1", 36000],
    ["E04", "黃美玲", "人事部", "2017/1/10", 45000], ["E05", "張文傑", "資訊部", "2020/5/18", 52000], ["E06", "李佩珊", "會計部", "2023/2/6", 35000]]}
