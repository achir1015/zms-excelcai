"""第六篇：資料分析（主題參考第 9、16、17、18 章）。講解與題目全部原創，範例資料虛構。"""
from itertools import product

from .common import E, L, Q, S, X, SALES, SALES2, SALES3, SALES_SETS, SCORE, SCORE2, STAFF, STOCK, book, click, key, sel, setv, tab, typ, write

COLS = "ABCDEFGHIJ"


def ci(col):
    return COLS.index(col)


def last_col(d):
    return COLS[len(d["data"][0]) - 1]


def rng_of(d):
    return "A1:" + last_col(d) + str(len(d["data"]))


def colvals(d, col):
    return [r[ci(col)] for r in d["data"][1:]]


def head(d, col):
    return d["data"][0][ci(col)]


def sheet(d, **kw):
    s = {"name": d["name"], "data": [list(r) for r in d["data"]]}
    s.update(kw)
    return s


DIRS = {"asc": ("從 A 到 Z 排序", "rb:sortAsc", "從小到大"), "desc": ("從 Z 到 A 排序", "rb:sortDesc", "從大到小")}

# ---------------------------------------------------------------------- F01 排序
F01_ONE = []
for d, col, dr in product([SALES, SALES2, SALES3, SCORE, SCORE2], ("C", "E"), ("asc", "desc")):
    name, t, word = DIRS[dr]
    F01_ONE.append({"d": d, "col": col, "field": head(d, col), "dir": dr, "dname": name, "t": t, "word": word, "rng": rng_of(d)})

F01_TWO = []
for d, k1, k2 in [(SALES, "B", "C"), (SALES3, "B", "E"), (STAFF, "C", "E"), (STOCK, "C", "D")]:
    for o2 in ("desc", "asc"):
        F01_TWO.append({"d": d, "rng": rng_of(d), "k1": k1, "n1": head(d, k1), "k2": k2, "n2": head(d, k2), "o2": o2, "o2name": "最大到最小" if o2 == "desc" else "最小到最大"})

# ---------------------------------------------------------------------- F02 自動篩選
F02 = []
for d, col, vals in [(SALES, "B", ["北區", "中區"]), (SALES3, "B", ["飲料", "點心"]), (STAFF, "C", ["業務部", "會計部"]), (STOCK, "C", ["文具", "電腦"])]:
    for v in vals:
        F02.append({"d": d, "col": col, "field": head(d, col), "v": v, "shown": colvals(d, col).count(v), "total": len(d["data"]) - 1})
F02_WAY = [{"name": "按 Ctrl＋Shift＋L", "play": [key("ctrl+shift+l")]}, {"name": "「資料」→「篩選」", "play": [tab("data"), click("rb:filter")]}]

# ---------------------------------------------------------------------- F03 數字篩選
TH = {"業績": {"gt": 115, "lt": 100, "lo": 100, "hi": 135}, "門市": {"gt": 260, "lt": 240, "lo": 220, "hi": 300}, "訂單": {"gt": 300, "lt": 250, "lo": 200, "hi": 400}}
F03 = []
for d, col, k in product(SALES_SETS, ("C", "E"), ("gt", "lt", "between", "top10")):
    t = TH[d["name"]]
    xs = colvals(d, col)
    if k == "gt":
        n, kname, desc, dlg, play = sum(x > t["gt"] for x in xs), "大於…", "大於 " + str(t["gt"]), "fltnum", [write("dlg:fltnum:v1", t["gt"]), click("dlg:fltnum:ok")]
    elif k == "lt":
        n, kname, desc, dlg, play = sum(x < t["lt"] for x in xs), "小於…", "小於 " + str(t["lt"]), "fltnum", [write("dlg:fltnum:v1", t["lt"]), click("dlg:fltnum:ok")]
    elif k == "between":
        n, kname, desc, dlg = sum(t["lo"] <= x <= t["hi"] for x in xs), "介於…", "介於 " + str(t["lo"]) + " 到 " + str(t["hi"]), "fltnum"
        play = [write("dlg:fltnum:v1", t["lo"]), write("dlg:fltnum:v2", t["hi"]), click("dlg:fltnum:ok")]
    else:
        top = sorted(xs, reverse=True)[2]
        n, kname, desc, dlg, play = sum(x >= top for x in xs), "前 10 項…", "最高的前 3 項", "top10", [write("dlg:top10:v1", 3), click("dlg:top10:ok")]
    tip = {"gt": "在值的欄位輸入 " + str(t.get("gt")), "lt": "在值的欄位輸入 " + str(t.get("lt")),
           "between": "第一格（大於或等於）輸入 " + str(t["lo"]) + "，第二格（小於或等於）輸入 " + str(t["hi"]), "top10": "把 10 改成 3"}[k]
    F03.append({"sh": sheet(d, filter=rng_of(d)), "dname": d["name"], "col": col, "field": head(d, col), "k": k, "kname": kname, "desc": desc, "dlg": dlg,
                "play": play, "shown": n, "tip": tip})
F03_AVG = []
for d, col in product(SALES_SETS, ("C", "D", "E")):
    xs = colvals(d, col)
    m = sum(xs) / len(xs)
    F03_AVG.append({"sh": sheet(d, filter=rng_of(d)), "dname": d["name"], "col": col, "field": head(d, col), "shown": sum(x > m for x in xs), "avg": round(m, 1)})

# ---------------------------------------------------------------------- F04 小計
SUBFN = [{"k": "sum", "name": "加總", "code": 9, "label": "總合計"}, {"k": "avg", "name": "平均值", "code": 1, "label": "總平均"}, {"k": "max", "name": "最大值", "code": 4, "label": "總最大"}]
F04 = []
for (d, by, val), fn, lv in product([(SALES, "B", "E"), (SALES3, "B", "C"), (STAFF, "C", "E"), (STOCK, "C", "E")], SUBFN, (2, 1)):
    xs = colvals(d, val)
    groups = len(set(colvals(d, by)))
    n = len(xs)
    tot = 1 + n + groups + 1
    want = sum(xs) if fn["k"] == "sum" else sum(xs) / n if fn["k"] == "avg" else max(xs)
    F04.append({"d": d, "rng": rng_of(d), "by": by, "byname": head(d, by), "val": val, "valname": head(d, val), "fn": fn, "lv": lv,
                "lvname": "只看每組的小計和總計" if lv == 2 else "只看總計",
                "check": {"subtotal": True, "cells": {by + str(tot): {"v": fn["label"]}, val + str(tot): {"v": want, "has": "SUBTOTAL(" + str(fn["code"]) + ","}}}})

# ---------------------------------------------------------------------- F05 樞紐分析表
PVFN = [{"k": "avg", "name": "平均值"}, {"k": "max", "name": "最大值"}, {"k": "count", "name": "計數"}]
F05 = [{"d": d, "row": r, "val": v} for d, r, v in [(SALES, "地區", "一月"), (SALES, "地區", "三月"), (SALES3, "類別", "二月"), (STAFF, "部門", "月薪"), (STOCK, "類別", "庫存量")]]

# ---------------------------------------------------------------------- F06 目標搜尋
F06 = []
for price, qty, cost, target in [(250, 300, 60000, 30000), (80, 1000, 50000, 40000), (120, 500, 45000, 27000)]:
    F06.append({"sh": {"name": "損益", "data": [["項目", "數值"], ["單價", price], ["銷售量", qty], ["營收", "=B2*B3"], ["固定成本", cost], ["利潤", "=B4-B5"]], "cw": {"A": 12}},
                "story": "單價 " + str(price) + " 元、固定成本 " + str(cost) + " 元，利潤要達到 **" + str(target) + "** 元，銷售量要多少？",
                "set": "B6", "setname": "利潤", "to": target, "by": "B3", "byname": "銷售量", "x": (target + cost) / price})
for monthly, months, target in [(3000, 12, 54000), (2500, 24, 90000)]:
    F06.append({"sh": {"name": "存錢", "data": [["項目", "數值"], ["每月存款", monthly], ["存幾個月", months], ["累積金額", "=B2*B3"]], "cw": {"A": 12}},
                "story": "存 " + str(months) + " 個月想存到 **" + str(target) + "** 元，每個月要存多少？",
                "set": "B4", "setname": "累積金額", "to": target, "by": "B2", "byname": "每月存款", "x": target / months})
for mid, usual, target in [(72, 80, 80), (65, 90, 75)]:
    F06.append({"sh": {"name": "成績", "data": [["項目", "分數", "比重"], ["期中考", mid, 0.3], ["平時成績", usual, 0.3], ["期末考", 60, 0.4], ["學期成績", "=B2*C2+B3*C3+B4*C4"]], "cw": {"A": 12}},
                "story": "期中考 " + str(mid) + " 分、平時 " + str(usual) + " 分，學期成績想拿 **" + str(target) + "** 分，期末考要考幾分？",
                "set": "B5", "setname": "學期成績", "to": target, "by": "B4", "byname": "期末考", "x": (target - mid * 0.3 - usual * 0.3) / 0.4})
for c in F06:
    c["check"] = {"cells": {c["by"]: {"v": c["x"]}, c["set"]: {"v": c["to"]}}}

# ---------------------------------------------------------------------- F07 PMT、移除重複
F07_LOAN = []
for amt, rate, years, label in [(1000000, 0.02, 20, "房屋修繕貸款"), (3000000, 0.018, 30, "首購房貸"), (500000, 0.03, 5, "汽車貸款"), (800000, 0.025, 7, "創業貸款")]:
    F07_LOAN.append({"sh": {"name": "貸款", "data": [["項目", "數值"], ["貸款金額", amt], ["年利率", rate], ["年數", years], ["每月還款", None]],
                            "cw": {"A": 12, "B": 14}, "fmt": {"B2": {"nf": "comma"}, "B3": {"nf": "percent", "dec": 1}}},
                     "label": label, "amt": "{:,}".format(amt), "rate": ("%.1f" % (rate * 100)).rstrip("0").rstrip(".") + "%", "years": years})
MEMBERS1 = {"name": "會員", "data": [
    ["會員編號", "姓名", "城市"], ["M001", "趙子涵", "台北"], ["M002", "錢柏宇", "新竹"], ["M003", "孫若彤", "台中"], ["M002", "錢柏宇", "新竹"],
    ["M004", "李宗翰", "高雄"], ["M001", "趙子涵", "台北"], ["M005", "周芷晴", "台南"], ["M006", "吳承軒", "桃園"], ["M004", "李宗翰", "高雄"]]}
MEMBERS2 = {"name": "報名", "data": [
    ["姓名", "課程", "電話末三碼"], ["鄭雅文", "插花", "128"], ["王俊凱", "攝影", "552"], ["鄭雅文", "插花", "128"], ["林書豪", "烘焙", "903"],
    ["陳思穎", "攝影", "417"], ["王俊凱", "攝影", "552"], ["許志豪", "烘焙", "286"], ["林書豪", "烘焙", "903"]]}
F07_DUP = []
for d in (MEMBERS1, MEMBERS2):
    seen, keep = set(), []
    for r in d["data"][1:]:
        if r[0] not in seen:
            seen.add(r[0])
            keep.append(r)
    last = 1 + len(keep)
    F07_DUP.append({"d": d, "rng": "A1:C" + str(len(d["data"])), "field": head(d, "A"), "removed": len(d["data"]) - 1 - len(keep), "kept": len(keep),
                    "check": {"cells": {"A" + str(last): {"v": keep[-1][0]}, "A" + str(last + 1): {"empty": True}}}})


F = [
    # ------------------------------------------------------------------ F01
    L("F01", "排序", 15, "第 9 章", [
        "用「從 A 到 Z」「從 Z 到 A」依某一欄快速排序", "知道排序時要點選欄位裡的一格，而不是選取整欄", "用「排序」對話框設定兩層排序條件"], [
        E("點一格就好", "要依「一月」排序，只要點選「一月」那一欄裡的任何一格，再按排序按鈕。Excel 會自動找出整個表格，整列一起移動，姓名和數字不會對錯。", mark="rb:sortAsc", setup=book([SALES], tab="data")),
        E("遞增與遞減", "「從 A 到 Z」＝遞增（小到大、筆畫或字母由前到後）；「從 Z 到 A」＝遞減（大到小）。想看誰業績最好，就用遞減。"),
        E("不要只選一欄", "如果只把一欄選起來排序，可能只有那一欄的順序變了，其他欄沒跟著動，資料就亂掉了。點一格就好最安全；做錯就按 Ctrl＋Z。"),
        E("兩層排序", "「資料」→「排序」可以設定多個條件。例如先依「地區」排，同一區再依「一月」從大到小排。按「新增層級」就能加第二個條件。", mark="rb:sort", setup=book([SALES], tab="data")),
    ], [
        X("t1", "「{{c.d.name}}」依「{{c.field}}」{{c.word}}排序", "請把「{{c.d.name}}」依「**{{c.field}}**」（{{c.col}} 欄）**{{c.word}}**排序。", [
            sel("{{c.col}}3", say="點選「{{c.field}}」欄裡的 {{c.col}}3"),
            S("切換到「資料」索引標籤", check={"tab": "data"}, play=[tab("data")], where="畫面上方的「資料」。"),
            S("按「{{c.dname}}」", check={"sorted": {"range": "{{c.rng}}", "by": "{{c.col}}", "dir": "{{c.dir}}"}}, play=[click("{{c.t}}")],
              where="「資料」→「排序與篩選」區，A↓Z 是小到大、Z↓A 是大到小。", hint="排序依據的是「目前點選的那一欄」。"),
        ], ["先點「{{c.field}}」欄裡的一格。", "排序按鈕在「資料」索引標籤。", "{{c.word}}要按「{{c.dname}}」。"],
          params={"c": F01_ONE}, setup=book(["{{c.d}}"])),
        X("t2", "先依「{{c.n1}}」、再依「{{c.n2}}」排序", "請用「排序」對話框排兩層：\n1. 主要依「**{{c.n1}}**」從 A 到 Z\n2. 相同的再依「**{{c.n2}}**」從**{{c.o2name}}**", [
            sel("A2", say="點選資料裡的 A2"),
            S("切換到「資料」索引標籤", check={"tab": "data"}, play=[tab("data")]),
            S("按「排序」", check={"dlg": "sort"}, play=[click("rb:sort")], where="「排序與篩選」區中間的大按鈕「排序」。"),
            S("設定兩層條件，按確定", check={"sorted": {"range": "{{c.rng}}", "by": "{{c.k1}}", "dir": "asc", "then": {"by": "{{c.k2}}", "dir": "{{c.o2}}"}}},
              play=[setv("dlg:sort:col1", "{{c.k1}}"), setv("dlg:sort:ord1", "asc"), click("dlg:sort:add"), setv("dlg:sort:col2", "{{c.k2}}"), setv("dlg:sort:ord2", "{{c.o2}}"), click("dlg:sort:ok")],
              where="「排序方式」選「{{c.n1}}」；按「＋ 新增層級」後，「次要排序方式」選「{{c.n2}}」、順序選「{{c.o2name}}」。",
              hint="第二層只會在第一層「相同」的資料之間排。"),
        ], ["排序對話框在「資料」索引標籤。", "按「新增層級」才有第二個條件。"],
          params={"c": F01_TWO}, setup=book(["{{c.d}}"])),
    ], [
        Q("要依「一月」欄排序，最安全的做法是？", "點一月欄裡任一格，再按排序", "只選取一月整欄再排序", "先刪掉其他欄", why="點一格，Excel 會自動整列一起排，資料不會錯位。"),
        Q("想讓業績最高的人排在最上面，要用？", "從 Z 到 A（遞減）", "從 A 到 Z（遞增）", "篩選", why="遞減是由大到小。"),
        Q("「先依地區，同一區再依業績」要用什麼？", "排序對話框的「新增層級」", "排兩次 A→Z 按鈕就一定對", "小計", why="排序對話框可以設定第二層條件。"),
    ]),

    # ------------------------------------------------------------------ F02
    L("F02", "自動篩選", 15, "第 16 章", [
        "用 Ctrl＋Shift＋L 或「資料」→「篩選」開啟自動篩選", "在篩選選單勾選要看的值", "清除篩選，讓資料全部顯示"], [
        E("篩選＝暫時藏起來", "篩選不會刪掉資料，只是把不符合條件的列暫時藏起來。列號變成藍色、篩選鈕出現漏斗，就表示目前有篩選。", mark="rb:filter", setup=book([SALES], tab="data")),
        E("開啟篩選", "點選資料裡任一格，按 Ctrl＋Shift＋L，或「資料」→「篩選」。每個欄位名稱右邊會出現 ▾ 按鈕。", mark="flt:B", setup=book([sheet(SALES, filter="A1:F7")])),
        E("勾選要看的值", "按 ▾ 會列出這一欄所有不重複的值。先按「全選」把勾勾全部取消，再勾想看的，按「確定」。"),
        E("清除篩選", "按同一個 ▾ →「清除篩選」，藏起來的列就回來了；再按一次 Ctrl＋Shift＋L 則是整個關掉篩選。"),
    ], [
        X("t1", "篩選「{{c.field}}」只看「{{c.v}}」", "請在「{{c.d.name}}」用自動篩選：\n1. 點選資料裡的 A2，用**{{way.name}}**開啟篩選\n2. 「{{c.field}}」只顯示「**{{c.v}}**」\n3. 看完後**清除**「{{c.field}}」的篩選", [
            sel("A2", say="點選資料裡的 A2"),
            S("{{way.name}}開啟篩選", check={"filter": {"on": True}}, play="{{way.play}}", where="Ctrl＋Shift＋L，或「資料」→「排序與篩選」區的「篩選」。"),
            S("「{{c.field}}」只勾「{{c.v}}」，按確定", check={"filter": {"col": "{{c.col}}", "shown": "{{c.shown}}"}},
              play=[click("flt:{{c.col}}"), click("flt:all"), click("flt:v:{{c.v}}"), click("flt:ok")],
              where="按「{{c.field}}」右邊的 ▾，先取消「全選」，再勾「{{c.v}}」，按「確定」。", hint="篩選後應該剩下 {{c.shown}} 筆資料。"),
            S("清除「{{c.field}}」的篩選", check={"filter": {"on": True, "none": True}}, play=[click("flt:{{c.col}}"), click("flt:clear")],
              where="再按一次「{{c.field}}」的 ▾，選「清除篩選」。",
              wrong=[{"do": "key", "keys": "ctrl+shift+l", "say": "Ctrl＋Shift＋L 會把整個篩選關掉。這一步只要「清除篩選」，篩選鈕要留著。按 Ctrl＋Z 復原。"}]),
        ], ["先點資料裡的一格。", "篩選鈕在欄位名稱右邊。", "先取消全選，再勾要看的。"],
          params={"c": F02, "way": F02_WAY}, setup=book(["{{c.d}}"])),
    ], [
        Q("篩選後看不到的資料會怎樣？", "只是暫時隱藏，清除篩選就回來", "被刪除了", "移到別的工作表", why="篩選只隱藏不符合條件的列。"),
        Q("開啟／關閉自動篩選的快速鍵是？", "Ctrl＋Shift＋L", "Ctrl＋L", "Ctrl＋F", why="Ctrl＋Shift＋L 切換篩選。"),
        Q("篩選選單裡只想勾一個值，最快的做法是？", "先按「全選」取消全部，再勾那一個", "一個一個取消其他的", "按清除篩選", why="全選可以一次取消全部勾選。"),
    ]),

    # ------------------------------------------------------------------ F03
    L("F03", "數字篩選與前 10 項", 15, "第 16 章", [
        "用「數字篩選」找出大於、小於、介於某範圍的資料", "用「前 10 項」找出前幾名", "用「高於平均」並清除所有篩選"], [
        E("數字篩選", "數字欄的篩選選單裡有「數字篩選 ▸」，可以設定大於、小於、介於…等條件，比一個一個勾選快得多。", mark="flt:C", setup=book([sheet(SALES, filter="A1:F7")])),
        E("介於", "「介於」會開兩個條件：「大於或等於」和「小於或等於」，兩個都成立的資料才會留下。"),
        E("前 10 項與高於平均", "「前 10 項」可以改成前 3 項、前 5 項；「高於平均」不用輸入，Excel 會自己算平均。"),
        E("一次清除全部", "好幾欄都有篩選時，按「資料」→「清除」可以一次全部清掉；再按一次「篩選」則是把篩選鈕整個關掉。", mark="rb:clearFilter", setup=book([sheet(SALES, filter="A1:F7")], tab="data")),
    ], [
        X("t1", "「{{c.field}}」篩選{{c.desc}}", "「{{c.dname}}」已經開啟篩選。請用「**{{c.field}}**」欄的數字篩選，只顯示**{{c.desc}}**的資料。", [
            S("「{{c.field}}」篩選鈕 →「數字篩選」→「{{c.kname}}」", check={"dlg": "{{c.dlg}}"}, play=[click("flt:{{c.col}}"), click("flt:num"), click("flt:op:{{c.k}}")],
              where="「{{c.field}}」右邊的 ▾ → 選單裡的「數字篩選 ▸」→「{{c.kname}}」。"),
            S("{{c.tip}}，按確定", check={"filter": {"col": "{{c.col}}", "shown": "{{c.shown}}"}}, play="{{c.play}}", where="對話框裡輸入數字，再按「確定」。",
              hint="符合條件的應該有 {{c.shown}} 筆。"),
        ], ["數字篩選在篩選鈕的選單裡。", "輸入數字後按確定。"],
          params={"c": F03}, setup=book(["{{c.sh}}"])),
        X("t2", "「{{c.field}}」高於平均，再清除並關閉篩選", "「{{c.dname}}」已經開啟篩選。請：\n1. 「**{{c.field}}**」只顯示**高於平均**（平均約 {{c.avg}}）\n2. 用「資料」→「**清除**」清掉篩選\n3. 再按「**篩選**」把篩選關掉", [
            S("「{{c.field}}」篩選鈕 →「數字篩選」→「高於平均」", check={"filter": {"col": "{{c.col}}", "shown": "{{c.shown}}"}}, play=[click("flt:{{c.col}}"), click("flt:num"), click("flt:op:aboveAvg")],
              where="「{{c.field}}」右邊的 ▾ →「數字篩選 ▸」→「高於平均」。"),
            S("「資料」→「清除」", check={"filter": {"on": True, "none": True}}, play=[tab("data"), click("rb:clearFilter")], where="「資料」→「排序與篩選」區，「篩選」旁邊的「清除」。"),
            S("再按「篩選」關閉篩選", check={"filter": {"on": False}}, play=[click("rb:filter")], where="「排序與篩選」區的「篩選」大按鈕（或 Ctrl＋Shift＋L）。"),
        ], ["高於平均在數字篩選裡。", "清除在「資料」索引標籤。"],
          params={"c": F03_AVG}, setup=book(["{{c.sh}}"])),
    ], [
        Q("想找出業績「介於 100 到 130」的人，要用哪個數字篩選？", "介於", "前 10 項", "等於", why="介於會同時設定大於或等於、小於或等於兩個條件。"),
        Q("「前 10 項」可以改成只看前 3 名嗎？", "可以，把 10 改成 3", "不行，一定是 10 項", "要用排序", why="前 10 項對話框可以改數字。"),
        Q("「資料」→「清除」和「篩選」按鈕有什麼不同？", "清除只拿掉條件，篩選鈕還在；篩選是整個開關", "完全一樣", "清除會刪除資料", why="清除＝去掉所有條件；篩選＝開／關篩選功能。"),
    ]),

    # ------------------------------------------------------------------ F04
    L("F04", "小計與大綱", 20, "第 17 章", [
        "做小計前先依分組欄位排序", "用「資料」→「小計」依組別算加總、平均或最大值", "用左邊的大綱層級 1、2、3 切換顯示"], [
        E("一定要先排序", "小計會在「分組欄位的值改變的地方」插入一列小計。所以要先依分組欄位排序，讓同一組的資料排在一起，不然同一組會被切成好幾段。", mark="rb:sortAsc", setup=book([SALES], tab="data")),
        E("小計對話框", "按「資料」→「小計」，設定三件事：「分組小計欄位」（依哪一欄分組）、「使用函數」（加總、平均…）、「新增小計位置」（要算哪一欄）。", mark="rb:subtotal", setup=book([SALES], tab="data")),
        E("大綱層級", "做好小計後，工作表左上角會出現 1、2、3 按鈕：按 1 只看總計，按 2 看每組小計和總計，按 3 看全部明細。"),
        E("小計用的是 SUBTOTAL", "小計列裡的公式是 `SUBTOTAL`，它會自動跳過其他小計，總計才不會重複加到。"),
    ], [
        X("t1", "依「{{c.byname}}」小計「{{c.valname}}」的{{c.fn.name}}", "請在「{{c.d.name}}」做小計：\n1. 先依「**{{c.byname}}**」從 A 到 Z 排序\n2. 用「小計」：依「{{c.byname}}」分組，對「**{{c.valname}}**」算**{{c.fn.name}}**\n3. 按大綱層級 **{{c.lv}}**（{{c.lvname}}）", [
            sel("{{c.by}}2", say="點選「{{c.byname}}」欄的 {{c.by}}2"),
            S("切換到「資料」索引標籤", check={"tab": "data"}, play=[tab("data")]),
            S("按「從 A 到 Z 排序」", check={"sorted": {"range": "{{c.rng}}", "by": "{{c.by}}", "dir": "asc"}}, play=[click("rb:sortAsc")],
              where="「排序與篩選」區的 A↓Z。", hint="先排序，同一組才會排在一起。"),
            S("按「小計」", check={"dlg": "sub"}, play=[click("rb:subtotal")], where="「資料」索引標籤最右邊「大綱」區的「小計」。"),
            S("分組依「{{c.byname}}」、函數「{{c.fn.name}}」、位置勾「{{c.valname}}」，按確定", check="{{c.check}}",
              play=[setv("dlg:sub:by", "{{c.by}}"), setv("dlg:sub:fn", "{{c.fn.k}}"), setv("dlg:sub:col", "{{c.val}}"), click("dlg:sub:ok")],
              where="對話框三個下拉選單由上到下：分組小計欄位、使用函數、新增小計位置。"),
            S("按大綱層級 {{c.lv}}", check={"outline": "{{c.lv}}"}, play=[click("outline:{{c.lv}}")], where="工作表左上角、列號旁邊的小按鈕 1 2 3。"),
        ], ["小計前先排序。", "小計在「資料」索引標籤的「大綱」區。", "大綱 1 只看總計、2 看小計、3 看全部。"],
          params={"c": F04}, setup=book(["{{c.d}}"])),
    ], [
        Q("做小計之前一定要先做什麼？", "依分組欄位排序", "加上框線", "開啟篩選", why="同一組要排在一起，小計才不會被切成好幾段。"),
        Q("小計做好後，按大綱層級「2」會看到？", "每一組的小計和總計", "只有總計", "全部明細", why="1 只有總計、2 有各組小計、3 是全部。"),
        Q("小計列使用的函數是？", "SUBTOTAL", "SUMIF", "VLOOKUP", why="SUBTOTAL 會跳過其他小計，總計不會重複計算。"),
    ]),

    # ------------------------------------------------------------------ F05
    L("F05", "樞紐分析表", 20, "第 18 章", [
        "從資料建立樞紐分析表", "把欄位拖到「列」與「Σ 值」區域做統計", "把值的計算方式改成平均、最大值或計數"], [
        E("幾秒鐘做出統計表", "樞紐分析表可以把一長串明細，依某個欄位分組統計，例如「每個地區的一月業績合計」。不用寫任何公式。", mark="rb:pivot", setup=book([SALES], tab="insert")),
        E("建立的步驟", "點選資料裡任一格 →「插入」→「樞紐分析表」→ 確認範圍，選「新工作表」→「確定」。右邊會出現「樞紐分析表欄位」窗格。"),
        E("列與值", "想「依什麼分組」就放到「列」；想「算什麼數字」就放到「Σ 值」。數字欄位預設是加總，文字欄位預設是計數。"),
        E("改計算方式", "在欄位窗格下方的「值的計算方式」，可以把加總改成平均值、最大值、最小值或計數，表格會立刻重算。"),
    ], [
        X("t1", "依「{{c.row}}」統計「{{c.val}}」的{{fn.name}}", "請用「{{c.d.name}}」建立樞紐分析表（放在新工作表）：\n1. 「**{{c.row}}**」放到**列**\n2. 「**{{c.val}}**」放到 **Σ 值**\n3. 計算方式改成「**{{fn.name}}**」", [
            sel("A2", say="點選資料裡的 A2"),
            S("「插入」→「樞紐分析表」", check={"dlg": "pivot"}, play=[tab("insert"), click("rb:pivot")], where="「插入」索引標籤最左邊的「樞紐分析表」。"),
            S("選「新工作表」，按確定", check={"pane": True, "sheetCount": 2}, play=[click("dlg:pivot:ok")], where="對話框的範圍應該是整個資料表，位置選「新工作表」，按「確定」。"),
            S("「{{c.row}}」放到「列」", check={"pivot": {"rows": "{{c.row}}"}}, play=[click("pv:{{c.row}}:rows")], where="右邊欄位窗格，「{{c.row}}」那一行的「列」按鈕。"),
            S("「{{c.val}}」放到「Σ 值」", check={"pivot": {"rows": "{{c.row}}", "vals": "{{c.val}}"}}, play=[click("pv:{{c.val}}:vals")], where="「{{c.val}}」那一行的「Σ 值」按鈕。",
              wrong=[{"do": "click", "t": "pv:{{c.val}}:rows", "say": "「{{c.val}}」是要計算的數字，應該放到「Σ 值」，不是「列」。"}]),
            S("計算方式改成「{{fn.name}}」", check={"pivot": {"rows": "{{c.row}}", "vals": "{{c.val}}", "fn": "{{fn.k}}"}}, play=[setv("pv:fn", "{{fn.k}}")],
              where="欄位窗格最下面的「值的計算方式」下拉選單。"),
        ], ["點資料裡的一格再插入樞紐分析表。", "分組的欄位放「列」，數字放「Σ 值」。", "計算方式在窗格最下面。"],
          params={"c": F05, "fn": PVFN}, setup=book(["{{c.d}}"])),
    ], [
        Q("樞紐分析表裡，想「依地區分組」，地區要放到哪一區？", "列", "Σ 值", "篩選", why="分組依據放「列」（或欄），要計算的數字放「Σ 值」。"),
        Q("數字欄位放到 Σ 值，預設的計算方式是？", "加總", "平均值", "最大值", why="數字預設加總，文字預設計數。"),
        Q("建立樞紐分析表前，要先點選哪裡？", "資料範圍裡任何一格", "一個空白儲存格", "工作表索引標籤", why="Excel 會從選到的那一格找出整個資料範圍。"),
    ]),

    # ------------------------------------------------------------------ F06
    L("F06", "目標搜尋", 15, "第 18 章", [
        "知道「目標搜尋」是從結果倒推輸入值", "設定目標儲存格、目標值、變數儲存格", "用目標搜尋算出需要的銷售量、存款或分數"], [
        E("倒過來算", "平常是「輸入數字 → 公式算出結果」。目標搜尋剛好相反：先決定「想要的結果」，讓 Excel 幫你試出「輸入要多少」。", mark="rb:whatif", setup=book([F06[0]["sh"]], tab="data")),
        E("三個欄位", "「目標儲存格」是放公式、要達到目標的那一格；「目標值」是想要的數字；「變數儲存格」是可以被改動的那一格（必須是數字，不能是公式）。"),
        E("要有公式連起來", "目標儲存格的公式一定要直接或間接用到變數儲存格。例如利潤＝營收－成本、營收＝單價×銷售量，改銷售量利潤才會變。"),
    ], [
        X("t1", "目標搜尋：{{c.setname}}達到 {{c.to}}，{{c.byname}}要多少？", "{{c.story}}\n請用「**目標搜尋**」：目標儲存格 **{{c.set}}**（{{c.setname}}）、目標值 **{{c.to}}**、變數儲存格 **{{c.by}}**（{{c.byname}}）。", [
            sel("{{c.set}}", say="點選「{{c.setname}}」的 {{c.set}}"),
            S("「資料」→「模擬分析」→「目標搜尋」", check={"dlg": "goal"}, play=[tab("data"), click("rb:whatif"), click("menu:whatif:goal")],
              where="「資料」索引標籤「預測」區的「模擬分析」，點開後選「目標搜尋…」。"),
            S("目標儲存格 {{c.set}}、目標值 {{c.to}}、變數儲存格 {{c.by}}，按確定", check="{{c.check}}",
              play=[write("dlg:goal:set", "{{c.set}}"), write("dlg:goal:to", "{{c.to}}"), write("dlg:goal:by", "{{c.by}}"), click("dlg:goal:ok")],
              where="對話框由上到下三格：目標儲存格、目標值、變數儲存格。", hint="變數儲存格要選「可以改的數字」那一格，不是公式。"),
            S("看完結果，按「確定」", check={"dlg": None}, play=[click("dlg:msg:ok")], where="「目標搜尋狀態」視窗的「確定」。"),
        ], ["先點有公式的目標儲存格。", "目標搜尋在「資料」→「模擬分析」。", "變數儲存格是要被改動的數字。"],
          params={"c": F06}, setup=book(["{{c.sh}}"])),
    ], [
        Q("目標搜尋適合用來解決哪種問題？", "已知想要的結果，倒推輸入要多少", "把資料排序", "找出重複的資料", why="目標搜尋是從結果倒推輸入值。"),
        Q("「目標儲存格」必須是？", "含有公式的儲存格", "空白儲存格", "文字", why="目標儲存格要是公式，Excel 才能試算結果。"),
        Q("「變數儲存格」可以是公式嗎？", "不行，要是可以改的數字", "可以", "一定要是公式", why="Excel 要改動變數儲存格的值來試算，所以它必須是數字。"),
    ]),

    # ------------------------------------------------------------------ F07
    L("F07", "貸款試算 PMT 與移除重複項", 20, "第 18 章", [
        "用 PMT 算出貸款每月要還多少", "知道年利率要除以 12、年數要乘以 12", "用「移除重複項」整理重複的名單"], [
        E("PMT 函數", "`PMT(利率, 期數, 貸款金額)` 算每一期要付的金額。注意三個參數的「單位」要一致：每月還款，利率就要用「月利率」，期數用「總月數」。", mark="fx", setup=book([F07_LOAN[0]["sh"]])),
        E("年利率與年數的換算", "年利率 2% → 月利率是 `B3/12`；20 年 → 總共 `B4*12` 個月。寫成 `=PMT(B3/12,B4*12,-B2)`。"),
        E("為什麼有負號", "PMT 用「錢流出是負的」的觀念：借到的錢是正的，還出去的錢會算成負數。在貸款金額前加負號（-B2），結果就會是正的，比較好讀。"),
        E("移除重複項", "名單常常重複輸入。點選資料裡任一格 →「資料」→「移除重複項」，選依據哪一欄判斷，Excel 會刪掉後面重複的列，只保留第一次出現的。", mark="rb:dedupe", setup=book([MEMBERS1], tab="data")),
    ], [
        X("t1", "{{c.label}}：{{c.amt}} 元、年利率 {{c.rate}}、{{c.years}} 年，每月還多少？", "這筆「{{c.label}}」借 {{c.amt}} 元、年利率 {{c.rate}}、分 {{c.years}} 年還。請：\n1. 在 **B5** 用 **PMT** 算出每月還款（結果要是正數）\n2. 把 B5 設成**會計數字格式**", [
            typ("B5", "=PMT(B3/12,B4*12,-B2)", check={"cells": {"B5": {"f": "PMT", "calc": "ABS(PMT(B3/12,B4*12,B2))", "has": "/12"}}}, say="在 B5 輸入 PMT 公式",
                where="點 B5，輸入 =PMT(B3/12,B4*12,-B2) 再按 Enter。", hint="月利率＝年利率÷12，期數＝年數×12；貸款金額前加負號，結果才會是正的。"),
            sel("B5", say="點選 B5"),
            S("按「會計數字格式」", check={"cells": {"B5": {"nf": "currency|acct"}}}, play=[click("rb:currency")], where="「常用」→「數值」區的「$」按鈕。"),
        ], ["PMT(月利率, 總月數, -貸款金額)。", "月利率是 B3/12。", "總月數是 B4*12。"],
          params={"c": F07_LOAN}, setup=book(["{{c.sh}}"])),
        X("t2", "「{{c.d.name}}」依「{{c.field}}」移除重複項", "「{{c.d.name}}」名單有重複輸入的資料。請依「**{{c.field}}**」移除重複項（應該會移除 {{c.removed}} 筆、留下 {{c.kept}} 筆）。", [
            sel("A2", say="點選資料裡的 A2"),
            S("「資料」→「移除重複項」", check={"dlg": "dedupe"}, play=[tab("data"), click("rb:dedupe")], where="「資料」→「資料工具」區的「移除重複項」。"),
            S("依據「{{c.field}}」，按確定", check="{{c.check}}", play=[setv("dlg:dedupe:col", "A"), click("dlg:dedupe:ok")], where="「依據欄位」選「{{c.field}}」，按「確定」。"),
            S("看完結果，按「確定」", check={"dlg": None}, play=[click("dlg:msg:ok")], where="訊息視窗的「確定」。"),
        ], ["移除重複項在「資料」索引標籤。", "依據「{{c.field}}」判斷是否重複。"],
          params={"c": F07_DUP}, setup=book(["{{c.d}}"])),
    ], [
        Q("用 PMT 算「每月」還款，年利率 2% 要怎麼放進公式？", "2%/12（月利率）", "直接用 2%", "2%*12", why="期數是月，利率也要換成月利率。"),
        Q("貸款 20 年、每月還款，PMT 的期數要填？", "20*12", "20", "12", why="每月一期，20 年共 240 期。"),
        Q("「移除重複項」會保留哪一筆？", "第一次出現的那一筆", "最後一筆", "全部刪掉", why="移除重複項保留第一筆，刪除後面重複的。"),
        Q("PMT 的結果是負數，代表什麼？", "錢要付出去（流出）", "公式錯了", "利率是負的", why="PMT 用負數表示付出的錢，在貸款金額前加負號就會變正數。"),
    ]),
]

PART = ("F", "F_analysis.json", "📊", "第六篇：資料分析", "排序、自動篩選、數字篩選、小計與大綱、樞紐分析表、目標搜尋、PMT 貸款試算與移除重複項", F)
