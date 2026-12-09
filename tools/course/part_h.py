"""第八篇：列印、保護與巨集（主題參考第 14、19、20、21 章）。"""
from .common import E, L, Q, S, X, SALES, SALES_SETS, SCORE_SETS, STOCK, STAFF, book, click, key, sel, setv, tab, typ, write

DATA = [{"d": SALES, "what": "業績表"}, {"d": SALES_SETS[1], "what": "門市營業額"}, {"d": STOCK, "what": "庫存表"}, {"d": STAFF, "what": "員工名冊"}]

ORIENT = [{"k": "landscape", "name": "橫向", "from": "portrait"}, {"k": "portrait", "name": "直向", "from": "landscape"}]


def printed_book(p):
    """情境：一張資料表，列印方向先設成和題目相反（題目才有事可做）。"""
    return {"scene": "excel", "sheets": [{"name": "{{" + p + ".d.name}}", "data": "{{" + p + ".d.data}}", "print": {"orient": "{{o.from}}"}}]}
MARGIN = [{"k": "narrow", "name": "窄"}, {"k": "wide", "name": "寬"}]
FIT = [{"k": "page", "name": "將工作表放入單一頁面"}, {"k": "cols", "name": "將所有欄放入單一頁面"}]

# 巨集要套用的格式（填滿色彩）
COLORS = [{"k": "yellow", "name": "黃色"}, {"k": "lightblue", "name": "淺藍色"}, {"k": "lightgreen", "name": "淺綠色"}]

# 綜合練習：小帳單（虛構）
BILLS = [
    {"file": "文具採購", "h": "品項", "a2": "原子筆", "b2": 150, "a3": "筆記本", "b3": 270},
    {"file": "早餐花費", "h": "早餐", "a2": "蛋餅", "b2": 35, "a3": "豆漿", "b3": 25},
    {"file": "水電帳單", "h": "費用", "a2": "電費", "b2": 1280, "a3": "水費", "b3": 340},
    {"file": "社團收費", "h": "名目", "a2": "社費", "b2": 500, "a3": "活動費", "b3": 800},
]

H = [
    L("H01", "版面設定", 15, "第 14 章", [
        "依表格形狀選擇直向或橫向", "調整邊界，讓一頁放得下更多內容", "用「縮放」把整張表放進一頁"], [
        E("先想好要怎麼印", "表格欄位很多、比較「寬」，用**橫向**；列數很多、比較「長」，用**直向**。這些設定在「頁面配置」索引標籤的「版面設定」區。", mark="rb:orient", setup=book([SALES], tab="layout")),
        E("邊界", "邊界是紙張四周留白的寬度。選「窄」可以多放一點內容；要裝訂或寫筆記，就選「寬」。", mark="rb:margins", setup=book([SALES], tab="layout")),
        E("縮放到一頁", "印出來只多了一兩欄跑到第二頁，最惱人了。「縮放」選「將工作表放入單一頁面」，Excel 會自動縮小，讓整張表剛好印在一張紙上；只想讓欄都在同一頁，就選「將所有欄放入單一頁面」。", mark="rb:fit", setup=book([SALES], tab="layout")),
        E("版面設定對話框", "按「頁面配置」→「版面設定」，可以在同一個對話框裡一次設定方向、邊界、縮放和頁首頁尾，設定完按「確定」。"),
    ], [
        X("t1", "{{p.what}}：{{o.name}}、{{m.name}}邊界、{{f.name}}", "請替這份{{p.what}}設定列印版面：\n1. 方向改成**{{o.name}}**\n2. 邊界改成**{{m.name}}**\n3. 縮放選「**{{f.name}}**」", [
            S("切換到「頁面配置」索引標籤", check={"tab": "layout"}, play=[tab("layout")], where="功能區上方「插入」右邊的「頁面配置」。"),
            S("「方向」選「{{o.name}}」", check={"print": {"orient": "{{o.k}}"}}, play=[click("rb:orient"), click("menu:orient:{{o.k}}")], where="「頁面配置」→「版面設定」區的「方向」。"),
            S("「邊界」選「{{m.name}}」", check={"print": {"orient": "{{o.k}}", "margins": "{{m.k}}"}}, play=[click("rb:margins"), click("menu:margins:{{m.k}}")], where="「版面設定」區最左邊的「邊界」。"),
            S("「縮放」選「{{f.name}}」", check={"print": {"orient": "{{o.k}}", "margins": "{{m.k}}", "fit": "{{f.k}}"}}, play=[click("rb:fit"), click("menu:fit:{{f.k}}")],
              where="「頁面配置」→「配合調整大小」區的「縮放」。", hint="縮放到一頁，就不會有一兩欄跑到第二頁。"),
        ], ["列印設定在「頁面配置」索引標籤。", "方向、邊界、縮放都是按了再從選單選。"],
          params={"p": DATA[:3], "o": ORIENT, "m": MARGIN, "f": FIT}, setup=printed_book("p")),
        X("t2", "用「版面設定」對話框一次設好：{{o.name}}、{{f.name}}", "請用「頁面配置」→「**版面設定**」對話框，一次把方向設成**{{o.name}}**、縮放設成「**{{f.name}}**」。", [
            S("打開「版面設定」對話框", check={"dlg": "pagesetup"}, play=[tab("layout"), click("rb:pagesetup")], where="「頁面配置」→「版面設定」區最右邊的「版面設定」⚙。"),
            S("方向選「{{o.name}}」、縮放選「{{f.name}}」，按確定", check={"print": {"orient": "{{o.k}}", "fit": "{{f.k}}"}, "dlg": None},
              play=[setv("dlg:pagesetup:orient", "{{o.k}}"), setv("dlg:pagesetup:fit", "{{f.k}}"), click("dlg:pagesetup:ok")], where="對話框裡的「方向」和「縮放比例」下拉選單，選好按「確定」。"),
        ], ["「版面設定」對話框可以一次設定很多項目。", "設定完要按「確定」。"],
          params={"p": DATA, "o": ORIENT, "f": FIT}, setup=printed_book("p")),
    ], [
        Q("表格欄位很多、比較寬，列印時適合用？", "橫向", "直向", "不用設定", why="橫向的紙比較寬，放得下比較多欄。"),
        Q("只有最右邊一欄跑到第二頁，最快的解決方法？", "縮放選「將所有欄放入單一頁面」", "把那一欄刪掉", "改成寬邊界", why="縮放會自動把欄寬縮小到同一頁。"),
        Q("方向、邊界、縮放在哪個索引標籤？", "頁面配置", "插入", "資料", why="列印相關的版面設定都在「頁面配置」。"),
        Q("邊界選「窄」的好處是？", "一頁可以放比較多內容", "字會變大", "會自動加上頁碼", why="四周留白變少，可用的空間就變多。"),
    ]),

    L("H02", "頁首及頁尾", 15, "第 14 章", [
        "知道頁首、頁尾會印在每一頁的上下方", "加上報表名稱、日期、頁碼", "在列印預覽確認頁首頁尾"], [
        E("頁首與頁尾", "頁首是每一頁最上方的文字，頁尾是最下方的文字。報表名稱、公司名稱、頁碼放在這裡，印出很多頁時每一頁都會有，不怕順序搞混。"),
        E("在哪裡設定", "到「插入」索引標籤，按「頁首及頁尾」，在對話框裡輸入頁首和頁尾的文字，按確定就好。也可以在「頁面配置」→「版面設定」對話框裡設定。", mark="rb:hf", setup=book([SALES], tab="insert")),
        E("頁碼", "在頁尾輸入 `第 &[頁碼] 頁`，列印時 `&[頁碼]` 會自動變成 1、2、3…，不用一頁一頁自己打。"),
        E("在列印預覽確認", "頁首頁尾在一般畫面看不到。到「檔案」→「列印」，右邊的預覽就會顯示印出來的樣子，記得確認一下。", mark="tab:file", setup=book([SALES])),
    ], [
        X("t1", "頁首「{{h}}」、頁尾「{{f}}」", "請替這份{{p.what}}加上頁首「**{{h}}**」和頁尾「**{{f}}**」，最後到「檔案」→「列印」看看預覽。", [
            S("切換到「插入」索引標籤", check={"tab": "insert"}, play=[tab("insert")]),
            S("按「頁首及頁尾」", check={"dlg": "hf"}, play=[click("rb:hf")], where="「插入」索引標籤最右邊「文字」區的「頁首及頁尾」。"),
            S("頁首輸入「{{h}}」、頁尾輸入「{{f}}」，按確定", check={"print": {"header": "{{h}}", "footer": "{{f}}"}, "dlg": None},
              play=[write("dlg:hf:header", "{{h}}"), write("dlg:hf:footer", "{{f}}"), click("dlg:hf:ok")], where="對話框上面是「頁首」、下面是「頁尾」，輸入後按「確定」。"),
            S("到「檔案」→「列印」看預覽", check={"bs": "print"}, play=[tab("file"), click("bs:print")], where="左上角的「檔案」，左邊清單的「列印」。"),
        ], ["頁首及頁尾在「插入」索引標籤。", "&[頁碼] 會自動變成頁碼。", "列印預覽在「檔案」→「列印」。"],
          params={"p": DATA[:2], "h": ["第一季業績報告", "內部資料　請勿外流", "2026 年度報表"], "f": ["第 &[頁碼] 頁", "製表：營業部"]},
          setup={"scene": "excel", "sheets": ["{{p.d}}"]}),
        X("t2", "用版面設定加上頁尾「{{f}}」並改成{{o.name}}", "這次請用「頁面配置」→「**版面設定**」對話框：頁尾輸入「**{{f}}**」，方向改成**{{o.name}}**。", [
            S("打開「版面設定」對話框", check={"dlg": "pagesetup"}, play=[tab("layout"), click("rb:pagesetup")], where="「頁面配置」→「版面設定」區的「版面設定」⚙。"),
            S("頁尾輸入「{{f}}」、方向選「{{o.name}}」，按確定", check={"print": {"footer": "{{f}}", "orient": "{{o.k}}"}, "dlg": None},
              play=[write("dlg:pagesetup:footer", "{{f}}"), setv("dlg:pagesetup:orient", "{{o.k}}"), click("dlg:pagesetup:ok")]),
        ], ["版面設定對話框裡也有頁首、頁尾。"],
          params={"p": DATA, "f": ["第 &[頁碼] 頁", "資料助秘製表"], "o": ORIENT}, setup=printed_book("p")),
    ], [
        Q("頁首會出現在哪裡？", "每一頁印出來的最上方", "只有第一頁", "工作表的 A1 儲存格", why="頁首、頁尾會印在每一頁。"),
        Q("想在頁尾自動印出頁碼，要輸入？", "&[頁碼]", "自己在每頁打 1、2、3", "=PAGE()", why="&[頁碼] 列印時會自動換成目前的頁碼。"),
        Q("「頁首及頁尾」按鈕在哪個索引標籤？", "插入", "公式", "校閱", why="在「插入」→「文字」區。"),
        Q("在一般編輯畫面看不到頁首，要怎麼確認？", "到「檔案」→「列印」看預覽", "放大縮放比例", "重新開機", why="列印預覽會顯示印出來的樣子。"),
    ]),

    L("H03", "列印與匯出 PDF", 15, "第 14 章", [
        "在「檔案」→「列印」設定份數並列印", "列印前先看預覽，必要時改方向", "把報表另存成 PDF 傳給別人"], [
        E("列印畫面", "按「檔案」→「列印」（或 Ctrl＋P），左邊可以設定份數、方向、邊界、縮放，右邊是預覽。確認沒問題再按大大的「列印」按鈕。", mark="tab:file", setup=book([SALES])),
        E("先看預覽", "預覽會顯示真正印出來的樣子：有沒有跑到第二頁、方向對不對、頁首頁尾有沒有出現。先看預覽再印，可以省下很多紙。"),
        E("匯出 PDF", "要把報表寄給別人，又不希望對方改到內容，就存成 PDF：「檔案」→「另存新檔」，「檔案類型」選「PDF」，再按「儲存」。原本的 Excel 檔不受影響。"),
    ], [
        X("t1", "{{o.name}}列印 {{n}} 份", "請把這份{{p.what}}用**{{o.name}}**印出 **{{n}} 份**。", [
            S("到「檔案」→「列印」", check={"bs": "print"}, play=[tab("file"), click("bs:print")], where="左上角「檔案」→ 左邊清單的「列印」。也可以按 Ctrl＋P。"),
            S("方向選「{{o.name}}」", check={"print": {"orient": "{{o.k}}"}}, play=[setv("bs:orient", "{{o.k}}")], where="列印畫面左邊的「方向」下拉選單。"),
            S("份數輸入 {{n}}，按「列印」", check={"printed": True, "lastPrint": {"copies": "{{n}}", "orient": "{{o.k}}"}}, play=[write("bs:copies", "{{n}}"), click("bs:doprint")],
              where="「列印」按鈕旁邊的「份數」框，改好再按 🖨「列印」。"),
        ], ["列印在「檔案」→「列印」，快速鍵 Ctrl＋P。", "份數在列印按鈕旁邊。"],
          params={"p": DATA, "o": [ORIENT[0]], "n": [2, 3, 5]}, setup={"scene": "excel", "sheets": ["{{p.d}}"], "file": "{{p.what}}", "saved": True}),
        X("t2", "把{{p.what}}另存成 PDF「{{name}}」", "請把這份{{p.what}}匯出成 **PDF** 檔，檔名「**{{name}}**」。", [
            S("到「檔案」→「另存新檔」", check={"bs": "saveas"}, play=[tab("file"), click("bs:saveas")], where="左上角「檔案」→ 左邊清單的「另存新檔」。"),
            S("檔名輸入「{{name}}」、類型選 PDF，按「儲存」", check={"exported": "pdf", "fileExists": "{{name}}.pdf"},
              play=[write("bs:name", "{{name}}"), setv("bs:type", "pdf"), click("bs:dosave")], where="「檔案名稱」框輸入檔名，「檔案類型」下拉選單選「PDF (*.pdf)」，再按「儲存」。",
              hint="PDF 別人打開只能看、不容易修改，適合寄送。"),
        ], ["PDF 是在「另存新檔」選檔案類型。", "原本的 Excel 檔不會被改變。"],
          params={"p": DATA, "name": ["第一季業績", "報表給主管", "列印用報表"]}, setup={"scene": "excel", "sheets": ["{{p.d}}"], "file": "{{p.what}}", "saved": True}),
    ], [
        Q("列印的快速鍵是？", "Ctrl＋P", "Ctrl＋S", "Ctrl＋Z", why="P 是 Print（列印）。"),
        Q("要把報表寄給別人看、又不想被修改，適合存成？", "PDF", "CSV", "什麼都不用存", why="PDF 格式固定，適合閱讀與傳送。"),
        Q("列印前先看預覽的好處是？", "確認版面正確，避免浪費紙", "印得比較快", "可以印成彩色", why="預覽就是印出來的樣子。"),
    ]),

    L("H04", "保護工作表與鎖定儲存格", 20, "第 19 章", [
        "知道「鎖定」要搭配「保護工作表」才有效", "先把要讓人填寫的儲存格解除鎖定，再保護工作表", "需要修改時，取消保護工作表"], [
        E("為什麼要保護", "做好的表格交給別人填，最怕標題、公式被不小心改掉。「保護工作表」之後，被鎖定的儲存格就不能修改，只有開放的格子可以填。", mark="rb:protect", setup=book([SALES], tab="review")),
        E("鎖定是預設的", "其實每個儲存格**預設都是「鎖定」**，只是沒有保護工作表時不會生效。所以順序是：先選要開放填寫的格子 → 按右鍵「儲存格格式」→ 取消勾選「鎖定」→ 再保護工作表。"),
        E("保護工作表", "到「校閱」→「保護工作表」，可以設定密碼（也可以空白），按確定就完成。之後改到鎖定的儲存格，Excel 會跳出提醒。"),
        E("取消保護", "要修改時，再按一次「校閱」→「取消保護工作表」；有設密碼就要輸入同樣的密碼。密碼忘了就很難解開，記得記下來。"),
    ], [
        X("t1", "開放 {{r}} 可以填寫，再保護工作表", "這份{{p.what}}要交給同事填數字。請：\n1. 把 **{{r}}** 解除鎖定\n2. 保護工作表\n3. 在 **{{c}}** 輸入 **{{v}}**，確認開放的格子還能填", [
            sel("{{r}}"),
            S("打開「儲存格格式」", check={"dlg": "fmt"}, play=[{"do": "rclick", "t": "cell:{{c}}"}, click("ctx:format")], where="在選取範圍上按右鍵 →「儲存格格式…」，或按 Ctrl＋1。"),
            S("取消勾選「鎖定」，按確定", check={"ranges": {"{{r}}": {"lock": False}}, "dlg": None}, play=[setv("dlg:fmt:lock", False), click("dlg:fmt:ok")],
              where="「儲存格格式」對話框最下面的「鎖定」勾選框，取消勾選後按「確定」。", hint="鎖定要等保護工作表後才生效，所以要先把開放的格子解除鎖定。"),
            S("到「校閱」→「保護工作表」", check={"dlg": "protect"}, play=[tab("review"), click("rb:protect")], where="「校閱」索引標籤右邊的「保護工作表」🔒。"),
            S("按確定，完成保護", check={"protect": True}, play=[click("dlg:protect:ok")], where="密碼可以空白，直接按「確定」。"),
            typ("{{c}}", "{{v}}", check={"cells": {"{{c}}": {"v": "{{v}}"}}, "protect": True}, where="點選 {{c}} 直接輸入，按 Enter。"),
        ], ["每格預設都是鎖定的。", "先解除鎖定，再保護工作表。", "保護工作表在「校閱」索引標籤。"],
          params={"p": DATA[:2], "r": ["C2:E7"], "c": ["C3", "D5", "E4"], "v": [150, 99, 120]}, pairs=[["c", "v"]],
          setup={"scene": "excel", "sheets": ["{{p.d}}"]}),
        X("t2", "取消保護後修改 {{c}}", "這張{{p.what}}已經被保護了（{{pw.name}}）。請先**取消保護工作表**，再把 **{{c}}** 改成 **{{v}}**。", [
            S("到「校閱」→「取消保護工作表」", check={"dlg": "unprotect"}, play=[tab("review"), click("rb:protect")], where="「校閱」索引標籤右邊的「取消保護工作表」🔒。"),
            S("{{pw.say}}", check={"protect": False}, play="{{pw.play}}", where="{{pw.where}}"),
            typ("{{c}}", "{{v}}", where="取消保護後，點選 {{c}} 直接輸入新數字。"),
        ], ["取消保護也在「校閱」→「保護工作表」那個按鈕。", "有密碼就要輸入相同的密碼。"],
          params={"p": [{"d": dict(SALES, protect=True), "what": "業績表"}, {"d": dict(SALES_SETS[2], protect=True), "what": "訂單表"}],
                  "pw": [{"name": "沒有密碼", "say": "直接按確定", "where": "沒有密碼，密碼框留空按「確定」。", "play": [click("dlg:unprotect:ok")]}],
                  "c": ["C2", "D3", "E6"], "v": [200, 88]},
          setup={"scene": "excel", "sheets": ["{{p.d}}"]}),
        X("t3", "用密碼「{{pw}}」解除保護並修改 {{c}}", "這張{{p.what}}被設了密碼保護，密碼是「**{{pw}}**」（練習用）。請取消保護，再把 **{{c}}** 改成 **{{v}}**。", [
            S("到「校閱」→「取消保護工作表」", check={"dlg": "unprotect"}, play=[tab("review"), click("rb:protect")]),
            S("輸入密碼「{{pw}}」按確定", check={"protect": False}, play=[write("dlg:unprotect:pw", "{{pw}}"), click("dlg:unprotect:ok")],
              where="「取消保護工作表」對話框的密碼框，輸入後按「確定」。密碼有分大小寫。"),
            typ("{{c}}", "{{v}}"),
        ], ["密碼要和保護時設定的一樣。"],
          params={"p": [{"d": SALES, "what": "業績表"}, {"d": SALES_SETS[1], "what": "門市表"}], "pw": ["abc", "2026"], "c": ["C4", "E7"], "v": [111]},
          setup={"scene": "excel", "sheets": [{"name": "{{p.d.name}}", "data": "{{p.d.data}}", "protect": "{{pw}}"}]}),
    ], [
        Q("儲存格的「鎖定」什麼時候才會生效？", "保護工作表之後", "存檔之後", "一輸入資料就生效", why="鎖定要搭配保護工作表才有作用。"),
        Q("想讓別人只能填某些格子，正確順序是？", "先把那些格子解除鎖定，再保護工作表", "先保護工作表，再鎖定那些格子", "把其他格子刪掉", why="每格預設都鎖定，先開放要填的格子再保護。"),
        Q("「保護工作表」按鈕在哪個索引標籤？", "校閱", "常用", "插入", why="保護、附註都在「校閱」。"),
        Q("保護工作表時設了密碼，取消保護時要？", "輸入一樣的密碼", "重新開機", "存成 PDF", why="密碼不對就不能取消保護。"),
    ]),

    L("H05", "錄製巨集", 20, "第 20 章", [
        "知道巨集可以把重複的操作錄下來", "用「檢視」→「巨集」→「錄製巨集」開始錄製", "做完格式設定後停止錄製"], [
        E("什麼是巨集", "巨集就像錄影機：把你在 Excel 做的一連串動作（例如粗體、填色、置中）錄下來，下次按一下就能自動重做一遍。每個月都要做一樣的格式，交給巨集最省時。"),
        E("開始錄製", "到「檢視」→「巨集」→「錄製巨集」，取一個好懂的名字（開頭要是文字，不能有空白），按確定後就開始錄了。這時候做的每個動作都會被記下來。", mark="rb:macro", setup=book([SALES], tab="view")),
        E("停止錄製", "動作做完，記得停止錄製：按「檢視」→「巨集」→「停止錄製」，或按畫面最下方狀態列的小方塊 ■。忘記停止的話，後面的動作也會被錄進去。"),
        E("先選好範圍再錄", "這裡錄製的巨集會套用在「當時選取的範圍」。所以先選好範圍再開始錄，錄製時只做格式動作，之後選別的範圍執行，就會套用同樣的格式。"),
    ], [
        X("t1", "錄製巨集「{{name}}」：粗體＋{{col.name}}填滿", "請錄製一個叫「**{{name}}**」的巨集，內容是把標題列 **{{r}}** 設成**粗體**、填滿**{{col.name}}**，最後用「{{stop.name}}」停止錄製。", [
            sel("{{r}}", where="先選好標題列再開始錄製。"),
            S("到「檢視」→「巨集」→「錄製巨集」", check={"dlg": "macro"}, play=[tab("view"), click("rb:macro"), click("menu:macro:record")], where="「檢視」索引標籤最右邊的「巨集」⏺，選「錄製巨集…」。"),
            S("名稱輸入「{{name}}」，按確定開始錄製", check={"recording": True}, play=[write("dlg:macro:name", "{{name}}"), click("dlg:macro:ok")],
              where="「錄製巨集」對話框的「巨集名稱」，先刪掉預設的「巨集1」再輸入。", hint="巨集名稱開頭要是文字，不能有空白。"),
            S("按「粗體」", check={"recording": True, "ranges": {"{{r}}": {"b": True}}}, play=[tab("home"), click("rb:bold")], where="「常用」索引標籤的 **B**，或按 Ctrl＋B。"),
            S("填滿色彩選「{{col.name}}」", check={"recording": True, "ranges": {"{{r}}": {"b": True, "fill": "{{col.k}}"}}}, play=[click("rb:fill:menu"), click("color:{{col.k}}")],
              where="「常用」→「字型」區的油漆桶旁邊的 ▾，選「{{col.name}}」。"),
            S("{{stop.name}}", check={"recording": False, "macro": "{{name}}"}, play="{{stop.play}}", where="{{stop.where}}"),
        ], ["巨集在「檢視」索引標籤最右邊。", "錄製時做的動作都會被記下來。", "做完一定要停止錄製。"],
          params={"name": ["標題格式", "表頭上色", "月報標題"], "col": COLORS, "r": ["A1:F1"],
                  "stop": [{"name": "按狀態列的 ■ 停止錄製", "where": "畫面最下方狀態列左邊的小方塊 ■。", "play": [click("macro:stop")]},
                           {"name": "「檢視」→「巨集」→「停止錄製」", "where": "「檢視」索引標籤 →「巨集」→「停止錄製」。", "play": [tab("view"), click("rb:macro"), click("menu:macro:stop")]}]},
          setup=book([SALES])),
        X("t2", "錄製巨集「{{name}}」：{{fx.name}}", "請錄製一個叫「**{{name}}**」的巨集：選好 **{{r}}** 後開始錄製，{{fx.name}}，再停止錄製。", [
            sel("{{r}}"),
            S("開始錄製巨集「{{name}}」", check={"recording": True}, play=[tab("view"), click("rb:macro"), click("menu:macro:record"), write("dlg:macro:name", "{{name}}"), click("dlg:macro:ok")],
              where="「檢視」→「巨集」→「錄製巨集…」，輸入名稱後按「確定」。"),
            S("{{fx.name}}", check="{{fx.check}}", play="{{fx.play}}", where="{{fx.where}}"),
            S("停止錄製", check={"recording": False, "macro": "{{name}}"}, play=[click("macro:stop")], where="狀態列左邊的小方塊 ■，或「檢視」→「巨集」→「停止錄製」。"),
        ], ["先選範圍，再錄製。", "停止錄製後巨集才會存起來。"],
          params={"name": ["千分位", "金額格式"], "r": ["C2:E7"],
                  "fx": [{"name": "套用「千分位樣式」", "check": {"recording": True, "ranges": {"C2:E7": {"nf": "comma"}}}, "play": [tab("home"), click("rb:comma")], "where": "「常用」→「數值」區的逗號「,」按鈕。"},
                         {"name": "設成「斜體」並「置中」", "check": {"recording": True, "ranges": {"C2:E7": {"i": True, "align": "center"}}}, "play": [tab("home"), click("rb:italic"), click("rb:alignC")], "where": "「常用」→「字型」區的 I，再按「對齊方式」區的置中。"}],
                  "d": SALES_SETS},
          setup=book(["{{d}}"])),
    ], [
        Q("巨集最適合用來做什麼？", "把每次都一樣的重複操作自動化", "加快電腦開機", "保護工作表", why="巨集會把錄下來的動作自動重做一遍。"),
        Q("「錄製巨集」在哪個索引標籤？", "檢視", "插入", "資料", why="「檢視」→「巨集」→「錄製巨集」。"),
        Q("錄製完忘了按停止，會怎樣？", "後面做的動作也會一直被錄進去", "巨集自動刪除", "Excel 會關閉", why="一定要停止錄製，巨集才會結束並存起來。"),
        Q("下列哪個巨集名稱可以用？", "標題格式", "標題 格式", "1標題", why="名稱開頭要是文字，中間不能有空白。"),
    ]),

    L("H06", "執行巨集與存成啟用巨集的活頁簿", 20, "第 20 章", [
        "選好範圍後執行巨集，一鍵套用格式", "知道存成 .xlsx 會把巨集刪掉", "把有巨集的檔案存成 .xlsm"], [
        E("執行巨集", "先選好要套用的範圍，到「檢視」→「巨集」→「檢視巨集」，在清單選巨集名稱，按「執行」，剛剛錄的動作就會自動做一遍。", mark="rb:macro", setup=book([SALES], tab="view")),
        E("兩種檔案格式", "一般的 Excel 檔是 **.xlsx**，它**不能**存巨集；有巨集的檔案要存成「Excel 啟用巨集的活頁簿」**.xlsm**。如果存成 .xlsx，Excel 會提醒你巨集會遺失。"),
        E("另存成 .xlsm", "「檔案」→「另存新檔」，輸入檔名，「檔案類型」選「Excel 啟用巨集的活頁簿 (*.xlsm)」，再按儲存。下次打開這個檔，巨集都還在。"),
        E("巨集的安全性", "巨集可以做很多事，也可能被有心人拿來做壞事。別人寄來、來路不明的 .xlsm 檔，不要隨便啟用巨集。"),
    ], [
        X("t1", "對 {{r}} 執行巨集「{{m.name}}」", "這本活頁簿已經有巨集「**{{m.name}}**」（{{m.desc}}）。請選取 **{{r}}**，執行這個巨集。", [
            sel("{{r}}"),
            S("到「檢視」→「巨集」→「檢視巨集」", check={"dlg": "macrorun"}, play=[tab("view"), click("rb:macro"), click("menu:macro:run")], where="「檢視」索引標籤最右邊的「巨集」，選「檢視巨集…」。"),
            S("選「{{m.name}}」，按「執行」", check="{{m.check}}", play=[setv("dlg:macrorun:name", "{{m.name}}"), click("dlg:macrorun:run")],
              where="「巨集」對話框的清單選「{{m.name}}」，再按「執行」。", hint="巨集會套用在目前選取的範圍。"),
        ], ["執行巨集前先選好範圍。", "「檢視」→「巨集」→「檢視巨集」→「執行」。"],
          params={"r": ["A1:F1"], "m": [
              {"name": "標題格式", "desc": "粗體＋黃色填滿＋置中", "check": {"ranges": {"A1:F1": {"b": True, "fill": "yellow", "align": "center"}}}},
              {"name": "表頭上色", "desc": "粗體＋淺藍色填滿", "check": {"ranges": {"A1:F1": {"b": True, "fill": "lightblue"}}}}],
              "d": SALES_SETS + [STOCK]},
          setup={"scene": "excel", "sheets": ["{{d}}"], "macros": {
              "標題格式": [{"cmd": "bold"}, {"cmd": "fill", "arg": "yellow"}, {"cmd": "alignC"}],
              "表頭上色": [{"cmd": "bold"}, {"cmd": "fill", "arg": "lightblue"}]}}),
        X("t2", "把有巨集的「{{name}}」改存成 .xlsm", "「**{{name}}**」目前是一般的 .xlsx 檔，剛剛又加了巨集。請先按 **Ctrl＋S** 存檔，看看 Excel 的提醒；再用「另存新檔」改存成**啟用巨集的活頁簿**「**{{name}}.xlsm**」。", [
            S("按 Ctrl＋S 存檔，看提醒", check={"dlg": "msg"}, play=[key("ctrl+s")], where="鍵盤按住 Ctrl 再按 S，或標題列左上的💾。"),
            S("看完提醒，按「確定」", check={"dlg": None}, play=[click("dlg:msg:ok")], where="提醒視窗的「確定」按鈕。",
              hint="提醒的意思是：.xlsx 不能存巨集，存了巨集就會不見。"),
            S("到「檔案」→「另存新檔」", check={"bs": "saveas"}, play=[tab("file"), click("bs:saveas")], where="左上角「檔案」→ 左邊清單的「另存新檔」。"),
            S("類型改成 .xlsm，按「儲存」", check={"saved": True, "file": "{{name}}", "ext": "xlsm"}, play=[setv("bs:type", "xlsm"), click("bs:dosave")],
              where="檔名不用改，「檔案類型」下拉選單選「Excel 啟用巨集的活頁簿 (*.xlsm)」，再按「儲存」。", hint=".xlsx 不能存巨集，要用 .xlsm。"),
        ], [".xlsx 不能存巨集。", "有巨集要存成 .xlsm。"],
          params={"name": ["月報自動化", "格式巨集", "業績報表"], "d": SALES_SETS},
          setup={"scene": "excel", "sheets": ["{{d}}"], "file": "{{name}}", "saved": True, "dirty": True, "macros": {"標題格式": [{"cmd": "bold"}, {"cmd": "fill", "arg": "yellow"}]}}),
    ], [
        Q("有巨集的活頁簿要存成哪種格式？", ".xlsm", ".xlsx", ".csv", why=".xlsm 是「啟用巨集的活頁簿」。"),
        Q("把有巨集的檔案存成 .xlsx，會怎樣？", "巨集會遺失", "巨集會自動轉成公式", "檔案打不開", why=".xlsx 格式不能保存巨集，Excel 會提醒你。"),
        Q("執行巨集前要先做什麼？", "選好要套用的範圍", "保護工作表", "關閉 Excel", why="這裡的巨集會套用在目前選取的範圍。"),
        Q("收到來路不明的 .xlsm 檔，應該？", "不要隨便啟用巨集", "馬上執行所有巨集", "轉寄給所有同事", why="巨集可能被用來做壞事，要小心。"),
    ]),

    L("H07", "綜合練習：從開機到關機完成一份報表", 30, "第 1、12、14 章", [
        "從開機、開啟 Excel 到建立表格，一氣呵成", "用 SUM 加總、設定標題格式、插入圖表", "存檔、關閉 Excel 並正確關機"], [
        E("完整的工作流程", "實際工作時，順序通常是：開機 → 開啟 Excel → 開新檔或開舊檔 → 輸入資料 → 計算 → 美化 → 畫圖表 → 存檔 → 關閉 → 關機。這一課把前面學過的串起來，從頭做一次。", mark="hw:power", setup={"scene": "off"}),
        E("先存檔再關閉", "做完一定要記得存檔。第一次存檔要取檔名；開舊檔修改後按 Ctrl＋S 會直接存回原本的檔案。關閉時如果 Excel 問「要儲存嗎？」，代表還有沒存的修改。"),
        E("小提醒", "每做完一個段落就按一次 Ctrl＋S，萬一當機也不怕。關機要從「開始」→ 電源 →「關機」，不要直接按電源鍵。", mark="qa:save", setup=book([SALES])),
    ], [
        X("t1", "開機做一張「{{b.file}}」小帳單", "電腦是關著的。請：\n1. 開機進入桌面，開啟 Excel 的**空白活頁簿**\n2. 輸入下面的資料，並在 **B4** 用 **SUM** 算出合計\n\n| | A | B |\n|---|---|---|\n| 1 | {{b.h}} | 金額 |\n| 2 | {{b.a2}} | {{b.b2}} |\n| 3 | {{b.a3}} | {{b.b3}} |\n| 4 | 合計 | （SUM） |\n\n3. 存成「**{{b.file}}**」，關閉 Excel，再把電腦關機", [
            S("按電源鍵開機", check={"scene": "boot|lock|desk"}, play=[click("hw:power")], where="主機（或筆電鍵盤右上角）有 ⏻ 符號的按鈕。"),
            S("在鎖定畫面按一下，進入桌面", check={"scene": "desk"}, play=[{"do": "wait", "check": {"scene": "lock"}}, click("lock")]),
            S("開啟 Excel", check={"scene": "xlstart|excel"}, play=[{"do": "dblclick", "t": "desk:excel"}], where="桌面上的綠色 X 圖示連按兩下，或從「開始」、工作列開啟。"),
            S("按「空白活頁簿」", check={"scene": "excel"}, play=[click("xl:blank")]),
            typ("A1", "{{b.h}}"),
            typ("B1", "金額"),
            typ("A2", "{{b.a2}}"),
            typ("B2", "{{b.b2}}"),
            typ("A3", "{{b.a3}}"),
            typ("B3", "{{b.b3}}"),
            typ("A4", "合計"),
            typ("B4", "=SUM(B2:B3)", check={"cells": {"B4": {"f": "SUM", "calc": "SUM(B2:B3)"}}}, say="在 B4 用 SUM 算出合計", where="點 B4，輸入 =SUM(B2:B3) 按 Enter；也可以按「自動加總」Σ。"),
            S("按 Ctrl＋S，存成「{{b.file}}」", check={"saved": True, "file": "{{b.file}}"}, play=[key("ctrl+s"), write("bs:name", "{{b.file}}"), click("bs:dosave")],
              where="Ctrl＋S → 檔案名稱輸入「{{b.file}}」→ 按「儲存」。"),
            S("關閉 Excel", check={"scene": "desk"}, play=[click("xl:close")], where="視窗最右上角的 ✕。"),
            S("開始 → 電源 → 關機", check={"scene": "shut|off"}, play=[click("tb:start"), click("start:power"), click("power:shutdown")]),
        ], ["電源鍵有 ⏻ 符號。", "SUM 可以加總一個範圍。", "第一次存檔要取檔名。", "關機從「開始」→ 電源。"],
          params={"b": BILLS, "dev": ["pc", "laptop"]}, setup={"scene": "off", "device": "{{dev}}"}),
        X("t2", "開啟「{{f.file}}」，完成合計、標題與圖表", "桌面已經開好。請：\n1. 開啟 Excel，從「最近」打開「**{{f.file}}**」\n2. 在 **{{f.tot}}** 用 SUM 算出合計\n3. 標題列 **{{f.head}}** 設成**粗體**、填滿**{{col.name}}**\n4. 選 **{{f.src}}** 插入**{{c.name}}**\n5. 存檔、關閉 Excel、關機", [
            S("開啟 Excel", check={"scene": "xlstart|excel"}, play=[click("tb:excel")], where="工作列上的綠色 X，或桌面圖示連按兩下。"),
            S("從「最近」開啟「{{f.file}}」", check={"scene": "excel", "file": "{{f.file}}"}, play=[click("xl:recent:{{f.file}}.xlsx")], where="開始畫面下方「最近」清單。"),
            typ("{{f.tot}}", "={{f.fx}}", check={"cells": {"{{f.tot}}": {"f": "SUM", "calc": "{{f.fx}}"}}}, say="在 {{f.tot}} 用 SUM 算出合計", where="點 {{f.tot}}，輸入 ={{f.fx}} 按 Enter。"),
            sel("{{f.head}}"),
            S("按「粗體」", check={"ranges": {"{{f.head}}": {"b": True}}}, play=[click("rb:bold")], where="「常用」→「字型」區的 B，或 Ctrl＋B。"),
            S("填滿「{{col.name}}」", check={"ranges": {"{{f.head}}": {"b": True, "fill": "{{col.k}}"}}}, play=[click("rb:fill:menu"), click("color:{{col.k}}")], where="油漆桶旁邊的 ▾。"),
            sel("{{f.src}}"),
            S("「插入」→「{{c.name}}」", check={"chart": {"type": "{{c.k}}", "src": "{{f.src}}"}}, play=[tab("insert"), click("rb:chart:{{c.k}}")], where="「插入」→「圖表」區。"),
            S("按 Ctrl＋S 存檔", check={"saved": True, "file": "{{f.file}}"}, play=[key("ctrl+s")], where="這個檔案已經有檔名，按 Ctrl＋S 就會直接存回去。"),
            S("關閉 Excel", check={"scene": "desk"}, play=[click("xl:close")]),
            S("開始 → 電源 → 關機", check={"scene": "shut|off"}, play=[click("tb:start"), click("start:power"), click("power:shutdown")]),
        ], ["最近的檔案在 Excel 開始畫面。", "SUM 加總、Ctrl＋B 粗體。", "圖表在「插入」索引標籤。", "存檔後再關閉、關機。"],
          params={"f": [
              {"file": "一月家計", "tot": "C7", "fx": "SUM(C2:C6)", "head": "A1:C1", "src": "A1:C6",
               "data": [["日期", "項目", "支出"], ["1/3", "超市", 1850], ["1/8", "水電", 2300], ["1/12", "加油", 1200], ["1/15", "聚餐", 1680], ["1/26", "網路", 999], [None, "合計", None]]},
              {"file": "社團收入", "tot": "C6", "fx": "SUM(C2:C5)", "head": "A1:C1", "src": "A1:C5",
               "data": [["月份", "來源", "金額"], ["一月", "社費", 6000], ["二月", "義賣", 3200], ["三月", "贊助", 5000], ["四月", "社費", 4500], [None, "合計", None]]}],
              "col": COLORS[:2], "c": [{"k": "column", "name": "直條圖"}, {"k": "pie", "name": "圓形圖"}]},
          setup={"scene": "desk", "files": {"{{f.file}}.xlsx": {"scene": "excel", "sheets": [{"name": "工作表1", "data": "{{f.data}}"}]}}}),
    ], [
        Q("完成報表的正確順序是？", "輸入資料 → 計算 → 美化 → 存檔 → 關閉", "關閉 → 存檔 → 輸入資料", "存檔 → 關機 → 輸入資料", why="先完成內容，最後存檔再關閉。"),
        Q("開舊檔修改後按 Ctrl＋S 會怎樣？", "直接存回原本的檔案", "一定會出現另存新檔", "檔案被刪除", why="已經有檔名的檔案，Ctrl＋S 會直接覆蓋儲存。"),
        Q("工作做完，正確的結束方式是？", "存檔 → 關閉 Excel → 開始 → 電源 → 關機", "直接長按電源鍵", "直接拔插頭", why="正確關機才不會讓檔案損壞。"),
    ]),
]

PART = ("H", "H_print.json", "🖨️", "第八篇：列印、保護與巨集", "版面設定、頁首頁尾、列印與 PDF、保護工作表、錄製與執行巨集，以及從開機到關機的綜合練習", H)
