"""Excel MCP 出題伺服器（stdio，JSON-RPC 2.0）。

讓 Claude Desktop、Claude Code 等 MCP 用戶端當學員的家教：看講解與示範步驟、出題（內建題目變化，不會一直考同一題，
出好的題目會出現在桌面版的「上課 → 實作測驗」，學員在虛擬 Excel 上親手操作）、查學員最近的操作錯誤（公式錯誤、輸入到錯的儲存格…）、
給「提示」（不給完整步驟、不給完整公式）、查函數說明、出觀念題並批改、看學習進度。學習紀錄寫進同一個資料庫。

用戶端設定範例（Claude Desktop 的 claude_desktop_config.json）：
  "mcpServers": { "excel-cai": { "command": "C:\\\\Users\\\\你\\\\AppData\\\\Local\\\\Programs\\\\ZMSExcelCAI\\\\ZMSExcelCAI.exe",
                                   "args": ["--mcp", "--user", "你的帳號"] } }
（從原始碼執行：command 改成 .venv 的 python，args ["main.py", "--mcp", "--user", "帳號"]）
"""
import io
import json
import sys
import threading

import random

from . import APP_NAME, APP_VERSION, course

PROTOCOL = "2025-06-18"

TOOLS = [
    {"name": "list_lessons", "description": "列出 Excel 學習 CAI 的課程目錄（8 篇）與這位學員每一課的狀態（已通過／學習中／未解鎖）。",
     "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
    {"name": "get_lesson", "description": "取得一課的學習目標、講解，以及示範的操作步驟（上課第一步：先講解、示範，再出題）。",
     "inputSchema": {"type": "object", "properties": {"lesson_id": {"type": "string", "description": "課程代號，例如 A01、B05"}},
                     "required": ["lesson_id"], "additionalProperties": False}},
    {"name": "new_exercise", "description": "替學員出一道這一課的實作題（從題目範本挑學員還沒做過的變化）。題目會出現在桌面版「上課 → 實作測驗」，由學員在虛擬 Excel 上親手操作；回傳題目說明與步驟數，不含操作答案。",
     "inputSchema": {"type": "object", "properties": {"lesson_id": {"type": "string"}},
                     "required": ["lesson_id"], "additionalProperties": False}},
    {"name": "get_hint", "description": "取得這道題第 step 步的提示（level 1 說這一步要做什麼、2 給位置）。AI 助秘只能給提示，不能一次給完整步驟或替學員操作。",
     "inputSchema": {"type": "object", "properties": {"exercise_id": {"type": "integer"}, "step": {"type": "integer", "description": "第幾步，從 1 開始"},
                                                      "level": {"type": "integer", "description": "1 或 2"}},
                     "required": ["exercise_id", "step"], "additionalProperties": False}},
    {"name": "recent_mistakes", "description": "學員最近的操作錯誤（例如公式少了等號、函數打錯出現 #NAME?、範圍選錯、輸入到錯的儲存格、少了 $ 絕對參照）與已收到的提示，方便針對錯誤輔導。",
     "inputSchema": {"type": "object", "properties": {"lesson_id": {"type": "string"}, "limit": {"type": "integer"}}, "additionalProperties": False}},
    {"name": "concept_quiz", "description": "出這一課的觀念選擇題（選項已打亂，不含答案）。學員回答後用 check_concept 批改。",
     "inputSchema": {"type": "object", "properties": {"lesson_id": {"type": "string"}, "count": {"type": "integer"}},
                     "required": ["lesson_id"], "additionalProperties": False}},
    {"name": "check_concept", "description": "批改觀念題：answers 依序填學員選的選項文字。回傳對錯與說明（記錄在學習紀錄）。",
     "inputSchema": {"type": "object", "properties": {"lesson_id": {"type": "string"}, "questions": {"type": "array", "items": {"type": "string"}},
                                                      "answers": {"type": "array", "items": {"type": "string"}}},
                     "required": ["lesson_id", "questions", "answers"], "additionalProperties": False}},
    {"name": "function_help", "description": "查 Excel 函數的語法與用途（例如 VLOOKUP、SUMIF、IF），用來向學員解釋觀念；回答時不要直接寫出這一題的完整公式。",
     "inputSchema": {"type": "object", "properties": {"name": {"type": "string", "description": "函數名稱，例如 SUMIF；空白＝列出全部"}}, "additionalProperties": False}},
    {"name": "my_progress", "description": "學員的學習進度：通過幾課、總上課時間、發問與操作錯誤次數、最近上課時間。",
     "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False}},
]

INSTRUCTIONS = ("你是「AI CAI 助秘」，用繁體中文（台灣用語）有耐心地教學員使用 Excel。上課流程：get_lesson 講解與示範步驟 → "
                "new_exercise 出題（學員在桌面版的虛擬 Excel 上親手操作）→ 卡住時用 get_hint、recent_mistakes、function_help 給提示 → concept_quiz／check_concept 觀念題。"
                "只能給提示，一次只提示一步，不可以替學員操作、不可以直接給完整公式或一次列出全部答案步驟。")


class Ctx:
    def __init__(self, uid):
        from .core import Base
        from .server import STATE, start_database
        start_database()
        if not STATE["ready"]:
            raise RuntimeError(STATE["error"] or "資料庫啟動失敗")
        self.state = STATE
        self.biz = Base(STATE["db"])
        u = STATE["db"].row("SELECT * FROM sys_user WHERE uid=%s AND active=1", (uid,))
        if not u:
            raise RuntimeError("找不到帳號 %s（請在 --user 後面填桌面版的帳號）" % uid)
        self.biz.user = u
        self.biz.perms = {r["func"]: r["lvl"] for r in STATE["db"].rows(
            "SELECT func, lvl FROM sys_user_perm WHERE uid=%s", (uid,))}
        self.sessions = {}

    def sid(self, lid):
        if lid not in self.sessions:
            self.sessions[lid] = self.biz.lesson_open(lid)["session_id"]
        return self.sessions[lid]


def _text(obj):
    return {"content": [{"type": "text", "text": obj if isinstance(obj, str) else json.dumps(obj, ensure_ascii=False, indent=1)}]}


_FN = {}


def function_table():
    """函數說明表：直接讀虛擬 Excel 的 js/excel/core.js（FN_HELP），兩邊不會不一致。"""
    if not _FN:
        import os
        import re
        here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        p = os.path.join(getattr(sys, "_MEIPASS", here), "js", "excel", "core.js")
        if not os.path.exists(p):
            p = os.path.join(here, "js", "excel", "core.js")
        with open(p, encoding="utf-8") as f:
            src = f.read()
        block = src[src.index("const FN_HELP = {"):src.index("Excel.FN_HELP")]
        for m in re.finditer(r"'?([A-Z][A-Z0-9.]*)'?: \['([^']*)', '([^']*)'\]", block):
            _FN[m.group(1)] = (m.group(2), m.group(3))
    return _FN


def call_tool(ctx, name, a):
    b = ctx.biz
    if name == "list_lessons":
        prog = b.progress()
        c = course.load()
        out, prev_ok = [], True
        for L in c["lessons"]:
            st = (prog.get(L["id"]) or {}).get("status")
            out.append({"id": L["id"], "title": L["title"],
                        "status": "已通過" if st == "passed" else ("學習中" if st else ("可以上" if prev_ok else "未解鎖"))})
            prev_ok = st == "passed"
        return _text(out)
    if name == "get_lesson":
        L = course.lesson(a.get("lesson_id"))
        if not L:
            return _text("找不到這一課")
        sid = ctx.sid(L["id"])
        b.event(sid, L["id"], "explain", "MCP：取得講解")
        demo = []
        for t in L.get("exercises") or []:
            v = {k: vals[0] for k, vals in (t.get("params") or {}).items()}
            ex = course.instantiate(L, t, v)
            demo.append({"title": ex["title"], "steps": [s_["say"] for s_ in ex["steps"]]})
        return _text({"id": L["id"], "title": L["title"], "source": L.get("source"), "goals": L.get("goals"),
                      "explain": [{"h": e["h"], "p": e["p"]} for e in L.get("explain") or []], "demo": demo})
    if name == "new_exercise":
        L = course.lesson(a.get("lesson_id"))
        if not L:
            return _text("找不到這一課")
        sid = ctx.sid(L["id"])
        ex = course.pick_exercise(L, b.used_variants(L["id"]))
        eid = b.exercise_new(L["id"], ex)
        b.draft_save(L["id"], "quiz", 0, eid, "{}", [{"role": "sys", "text": "新題目（MCP 出題）：" + ex["title"]}])
        b.event(sid, L["id"], "quiz", "MCP 出題：" + ex["title"])
        return _text({"exercise_id": eid, "title": ex["title"], "prompt": ex["prompt"], "steps": len(ex["steps"]),
                      "note": "請學員打開桌面版「上課」→ " + L["id"] + " →「③ 實作測驗」，就會看到這一題並在虛擬 Excel 上操作。"})
    if name == "get_hint":
        ex = b.exercise_get(a.get("exercise_id"))
        if not ex:
            return _text("找不到這道題目")
        steps = ex.get("steps") or []
        i = max(1, min(len(steps), int(a.get("step") or 1)))
        s_ = steps[i - 1]
        lv = 2 if int(a.get("level") or 1) >= 2 else 1
        h = ("第 %d 步要做的是：%s" % (i, s_["say"])) if lv == 1 else ("位置提示：" + (s_.get("where") or s_["say"]))
        b.event(ctx.sid(ex["lesson"]), ex["lesson"], "hint", "MCP 提示（第 %d 步）：%s" % (i, h))
        return _text({"step": i, "of": len(steps), "level": lv, "hint": h})
    if name == "recent_mistakes":
        rows = b.events(lesson=a.get("lesson_id") or "", kinds=["error", "hint"], limit=int(a.get("limit") or 12))
        return _text([{"at": str(r["at"]), "lesson": r["lesson"], "kind": "操作錯誤" if r["kind"] == "error" else "提示", "content": r["content"]} for r in rows])
    if name == "concept_quiz":
        L = course.lesson(a.get("lesson_id"))
        if not L:
            return _text("找不到這一課")
        qs = random.sample(L.get("choices") or [], min(int(a.get("count") or 2), len(L.get("choices") or [])))
        return _text([{"q": q["q"], "options": random.sample(q["opts"], len(q["opts"]))} for q in qs])
    if name == "check_concept":
        L = course.lesson(a.get("lesson_id"))
        if not L:
            return _text("找不到這一課")
        bank = {q["q"]: q for q in L.get("choices") or []}
        res, ok = [], 0
        for q, ans in zip(a.get("questions") or [], a.get("answers") or []):
            item = bank.get(q)
            if not item:
                res.append({"q": q, "result": "找不到這題"})
                continue
            right = ans.strip() == item["opts"][0]
            ok += right
            res.append({"q": q, "correct": right, "why": item.get("why") or ("正確答案：" + item["opts"][0] if not right else "")})
        b.event(ctx.sid(L["id"]), L["id"], "submit" if ok == len(res) else "error", "MCP 觀念題：%d／%d 答對" % (ok, len(res)))
        return _text({"ok": ok, "total": len(res), "detail": res})
    if name == "function_help":
        fns = function_table()
        n = (a.get("name") or "").strip().upper()
        if not n:
            return _text([{"name": k, "use": v[1]} for k, v in fns.items()])
        if n not in fns:
            return _text("虛擬 Excel 沒有這個函數：%s（可以不帶名稱呼叫，列出全部支援的函數）" % n)
        return _text({"name": n, "syntax": fns[n][0], "use": fns[n][1]})
    if name == "my_progress":
        s = b.summary()
        passed = sum(1 for v in s["progress"].values() if v["status"] == "passed")
        return _text({"name": s["user"]["name"], "passed": passed, "total": len(course.load()["lessons"]),
                      "minutes": s["seconds"] // 60, "asks": s["counts"].get("ask", 0),
                      "errors": s["counts"].get("error", 0), "last": s["last"]})
    raise ValueError("沒有這個工具：" + name)


def main():
    uid = ""
    if "--user" in sys.argv:
        i = sys.argv.index("--user")
        uid = sys.argv[i + 1] if len(sys.argv) > i + 1 else ""
    # MCP 規定 UTF-8：安裝版在中文 Windows 預設是 cp950（Big5），中文會變亂碼，一定要改
    stdin = io.TextIOWrapper(sys.stdin.buffer, encoding="utf-8", errors="replace")
    out = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", newline="\n")
    try:
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    sys.stdout = sys.stderr                     # 任何 print 都不可以混進 MCP 的通訊
    lock = threading.Lock()
    ctx = {"v": None, "err": ""}

    def send(msg):
        with lock:
            out.write(json.dumps(msg, ensure_ascii=False) + "\n")
            out.flush()

    def get_ctx():
        if ctx["v"] is None:
            from .settings import Settings
            u = uid or Settings.load().last_user
            ctx["v"] = Ctx(u)
        return ctx["v"]

    for line in stdin:
        line = line.strip()
        if not line:
            continue
        try:
            m = json.loads(line)
        except ValueError:
            continue
        mid, method, p = m.get("id"), m.get("method"), m.get("params") or {}
        if mid is None:
            continue                            # 通知（notifications/initialized 等）不用回
        try:
            if method == "initialize":
                res = {"protocolVersion": p.get("protocolVersion") or PROTOCOL,
                       "capabilities": {"tools": {}}, "instructions": INSTRUCTIONS,
                       "serverInfo": {"name": "zms-excelcai", "title": APP_NAME, "version": APP_VERSION}}
            elif method == "ping":
                res = {}
            elif method == "tools/list":
                res = {"tools": TOOLS}
            elif method == "tools/call":
                try:
                    res = call_tool(get_ctx(), p.get("name"), p.get("arguments") or {})
                except Exception as e:          # 工具錯誤回給 AI 看，不是通訊錯誤
                    res = dict(_text("錯誤：%s" % e), isError=True)
            else:
                send({"jsonrpc": "2.0", "id": mid, "error": {"code": -32601, "message": "沒有這個方法：%s" % method}})
                continue
            send({"jsonrpc": "2.0", "id": mid, "result": res})
        except Exception as e:
            send({"jsonrpc": "2.0", "id": mid, "error": {"code": -32603, "message": str(e)}})
    from .server import stop_database
    stop_database()
