"""產生課程資料 assets/course/*.json（電腦版、線上版、手機版、MCP 共用）。

課程主題參考《Excel 入門到完整學習》的章節安排與 Excel 教學影片播放清單的主題；
講解文字、示範與題目全部自己用繁體中文（台灣用語）原創撰寫，不抄書。

課程內容在 tools/course/part_a.py … part_h.py（每篇一個檔），共用的小工具與虛擬範例資料在 tools/course/common.py。
用法：python tools/build_course.py      （改完內容後執行，會覆寫 assets/course/）
檢查：python tools/check_course.py；node tests/run_verify.js [課號前綴]（在看不見的虛擬 Excel 上自動做一遍）
格式說明見 docs/課程格式.md。
"""
import importlib
import json
import os
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(HERE, "tools"))
OUT = os.path.join(HERE, "assets", "course")
PART_MODULES = ["part_a", "part_b", "part_c", "part_d", "part_e", "part_f", "part_g", "part_h"]


def expand_params(ex):
    """pairs：成對的參數要一起變化，不做交叉組合 → 合併成一個物件參數；flatten：物件參數的欄位直接當頂層變數用。"""
    params = ex.get("params") or {}
    pairs = ex.pop("pairs", None)
    if pairs:
        for group in pairs:
            vals = list(zip(*[params[k] for k in group]))
            key = "_" + "_".join(group)
            params[key] = [dict(zip(group, v)) for v in vals]
            for k in group:
                del params[k]
            ex.setdefault("alias", {}).update({k: key + "." + k for k in group})
    fl = ex.pop("flatten", None)
    if fl:
        ex.setdefault("alias", {})
        for k in params[fl][0]:
            ex["alias"][k] = fl + "." + k
    ex["params"] = params
    return ex


def load_parts(only=None):
    parts = []
    for name in PART_MODULES:
        if only and name[-1].upper() not in only:
            continue
        try:
            mod = importlib.import_module("course." + name)
        except ModuleNotFoundError as e:
            if e.name == "course." + name:
                continue
            raise
        parts.append(mod.PART)
    return parts


def write_json(path, data, indent):
    tmp = path + ".tmp%d" % os.getpid()
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=indent)
    os.replace(tmp, path)


def main():
    """python tools/build_course.py [--only B,D]（--only：只產生這幾篇，其他篇的檔案與目錄保持不動）"""
    only = None
    if "--only" in sys.argv:
        only = set(sys.argv[sys.argv.index("--only") + 1].upper().replace(" ", "").split(","))
    os.makedirs(OUT, exist_ok=True)
    idx_path = os.path.join(OUT, "index.json")
    entries = {}
    if only and os.path.exists(idx_path):
        with open(idx_path, encoding="utf-8") as f:
            entries = {p["id"]: p for p in json.load(f)["parts"]}
    total = 0
    keep = set()
    for pid, fname, icon, title, desc, lessons in load_parts(only):
        for Ls in lessons:
            Ls["exercises"] = [expand_params(x) for x in Ls["exercises"]]
        entries[pid] = {"id": pid, "file": fname, "icon": icon, "title": title, "desc": desc}
        write_json(os.path.join(OUT, fname), {"part": pid, "lessons": lessons}, 1)
        keep.add(fname)
        total += len(lessons)
    write_json(idx_path, {"parts": [entries[k] for k in sorted(entries)]}, 2)
    if not only:
        for fn in os.listdir(OUT):
            if fn.endswith(".json") and fn != "index.json" and fn not in keep:
                os.remove(os.path.join(OUT, fn))
    print("課程：%d 篇、%d 課（這次產生）" % (len(keep), total))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()
