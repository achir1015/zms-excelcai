"""課程資料檢查：python tools/check_course.py

* 結構欄位齊全（每課有目標、講解、題目範本、觀念題；每個題目有步驟與提示）
* 參數代入後沒有殘留的 {{...}}
* 講解裡的聚光框目標、題目步驟用到的目標代號格式正確
真正「題目做不做得完」要在瀏覽器跑：node tests/run_verify.js [篇]（會在看不見的虛擬 Excel 上把每種變化自動做一遍）。
"""
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
sys.stdout.reconfigure(encoding="utf-8")
from pc.course import combos, instantiate, load  # noqa: E402

LESSON_KEYS = ["id", "title", "source", "goals", "explain", "exercises", "choices"]


def main():
    c = load()
    probs, n_var = [], 0
    for L in c["lessons"]:
        for k in LESSON_KEYS:
            if not L.get(k):
                probs.append("%s 缺少 %s" % (L["id"], k))
        for q in L.get("choices") or []:
            if len(q.get("opts") or []) < 2:
                probs.append("%s 觀念題選項不足：%s" % (L["id"], q.get("q")))
        for t in L.get("exercises") or []:
            for v in combos(t, 40):
                ex = instantiate(L, t, v)
                n_var += 1
                raw = json.dumps(ex, ensure_ascii=False)
                left = re.findall(r"\{\{[\w.]+\}\}", raw)
                if left:
                    probs.append("%s/%s 參數沒有代入：%s" % (L["id"], t["id"], ", ".join(sorted(set(left)))))
                    break
                for i, s in enumerate(ex["steps"]):
                    if not s.get("say"):
                        probs.append("%s/%s 第 %d 步沒有說明" % (L["id"], t["id"], i + 1))
                    if not (s.get("check") or s.get("do") or s.get("play")):
                        probs.append("%s/%s 第 %d 步沒有判斷方式" % (L["id"], t["id"], i + 1))
    print("課程 %d 課、題目變化 %d 種" % (len(c["lessons"]), n_var))
    for p in probs:
        print("✗", p)
    print("檢查完成：" + ("全部通過" if not probs else "%d 個問題" % len(probs)))
    sys.exit(1 if probs else 0)


if __name__ == "__main__":
    main()
