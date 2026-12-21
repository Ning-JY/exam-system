#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""考试系统本地测试：单元测试（组卷/阅卷）+ 全流程 API 测试。"""
import io
import json
import os
import subprocess
import sys
import time
import urllib.request
import urllib.error
import http.cookiejar

TESTDIR = "/tmp/exam-test"
DB = os.path.join(TESTDIR, "exam.db")
PORT = 8901
BASE = "http://127.0.0.1:%d" % PORT

os.makedirs(TESTDIR, exist_ok=True)
for f in (DB, DB + ".secret"):
    if os.path.exists(f):
        os.remove(f)

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "app"))
os.environ["EXAM_DB"] = DB
os.environ["EXAM_ADMIN_PASSWORD"] = "test-admin-password"
import server  # noqa: E402

fails = []
def check(name, cond, extra=""):
    print(("PASS " if cond else "FAIL ") + name + ((" | " + str(extra)) if extra and not cond else ""))
    if not cond:
        fails.append(name)

# ---------------- 单元测试 ----------------
server.SECRET = server.get_secret()
server.init_db()
conn = server.db()
cat_id = conn.execute("SELECT id FROM categories WHERE name LIKE '安全培训%'").fetchone()["id"]
rules = [{"category_id": cat_id, "type": "", "difficulty": 0, "count": 6, "score": 10}]
client, full = server.build_paper(conn, rules)
check("组卷抽题数", len(client) == 6 and len(full) == 6, len(client))
check("客户端卷面不含答案", all("answer" not in c for c in client))
answers = {str(f["qid"]): f["answer"] for f in full}
score, detail = server.grade_attempt(full, answers)
check("全对满分", score == 60, score)
wrong = {}
for f in full:
    if f["type"] in ("single",):
        wrong[str(f["qid"])] = "A" if f["answer"] != "A" else "B"
    elif f["type"] == "multi":
        wrong[str(f["qid"])] = "A"
    elif f["type"] == "judge":
        wrong[str(f["qid"])] = "false" if f["answer"] == "true" else "true"
    else:
        wrong[str(f["qid"])] = "乱填的答案"
score2, _ = server.grade_attempt(full, wrong)
check("全错零分", score2 == 0, score2)
score3, _ = server.grade_attempt(full, {})
check("空白零分", score3 == 0, score3)
# 填空宽容：空格/大小写
blank_q = next(f for f in full if f["type"] == "blank")
s, d = server.grade_attempt([blank_q], {str(blank_q["qid"]): " 预防为主 "})
check("填空去空格判对", s == blank_q["score"], s)
try:
    server.build_paper(conn, [{"category_id": cat_id, "type": "", "difficulty": 0,
                               "count": 99, "score": 1}])
    check("题库不足报错", False)
except ValueError:
    check("题库不足报错", True)
conn.close()

# ---------------- API 全流程 ----------------
env = dict(os.environ, EXAM_DB=DB, PORT=str(PORT))
proc = subprocess.Popen([sys.executable, os.path.join("app", "server.py")],
                        cwd=os.path.dirname(os.path.abspath(__file__)),
                        env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
def wait_health():
    for _ in range(50):
        try:
            with urllib.request.urlopen(BASE + "/health", timeout=2) as r:
                return r.status == 200
        except Exception:
            time.sleep(0.2)
    return False

class Client:
    def __init__(self):
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.HTTPCookieProcessor(self.cj))
    def call(self, method, path, body=None, raw=None):
        data = raw
        headers = {}
        if body is not None:
            data = json.dumps(body).encode()
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(BASE + path, data=data, headers=headers, method=method)
        try:
            with self.opener.open(req, timeout=10) as r:
                payload = r.read()
                if path.endswith(("template", "export", "export-scores")):
                    return r.status, payload
                return r.status, json.loads(payload.decode())
        except urllib.error.HTTPError as e:
            payload = e.read()
            try:
                return e.code, json.loads(payload.decode())
            except Exception:
                return e.code, payload

try:
    check("服务启动", wait_health())
    admin = Client()
    st, r = admin.call("POST", "/api/login", {"username": "admin", "password": "test-admin-password"})
    check("管理员登录", st == 200 and r.get("role") == "admin", r)
    st, r = admin.call("POST", "/api/login", {"username": "admin", "password": "wrong"})
    check("错误密码拒绝", st == 401, st)

    st, cats = admin.call("GET", "/api/categories")
    sample_cat = next(c for c in cats["rows"] if "示例" in c["name"])
    check("示例分类 6 题", sample_cat["cnt"] == 6, sample_cat)

    st, r = admin.call("POST", "/api/questions", {
        "category_id": sample_cat["id"], "type": "单选", "stem": "测试题：1+1=？",
        "options": [{"text": "1"}, {"text": "2"}], "answer": "B",
        "explanation": "基础算术", "difficulty": 1})
    check("新增题目", st == 200, r)

    # Excel 导入：3 好 1 坏
    import openpyxl, base64
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["分类", "题型", "难度", "题干", "选项A", "选项B", "选项C", "选项D",
               "选项E", "选项F", "正确答案", "解析"])
    ws.append(["导入分类", "单选", "易", "导入单选1", "甲", "乙", "", "", "", "", "A", ""])
    ws.append(["导入分类", "判断", "中", "导入判断1", "", "", "", "", "", "", "对", ""])
    ws.append(["导入分类", "填空", "难", "导入填空1：____", "", "", "", "", "", "", "答案一|答案二", ""])
    ws.append(["导入分类", "单选", "易", "坏行", "甲", "乙", "", "", "", "", "Z", ""])
    buf = io.BytesIO(); wb.save(buf)
    st, r = admin.call("POST", "/api/questions/import",
                       {"data": base64.b64encode(buf.getvalue()).decode()})
    check("Excel导入3道", st == 200 and r.get("imported") == 3, r)
    check("Excel导入坏行报告", st == 200 and len(r.get("errors", [])) == 1
          and r["errors"][0]["row"] == 5, r)

    st, r = admin.call("GET", "/api/questions/template")
    check("题库模板下载", st == 200 and r[:2] == b"PK", st)
    st, r = admin.call("GET", "/api/questions/export")
    check("题库导出", st == 200 and r[:2] == b"PK", st)

    st, r = admin.call("POST", "/api/users", {"username": "emp1", "name": "员工一",
                                              "dept": "生产部", "password": "123456"})
    check("新增员工", st == 200, r)
    st, r = admin.call("POST", "/api/users", {"username": "emp1", "name": "x",
                                              "dept": "", "password": "123456"})
    check("重复用户名拒绝", st == 400, st)

    # 建考试：示例分类抽 6 题（此时该分类共 7 题）
    st, r = admin.call("POST", "/api/exams", {
        "title": "流程测试考试", "duration_min": 30, "pass_score": 30,
        "allow_retake": False, "show_answer": True,
        "rules": [{"category_id": sample_cat["id"], "type": "", "difficulty": 0,
                   "count": 6, "score": 10}]})
    check("新建考试", st == 200, r)
    st, exams = admin.call("GET", "/api/exams")
    exam = next(e for e in exams["rows"] if e["title"] == "流程测试考试")
    check("考试满分60", exam["total_score"] == 60, exam["total_score"])
    st, r = admin.call("POST", "/api/exams/%d/publish" % exam["id"], {"publish": True})
    check("发布考试", st == 200, r)

    emp = Client()
    st, r = emp.call("POST", "/api/login", {"username": "emp1", "password": "123456"})
    check("员工登录", st == 200 and r.get("role") == "employee", r)
    st, mine = emp.call("GET", "/api/my/exams")
    row = next(x for x in mine["rows"] if x["id"] == exam["id"])
    check("员工看到考试且开放", row["state"] == "open", row)
    st, r = emp.call("POST", "/api/exams/%d/start" % exam["id"], {})
    check("开始考试", st == 200 and r.get("attempt_id"), r)
    aid = r["attempt_id"]
    st, att = emp.call("GET", "/api/attempts/%d" % aid)
    check("卷面6题", st == 200 and len(att["paper"]) == 6, att.get("status"))
    check("卷面无答案字段", all("answer" not in q for q in att["paper"]))
    answers = {}
    for q in att["paper"]:
        if q["type"] == "blank":
            answers[str(q["qid"])] = "预防为主"
        elif q["type"] == "judge":
            answers[str(q["qid"])] = "false"
        elif q["type"] == "single":
            answers[str(q["qid"])] = "A"
        else:
            answers[str(q["qid"])] = "AB"
    st, r = emp.call("POST", "/api/attempts/%d/save" % aid, {"answers": answers})
    check("保存答案", st == 200, r)
    st, att2 = emp.call("GET", "/api/attempts/%d" % aid)
    check("答案已保存可续考", att2["answers"] == answers, att2.get("answers"))
    st, r = emp.call("POST", "/api/attempts/%d/submit" % aid, {})
    check("交卷出分", st == 200 and r.get("score") is not None, r)
    api_score = r["score"]
    st, rev = emp.call("GET", "/api/attempts/%d/review" % aid)
    gained = sum(i["gained"] for i in rev["items"])
    check("回顾得分与总分一致", abs(gained - api_score) < 1e-9, (gained, api_score))
    check("回顾含正确答案与解析", all("answer" in i for i in rev["items"]))
    st, r = emp.call("POST", "/api/exams/%d/start" % exam["id"], {})
    check("不允许重考被拒", st == 400, st)

    st, stats = admin.call("GET", "/api/exams/%d/stats" % exam["id"])
    check("统计参考人数1", stats["stats"]["participants"] == 1, stats["stats"])
    check("统计每题作答数", all(q["n"] == 1 for q in stats["per_question"]),
          stats["per_question"])
    st, r = admin.call("GET", "/api/exams/%d/export-scores" % exam["id"])
    check("成绩导出", st == 200 and r[:2] == b"PK", st)

    # 名单导入
    wb2 = openpyxl.Workbook(); ws2 = wb2.active
    ws2.append(["用户名", "姓名", "部门", "初始密码"])
    ws2.append(["emp2", "员工二", "仓储部", ""])
    ws2.append(["emp1", "重复", "", ""])
    buf2 = io.BytesIO(); wb2.save(buf2)
    st, r = admin.call("POST", "/api/users/import",
                       {"data": base64.b64encode(buf2.getvalue()).decode()})
    check("名单导入1人+1重复跳过", st == 200 and r.get("imported") == 1
          and len(r.get("errors", [])) == 1, r)

    # ---- 本轮新增：访客匿名 ----
    guest = Client()
    st, r = guest.call("POST", "/api/guest-enter", {"name": "访客甲", "dept": "测试部"})
    check("访客进入", st == 200 and r.get("role") == "guest", r)
    st, r = guest.call("POST", "/api/guest-enter", {"name": "", "dept": ""})
    check("访客无名拒绝", st == 400, st)
    st, mine = guest.call("GET", "/api/my/exams")
    grow = next((x for x in mine["rows"] if x["id"] == exam["id"]), None)
    check("访客看到考试", grow is not None and grow["state"] == "open", grow)
    st, r = guest.call("POST", "/api/exams/%d/start" % exam["id"], {})
    check("访客开考", st == 200 and r.get("attempt_id"), r)
    gaid = r["attempt_id"]
    st, r = guest.call("POST", "/api/attempts/%d/submit" % gaid, {})
    check("访客交卷", st == 200 and r.get("score") is not None, r)
    st, r = guest.call("POST", "/api/change-password", {"old": "x", "new": "123456"})
    check("访客不能改密码", st == 400, st)
    st, stats = admin.call("GET", "/api/exams/%d/stats" % exam["id"])
    check("统计含访客共2人", stats["stats"]["participants"] == 2, stats["stats"])
    check("统计标记访客角色",
          any(a["role"] == "guest" and a["name"] == "访客甲" for a in stats["attempts"]),
          stats["attempts"])
    st, users = admin.call("GET", "/api/users")
    check("员工列表不含访客", all(u["role"] != "guest" for u in users["rows"]))

    # ---- 本轮新增：组卷预览与换题 ----
    st, pv = admin.call("POST", "/api/exams/%d/preview" % exam["id"], {})
    check("组卷预览6题带答案", st == 200 and len(pv.get("items", [])) == 6
          and all("answer" in i and "rule" in i for i in pv["items"]), pv)
    item0 = pv["items"][0]
    st, sw = admin.call("POST", "/api/exams/%d/preview/swap" % exam["id"], {
        "rule": item0["rule"], "score": item0["score"],
        "exclude": [i["qid"] for i in pv["items"]]})
    check("换一题返回新题", st == 200 and sw.get("item", {}).get("qid") not in
          [i["qid"] for i in pv["items"]], sw)
    st, sw2 = admin.call("POST", "/api/exams/%d/preview/swap" % exam["id"], {
        "rule": {"category_id": sample_cat["id"], "type": "judge", "difficulty": 3},
        "score": 10, "exclude": []})
    check("无可换题时报错", st == 400, st)

    # ---- 本轮新增：固定试卷 ----
    st, r = admin.call("POST", "/api/exams", {
        "title": "固定卷测试", "duration_min": 30, "pass_score": 30,
        "allow_retake": True, "show_answer": True, "paper_mode": "fixed",
        "rules": [{"category_id": sample_cat["id"], "type": "", "difficulty": 0,
                   "count": 3, "score": 10}]})
    check("新建固定卷考试", st == 200, r)
    st, exams = admin.call("GET", "/api/exams")
    fexam = next(e for e in exams["rows"] if e["title"] == "固定卷测试")
    check("考试带 paper_mode", fexam.get("paper_mode") == "fixed"
          and fexam.get("has_fixed_paper") is False, fexam.get("paper_mode"))
    st, r = admin.call("POST", "/api/exams/%d/publish" % fexam["id"], {"publish": True})
    check("未组卷不能发布", st == 400, st)
    st, pv2 = admin.call("POST", "/api/exams/%d/preview" % fexam["id"], {})
    check("固定卷预览3题", st == 200 and len(pv2.get("items", [])) == 3, pv2)
    fixed_qids = sorted(i["qid"] for i in pv2["items"])
    st, r = admin.call("POST", "/api/exams/%d/fixed-paper" % fexam["id"], {
        "items": [{"qid": i["qid"], "score": i["score"]} for i in pv2["items"]]})
    check("保存固定试卷", st == 200 and r.get("total_score") == 30, r)
    st, r = admin.call("POST", "/api/exams/%d/publish" % fexam["id"], {"publish": True})
    check("组卷后可发布", st == 200, r)
    emp2 = Client()
    st, r = emp2.call("POST", "/api/login", {"username": "emp2", "password": "123456"})
    check("员工二登录", st == 200, r)
    st, r = emp2.call("POST", "/api/exams/%d/start" % fexam["id"], {})
    check("固定卷开考", st == 200 and r.get("attempt_id"), r)
    st, att3 = emp2.call("GET", "/api/attempts/%d" % r["attempt_id"])
    got_qids = sorted(q["qid"] for q in att3["paper"])
    check("固定卷题目集合一致", got_qids == fixed_qids, (got_qids, fixed_qids))
finally:
    proc.terminate()
    try:
        out = proc.stdout.read().decode() if proc.stdout else ""
    except Exception:
        out = ""

print()
if fails:
    print("失败项：", fails)
    sys.exit(1)
print("全部通过")
