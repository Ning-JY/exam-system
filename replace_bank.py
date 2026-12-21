#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""清空题库并导入新题库（在容器内运行：/app/server.py 同目录，DB=/data/exam.db）。
同名分类保留原 id，避免已有考试组卷规则失效；新文件没有的分类删除。
导入前先在线备份数据库到 /data/。"""
import json
import sqlite3
import sys
from datetime import datetime

sys.path.insert(0, "/app")
import openpyxl
import server

XLSX = "/tmp/bank.xlsx"

wb = openpyxl.load_workbook(XLSX, data_only=True)
ws = wb.active
h = server.Handler.__new__(server.Handler)

rows, errors, fixed = [], [], 0
for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
    if row is None or all(v is None or str(v).strip() == "" for v in row):
        continue
    vals = list(row) + [None] * 12
    cat_name = str(vals[0] or "").strip()
    if not cat_name:
        errors.append((idx, "分类为空"))
        continue
    qtype = vals[1]
    # 多选但只有一个答案字母的，实际是单选，纠正题型
    ans = str(vals[10] or "").strip().upper().replace(",", "").replace("，", "")
    if str(qtype).strip() in ("多选", "multi") and len(ans) == 1 and ans.isalpha():
        qtype = "单选"
        fixed += 1
    opts = [vals[i] for i in range(4, 10)]
    data = {"type": qtype, "difficulty": vals[2], "stem": vals[3],
            "options": [{"text": o} for o in opts if o is not None and str(o).strip()],
            "answer": vals[10], "explanation": vals[11]}
    clean, err = h.validate_question(data)
    if err:
        errors.append((idx, err))
        continue
    rows.append((cat_name, clean))

print("parsed ok=%d fixed_type=%d errors=%s" % (len(rows), fixed, errors[:10]))
if errors:
    print("ABORT: 有坏行，未动数据库")
    sys.exit(1)

conn = server.db()
old_q = conn.execute("SELECT COUNT(*) AS n FROM questions").fetchone()["n"]
old_cats = {r["name"]: r["id"] for r in conn.execute("SELECT * FROM categories").fetchall()}
print("before questions=%d categories=%s" % (old_q, old_cats))

# 备份
ts = datetime.now().strftime("%Y%m%d%H%M%S")
bak_path = "/data/backup-before-replace-%s.db" % ts
bak = sqlite3.connect(bak_path)
conn.backup(bak)
bak.close()
print("backup=%s" % bak_path)

new_cat_names = []
for name, _ in rows:
    if name not in new_cat_names:
        new_cat_names.append(name)

try:
    conn.execute("BEGIN")
    conn.execute("DELETE FROM practice_records")
    conn.execute("DELETE FROM questions")
    # 删除新题库没有的分类，同名保留 id
    for name, cid in old_cats.items():
        if name not in new_cat_names:
            conn.execute("DELETE FROM categories WHERE id=?", (cid,))
    cats = dict(old_cats)
    for name in new_cat_names:
        if name not in cats:
            cur = conn.execute("INSERT INTO categories(name) VALUES(?)", (name,))
            cats[name] = cur.lastrowid
    for cat_name, clean in rows:
        conn.execute(
            "INSERT INTO questions(category_id,type,stem,options,answer,explanation,"
            "difficulty,created_at) VALUES(?,?,?,?,?,?,?,?)",
            (cats[cat_name], clean["type"], clean["stem"],
             json.dumps(clean["options"], ensure_ascii=False), clean["answer"],
             clean["explanation"], clean["difficulty"], server.now_str()))
    conn.commit()
except Exception:
    conn.rollback()
    raise

after = conn.execute(
    "SELECT c.name, COUNT(q.id) AS n FROM categories c"
    " LEFT JOIN questions q ON q.category_id=c.id GROUP BY c.id ORDER BY c.id").fetchall()
total = conn.execute("SELECT COUNT(*) AS n FROM questions").fetchone()["n"]
print("after total=%d" % total)
for r in after:
    print("cat %s = %d" % (r["name"], r["n"]))
conn.close()
print("DONE")
