#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""员工内部考试系统：题库管理 / Excel 批量导入 / 随机组卷 / 自动阅卷 / 成绩统计。
纯 Python 标准库 + openpyxl，SQLite 存储，单文件后端。"""
import base64
import hashlib
import hmac
import io
import json
import os
import random
import re
import secrets
import sqlite3
import sys
import time
from datetime import datetime, timedelta, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, quote

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("EXAM_DB", os.path.join(BASE_DIR, "exam.db"))
PORT = int(os.environ.get("PORT", "8088"))
PBKDF2_ROUNDS = 120000

# ---------------------------------------------------------------- 工具函数

BEIJING = timezone(timedelta(hours=8))

def now_dt():
    """北京时间（不带时区标记，与库里存的时间字符串口径一致）。"""
    return datetime.now(BEIJING).replace(tzinfo=None)

def now_str():
    return now_dt().strftime("%Y-%m-%d %H:%M:%S")

def hash_pw(password, salt=None):
    if salt is None:
        salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"),
                             bytes.fromhex(salt), PBKDF2_ROUNDS)
    return salt, dk.hex()

def check_pw(password, salt, expected_hex):
    _, got = hash_pw(password, salt)
    return hmac.compare_digest(got, expected_hex)

def get_secret():
    path = DB_PATH + ".secret"
    if os.path.exists(path):
        with open(path, "r") as f:
            return f.read().strip()
    s = secrets.token_hex(32)
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w") as f:
        f.write(s)
    return s

SECRET = None  # main() 里初始化

def make_session(user_id):
    payload = "%d.%d" % (user_id, int(time.time()))
    sig = hmac.new(SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
    return payload + "." + sig

def parse_session(token):
    try:
        uid, ts, sig = token.split(".")
        payload = uid + "." + ts
        expect = hmac.new(SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expect):
            return None
        if int(time.time()) - int(ts) > 7 * 24 * 3600:
            return None
        return int(uid)
    except Exception:
        return None

def db():
    # WAL + busy_timeout：多人同时答题保存时写请求排队等待，不再报 database is locked
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON")
    conn.execute("PRAGMA busy_timeout=30000")
    conn.execute("PRAGMA synchronous=NORMAL")
    return conn

def norm_blank(s):
    return re.sub(r"\s+", "", str(s or "")).lower()

def parse_answer_multi(raw):
    """多选答案归一化：'A,C' / 'AC' / 'A、C' -> 'AC'（排序去重）"""
    letters = re.findall(r"[A-Fa-f]", str(raw or ""))
    return "".join(sorted(set(x.upper() for x in letters)))

def parse_answer_judge(raw):
    s = str(raw or "").strip().lower()
    if s in ("true", "t", "1", "对", "正确", "是", "√", "yes", "y"):
        return "true"
    if s in ("false", "f", "0", "错", "错误", "否", "×", "x", "no", "n"):
        return "false"
    return ""

TYPE_NAMES = {"single": "单选", "multi": "多选", "judge": "判断", "blank": "填空"}
TYPE_ALIAS = {}
for _k, _v in TYPE_NAMES.items():
    TYPE_ALIAS[_v] = _k
    TYPE_ALIAS[_k] = _k
TYPE_ALIAS.update({"单选题": "single", "多选题": "multi", "判断题": "judge", "填空题": "blank"})
DIFF_NAMES = {1: "易", 2: "中", 3: "难"}
DIFF_ALIAS = {"易": 1, "简单": 1, "容易": 1, "中": 2, "中等": 2, "难": 3, "困难": 3,
              "1": 1, "2": 2, "3": 3}

# ---------------------------------------------------------------- 建表与种子

SCHEMA = """
CREATE TABLE IF NOT EXISTS users(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  username TEXT UNIQUE NOT NULL,
  name TEXT NOT NULL DEFAULT '',
  dept TEXT NOT NULL DEFAULT '',
  role TEXT NOT NULL DEFAULT 'employee',
  salt TEXT NOT NULL,
  pw_hash TEXT NOT NULL,
  is_active INTEGER NOT NULL DEFAULT 1,
  created_at TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS meta (
  key TEXT PRIMARY KEY,
  value TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS categories(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT UNIQUE NOT NULL
);
CREATE TABLE IF NOT EXISTS questions(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  category_id INTEGER NOT NULL REFERENCES categories(id),
  type TEXT NOT NULL,
  stem TEXT NOT NULL,
  options TEXT NOT NULL DEFAULT '[]',
  answer TEXT NOT NULL DEFAULT '',
  explanation TEXT NOT NULL DEFAULT '',
  difficulty INTEGER NOT NULL DEFAULT 2,
  created_at TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS exams(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  title TEXT NOT NULL,
  duration_min INTEGER NOT NULL DEFAULT 60,
  start_at TEXT NOT NULL DEFAULT '',
  end_at TEXT NOT NULL DEFAULT '',
  pass_score REAL NOT NULL DEFAULT 60,
  allow_retake INTEGER NOT NULL DEFAULT 0,
  show_answer INTEGER NOT NULL DEFAULT 1,
  rules TEXT NOT NULL DEFAULT '[]',
  total_score REAL NOT NULL DEFAULT 0,
  paper_mode TEXT NOT NULL DEFAULT 'random',
  fixed_paper TEXT NOT NULL DEFAULT '[]',
  status TEXT NOT NULL DEFAULT 'draft',
  created_at TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS attempts(
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  exam_id INTEGER NOT NULL REFERENCES exams(id),
  user_id INTEGER NOT NULL REFERENCES users(id),
  paper TEXT NOT NULL DEFAULT '[]',
  answers TEXT NOT NULL DEFAULT '{}',
  score REAL,
  detail TEXT,
  status TEXT NOT NULL DEFAULT 'ongoing',
  started_at TEXT NOT NULL DEFAULT '',
  submitted_at TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS practice_records(
  user_id INTEGER NOT NULL REFERENCES users(id),
  question_id INTEGER NOT NULL REFERENCES questions(id),
  correct_count INTEGER NOT NULL DEFAULT 0,
  wrong_count INTEGER NOT NULL DEFAULT 0,
  streak INTEGER NOT NULL DEFAULT 0,
  in_wrong INTEGER NOT NULL DEFAULT 0,
  favorite INTEGER NOT NULL DEFAULT 0,
  updated_at TEXT NOT NULL DEFAULT '',
  PRIMARY KEY(user_id, question_id)
);
CREATE INDEX IF NOT EXISTS idx_attempts_exam ON attempts(exam_id);
CREATE INDEX IF NOT EXISTS idx_attempts_user ON attempts(user_id);
CREATE INDEX IF NOT EXISTS idx_questions_cat ON questions(category_id);
"""

SAMPLE_QUESTIONS = [
    # (题型, 题干, 选项, 答案, 解析, 难度)
    ("single", "发生火灾时，正确的逃生方式是？",
     ["用湿毛巾捂住口鼻，低姿沿安全通道撤离", "乘坐电梯快速下楼", "躲在桌子下面等待救援", "返回火场抢救贵重物品"],
     "A", "火灾逃生应低姿、捂口鼻、走安全通道，严禁乘电梯或返回火场。", 1),
    ("single", "灭火器的正确使用顺序是？",
     ["拔销→对准火焰根部→压把喷射", "压把→拔销→对准火焰顶部", "对准火焰顶部→拔销→压把", "摇晃→对准火焰中部→压把"],
     "A", "灭火器口诀“提拔握压”：拔掉保险销，对准火焰根部，压下压把。", 1),
    ("multi", "下列哪些属于安全生产“三违”行为？",
     ["违章指挥", "违章作业", "违反劳动纪律", "按规程操作"],
     "ABC", "“三违”指违章指挥、违章作业、违反劳动纪律。", 2),
    ("multi", "进入施工现场必须佩戴的劳动防护用品包括？",
     ["安全帽", "安全带（高处作业）", "防护手套", "墨镜"],
     "ABC", "墨镜不属于必备劳保用品；安全帽、高处作业安全带、防护手套均为必备。", 2),
    ("judge", "电气设备着火时，可以直接用水扑救。",
     [], "false", "电气火灾应先切断电源，使用干粉或二氧化碳灭火器，严禁直接用水。", 1),
    ("blank", "我国安全生产方针是“安全第一、____、综合治理”。",
     [], "预防为主", "安全生产方针：安全第一、预防为主、综合治理。", 1),
]

def init_db():
    conn = db()
    conn.execute("PRAGMA journal_mode=WAL")  # 只在启动时设置一次，WAL 模式持久保存在库文件里
    conn.executescript(SCHEMA)
    # 增量迁移：exams 固定试卷字段
    cols = [r["name"] for r in conn.execute("PRAGMA table_info(exams)").fetchall()]
    if "paper_mode" not in cols:
        conn.execute("ALTER TABLE exams ADD COLUMN paper_mode TEXT NOT NULL DEFAULT 'random'")
    if "fixed_paper" not in cols:
        conn.execute("ALTER TABLE exams ADD COLUMN fixed_paper TEXT NOT NULL DEFAULT '[]'")
    if "published_at" not in cols:
        conn.execute("ALTER TABLE exams ADD COLUMN published_at TEXT NOT NULL DEFAULT ''")
    conn.commit()
    # 管理员
    row = conn.execute("SELECT id FROM users WHERE username='admin'").fetchone()
    if not row:
        # 初始管理员密码：优先环境变量 EXAM_ADMIN_PASSWORD，未设置则随机生成并打印到启动日志
        init_pw = os.environ.get("EXAM_ADMIN_PASSWORD") or secrets.token_urlsafe(12)
        print(f"初始管理员账号 admin，初始密码：{init_pw}（请登录后立即修改）", flush=True)
        salt, ph = hash_pw(init_pw)
        conn.execute(
            "INSERT INTO users(username,name,dept,role,salt,pw_hash,is_active,created_at)"
            " VALUES('admin','管理员','','admin',?,?,1,?)", (salt, ph, now_str()))
    # 示例数据（可删）：只在首次初始化时种一次并落标记；之后用户删掉或改名
    # 示例分类/员工/考试都不会复活，也不会重复插入示例员工撞唯一约束导致启动失败
    seeded = conn.execute("SELECT value FROM meta WHERE key='seeded_v1'").fetchone()
    if not seeded:
        cat = conn.execute(
            "SELECT id FROM categories WHERE name='安全培训（示例）'").fetchone()
        if cat:
            cat_id = cat["id"]
        else:
            cur = conn.execute("INSERT INTO categories(name) VALUES('安全培训（示例）')")
            cat_id = cur.lastrowid
            for typ, stem, opts, ans, expl, diff in SAMPLE_QUESTIONS:
                options = [{"key": chr(65 + i), "text": t} for i, t in enumerate(opts)]
                conn.execute(
                    "INSERT INTO questions(category_id,type,stem,options,answer,explanation,difficulty,created_at)"
                    " VALUES(?,?,?,?,?,?,?,?)",
                    (cat_id, typ, stem, json.dumps(options, ensure_ascii=False),
                     ans, expl, diff, now_str()))
        if not conn.execute("SELECT id FROM users WHERE username='demo'").fetchone():
            salt, ph = hash_pw("123456")
            conn.execute(
                "INSERT INTO users(username,name,dept,role,salt,pw_hash,is_active,created_at)"
                " VALUES('demo','示例员工','示例部门','employee',?,?,1,?)", (salt, ph, now_str()))
        if not conn.execute(
                "SELECT id FROM exams WHERE title='安全培训示例考试'").fetchone():
            rules = [{"category_id": cat_id, "type": "", "difficulty": 0,
                      "count": 6, "score": 10}]
            conn.execute(
                "INSERT INTO exams(title,duration_min,start_at,end_at,pass_score,allow_retake,"
                "show_answer,rules,total_score,status,created_at)"
                " VALUES('安全培训示例考试',30,'','',36,1,1,?,60,'published',?)",
                (json.dumps(rules, ensure_ascii=False), now_str()))
        conn.execute("INSERT INTO meta(key,value) VALUES('seeded_v1','1')")
    conn.commit()
    conn.close()

# ---------------------------------------------------------------- Excel 帮助

def xlsx_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def header_style(cell):
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="4A6FA5")
    cell.alignment = Alignment(horizontal="center", vertical="center")

def build_question_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "题库导入"
    headers = ["分类", "题型", "难度", "题干", "选项A", "选项B", "选项C", "选项D",
               "选项E", "选项F", "正确答案", "解析"]
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=i, value=h)
        header_style(c)
    examples = [
        ["安全培训", "单选", "易", "发生火灾时应如何逃生？", "乘电梯下楼", "低姿捂口鼻走安全通道",
         "躲进卫生间", "返回拿物品", "", "", "B", "严禁乘电梯"],
        ["安全培训", "多选", "中", "下列哪些是三违行为？", "违章指挥", "违章作业",
         "违反劳动纪律", "按规程操作", "", "", "ABC", "三违不含按规程操作"],
        ["安全培训", "判断", "易", "电气火灾可以直接用水扑救。", "", "", "", "", "", "",
         "错", "应先断电，用干粉灭火器"],
        ["安全培训", "填空", "易", "安全生产方针是安全第一、____、综合治理。", "", "", "", "",
         "", "", "预防为主", "多个可接受答案用 | 分隔，如：预防为主|以预防为主"],
    ]
    for r, row in enumerate(examples, 2):
        for i, v in enumerate(row, 1):
            ws.cell(row=r, column=i, value=v)
    widths = [14, 8, 8, 42, 20, 20, 20, 20, 14, 14, 12, 30]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws2 = wb.create_sheet("填写说明")
    notes = [
        "1. 第一行是表头，不要修改；从第二行开始填写，一行一道题。",
        "2. 分类：题库分类名称，不存在时自动新建。",
        "3. 题型：单选 / 多选 / 判断 / 填空（四选一）。",
        "4. 难度：易 / 中 / 难，可留空（默认中）。",
        "5. 单选、多选：选项填在选项A~F列，用不到的留空，至少 2 个选项。",
        "6. 正确答案：单选填一个字母（如 B）；多选填多个字母（如 ABC 或 A,C）；",
        "   判断填 对/错（或 正确/错误）；填空填答案文本，多个可接受答案用 | 分隔。",
        "7. 判断题、填空题不需要填选项列。",
        "8. 解析可留空。导入后如有错误行，系统会逐行报告原因，修正后可重新导入。",
    ]
    for i, n in enumerate(notes, 1):
        ws2.cell(row=i, column=1, value=n)
    ws2.column_dimensions["A"].width = 90
    return xlsx_bytes(wb)

def build_roster_template():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "员工名单"
    for i, h in enumerate(["用户名", "姓名", "部门", "初始密码"], 1):
        c = ws.cell(row=1, column=i, value=h)
        header_style(c)
    rows = [["zhangsan", "张三", "生产部", "123456"],
            ["lisi", "李四", "仓储部", ""]]
    for r, row in enumerate(rows, 2):
        for i, v in enumerate(row, 1):
            ws.cell(row=r, column=i, value=v)
    for i, w in enumerate([18, 14, 16, 14], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws2 = wb.create_sheet("填写说明")
    notes = [
        "1. 用户名是登录账号，必须唯一（可用工号或拼音），已存在的用户名会被跳过并报告。",
        "2. 初始密码可留空，留空默认 123456，员工登录后可自行修改。",
        "3. 姓名、部门可留空。",
    ]
    for i, n in enumerate(notes, 1):
        ws2.cell(row=i, column=1, value=n)
    ws2.column_dimensions["A"].width = 90
    return xlsx_bytes(wb)

# ---------------------------------------------------------------- 阅卷与组卷

def grade_answer(qtype, correct, given):
    """返回 True/False。correct/given 均为归一化前的原始值。"""
    if given is None:
        return False
    if qtype == "single":
        return str(given).strip().upper() == str(correct).strip().upper()
    if qtype == "multi":
        return parse_answer_multi(given) == parse_answer_multi(correct) and parse_answer_multi(correct) != ""
    if qtype == "judge":
        return parse_answer_judge(given) == str(correct).strip().lower()
    if qtype == "blank":
        accepted = [norm_blank(x) for x in re.split(r"[|｜]", str(correct))]
        return norm_blank(given) in accepted and norm_blank(given) != ""
    return False

def make_paper_items(chosen):
    """chosen: [(question_row, score)] -> (paper_client, paper_full)，选项顺序打乱并重映射答案。"""
    paper_client, paper_full = [], []
    for row, score in chosen:
        options = json.loads(row["options"] or "[]")
        correct = row["answer"]
        client_opts = []
        if row["type"] in ("single", "multi"):
            shuffled = options[:]
            random.shuffle(shuffled)
            keymap = {}
            for i, opt in enumerate(shuffled):
                new_key = chr(65 + i)
                keymap[opt["key"]] = new_key
                client_opts.append({"key": new_key, "text": opt["text"]})
            if row["type"] == "single":
                correct_full = keymap.get(str(correct).strip().upper(), correct)
            else:
                correct_full = "".join(sorted(
                    keymap.get(ch, ch) for ch in parse_answer_multi(correct)))
        else:
            correct_full = correct
        item = {"qid": row["id"], "type": row["type"], "stem": row["stem"],
                "options": client_opts, "difficulty": row["difficulty"], "score": score,
                "category_id": row["category_id"]}
        paper_client.append(item)
        full = dict(item)
        full["answer"] = correct_full
        full["orig_answer"] = row["answer"]
        full["explanation"] = row["explanation"]
        paper_full.append(full)
    return paper_client, paper_full

def rule_cat_ids(rule):
    """一条组卷规则可选多个分类：优先 category_ids 列表，兼容旧的单个 category_id。"""
    ids = rule.get("category_ids")
    if isinstance(ids, list) and ids:
        out = []
        for x in ids:
            try:
                v = int(x)
            except (TypeError, ValueError):
                continue
            if v and v not in out:
                out.append(v)
        if out:
            return out
    cat_id = int(rule.get("category_id") or 0)
    return [cat_id] if cat_id else []

def build_paper(conn, rules):
    """按规则随机抽题，返回 (paper_client, paper_full)。题库不足时抛 ValueError。
    一条规则可跨多个分类合并题池抽题；同一道题不会在整张卷里重复出现。"""
    chosen = []
    used = set()
    cats = {c["id"]: c["name"] for c in conn.execute("SELECT * FROM categories").fetchall()}
    for rule in rules:
        cat_ids = rule_cat_ids(rule)
        typ = rule.get("type") or ""
        diff = int(rule.get("difficulty") or 0)
        count = int(rule.get("count") or 0)
        score = float(rule.get("score") or 0)
        if count <= 0:
            continue
        rows = [r for r in pool_questions(conn, cat_ids, typ, diff)
                if r["id"] not in used]
        if len(rows) < count:
            raise ValueError("题库不足：分类「%s」%s%s 只有 %d 道，需要 %d 道" % (
                "、".join(cats.get(c, str(c)) for c in cat_ids),
                TYPE_NAMES.get(typ, "") if typ else "全部题型",
                ("难度" + DIFF_NAMES.get(diff, "")) if diff else "",
                len(rows), count))
        for row in random.sample(rows, count):
            used.add(row["id"])
            chosen.append((row, score))
    return make_paper_items(chosen)

def pool_questions(conn, cat_ids, typ, diff):
    if isinstance(cat_ids, (int, str)):
        cat_ids = [int(cat_ids)]
    cat_ids = [int(c) for c in cat_ids if int(c)]
    if not cat_ids:
        return []
    sql = ("SELECT * FROM questions WHERE category_id IN (%s)"
           % ",".join("?" * len(cat_ids)))
    args = list(cat_ids)
    if typ:
        sql += " AND type=?"
        args.append(typ)
    if diff:
        sql += " AND difficulty=?"
        args.append(int(diff))
    return conn.execute(sql, args).fetchall()

def build_paper_fixed(conn, fixed_items):
    """固定试卷：fixed_items=[{qid, score}]，题目集合固定，选项顺序仍每人打乱。"""
    chosen = []
    for it in fixed_items:
        row = conn.execute("SELECT * FROM questions WHERE id=?",
                           (int(it.get("qid") or 0),)).fetchone()
        if not row:
            raise ValueError("试卷中有一道题已被删除，请管理员重新组卷")
        chosen.append((row, float(it.get("score") or 0)))
    if not chosen:
        raise ValueError("试卷为空，请管理员先组卷并保存")
    return make_paper_items(chosen)

def grade_attempt(paper_full, answers):
    total = 0.0
    detail = []
    for item in paper_full:
        given = answers.get(str(item["qid"]))
        ok = grade_answer(item["type"], item["answer"], given)
        gained = item["score"] if ok else 0.0
        total += gained
        detail.append({"qid": item["qid"], "given": given, "correct": ok, "gained": gained})
    return total, detail

# ---------------------------------------------------------------- HTTP 处理

class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        sys.stderr.write("[%s] %s\n" % (now_str(), fmt % args))

    # ---------- 基础 ----------
    def send_json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_file(self, data, filename, ctype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"):
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Disposition",
                         "attachment; filename*=UTF-8''" + quote(filename))
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def read_body(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n) if n else b""
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except Exception:
            return {}

    def current_user(self):
        cookie = self.headers.get("Cookie") or ""
        token = None
        for part in cookie.split(";"):
            part = part.strip()
            if part.startswith("exam_session="):
                token = part[len("exam_session="):]
        if not token:
            return None
        uid = parse_session(token)
        if not uid:
            return None
        conn = db()
        row = conn.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        conn.close()
        if not row or not row["is_active"]:
            return None
        return row

    def need_login(self):
        u = self.current_user()
        if not u:
            self.send_json({"error": "未登录"}, 401)
            return None
        return u

    def need_admin(self):
        u = self.need_login()
        if u and u["role"] != "admin":
            self.send_json({"error": "需要管理员权限"}, 403)
            return None
        return u

    # ---------- 路由 ----------
    def do_GET(self):
        parsed = urlparse(self.path)
        path, qs = parsed.path, parse_qs(parsed.query)
        try:
            if path == "/" or path == "/index.html" or path == "/admin" or path == "/admin/":
                return self.serve_index()
            if path == "/health":
                return self.send_json({"status": "ok", "time": now_str()})
            if path == "/api/me":
                return self.api_me()
            if path == "/api/categories":
                return self.api_categories_list()
            if path == "/api/questions":
                return self.api_questions_list(qs)
            if path == "/api/questions/template":
                return self.api_question_template()
            if path == "/api/questions/export":
                return self.api_questions_export()
            if path == "/api/users/template":
                return self.api_roster_template()
            if path == "/api/users":
                return self.api_users_list()
            if path == "/api/exams":
                return self.api_exams_list()
            m = re.match(r"^/api/exams/(\d+)$", path)
            if m:
                return self.api_exam_get(int(m.group(1)))
            m = re.match(r"^/api/exams/(\d+)/stats$", path)
            if m:
                return self.api_exam_stats(int(m.group(1)))
            m = re.match(r"^/api/exams/(\d+)/export-scores$", path)
            if m:
                return self.api_exam_export_scores(int(m.group(1)))
            m = re.match(r"^/api/exams/(\d+)/stats-by-date$", path)
            if m:
                return self.api_exam_stats_by_date(int(m.group(1)), qs)
            m = re.match(r"^/api/exams/(\d+)/export-by-date$", path)
            if m:
                return self.api_exam_export_by_date(int(m.group(1)), qs)
            if path == "/api/my/exams":
                return self.api_my_exams()
            if path == "/api/my/results":
                return self.api_my_results()
            if path == "/api/my/task-progress":
                return self.api_my_task_progress()
            m = re.match(r"^/api/exams/(\d+)/score-detail$", path)
            if m:
                return self.api_exam_score_detail(int(m.group(1)), qs)
            if path == "/api/practice/questions":
                return self.api_practice_questions(qs)
            if path == "/api/practice/stats":
                return self.api_practice_stats()
            m = re.match(r"^/api/attempts/(\d+)$", path)
            if m:
                return self.api_attempt_get(int(m.group(1)))
            m = re.match(r"^/api/attempts/(\d+)/review$", path)
            if m:
                return self.api_attempt_review(int(m.group(1)))
            return self.send_json({"error": "not found"}, 404)
        except Exception as e:
            sys.stderr.write("GET %s error: %r\n" % (path, e))
            return self.send_json({"error": "服务器错误：%s" % e}, 500)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        body = self.read_body()
        try:
            if path == "/api/login":
                return self.api_login(body)
            if path == "/api/guest-enter":
                return self.api_guest_enter(body)
            if path == "/api/logout":
                return self.api_logout()
            if path == "/api/change-password":
                return self.api_change_password(body)
            if path == "/api/categories":
                return self.api_category_create(body)
            if path == "/api/questions":
                return self.api_question_save(body)
            if path == "/api/questions/import":
                return self.api_questions_import(body)
            if path == "/api/users":
                return self.api_user_save(body)
            if path == "/api/users/import":
                return self.api_users_import(body)
            if path == "/api/exams":
                return self.api_exam_save(body)
            m = re.match(r"^/api/exams/(\d+)/publish$", path)
            if m:
                return self.api_exam_publish(int(m.group(1)), body)
            m = re.match(r"^/api/exams/(\d+)/preview$", path)
            if m:
                return self.api_exam_preview(int(m.group(1)))
            m = re.match(r"^/api/exams/(\d+)/preview/swap$", path)
            if m:
                return self.api_exam_preview_swap(int(m.group(1)), body)
            m = re.match(r"^/api/exams/(\d+)/fixed-paper$", path)
            if m:
                return self.api_exam_fixed_paper_save(int(m.group(1)), body)
            m = re.match(r"^/api/exams/(\d+)/start$", path)
            if m:
                return self.api_exam_start(int(m.group(1)))
            m = re.match(r"^/api/attempts/(\d+)/save$", path)
            if m:
                return self.api_attempt_save(int(m.group(1)), body)
            m = re.match(r"^/api/attempts/(\d+)/submit$", path)
            if m:
                return self.api_attempt_submit(int(m.group(1)))
            if path == "/api/practice/answer":
                return self.api_practice_answer(body)
            if path == "/api/practice/favorite":
                return self.api_practice_favorite(body)
            return self.send_json({"error": "not found"}, 404)
        except Exception as e:
            sys.stderr.write("POST %s error: %r\n" % (path, e))
            return self.send_json({"error": "服务器错误：%s" % e}, 500)

    def do_DELETE(self):
        path = urlparse(self.path).path
        try:
            m = re.match(r"^/api/categories/(\d+)$", path)
            if m:
                return self.api_category_delete(int(m.group(1)))
            m = re.match(r"^/api/questions/(\d+)$", path)
            if m:
                return self.api_question_delete(int(m.group(1)))
            m = re.match(r"^/api/users/(\d+)$", path)
            if m:
                return self.api_user_delete(int(m.group(1)))
            m = re.match(r"^/api/exams/(\d+)$", path)
            if m:
                return self.api_exam_delete(int(m.group(1)))
            return self.send_json({"error": "not found"}, 404)
        except Exception as e:
            sys.stderr.write("DELETE %s error: %r\n" % (path, e))
            return self.send_json({"error": "服务器错误：%s" % e}, 500)

    def serve_index(self):
        p = os.path.join(BASE_DIR, "index.html")
        with open(p, "rb") as f:
            data = f.read()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    # ---------- 账号 ----------
    def api_login(self, body):
        username = str(body.get("username") or "").strip()
        password = str(body.get("password") or "")
        conn = db()
        row = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        conn.close()
        if not row or not row["is_active"] or not check_pw(password, row["salt"], row["pw_hash"]):
            return self.send_json({"error": "用户名或密码不正确"}, 401)
        token = make_session(row["id"])
        body_out = json.dumps({"id": row["id"], "username": row["username"],
                               "name": row["name"], "dept": row["dept"],
                               "role": row["role"]}, ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Set-Cookie",
                         "exam_session=%s; Path=/; Max-Age=%d; HttpOnly; SameSite=Lax"
                         % (token, 7 * 24 * 3600))
        self.send_header("Content-Length", str(len(body_out)))
        self.end_headers()
        self.wfile.write(body_out)

    def api_guest_enter(self, body):
        """匿名访客：填姓名/部门即建一个访客账号并发会话，凭此参加考试。"""
        name = str(body.get("name") or "").strip()
        dept = str(body.get("dept") or "").strip()
        if not name:
            return self.send_json({"error": "请填写姓名"}, 400)
        if len(name) > 30 or len(dept) > 30:
            return self.send_json({"error": "姓名或部门过长"}, 400)
        username = "guest_" + secrets.token_hex(5)
        salt, ph = hash_pw(secrets.token_hex(16))
        conn = db()
        cur = conn.execute(
            "INSERT INTO users(username,name,dept,role,salt,pw_hash,is_active,created_at)"
            " VALUES(?,?,?,'guest',?,?,1,?)", (username, name, dept, salt, ph, now_str()))
        uid = cur.lastrowid
        conn.commit()
        conn.close()
        token = make_session(uid)
        body_out = json.dumps({"id": uid, "username": username, "name": name,
                               "dept": dept, "role": "guest"},
                              ensure_ascii=False).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Set-Cookie",
                         "exam_session=%s; Path=/; Max-Age=%d; HttpOnly; SameSite=Lax"
                         % (token, 7 * 24 * 3600))
        self.send_header("Content-Length", str(len(body_out)))
        self.end_headers()
        self.wfile.write(body_out)

    def api_logout(self):
        self.send_response(200)
        body = b'{"ok":true}'
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Set-Cookie", "exam_session=; Path=/; Max-Age=0")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def api_me(self):
        u = self.need_login()
        if not u:
            return
        self.send_json({"id": u["id"], "username": u["username"], "name": u["name"],
                        "dept": u["dept"], "role": u["role"]})

    def api_change_password(self, body):
        u = self.need_login()
        if not u:
            return
        if u["role"] == "guest":
            return self.send_json({"error": "访客账号不能修改密码"}, 400)
        old = str(body.get("old") or "")
        new = str(body.get("new") or "")
        if len(new) < 6:
            return self.send_json({"error": "新密码至少 6 位"}, 400)
        if not check_pw(old, u["salt"], u["pw_hash"]):
            return self.send_json({"error": "原密码不正确"}, 400)
        salt, ph = hash_pw(new)
        conn = db()
        conn.execute("UPDATE users SET salt=?, pw_hash=? WHERE id=?", (salt, ph, u["id"]))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    # ---------- 分类 ----------
    def api_categories_list(self):
        if not self.need_login():
            return
        conn = db()
        rows = conn.execute(
            "SELECT c.id, c.name, COUNT(q.id) AS cnt FROM categories c"
            " LEFT JOIN questions q ON q.category_id=c.id GROUP BY c.id ORDER BY c.id").fetchall()
        conn.close()
        self.send_json({"rows": [dict(r) for r in rows]})

    def api_category_create(self, body):
        if not self.need_admin():
            return
        name = str(body.get("name") or "").strip()
        if not name:
            return self.send_json({"error": "分类名不能为空"}, 400)
        conn = db()
        try:
            cur = conn.execute("INSERT INTO categories(name) VALUES(?)", (name,))
            conn.commit()
            cid = cur.lastrowid
        except sqlite3.IntegrityError:
            conn.close()
            return self.send_json({"error": "分类已存在"}, 400)
        conn.close()
        self.send_json({"ok": True, "id": cid})

    def api_category_delete(self, cid):
        if not self.need_admin():
            return
        conn = db()
        cnt = conn.execute("SELECT COUNT(*) c FROM questions WHERE category_id=?",
                           (cid,)).fetchone()["c"]
        if cnt:
            conn.close()
            return self.send_json({"error": "该分类下还有 %d 道题，不能删除" % cnt}, 400)
        conn.execute("DELETE FROM categories WHERE id=?", (cid,))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    # ---------- 题目 ----------
    def question_row_out(self, r, cat_names):
        return {"id": r["id"], "category_id": r["category_id"],
                "category": cat_names.get(r["category_id"], ""),
                "type": r["type"], "type_name": TYPE_NAMES.get(r["type"], r["type"]),
                "stem": r["stem"], "options": json.loads(r["options"] or "[]"),
                "answer": r["answer"], "explanation": r["explanation"],
                "difficulty": r["difficulty"],
                "difficulty_name": DIFF_NAMES.get(r["difficulty"], "")}

    def api_questions_list(self, qs):
        if not self.need_admin():
            return
        cat = (qs.get("category_id") or [""])[0]
        typ = (qs.get("type") or [""])[0]
        diff = (qs.get("difficulty") or [""])[0]
        kw = (qs.get("keyword") or [""])[0].strip()
        page = max(1, int((qs.get("page") or ["1"])[0]))
        size = min(100, max(1, int((qs.get("size") or ["20"])[0])))
        sql = "SELECT * FROM questions WHERE 1=1"
        args = []
        if cat:
            sql += " AND category_id=?"
            args.append(int(cat))
        if typ:
            sql += " AND type=?"
            args.append(typ)
        if diff:
            sql += " AND difficulty=?"
            args.append(int(diff))
        if kw:
            sql += " AND stem LIKE ?"
            args.append("%" + kw + "%")
        conn = db()
        total = conn.execute(sql.replace("SELECT *", "SELECT COUNT(*) c"), args).fetchone()["c"]
        rows = conn.execute(sql + " ORDER BY id DESC LIMIT ? OFFSET ?",
                            args + [size, (page - 1) * size]).fetchall()
        cats = {r["id"]: r["name"] for r in conn.execute("SELECT * FROM categories").fetchall()}
        conn.close()
        self.send_json({"rows": [self.question_row_out(r, cats) for r in rows],
                        "total": total, "page": page, "size": size})

    def validate_question(self, data):
        """校验并归一化一道题，返回 (clean_dict, error_str)"""
        typ = TYPE_ALIAS.get(str(data.get("type") or "").strip())
        if not typ:
            return None, "题型不正确（应为 单选/多选/判断/填空）"
        stem = str(data.get("stem") or "").strip()
        if not stem:
            return None, "题干不能为空"
        diff = DIFF_ALIAS.get(str(data.get("difficulty") or "中").strip(), 2)
        options = []
        answer = str(data.get("answer") or "").strip()
        if typ in ("single", "multi"):
            raw_opts = data.get("options") or []
            texts = []
            if isinstance(raw_opts, list):
                for o in raw_opts:
                    if isinstance(o, dict):
                        texts.append(str(o.get("text") or "").strip())
                    else:
                        texts.append(str(o or "").strip())
            texts = [t for t in texts if t]
            if len(texts) < 2:
                return None, "选择题至少需要 2 个选项"
            if len(texts) > 6:
                return None, "选项最多 6 个"
            options = [{"key": chr(65 + i), "text": t} for i, t in enumerate(texts)]
            if typ == "single":
                a = answer.upper()
                if len(a) != 1 or a not in [o["key"] for o in options]:
                    return None, "单选答案应为一个选项字母"
                answer = a
            else:
                a = parse_answer_multi(answer)
                if not a or any(ch not in [o["key"] for o in options] for ch in a):
                    return None, "多选答案应为选项字母组合（如 AC）"
                if len(a) < 2:
                    return None, "多选答案至少 2 个选项"
                answer = a
        elif typ == "judge":
            a = parse_answer_judge(answer)
            if not a:
                return None, "判断题答案应为 对/错"
            answer = a
        else:  # blank
            if not answer:
                return None, "填空题答案不能为空"
        return {"type": typ, "stem": stem, "options": options, "answer": answer,
                "explanation": str(data.get("explanation") or "").strip(),
                "difficulty": diff}, None

    def api_question_save(self, body):
        if not self.need_admin():
            return
        clean, err = self.validate_question(body)
        if err:
            return self.send_json({"error": err}, 400)
        cat_id = int(body.get("category_id") or 0)
        conn = db()
        if not conn.execute("SELECT id FROM categories WHERE id=?", (cat_id,)).fetchone():
            conn.close()
            return self.send_json({"error": "分类不存在"}, 400)
        qid = int(body.get("id") or 0)
        if qid:
            conn.execute(
                "UPDATE questions SET category_id=?,type=?,stem=?,options=?,answer=?,"
                "explanation=?,difficulty=? WHERE id=?",
                (cat_id, clean["type"], clean["stem"],
                 json.dumps(clean["options"], ensure_ascii=False), clean["answer"],
                 clean["explanation"], clean["difficulty"], qid))
        else:
            conn.execute(
                "INSERT INTO questions(category_id,type,stem,options,answer,explanation,"
                "difficulty,created_at) VALUES(?,?,?,?,?,?,?,?)",
                (cat_id, clean["type"], clean["stem"],
                 json.dumps(clean["options"], ensure_ascii=False), clean["answer"],
                 clean["explanation"], clean["difficulty"], now_str()))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def api_question_delete(self, qid):
        if not self.need_admin():
            return
        conn = db()
        conn.execute("DELETE FROM questions WHERE id=?", (qid,))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def api_question_template(self):
        if not self.need_admin():
            return
        self.send_file(build_question_template(), "题库导入模板.xlsx")

    def api_questions_import(self, body):
        if not self.need_admin():
            return
        try:
            raw = base64.b64decode(body.get("data") or "")
            wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        except Exception as e:
            return self.send_json({"error": "Excel 文件读取失败：%s" % e}, 400)
        ws = wb.active
        conn = db()
        cats = {r["name"]: r["id"] for r in conn.execute("SELECT * FROM categories").fetchall()}
        ok_count, errors = 0, []
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if row is None or all(v is None or str(v).strip() == "" for v in row):
                continue
            vals = list(row) + [None] * 12
            cat_name = str(vals[0] or "").strip()
            if not cat_name:
                errors.append({"row": idx, "msg": "分类为空"})
                continue
            if cat_name not in cats:
                cur = conn.execute("INSERT INTO categories(name) VALUES(?)", (cat_name,))
                cats[cat_name] = cur.lastrowid
            opts = [vals[4], vals[5], vals[6], vals[7], vals[8], vals[9]]
            data = {"type": vals[1], "difficulty": vals[2], "stem": vals[3],
                    "options": [{"text": o} for o in opts if o is not None and str(o).strip()],
                    "answer": vals[10], "explanation": vals[11]}
            clean, err = self.validate_question(data)
            if err:
                errors.append({"row": idx, "msg": err})
                continue
            conn.execute(
                "INSERT INTO questions(category_id,type,stem,options,answer,explanation,"
                "difficulty,created_at) VALUES(?,?,?,?,?,?,?,?)",
                (cats[cat_name], clean["type"], clean["stem"],
                 json.dumps(clean["options"], ensure_ascii=False), clean["answer"],
                 clean["explanation"], clean["difficulty"], now_str()))
            ok_count += 1
        conn.commit()
        conn.close()
        self.send_json({"ok": True, "imported": ok_count, "errors": errors})

    def api_questions_export(self):
        if not self.need_admin():
            return
        conn = db()
        cats = {r["id"]: r["name"] for r in conn.execute("SELECT * FROM categories").fetchall()}
        rows = conn.execute("SELECT * FROM questions ORDER BY category_id, id").fetchall()
        conn.close()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "题库"
        headers = ["分类", "题型", "难度", "题干", "选项A", "选项B", "选项C", "选项D",
                   "选项E", "选项F", "正确答案", "解析"]
        for i, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=i, value=h)
            header_style(c)
        for r, q in enumerate(rows, 2):
            opts = json.loads(q["options"] or "[]")
            texts = [o["text"] for o in opts] + [""] * 6
            ans = q["answer"]
            if q["type"] == "judge":
                ans = "对" if ans == "true" else "错"
            vals = [cats.get(q["category_id"], ""), TYPE_NAMES.get(q["type"], ""),
                    DIFF_NAMES.get(q["difficulty"], ""), q["stem"]] + texts[:6] + \
                   [ans, q["explanation"]]
            for i, v in enumerate(vals, 1):
                ws.cell(row=r, column=i, value=v)
        for i, w in enumerate([14, 8, 8, 42, 20, 20, 20, 20, 14, 14, 12, 30], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        self.send_file(xlsx_bytes(wb), "题库导出.xlsx")

    # ---------- 员工 ----------
    def api_users_list(self):
        if not self.need_admin():
            return
        conn = db()
        rows = conn.execute(
            "SELECT id,username,name,dept,role,is_active,created_at FROM users"
            " WHERE role != 'guest' ORDER BY role DESC, id").fetchall()
        conn.close()
        self.send_json({"rows": [dict(r) for r in rows]})

    def api_user_save(self, body):
        if not self.need_admin():
            return
        uid = int(body.get("id") or 0)
        conn = db()
        if uid:
            row = conn.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
            if not row:
                conn.close()
                return self.send_json({"error": "用户不存在"}, 400)
            conn.execute("UPDATE users SET name=?, dept=?, is_active=? WHERE id=?",
                         (str(body.get("name") or "").strip(),
                          str(body.get("dept") or "").strip(),
                          1 if body.get("is_active", 1) else 0, uid))
            newpw = str(body.get("password") or "")
            if newpw:
                if len(newpw) < 6:
                    conn.close()
                    return self.send_json({"error": "密码至少 6 位"}, 400)
                salt, ph = hash_pw(newpw)
                conn.execute("UPDATE users SET salt=?, pw_hash=? WHERE id=?",
                             (salt, ph, uid))
            conn.commit()
            conn.close()
            return self.send_json({"ok": True})
        username = str(body.get("username") or "").strip()
        password = str(body.get("password") or "")
        if not username:
            return self.send_json({"error": "用户名不能为空"}, 400)
        if len(password) < 6:
            return self.send_json({"error": "密码至少 6 位"}, 400)
        salt, ph = hash_pw(password)
        try:
            conn.execute(
                "INSERT INTO users(username,name,dept,role,salt,pw_hash,is_active,created_at)"
                " VALUES(?,?,?,'employee',?,?,1,?)",
                (username, str(body.get("name") or "").strip(),
                 str(body.get("dept") or "").strip(), salt, ph, now_str()))
            conn.commit()
        except sqlite3.IntegrityError:
            conn.close()
            return self.send_json({"error": "用户名已存在"}, 400)
        conn.close()
        self.send_json({"ok": True})

    def api_user_delete(self, uid):
        me = self.need_admin()
        if not me:
            return
        if uid == me["id"]:
            return self.send_json({"error": "不能删除自己"}, 400)
        conn = db()
        row = conn.execute("SELECT role FROM users WHERE id=?", (uid,)).fetchone()
        if row and row["role"] == "admin":
            conn.close()
            return self.send_json({"error": "不能删除管理员账号"}, 400)
        conn.execute("DELETE FROM attempts WHERE user_id=?", (uid,))
        conn.execute("DELETE FROM users WHERE id=?", (uid,))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def api_roster_template(self):
        if not self.need_admin():
            return
        self.send_file(build_roster_template(), "员工名单导入模板.xlsx")

    def api_users_import(self, body):
        if not self.need_admin():
            return
        try:
            raw = base64.b64decode(body.get("data") or "")
            wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        except Exception as e:
            return self.send_json({"error": "Excel 文件读取失败：%s" % e}, 400)
        ws = wb.active
        conn = db()
        ok_count, errors = 0, []
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if row is None or all(v is None or str(v).strip() == "" for v in row):
                continue
            vals = list(row) + [None] * 4
            username = str(vals[0] or "").strip()
            if not username:
                errors.append({"row": idx, "msg": "用户名为空"})
                continue
            pw = str(vals[3] or "").strip() or "123456"
            if len(pw) < 6:
                errors.append({"row": idx, "msg": "密码不足 6 位"})
                continue
            salt, ph = hash_pw(pw)
            try:
                conn.execute(
                    "INSERT INTO users(username,name,dept,role,salt,pw_hash,is_active,created_at)"
                    " VALUES(?,?,?,'employee',?,?,1,?)",
                    (username, str(vals[1] or "").strip(), str(vals[2] or "").strip(),
                     salt, ph, now_str()))
                ok_count += 1
            except sqlite3.IntegrityError:
                errors.append({"row": idx, "msg": "用户名「%s」已存在，跳过" % username})
        conn.commit()
        conn.close()
        self.send_json({"ok": True, "imported": ok_count, "errors": errors})

    # ---------- 考试 ----------
    def exam_out(self, r, conn):
        rules = json.loads(r["rules"] or "[]")
        cats = {c["id"]: c["name"] for c in conn.execute("SELECT * FROM categories").fetchall()}
        for rule in rules:
            ids = rule_cat_ids(rule)
            rule["category_ids"] = ids
            rule["category_id"] = ids[0] if ids else 0
            rule["category_name"] = "、".join(cats.get(c, "?") for c in ids)
        sub = conn.execute(
            "SELECT COUNT(*) c FROM attempts WHERE exam_id=? AND status='submitted'",
            (r["id"],)).fetchone()["c"]
        return {"id": r["id"], "title": r["title"], "duration_min": r["duration_min"],
                "start_at": r["start_at"], "end_at": r["end_at"],
                "pass_score": r["pass_score"], "allow_retake": r["allow_retake"],
                "show_answer": r["show_answer"], "rules": rules,
                "total_score": r["total_score"], "status": r["status"],
                "paper_mode": r["paper_mode"] if "paper_mode" in r.keys() else "random",
                "has_fixed_paper": bool(json.loads(r["fixed_paper"] or "[]"))
                if "fixed_paper" in r.keys() else False,
                "published_at": r["published_at"] if "published_at" in r.keys() else "",
                "created_at": r["created_at"], "submitted_count": sub}

    def api_exams_list(self):
        if not self.need_admin():
            return
        conn = db()
        rows = conn.execute("SELECT * FROM exams ORDER BY id DESC").fetchall()
        out = [self.exam_out(r, conn) for r in rows]
        conn.close()
        self.send_json({"rows": out})

    def api_exam_get(self, eid):
        u = self.need_login()
        if not u:
            return
        conn = db()
        r = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not r:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        out = self.exam_out(r, conn)
        conn.close()
        if u["role"] != "admin":
            out.pop("rules", None)
        self.send_json(out)

    def api_exam_save(self, body):
        if not self.need_admin():
            return
        title = str(body.get("title") or "").strip()
        if not title:
            return self.send_json({"error": "考试名称不能为空"}, 400)
        rules = body.get("rules") or []
        if not rules:
            return self.send_json({"error": "至少一条组卷规则"}, 400)
        total = 0.0
        clean_rules = []
        for rule in rules:
            cnt = int(rule.get("count") or 0)
            sc = float(rule.get("score") or 0)
            if cnt <= 0 or sc <= 0:
                return self.send_json({"error": "组卷规则的题数和分值必须大于 0"}, 400)
            total += cnt * sc
            cat_ids = rule_cat_ids(rule)
            if not cat_ids:
                return self.send_json({"error": "组卷规则至少选择一个题库分类"}, 400)
            clean_rules.append({"category_id": cat_ids[0],
                                "category_ids": cat_ids,
                                "type": rule.get("type") or "",
                                "difficulty": int(rule.get("difficulty") or 0),
                                "count": cnt, "score": sc})
        conn = db()
        for rule in clean_rules:
            for cid in rule["category_ids"]:
                if not conn.execute("SELECT id FROM categories WHERE id=?",
                                    (cid,)).fetchone():
                    conn.close()
                    return self.send_json({"error": "组卷规则里有不存在的分类"}, 400)
        vals = (title, int(body.get("duration_min") or 60),
                str(body.get("start_at") or "").strip(),
                str(body.get("end_at") or "").strip(),
                float(body.get("pass_score") or 60),
                1 if body.get("allow_retake") else 0,
                1 if body.get("show_answer", 1) else 0,
                json.dumps(clean_rules, ensure_ascii=False), total,
                "fixed" if body.get("paper_mode") == "fixed" else "random")
        eid = int(body.get("id") or 0)
        if eid:
            conn.execute(
                "UPDATE exams SET title=?,duration_min=?,start_at=?,end_at=?,pass_score=?,"
                "allow_retake=?,show_answer=?,rules=?,total_score=?,paper_mode=? WHERE id=?",
                vals + (eid,))
        else:
            conn.execute(
                "INSERT INTO exams(title,duration_min,start_at,end_at,pass_score,allow_retake,"
                "show_answer,rules,total_score,paper_mode,status,created_at)"
                " VALUES(?,?,?,?,?,?,?,?,?,?,'draft',?)", vals + (now_str(),))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def api_exam_publish(self, eid, body):
        if not self.need_admin():
            return
        publish = bool(body.get("publish", True))
        conn = db()
        r = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not r:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        if publish:
            try:
                if r["paper_mode"] == "fixed":
                    fixed = json.loads(r["fixed_paper"] or "[]")
                    if not fixed:
                        raise ValueError("固定试卷模式：请先点「组卷预览」生成并保存试卷，再发布")
                    build_paper_fixed(conn, fixed)
                else:
                    build_paper(conn, json.loads(r["rules"] or "[]"))
            except ValueError as e:
                conn.close()
                return self.send_json({"error": str(e)}, 400)
            conn.execute("UPDATE exams SET status='published', published_at=? WHERE id=?",
                         (now_str(), eid))
        else:
            conn.execute("UPDATE exams SET status='draft' WHERE id=?", (eid,))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def preview_items_for_exam(self, conn, exam):
        """按组卷规则生成一份预览卷（带答案），每题标注来源规则，供管理员预览/换题。"""
        rules = json.loads(exam["rules"] or "[]")
        cats = {c["id"]: c["name"] for c in conn.execute("SELECT * FROM categories").fetchall()}
        items = []
        used = set()
        for rule in rules:
            cat_ids = rule_cat_ids(rule)
            typ = rule.get("type") or ""
            diff = int(rule.get("difficulty") or 0)
            count = int(rule.get("count") or 0)
            score = float(rule.get("score") or 0)
            if count <= 0:
                continue
            rows = [r for r in pool_questions(conn, cat_ids, typ, diff)
                    if r["id"] not in used]
            if len(rows) < count:
                raise ValueError("题库不足：分类「%s」符合条件的只有 %d 道，需要 %d 道" % (
                    "、".join(cats.get(c, str(c)) for c in cat_ids), len(rows), count))
            picked = random.sample(rows, count)
            for r in picked:
                used.add(r["id"])
            chosen = [(r, score) for r in picked]
            _, full = make_paper_items(chosen)
            for f in full:
                f["rule"] = {"category_id": f["category_id"],
                             "category_ids": cat_ids,
                             "type": typ, "difficulty": diff}
                f["category_name"] = cats.get(f["category_id"], "")
                items.append(f)
        return items

    def api_exam_preview(self, eid):
        if not self.need_admin():
            return
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        try:
            if exam["paper_mode"] == "fixed" and json.loads(exam["fixed_paper"] or "[]"):
                fixed = json.loads(exam["fixed_paper"] or "[]")
                _, full = build_paper_fixed(conn, fixed)
                cats = {c["id"]: c["name"] for c in
                        conn.execute("SELECT * FROM categories").fetchall()}
                qrows = {r["id"]: r for r in conn.execute("SELECT * FROM questions").fetchall()}
                items = []
                for f in full:
                    q = qrows.get(f["qid"])
                    f["rule"] = {"category_id": f["category_id"],
                                 "type": q["type"] if q else "",
                                 "difficulty": q["difficulty"] if q else 0}
                    f["category_name"] = cats.get(f["category_id"], "")
                    items.append(f)
            else:
                items = self.preview_items_for_exam(conn, exam)
        except ValueError as e:
            conn.close()
            return self.send_json({"error": str(e)}, 400)
        conn.close()
        self.send_json({"items": items,
                        "total_score": sum(i["score"] for i in items),
                        "paper_mode": exam["paper_mode"]})

    def api_exam_preview_swap(self, eid, body):
        if not self.need_admin():
            return
        rule = body.get("rule") or {}
        score = float(body.get("score") or 0)
        exclude = set(int(x) for x in (body.get("exclude") or []))
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        cat_ids = rule_cat_ids(rule)
        rows = pool_questions(conn, cat_ids,
                              rule.get("type") or "", int(rule.get("difficulty") or 0))
        candidates = [r for r in rows if r["id"] not in exclude]
        if not candidates:
            conn.close()
            return self.send_json({"error": "题库里没有可替换的题目了（所选分类/题型/难度的题已全部用上）"}, 400)
        row = random.choice(candidates)
        _, full = make_paper_items([(row, score)])
        item = full[0]
        cat = conn.execute("SELECT name FROM categories WHERE id=?",
                           (row["category_id"],)).fetchone()
        item["rule"] = {"category_id": row["category_id"],
                        "category_ids": cat_ids,
                        "type": rule.get("type") or "",
                        "difficulty": int(rule.get("difficulty") or 0)}
        item["category_name"] = cat["name"] if cat else ""
        conn.close()
        self.send_json({"item": item})

    def api_exam_fixed_paper_save(self, eid, body):
        if not self.need_admin():
            return
        items = body.get("items") or []
        if not items:
            return self.send_json({"error": "试卷为空，不能保存"}, 400)
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        clean, total = [], 0.0
        for it in items:
            qid = int(it.get("qid") or 0)
            if not conn.execute("SELECT id FROM questions WHERE id=?", (qid,)).fetchone():
                conn.close()
                return self.send_json({"error": "试卷中有题目不存在（可能已被删除）"}, 400)
            sc = float(it.get("score") or 0)
            clean.append({"qid": qid, "score": sc})
            total += sc
        conn.execute("UPDATE exams SET fixed_paper=?, total_score=? WHERE id=?",
                     (json.dumps(clean, ensure_ascii=False), total, eid))
        conn.commit()
        conn.close()
        self.send_json({"ok": True, "total_score": total})

    def api_exam_delete(self, eid):
        if not self.need_admin():
            return
        conn = db()
        conn.execute("DELETE FROM attempts WHERE exam_id=?", (eid,))
        conn.execute("DELETE FROM exams WHERE id=?", (eid,))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    # ---------- 员工考试 ----------
    def exam_window_state(self, exam):
        n = now_str()
        if exam["status"] != "published":
            return "unpublished"
        if exam["start_at"] and n < exam["start_at"]:
            return "not_started"
        if exam["end_at"] and n > exam["end_at"]:
            return "ended"
        return "open"

    def api_my_exams(self):
        u = self.need_login()
        if not u:
            return
        conn = db()
        rows = conn.execute(
            "SELECT * FROM exams WHERE status='published' ORDER BY id DESC").fetchall()
        out = []
        for r in rows:
            atts = conn.execute(
                "SELECT * FROM attempts WHERE exam_id=? AND user_id=? ORDER BY id DESC",
                (r["id"], u["id"])).fetchall()
            submitted = [a for a in atts if a["status"] == "submitted"]
            ongoing = next((a for a in atts if a["status"] == "ongoing"), None)
            out.append({"id": r["id"], "title": r["title"],
                        "duration_min": r["duration_min"], "start_at": r["start_at"],
                        "end_at": r["end_at"], "pass_score": r["pass_score"],
                        "allow_retake": r["allow_retake"], "total_score": r["total_score"],
                        "state": self.exam_window_state(r),
                        "attempt_count": len(submitted),
                        "best_score": max([a["score"] for a in submitted], default=None),
                        "ongoing_attempt": ongoing["id"] if ongoing else None})
        conn.close()
        self.send_json({"rows": out})

    def api_exam_start(self, eid):
        u = self.need_login()
        if not u:
            return
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        if self.exam_window_state(exam) != "open":
            conn.close()
            return self.send_json({"error": "考试不在开放时间"}, 400)
        ongoing = conn.execute(
            "SELECT * FROM attempts WHERE exam_id=? AND user_id=? AND status='ongoing'",
            (eid, u["id"])).fetchone()
        if ongoing:
            conn.close()
            return self.send_json({"ok": True, "attempt_id": ongoing["id"], "resumed": True})
        submitted = conn.execute(
            "SELECT COUNT(*) c FROM attempts WHERE exam_id=? AND user_id=? AND status='submitted'",
            (eid, u["id"])).fetchone()["c"]
        if submitted and not exam["allow_retake"]:
            conn.close()
            return self.send_json({"error": "该考试不允许重考"}, 400)
        try:
            if exam["paper_mode"] == "fixed":
                paper_client, paper_full = build_paper_fixed(
                    conn, json.loads(exam["fixed_paper"] or "[]"))
            else:
                paper_client, paper_full = build_paper(conn, json.loads(exam["rules"] or "[]"))
        except ValueError as e:
            conn.close()
            return self.send_json({"error": str(e)}, 400)
        paper_store = {"client": paper_client, "full": paper_full}
        cur = conn.execute(
            "INSERT INTO attempts(exam_id,user_id,paper,answers,status,started_at)"
            " VALUES(?,?,?,'{}','ongoing',?)",
            (eid, u["id"], json.dumps(paper_store, ensure_ascii=False), now_str()))
        conn.commit()
        aid = cur.lastrowid
        conn.close()
        self.send_json({"ok": True, "attempt_id": aid, "resumed": False})

    def attempt_deadline(self, attempt, exam):
        start = datetime.strptime(attempt["started_at"], "%Y-%m-%d %H:%M:%S")
        return start + timedelta(minutes=exam["duration_min"])

    def load_attempt(self, aid, u):
        conn = db()
        a = conn.execute("SELECT * FROM attempts WHERE id=?", (aid,)).fetchone()
        if not a:
            conn.close()
            return None, None, "记录不存在"
        if u["role"] != "admin" and a["user_id"] != u["id"]:
            conn.close()
            return None, None, "无权访问"
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (a["exam_id"],)).fetchone()
        return a, exam, None

    def finalize_attempt(self, conn, attempt, exam):
        """到时或提交：阅卷落库，返回 attempt 行（最新）"""
        store = json.loads(attempt["paper"])
        answers = json.loads(attempt["answers"] or "{}")
        score, detail = grade_attempt(store["full"], answers)
        conn.execute(
            "UPDATE attempts SET score=?, detail=?, status='submitted', submitted_at=?"
            " WHERE id=?",
            (score, json.dumps(detail, ensure_ascii=False), now_str(), attempt["id"]))
        # 正式考试答错的题自动进错题本
        for d in detail:
            if not d["correct"]:
                self.record_practice(conn, attempt["user_id"], d["qid"], False)
        conn.commit()
        return conn.execute("SELECT * FROM attempts WHERE id=?", (attempt["id"],)).fetchone()

    def api_attempt_get(self, aid):
        u = self.need_login()
        if not u:
            return
        conn = db()
        a, exam, err = self.load_attempt(aid, u)
        if err:
            conn.close()
            return self.send_json({"error": err}, 404)
        if a["status"] == "ongoing" and now_dt() > self.attempt_deadline(a, exam):
            a = self.finalize_attempt(conn, a, exam)
        store = json.loads(a["paper"])
        remain = 0
        if a["status"] == "ongoing":
            remain = max(0, int((self.attempt_deadline(a, exam) - now_dt()).total_seconds()))
        out = {"id": a["id"], "exam_id": a["exam_id"], "exam_title": exam["title"],
               "status": a["status"], "score": a["score"],
               "total_score": exam["total_score"], "pass_score": exam["pass_score"],
               "started_at": a["started_at"], "submitted_at": a["submitted_at"],
               "remain_sec": remain, "answers": json.loads(a["answers"] or "{}"),
               "paper": store["client"]}
        conn.close()
        self.send_json(out)

    def api_attempt_save(self, aid, body):
        u = self.need_login()
        if not u:
            return
        conn = db()
        a, exam, err = self.load_attempt(aid, u)
        if err:
            conn.close()
            return self.send_json({"error": err}, 404)
        if a["status"] != "ongoing":
            conn.close()
            return self.send_json({"error": "已交卷"}, 400)
        if now_dt() > self.attempt_deadline(a, exam):
            self.finalize_attempt(conn, a, exam)
            conn.close()
            return self.send_json({"error": "时间已到，已自动交卷", "expired": True}, 400)
        answers = body.get("answers") or {}
        clean = {str(k): v for k, v in answers.items()}
        conn.execute("UPDATE attempts SET answers=? WHERE id=?",
                     (json.dumps(clean, ensure_ascii=False), aid))
        conn.commit()
        conn.close()
        self.send_json({"ok": True})

    def api_attempt_submit(self, aid):
        u = self.need_login()
        if not u:
            return
        conn = db()
        a, exam, err = self.load_attempt(aid, u)
        if err:
            conn.close()
            return self.send_json({"error": err}, 404)
        if a["status"] == "ongoing":
            a = self.finalize_attempt(conn, a, exam)
        out = {"ok": True, "score": a["score"], "total_score": exam["total_score"],
               "pass_score": exam["pass_score"],
               "passed": a["score"] is not None and a["score"] >= exam["pass_score"]}
        conn.close()
        self.send_json(out)

    def api_attempt_review(self, aid):
        u = self.need_login()
        if not u:
            return
        conn = db()
        a, exam, err = self.load_attempt(aid, u)
        if err:
            conn.close()
            return self.send_json({"error": err}, 404)
        if a["status"] != "submitted":
            conn.close()
            return self.send_json({"error": "尚未交卷"}, 400)
        if u["role"] != "admin" and not exam["show_answer"] and \
                self.exam_window_state(exam) != "ended":
            conn.close()
            return self.send_json({"error": "该考试暂不开放答案查看"}, 403)
        store = json.loads(a["paper"])
        detail = {d["qid"]: d for d in json.loads(a["detail"] or "[]")}
        full = {f["qid"]: f for f in store["full"]}
        items = []
        for item in store["client"]:
            f = full[item["qid"]]
            d = detail.get(item["qid"], {})
            items.append({**item, "given": d.get("given"), "correct": d.get("correct"),
                          "gained": d.get("gained"), "answer": f["answer"],
                          "orig_answer": f["orig_answer"],
                          "explanation": f["explanation"]})
        out = {"id": a["id"], "exam_title": exam["title"], "score": a["score"],
               "total_score": exam["total_score"], "pass_score": exam["pass_score"],
               "submitted_at": a["submitted_at"], "items": items}
        conn.close()
        self.send_json(out)

    def api_my_results(self):
        u = self.need_login()
        if not u:
            return
        conn = db()
        rows = conn.execute(
            "SELECT a.id, a.exam_id, a.score, a.submitted_at, e.title, e.total_score,"
            " e.pass_score FROM attempts a JOIN exams e ON e.id=a.exam_id"
            " WHERE a.user_id=? AND a.status='submitted' ORDER BY a.id DESC",
            (u["id"],)).fetchall()
        conn.close()
        self.send_json({"rows": [dict(r) for r in rows]})

    # ---------- 刷题练习 ----------
    def record_practice(self, conn, user_id, qid, correct):
        row = conn.execute(
            "SELECT * FROM practice_records WHERE user_id=? AND question_id=?",
            (user_id, qid)).fetchone()
        if not row:
            conn.execute(
                "INSERT INTO practice_records(user_id,question_id,updated_at) VALUES(?,?,?)",
                (user_id, qid, now_str()))
            row = conn.execute(
                "SELECT * FROM practice_records WHERE user_id=? AND question_id=?",
                (user_id, qid)).fetchone()
        if correct:
            streak = row["streak"] + 1
            in_wrong = 0 if streak >= 2 else row["in_wrong"]
            conn.execute(
                "UPDATE practice_records SET correct_count=correct_count+1, streak=?,"
                " in_wrong=?, updated_at=? WHERE user_id=? AND question_id=?",
                (streak, in_wrong, now_str(), user_id, qid))
        else:
            conn.execute(
                "UPDATE practice_records SET wrong_count=wrong_count+1, streak=0,"
                " in_wrong=1, updated_at=? WHERE user_id=? AND question_id=?",
                (now_str(), user_id, qid))

    def api_practice_questions(self, qs):
        u = self.need_login()
        if not u:
            return
        cat_ids = []
        for part in (qs.get("category_ids", [""])[0] or "").split(","):
            if part.strip().isdigit():
                cat_ids.append(int(part))
        qtype = (qs.get("type", [""])[0] or "").strip()
        mode = (qs.get("mode", ["all"])[0] or "all").strip()
        conn = db()
        sql = ("SELECT q.*, c.name AS category_name,"
               " COALESCE(p.correct_count,0) AS pc, COALESCE(p.wrong_count,0) AS pw,"
               " COALESCE(p.in_wrong,0) AS in_wrong, COALESCE(p.favorite,0) AS favorite"
               " FROM questions q JOIN categories c ON c.id=q.category_id"
               " LEFT JOIN practice_records p ON p.question_id=q.id AND p.user_id=?"
               " WHERE 1=1")
        args = [u["id"]]
        if cat_ids:
            sql += " AND q.category_id IN (%s)" % ",".join("?" * len(cat_ids))
            args += cat_ids
        if qtype in ("single", "multi", "judge", "blank"):
            sql += " AND q.type=?"
            args.append(qtype)
        if mode == "wrong":
            sql += " AND p.in_wrong=1"
        elif mode == "favorite":
            sql += " AND p.favorite=1"
        elif mode == "unseen":
            sql += " AND p.question_id IS NULL"
        sql += " ORDER BY q.category_id, q.id"
        rows = conn.execute(sql, args).fetchall()
        conn.close()
        out = []
        for r in rows:
            out.append({"id": r["id"], "category_id": r["category_id"],
                        "category_name": r["category_name"], "type": r["type"],
                        "stem": r["stem"], "options": json.loads(r["options"] or "[]"),
                        "answer": r["answer"], "explanation": r["explanation"],
                        "difficulty": r["difficulty"],
                        "correct_count": r["pc"], "wrong_count": r["pw"],
                        "in_wrong": bool(r["in_wrong"]), "favorite": bool(r["favorite"])})
        self.send_json({"rows": out})

    def api_practice_answer(self, body):
        u = self.need_login()
        if not u:
            return
        qid = int(body.get("question_id") or 0)
        conn = db()
        q = conn.execute("SELECT * FROM questions WHERE id=?", (qid,)).fetchone()
        if not q:
            conn.close()
            return self.send_json({"error": "题目不存在"}, 404)
        correct = grade_answer(q["type"], q["answer"], body.get("given"))
        self.record_practice(conn, u["id"], qid, correct)
        conn.commit()
        rec = conn.execute(
            "SELECT * FROM practice_records WHERE user_id=? AND question_id=?",
            (u["id"], qid)).fetchone()
        conn.close()
        self.send_json({"ok": True, "correct": correct, "answer": q["answer"],
                        "explanation": q["explanation"],
                        "in_wrong": bool(rec["in_wrong"]), "streak": rec["streak"]})

    def api_practice_favorite(self, body):
        u = self.need_login()
        if not u:
            return
        qid = int(body.get("question_id") or 0)
        fav = 1 if body.get("favorite") else 0
        conn = db()
        if not conn.execute("SELECT id FROM questions WHERE id=?", (qid,)).fetchone():
            conn.close()
            return self.send_json({"error": "题目不存在"}, 404)
        conn.execute(
            "INSERT INTO practice_records(user_id,question_id,favorite,updated_at)"
            " VALUES(?,?,?,?) ON CONFLICT(user_id,question_id)"
            " DO UPDATE SET favorite=excluded.favorite, updated_at=excluded.updated_at",
            (u["id"], qid, fav, now_str()))
        conn.commit()
        conn.close()
        self.send_json({"ok": True, "favorite": bool(fav)})

    def api_practice_stats(self):
        u = self.need_login()
        if not u:
            return
        conn = db()
        total_q = conn.execute("SELECT COUNT(*) AS n FROM questions").fetchone()["n"]
        agg = conn.execute(
            "SELECT COALESCE(SUM(correct_count),0) AS c, COALESCE(SUM(wrong_count),0) AS w,"
            " COALESCE(SUM(in_wrong),0) AS wrong_n, COALESCE(SUM(favorite),0) AS fav_n,"
            " COUNT(*) AS seen FROM practice_records WHERE user_id=?",
            (u["id"],)).fetchone()
        cats = conn.execute(
            "SELECT c.name, COALESCE(SUM(p.correct_count),0) AS c,"
            " COALESCE(SUM(p.wrong_count),0) AS w FROM categories c"
            " LEFT JOIN questions q ON q.category_id=c.id"
            " LEFT JOIN practice_records p ON p.question_id=q.id AND p.user_id=?"
            " GROUP BY c.id ORDER BY c.id", (u["id"],)).fetchall()
        conn.close()
        self.send_json({"total_questions": total_q, "seen": agg["seen"],
                        "correct": agg["c"], "wrong": agg["w"],
                        "wrong_book": agg["wrong_n"], "favorites": agg["fav_n"],
                        "categories": [dict(r) for r in cats]})

    # ---------- 成绩统计 ----------
    def api_exam_stats(self, eid):
        if not self.need_admin():
            return
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        rows = conn.execute(
            "SELECT a.*, u.username, u.name, u.dept, u.role FROM attempts a"
            " JOIN users u ON u.id=a.user_id WHERE a.exam_id=? AND a.status='submitted'"
            " ORDER BY a.score DESC", (eid,)).fetchall()
        # 姓名+部门一致视为同一个人，折叠后每人取最高分计入总体统计
        def person_key(r):
            name = (r["name"] or "").strip()
            dept = (r["dept"] or "").strip()
            return (name, dept) if name else ("#%s" % r["user_id"], dept)
        best = {}
        counts = {}
        for r in rows:
            k = person_key(r)
            counts[k] = counts.get(k, 0) + 1
            if k not in best or r["score"] > best[k]["score"]:
                best[k] = r
        scores = [r["score"] for r in best.values()]
        total_score = exam["total_score"] or 0
        stats = {"participants": len(scores), "attempts": len(rows)}
        if scores:
            stats.update({
                "avg": round(sum(scores) / len(scores), 2),
                "max": max(scores), "min": min(scores),
                "pass_count": sum(1 for s in scores if s >= exam["pass_score"]),
                "pass_rate": round(100.0 * sum(1 for s in scores if s >= exam["pass_score"])
                                   / len(scores), 1),
            })
            buckets = {"0-59%": 0, "60-69%": 0, "70-79%": 0, "80-89%": 0, "90-100%": 0}
            for s in scores:
                pct = (s / total_score * 100) if total_score else 0
                if pct < 60:
                    buckets["0-59%"] += 1
                elif pct < 70:
                    buckets["60-69%"] += 1
                elif pct < 80:
                    buckets["70-79%"] += 1
                elif pct < 90:
                    buckets["80-89%"] += 1
                else:
                    buckets["90-100%"] += 1
            stats["distribution"] = buckets
        else:
            stats.update({"avg": None, "max": None, "min": None,
                          "pass_count": 0, "pass_rate": None, "distribution": {}})
        # 每题正确率（全部已交卷记录）
        qstat = {}
        qinfo = {}
        for r in rows:
            store = json.loads(r["paper"])
            for f in store["full"]:
                qinfo[f["qid"]] = {"stem": f["stem"], "type": f["type"]}
            for d in json.loads(r["detail"] or "[]"):
                qs = qstat.setdefault(d["qid"], {"n": 0, "ok": 0})
                qs["n"] += 1
                if d["correct"]:
                    qs["ok"] += 1
        per_question = []
        for qid, qs in qstat.items():
            info = qinfo.get(qid, {})
            per_question.append({"qid": qid, "stem": info.get("stem", ""),
                                 "type": info.get("type", ""),
                                 "type_name": TYPE_NAMES.get(info.get("type", ""), ""),
                                 "n": qs["n"], "ok": qs["ok"],
                                 "rate": round(100.0 * qs["ok"] / qs["n"], 1) if qs["n"] else None})
        per_question.sort(key=lambda x: (x["rate"] is None, x["rate"]))
        attempts_out = [{"id": r["id"], "username": r["username"], "name": r["name"],
                         "dept": r["dept"], "role": r["role"], "score": r["score"],
                         "submitted_at": r["submitted_at"],
                         "attempt_count": counts[person_key(r)],
                         "passed": r["score"] >= exam["pass_score"]}
                        for r in sorted(best.values(), key=lambda x: -x["score"])]
        conn.close()
        self.send_json({"exam": {"id": exam["id"], "title": exam["title"],
                                 "total_score": total_score,
                                 "pass_score": exam["pass_score"]},
                        "stats": stats, "per_question": per_question,
                        "attempts": attempts_out})

    def api_exam_export_scores(self, eid):
        if not self.need_admin():
            return
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        rows = conn.execute(
            "SELECT a.*, u.username, u.name, u.dept FROM attempts a"
            " JOIN users u ON u.id=a.user_id WHERE a.exam_id=? AND a.status='submitted'"
            " ORDER BY a.score DESC", (eid,)).fetchall()
        conn.close()
        # 姓名+部门一致视为同一个人，只导出最高分一行
        best = {}
        counts = {}
        for a in rows:
            name = (a["name"] or "").strip()
            k = (name, (a["dept"] or "").strip()) if name else ("#%s" % a["user_id"], "")
            counts[k] = counts.get(k, 0) + 1
            if k not in best or a["score"] > best[k]["score"]:
                best[k] = a
        folded = sorted(best.values(), key=lambda x: -x["score"])
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "成绩"
        for i, h in enumerate(["用户名", "姓名", "部门", "成绩", "满分", "及格线",
                               "是否及格", "交卷时间", "答题次数"], 1):
            c = ws.cell(row=1, column=i, value=h)
            header_style(c)
        for r, a in enumerate(folded, 2):
            name = (a["name"] or "").strip()
            k = (name, (a["dept"] or "").strip()) if name else ("#%s" % a["user_id"], "")
            vals = [a["username"], a["name"], a["dept"], a["score"], exam["total_score"],
                    exam["pass_score"], "及格" if a["score"] >= exam["pass_score"] else "不及格",
                    a["submitted_at"], counts[k]]
            for i, v in enumerate(vals, 1):
                ws.cell(row=r, column=i, value=v)
        for i, w in enumerate([16, 12, 14, 10, 10, 10, 10, 20, 10], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        self.send_file(xlsx_bytes(wb), "成绩导出.xlsx")

    # ---------- 成绩明细（按日期筛选、折叠、每次明细、合格天数） ----------
    def api_exam_score_detail(self, eid, qs):
        if not self.need_admin():
            return
        today = now_dt().strftime("%Y-%m-%d")
        start = (qs.get("start") or [today])[0].strip() or today
        end = (qs.get("end") or [today])[0].strip() or today
        try:
            datetime.strptime(start, "%Y-%m-%d")
            datetime.strptime(end, "%Y-%m-%d")
        except ValueError:
            return self.send_json({"error": "日期格式不正确"}, 400)
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            return self.send_json({"error": "考试不存在"}, 404)
        rows = conn.execute(
            "SELECT a.id, a.score, a.submitted_at, a.user_id, u.username, u.name, u.dept, u.role"
            " FROM attempts a JOIN users u ON u.id=a.user_id"
            " WHERE a.exam_id=? AND a.status='submitted'"
            " AND substr(a.submitted_at,1,10) BETWEEN ? AND ?"
            " ORDER BY a.submitted_at", (eid, start, end)).fetchall()
        conn.close()
        people = {}
        for r in rows:
            name = (r["name"] or "").strip()
            k = (name, (r["dept"] or "").strip()) if name else ("#%s" % r["user_id"], "")
            p = people.setdefault(k, {"name": r["name"], "dept": r["dept"],
                                      "username": r["username"], "role": r["role"],
                                      "attempts": [], "daily": {}})
            p["attempts"].append({"id": r["id"], "score": r["score"],
                                  "submitted_at": r["submitted_at"],
                                  "passed": r["score"] >= exam["pass_score"]})
            day = r["submitted_at"][:10]
            if day not in p["daily"] or r["score"] > p["daily"][day]:
                p["daily"][day] = r["score"]
        out = []
        for p in people.values():
            best = max(a["score"] for a in p["attempts"])
            out.append({"name": p["name"], "dept": p["dept"],
                        "username": p["username"], "role": p["role"],
                        "best_score": best, "passed": best >= exam["pass_score"],
                        "attempt_count": len(p["attempts"]),
                        "joined_days": len(p["daily"]),
                        "qualified_days": sum(1 for v in p["daily"].values()
                                              if v >= exam["pass_score"]),
                        "attempts": p["attempts"]})
        out.sort(key=lambda x: -x["best_score"])
        # 前三名徽章：按最高分名次（并列同名次，下一名次顺延），只回徽章等级不回名次文字
        rank, prev = 0, None
        for i, p in enumerate(out):
            if p["best_score"] != prev:
                rank, prev = i + 1, p["best_score"]
            p["medal"] = rank if rank <= 3 else 0
        self.send_json({"start": start, "end": end, "people": out,
                        "total_people": len(out), "total_attempts": len(rows)})

    # ---------- 用户端活动周任务进度 ----------
    def api_my_task_progress(self):
        u = self.need_login()
        if not u:
            return
        # 活动周任务参数：2026-12-21 至 12-27，累计 5 天每日最高分>=80 完成
        start, end, need_days, need_score = "2026-12-21", "2026-12-27", 5, 80
        conn = db()
        # 任务对应最后发布的一场考试
        exam = conn.execute(
            "SELECT * FROM exams WHERE status='published'"
            " ORDER BY published_at DESC, id DESC LIMIT 1").fetchone()
        if not exam:
            conn.close()
            return self.send_json({"has_task": False})
        name = (u["name"] or "").strip()
        if name:
            rows = conn.execute(
                "SELECT a.score, a.submitted_at FROM attempts a"
                " JOIN users x ON x.id=a.user_id"
                " WHERE a.exam_id=? AND a.status='submitted'"
                " AND trim(x.name)=? AND trim(coalesce(x.dept,''))=?"
                " AND substr(a.submitted_at,1,10) BETWEEN ? AND ?",
                (exam["id"], name, (u["dept"] or "").strip(), start, end)).fetchall()
        else:
            rows = conn.execute(
                "SELECT score, submitted_at FROM attempts"
                " WHERE exam_id=? AND user_id=? AND status='submitted'"
                " AND substr(submitted_at,1,10) BETWEEN ? AND ?",
                (exam["id"], u["id"], start, end)).fetchall()
        conn.close()
        daily = {}
        for r in rows:
            day = r["submitted_at"][:10]
            if day not in daily or r["score"] > daily[day]:
                daily[day] = r["score"]
        d0 = datetime.strptime(start, "%Y-%m-%d").date()
        dates = [(d0 + timedelta(days=i)).isoformat() for i in range(7)]
        days = [{"date": d, "score": daily.get(d),
                 "qualified": daily.get(d) is not None and daily[d] >= need_score}
                for d in dates]
        qualified = sum(1 for d in days if d["qualified"])
        self.send_json({"has_task": True, "exam_title": exam["title"],
                        "start": start, "end": end, "need_days": need_days,
                        "need_score": need_score, "days": days,
                        "qualified_days": qualified,
                        "done": qualified >= need_days,
                        "today": now_dt().strftime("%Y-%m-%d")})

    # ---------- 按日期统计（活动周奖励：参与天数 + 每日最高分达标） ----------
    def by_date_data(self, eid, qs):
        """返回 (exam, dates, people) 或 None（已发送错误响应）。
        口径：姓名+部门折叠为一人；每日取最高分；参与天数=有交卷的天数；
        达标天数=每日最高分>=min_score 的天数；获奖=参与天数>=min_days 且达标天数>=min_days。
        默认活动周 2026-12-21 至 2026-12-27、5 天、80 分（均包含本数）。"""
        def q(name, default):
            v = (qs.get(name) or [""])[0].strip()
            return v or default
        start, end = q("start", "2026-12-21"), q("end", "2026-12-27")
        try:
            d0 = datetime.strptime(start, "%Y-%m-%d").date()
            d1 = datetime.strptime(end, "%Y-%m-%d").date()
            min_days = int(q("min_days", "5"))
            min_score = float(q("min_score", "80"))
        except ValueError:
            self.send_json({"error": "日期或参数格式不正确"}, 400)
            return None
        if d1 < d0 or (d1 - d0).days > 62:
            self.send_json({"error": "日期范围不正确（最多 63 天）"}, 400)
            return None
        dates = [(d0 + timedelta(days=i)).isoformat()
                 for i in range((d1 - d0).days + 1)]
        conn = db()
        exam = conn.execute("SELECT * FROM exams WHERE id=?", (eid,)).fetchone()
        if not exam:
            conn.close()
            self.send_json({"error": "考试不存在"}, 404)
            return None
        rows = conn.execute(
            "SELECT a.score, a.submitted_at, a.user_id, u.username, u.name, u.dept, u.role"
            " FROM attempts a JOIN users u ON u.id=a.user_id"
            " WHERE a.exam_id=? AND a.status='submitted'"
            " AND substr(a.submitted_at,1,10) BETWEEN ? AND ?",
            (eid, start, end)).fetchall()
        conn.close()
        people = {}
        for a in rows:
            name = (a["name"] or "").strip()
            k = (name, (a["dept"] or "").strip()) if name else ("#%s" % a["user_id"], "")
            p = people.setdefault(k, {"name": a["name"], "dept": a["dept"],
                                      "username": a["username"], "role": a["role"],
                                      "daily": {}, "attempts": 0})
            day = a["submitted_at"][:10]
            p["attempts"] += 1
            if day not in p["daily"] or a["score"] > p["daily"][day]:
                p["daily"][day] = a["score"]
        out = []
        for p in people.values():
            daily = [p["daily"].get(d) for d in dates]
            joined = sum(1 for v in daily if v is not None)
            passed = sum(1 for v in daily if v is not None and v >= min_score)
            out.append({**p, "daily": daily, "joined_days": joined,
                        "passed_days": passed,
                        "awarded": joined >= min_days and passed >= min_days})
        out.sort(key=lambda x: (not x["awarded"], -x["passed_days"],
                                -x["joined_days"], x["name"] or ""))
        return exam, dates, out, min_days, min_score

    def api_exam_stats_by_date(self, eid, qs):
        if not self.need_admin():
            return
        r = self.by_date_data(eid, qs)
        if not r:
            return
        exam, dates, people, min_days, min_score = r
        self.send_json({"exam": {"id": exam["id"], "title": exam["title"],
                                 "total_score": exam["total_score"]},
                        "dates": dates, "min_days": min_days,
                        "min_score": min_score, "people": people,
                        "awarded_count": sum(1 for p in people if p["awarded"])})

    def api_exam_export_by_date(self, eid, qs):
        if not self.need_admin():
            return
        r = self.by_date_data(eid, qs)
        if not r:
            return
        exam, dates, people, min_days, min_score = r
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "按日期统计"
        heads = ["姓名", "部门"] + [d[5:] + "最高分" for d in dates] + \
                ["参与天数", "达标天数", "答题次数", "是否获奖"]
        for i, h in enumerate(heads, 1):
            header_style(ws.cell(row=1, column=i, value=h))
        for r_i, p in enumerate(people, 2):
            vals = [p["name"], p["dept"]] + \
                   [v if v is not None else "" for v in p["daily"]] + \
                   [p["joined_days"], p["passed_days"], p["attempts"],
                    "是" if p["awarded"] else "否"]
            for i, v in enumerate(vals, 1):
                ws.cell(row=r_i, column=i, value=v)
        widths = [12, 14] + [11] * len(dates) + [10, 10, 10, 10]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        self.send_file(xlsx_bytes(wb), "按日期统计导出.xlsx")


def main():
    global SECRET
    os.makedirs(os.path.dirname(DB_PATH) or ".", exist_ok=True)
    SECRET = get_secret()
    init_db()
    srv = ThreadingHTTPServer(("0.0.0.0", PORT), Handler)
    print("exam system listening on :%d (db=%s)" % (PORT, DB_PATH), flush=True)
    srv.serve_forever()

if __name__ == "__main__":
    main()
