# -*- coding: utf-8 -*-
"""Business logic of the stock-check program (barcode scan -> totals -> upload file -> storage)."""
import datetime
import hashlib
import io
import json
import os
import re
import secrets
import sqlite3
import threading
import sys

import xlsxio

PRICE_NAMES = ["소비자가"] + ["판매가 %d" % i for i in range(1, 11)]
MASTER_COLS = ["바코드", "상품명", "규격", "입고단가", "판매가", "최초저장일", "최종갱신일", "소비자가"] + ["판매가 %d" % i for i in range(1, 11)]
MASTER_FIELDS = ["bc", "name", "spec", "cost", "price", "first_saved", "last_updated", "cons"] + ["p%d" % i for i in range(1, 11)]
STORE_COLS = ["바코드", "상품명", "규격", "입고단가", "판매가", "누적수량", "최근수량", "최근일자", "최근작업", "입고횟수", "최초일자"]
STORE_FIELDS = ["bc", "name", "spec", "cost", "price", "total_qty", "last_qty", "last_date", "last_job", "cnt", "first_date"]
LOG_COLS = ["작업 (일자 | 작업명)", "저장일자", "작업명", "바코드", "상품명", "규격", "수량", "입고단가", "판매가", "입고금액", "작업자"]
LOG_FIELDS = ["wkey", "date", "job", "bc", "name", "spec", "qty", "cost", "price", "amount", "worker"]
LIST_COLS = ["작업 (일자 | 작업명)", "저장일자", "작업명", "상품 종류", "총 수량", "입고금액", "줄 수", "저장시각", "소속", "이름", "직위", "작업자"]
LIST_FIELDS = ["wkey", "date", "job", "kinds", "total_qty", "total_amt", "rows", "saved_at", "team", "name", "pos", "worker"]

MODES = ["DB 우선 → 백업", "DB만", "DB_백업만"]
DEFAULTS = {
    "app_title": "바코드 재고체크",
    "digits": "13",
    "defqty": "1",
    "store_mode": "누적",       # 누적 / 덮어쓰기
    "sound": "1",
    "price_kind": "판매가",
    "lookup_mode": MODES[0],
    "db_cols": "[]",
    "map_bc": "바코드", "map_name": "상품명", "map_spec": "규격", "map_cost": "입고단가", "map_price": "판매가", "map_qty": "입고수량",
    "db_file": "",
    "dup_col": "", "dup_order": "", "dup_tie": "첫 행",   # 같은 바코드가 여러 줄일 때 어느 줄을 쓸지
    "auto_on": "0", "auto_time": "06:00", "auto_dir": "", "auto_prefix": "재고관리Python_auto", "auto_keep": "7", "auto_master": "1",
    "auto_last": "", "auto_msg": "",     # 모바일 파일 자동 저장(예약): 마지막 실행 날짜 / 결과 메시지
}


def is_network_path(p):
    """네트워크 위치인지 (Windows: \\\\서버\\공유 또는 매핑된 네트워크 드라이브)"""
    try:
        p = os.path.abspath(p)
        if p.startswith("\\\\"):
            return True
        if sys.platform.startswith("win") and len(p) > 1 and p[1] == ":":
            import ctypes
            return ctypes.windll.kernel32.GetDriveTypeW(p[:2] + "\\") == 4
    except Exception:
        pass
    return False


class AppError(Exception):
    def __init__(self, msg, code=400):
        Exception.__init__(self, msg)
        self.msg = msg
        self.code = code


def norm(h):
    return re.sub(r"[\s_]+", "", str(h if h is not None else "")).lower()


def today():
    return datetime.date.today().isoformat()


def now():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")


def to_num(v, default=0.0):
    if v is None or v == "":
        return default
    if isinstance(v, (int, float)):
        return v
    try:
        s = str(v).replace(",", "").strip()
        f = float(s)
        return int(f) if f == int(f) and abs(f) < 1e15 else f
    except ValueError:
        return default


def is_num(v):
    if v is None or v == "":
        return False
    if isinstance(v, (int, float)):
        return True
    try:
        float(str(v).replace(",", "").strip())
        return True
    except ValueError:
        return False


def bc_text(v):
    """cell value -> barcode text (numbers keep all digits, no '.0')"""
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return str(v)


def hash_pw(pw, salt=None):
    salt = salt or secrets.token_hex(8)
    h = hashlib.pbkdf2_hmac("sha256", pw.encode("utf-8"), salt.encode("ascii"), 60000).hex()
    return salt, h


class Core:
    def __init__(self, path):
        self.path = path
        self.local = threading.local()
        self.lock = threading.RLock()
        self.sessions = {}
        c = self.conn()
        c.executescript("""
        CREATE TABLE IF NOT EXISTS settings(k TEXT PRIMARY KEY, v TEXT);
        CREATE TABLE IF NOT EXISTS users(id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE, team TEXT DEFAULT '', name TEXT DEFAULT '',
            pos TEXT DEFAULT '', salt TEXT, pw TEXT, role TEXT DEFAULT 'user', must_change INTEGER DEFAULT 0, created TEXT);
        CREATE TABLE IF NOT EXISTS db_rows(id INTEGER PRIMARY KEY AUTOINCREMENT, bc TEXT, d TEXT);
        CREATE INDEX IF NOT EXISTS ix_db_bc ON db_rows(bc);
        CREATE TABLE IF NOT EXISTS master(bc TEXT PRIMARY KEY, name TEXT, spec TEXT, cost, price, first_saved TEXT, last_updated TEXT, cons,
            p1,p2,p3,p4,p5,p6,p7,p8,p9,p10);
        CREATE TABLE IF NOT EXISTS store(bc TEXT PRIMARY KEY, name TEXT, spec TEXT, cost, price, total_qty, last_qty, last_date TEXT, last_job TEXT, cnt, first_date TEXT);
        CREATE TABLE IF NOT EXISTS worklog(id INTEGER PRIMARY KEY AUTOINCREMENT, wkey TEXT, date TEXT, job TEXT, bc TEXT, name TEXT, spec TEXT, qty, cost, price, amount, worker TEXT);
        CREATE INDEX IF NOT EXISTS ix_log_key ON worklog(wkey);
        CREATE INDEX IF NOT EXISTS ix_log_date ON worklog(date);
        CREATE TABLE IF NOT EXISTS worklist(wkey TEXT PRIMARY KEY, date TEXT, job TEXT, kinds, total_qty, total_amt, rows, saved_at TEXT, team TEXT, name TEXT, pos TEXT, worker TEXT);
        CREATE TABLE IF NOT EXISTS scan_rows(id INTEGER PRIMARY KEY AUTOINCREMENT, user_id INTEGER, bc TEXT, qty);
        CREATE INDEX IF NOT EXISTS ix_scan_u ON scan_rows(user_id);
        CREATE TABLE IF NOT EXISTS scan_meta(user_id INTEGER PRIMARY KEY, job TEXT, date TEXT, worker TEXT, mode TEXT);
        """)
        c.commit()
        for k, v in DEFAULTS.items():
            c.execute("INSERT OR IGNORE INTO settings(k,v) VALUES(?,?)", (k, v))
        if c.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
            salt, h = hash_pw("admin")
            c.execute("INSERT INTO users(username,name,salt,pw,role,must_change,created) VALUES('admin','관리자',?,?,'admin',1,?)", (salt, h, now()))
        c.commit()

    # ------------------------------------------------------------ connection / settings
    def conn(self):
        c = getattr(self.local, "c", None)
        if c is None:
            c = sqlite3.connect(self.path, timeout=60)
            c.row_factory = sqlite3.Row
            if is_network_path(self.path):
                # 네트워크 폴더(\\서버\공유, 매핑 드라이브)에서는 WAL 이 안전하지 않아 일반 저널 + 완전 동기 저장을 씁니다
                c.execute("PRAGMA journal_mode=DELETE")
                c.execute("PRAGMA synchronous=FULL")
            else:
                c.execute("PRAGMA journal_mode=WAL")
                c.execute("PRAGMA synchronous=NORMAL")
            self.local.c = c
        return c

    def get(self, k):
        r = self.conn().execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
        return r[0] if r else DEFAULTS.get(k, "")

    def put(self, k, v):
        self.conn().execute("INSERT INTO settings(k,v) VALUES(?,?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (k, str(v)))
        self.conn().commit()

    def settings(self):
        out = {}
        for k in DEFAULTS:
            out[k] = self.get(k)
        out["db_cols"] = json.loads(out["db_cols"] or "[]")
        return out

    def save_settings(self, d):
        for k in ("app_title", "digits", "defqty", "store_mode", "sound", "price_kind", "lookup_mode",
                  "map_bc", "map_name", "map_spec", "map_cost", "map_price", "map_qty", "dup_col", "dup_order", "dup_tie"):
            if k in d:
                v = str(d[k]).strip()
                if k == "digits":
                    if not v.isdigit():
                        raise AppError("기준 자리수는 숫자(0 = 검사 안 함)로 입력하세요.")
                if k == "defqty":
                    if not is_num(v) or to_num(v) <= 0:
                        raise AppError("기본 수량은 0보다 큰 숫자여야 합니다.")
                if k == "dup_tie" and v not in ("첫 행", "마지막 행"):
                    raise AppError("같은 순위일 때 사용할 줄이 올바르지 않습니다.")
                if k == "app_title" and not v:
                    raise AppError("프로그램 이름을 비워 둘 수 없습니다.")
                if k == "store_mode" and v not in ("누적", "덮어쓰기"):
                    raise AppError("보관함 수량 반영 방식이 올바르지 않습니다.")
                if k == "price_kind" and v not in ("판매가", "입고단가") + tuple(PRICE_NAMES):
                    raise AppError("가격 종류가 올바르지 않습니다.")
                self.put(k, v)

    # ------------------------------------------------------------ users / auth
    def label_of(self, u):
        name = (u["name"] or u["username"]).strip()
        tp = "/".join(x for x in ((u["team"] or "").strip(), (u["pos"] or "").strip()) if x)
        return "%s (%s)" % (name, tp) if tp else name

    def user_public(self, u):
        return {"id": u["id"], "username": u["username"], "team": u["team"], "name": u["name"], "pos": u["pos"],
                "role": u["role"], "must_change": bool(u["must_change"]), "label": self.label_of(u)}

    def login(self, username, password):
        u = self.conn().execute("SELECT * FROM users WHERE username=?", (username.strip(),)).fetchone()
        if not u:
            raise AppError("아이디 또는 비밀번호가 맞지 않습니다.", 401)
        _, h = hash_pw(password, u["salt"])
        if not secrets.compare_digest(h, u["pw"]):
            raise AppError("아이디 또는 비밀번호가 맞지 않습니다.", 401)
        tok = secrets.token_hex(16)
        self.sessions[tok] = u["id"]
        return tok, self.user_public(u)

    def user_by_token(self, tok):
        uid = self.sessions.get(tok or "")
        if not uid:
            return None
        u = self.conn().execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        return u

    def logout(self, tok):
        self.sessions.pop(tok or "", None)

    def change_password(self, u, old, new, force=False):
        if len(new) < 4:
            raise AppError("비밀번호는 4자 이상으로 정하세요.")
        _, h = hash_pw(old, u["salt"])
        if not secrets.compare_digest(h, u["pw"]):
            raise AppError("현재 비밀번호가 맞지 않습니다.")
        salt, h = hash_pw(new)
        self.conn().execute("UPDATE users SET salt=?, pw=?, must_change=0 WHERE id=?", (salt, h, u["id"]))
        self.conn().commit()

    def verify_pw(self, u, pw):
        _, h = hash_pw(pw or "", u["salt"])
        return secrets.compare_digest(h, u["pw"])

    def users_list(self):
        return [self.user_public(u) for u in self.conn().execute("SELECT * FROM users ORDER BY role='admin' DESC, id")]

    def user_save(self, d):
        c = self.conn()
        username = str(d.get("username", "")).strip()
        role = "admin" if d.get("role") == "admin" else "user"
        if not re.fullmatch(r"[A-Za-z0-9_.\-]{2,30}", username):
            raise AppError("아이디는 영문·숫자·_ . - 2~30자로 입력하세요.")
        fields = (str(d.get("team", "")).strip(), str(d.get("name", "")).strip(), str(d.get("pos", "")).strip())
        pw = str(d.get("password", ""))
        uid = d.get("id")
        if uid:
            u = c.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
            if not u:
                raise AppError("계정을 찾을 수 없습니다.")
            if u["role"] == "admin" and role != "admin":
                if c.execute("SELECT COUNT(*) FROM users WHERE role='admin'").fetchone()[0] <= 1:
                    raise AppError("관리자 계정이 최소 1개는 있어야 합니다.")
            dup = c.execute("SELECT id FROM users WHERE username=? AND id<>?", (username, uid)).fetchone()
            if dup:
                raise AppError("이미 있는 아이디입니다.")
            c.execute("UPDATE users SET username=?, team=?, name=?, pos=?, role=? WHERE id=?", (username,) + fields + (role, uid))
            if pw:
                if len(pw) < 4:
                    raise AppError("비밀번호는 4자 이상으로 정하세요.")
                salt, h = hash_pw(pw)
                c.execute("UPDATE users SET salt=?, pw=?, must_change=1 WHERE id=?", (salt, h, uid))
        else:
            if c.execute("SELECT id FROM users WHERE username=?", (username,)).fetchone():
                raise AppError("이미 있는 아이디입니다.")
            if len(pw) < 4:
                raise AppError("비밀번호는 4자 이상으로 정하세요.")
            salt, h = hash_pw(pw)
            c.execute("INSERT INTO users(username,team,name,pos,salt,pw,role,must_change,created) VALUES(?,?,?,?,?,?,?,1,?)",
                      (username,) + fields + (salt, h, role, now()))
        c.commit()

    def user_delete(self, uid, me):
        c = self.conn()
        u = c.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not u:
            raise AppError("계정을 찾을 수 없습니다.")
        if u["id"] == me["id"]:
            raise AppError("지금 로그인한 계정은 삭제할 수 없습니다.")
        if u["role"] == "admin" and c.execute("SELECT COUNT(*) FROM users WHERE role='admin'").fetchone()[0] <= 1:
            raise AppError("관리자 계정이 최소 1개는 있어야 합니다.")
        c.execute("DELETE FROM users WHERE id=?", (uid,))
        c.execute("DELETE FROM scan_rows WHERE user_id=?", (uid,))
        c.execute("DELETE FROM scan_meta WHERE user_id=?", (uid,))
        c.commit()
        for t in [t for t, i in self.sessions.items() if i == uid]:
            self.sessions.pop(t, None)

    def workers(self):
        return [self.label_of(u) for u in self.conn().execute("SELECT * FROM users ORDER BY id")]

    # ------------------------------------------------------------ DB mapping / lookup
    def db_cols(self):
        return json.loads(self.get("db_cols") or "[]")

    def col_map(self):
        cols = self.db_cols()
        nm = {norm(c): i for i, c in enumerate(cols)}
        m = {}
        for key in ("bc", "name", "spec", "cost", "price", "qty"):
            want = norm(self.get("map_" + key))
            m[key] = nm.get(want, -1)
        return m, cols

    # ---- 같은 바코드가 DB에 여러 줄 (낱개/묶음 등) 있을 때 어느 줄을 쓸지
    def dup_rule(self):
        cols = self.col_map()[1]
        col = self.get("dup_col")
        idx = next((i for i, c in enumerate(cols) if norm(c) == norm(col)), -1) if col else -1
        order = [norm(x) for x in re.split(r"[,\n，/]+", self.get("dup_order") or "") if x.strip()]
        return idx, order, self.get("dup_tie") == "마지막 행"

    @staticmethod
    def dup_key(rule, rid, d):
        idx, order, last = rule
        rank = len(order)
        if 0 <= idx < len(d):
            v = norm(cell_text(d[idx]))
            if v in order:
                rank = order.index(v)
        return (rank, -rid if last else rid)

    def dup_skip_ids(self):
        """ids of DB rows that are NOT used because the same barcode has a preferred row"""
        c = self.conn()
        rule = self.dup_rule()
        skip = set()
        for (bc,) in c.execute("SELECT bc FROM db_rows GROUP BY bc HAVING COUNT(*)>1").fetchall():
            rows = [(rid, json.loads(d)) for rid, d in c.execute("SELECT id,d FROM db_rows WHERE bc=?", (bc,))]
            best = min(rows, key=lambda x: self.dup_key(rule, x[0], x[1]))[0]
            skip.update(rid for rid, _ in rows if rid != best)
        return skip

    def dup_info(self, limit=60):
        c = self.conn()
        cm, cols = self.col_map()
        rule = self.dup_rule()
        groups = c.execute("SELECT COUNT(*) FROM (SELECT bc FROM db_rows GROUP BY bc HAVING COUNT(*)>1)").fetchone()[0]
        extra = c.execute("SELECT COALESCE(SUM(n-1),0) FROM (SELECT COUNT(*) n FROM db_rows GROUP BY bc HAVING n>1)").fetchone()[0]
        ex = []
        for (bc,) in c.execute("SELECT bc FROM db_rows GROUP BY bc HAVING COUNT(*)>1 ORDER BY MIN(id) LIMIT ?", (limit,)).fetchall():
            rows = [(rid, json.loads(d)) for rid, d in c.execute("SELECT id,d FROM db_rows WHERE bc=? ORDER BY id", (bc,))]
            best = min(rows, key=lambda x: self.dup_key(rule, x[0], x[1]))[0]
            items = []
            for rid, d in rows:
                def g(k):
                    i = cm[k]
                    return d[i] if 0 <= i < len(d) else None
                items.append({"unit": cell_text(d[rule[0]]) if 0 <= rule[0] < len(d) else "", "name": cell_text(g("name")), "spec": cell_text(g("spec")),
                              "price": g("price"), "qty": g("qty"), "used": rid == best})
            ex.append({"bc": bc, "items": items})
        return {"groups": groups, "extra": extra, "examples": ex, "col": cols[rule[0]] if 0 <= rule[0] < len(cols) else ""}

    def db_find(self, bc, cmap=None):
        """the DB row to use for this barcode (duplicates: by the priority rule) -> dict or None"""
        cm = cmap or self.col_map()[0]
        rows = self.conn().execute("SELECT id,d FROM db_rows WHERE bc=? ORDER BY id", (bc,)).fetchall()
        if not rows:
            return None
        if len(rows) == 1:
            rid, raw = rows[0]
            d = json.loads(raw)
        else:
            rule = self.dup_rule()
            rid, d = min(((r[0], json.loads(r[1])) for r in rows), key=lambda x: self.dup_key(rule, x[0], x[1]))

        def g(k):
            i = cm[k]
            return d[i] if 0 <= i < len(d) else None
        return {"name": cell_text(g("name")), "spec": cell_text(g("spec")), "cost": g("cost"), "price": g("price"), "qty": g("qty"), "row": d, "dups": len(rows)}

    def master_find(self, bc):
        r = self.conn().execute("SELECT * FROM master WHERE bc=?", (bc,)).fetchone()
        return dict(r) if r else None

    def lookup(self, bc, mode=None, cmap=None):
        """-> dict(found, src, name, spec, cost, price, qty)"""
        mode = mode or self.get("lookup_mode")
        res = {"found": False, "src": "", "name": "", "spec": "", "cost": None, "price": None, "qty": None}
        if mode in (MODES[0], MODES[1]):
            r = self.db_find(bc, cmap)
            if r:
                res.update(found=True, src="DB", name=r["name"], spec=r["spec"], cost=r["cost"], price=r["price"], qty=r["qty"])
                return res
        if mode in (MODES[0], MODES[2]):
            r = self.master_find(bc)
            if r:
                res.update(found=True, src="백업", name=r["name"] or "", spec=r["spec"] or "", cost=r["cost"], price=r["price"])
                return res
        return res

    # ------------------------------------------------------------ scan (current work, per user)
    def scan_meta(self, u):
        c = self.conn()
        r = c.execute("SELECT * FROM scan_meta WHERE user_id=?", (u["id"],)).fetchone()
        if not r:
            c.execute("INSERT INTO scan_meta(user_id,job,date,worker,mode) VALUES(?,?,?,?,?)", (u["id"], "", today(), self.label_of(u), self.get("lookup_mode")))
            c.commit()
            r = c.execute("SELECT * FROM scan_meta WHERE user_id=?", (u["id"],)).fetchone()
        return dict(r)

    def scan_set_meta(self, u, d):
        self.scan_meta(u)
        c = self.conn()
        for k in ("job", "date", "worker", "mode"):
            if k in d:
                v = str(d[k]).strip()
                if k == "date" and v and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
                    raise AppError("일자는 2026-11-09 형식으로 입력하세요.")
                if k == "mode" and v not in MODES:
                    raise AppError("조회 자료 선택이 올바르지 않습니다.")
                c.execute("UPDATE scan_meta SET %s=? WHERE user_id=?" % k, (v, u["id"]))
        c.commit()

    def check_digits(self, bc):
        n = int(self.get("digits") or 0)
        return n > 0 and len(bc) != n

    def scan_add(self, u, bc, qty):
        bc = bc.strip()
        if not bc:
            raise AppError("바코드를 입력하세요.")
        q = None
        if qty not in (None, ""):
            if not is_num(qty):
                raise AppError("수량은 숫자로 입력하세요.")
            q = to_num(qty)
        c = self.conn()
        c.execute("INSERT INTO scan_rows(user_id,bc,qty) VALUES(?,?,?)", (u["id"], bc, q))
        c.commit()
        meta = self.scan_meta(u)
        info = self.lookup(bc, meta["mode"])
        return {"bc": bc, "digit_bad": self.check_digits(bc), "found": info["found"], "name": info["name"]}

    def scan_ver(self, u):
        """다른 기기에서 스캔이 올라왔는지 알아보는 가벼운 값(건수·마지막 번호·수량 합·글자 수·작업명)"""
        cn = self.conn()
        r = cn.execute("SELECT COUNT(*), COALESCE(MAX(id),0), COALESCE(SUM(qty),0), COALESCE(SUM(LENGTH(bc)),0) FROM scan_rows WHERE user_id=?", (u["id"],)).fetchone()
        m = self.scan_meta(u)
        return "%s|%s|%s|%s|%s|%s|%s|%s" % (r[0], r[1], r[2], r[3], m["job"], m["date"], m["worker"], m["mode"])

    def scan_delete(self, u, rid):
        self.conn().execute("DELETE FROM scan_rows WHERE id=? AND user_id=?", (rid, u["id"]))
        self.conn().commit()

    def scan_update(self, u, rid, d):
        c = self.conn()
        if "bc" in d:
            bc = str(d["bc"]).strip()
            if not bc:
                raise AppError("바코드를 비울 수 없습니다.")
            c.execute("UPDATE scan_rows SET bc=? WHERE id=? AND user_id=?", (bc, rid, u["id"]))
        if "qty" in d:
            q = d["qty"]
            if q in (None, ""):
                c.execute("UPDATE scan_rows SET qty=NULL WHERE id=? AND user_id=?", (rid, u["id"]))
            else:
                if not is_num(q):
                    raise AppError("수량은 숫자로 입력하세요.")
                c.execute("UPDATE scan_rows SET qty=? WHERE id=? AND user_id=?", (to_num(q), rid, u["id"]))
        c.commit()

    def scan_clear(self, u, keep_meta=False):
        c = self.conn()
        c.execute("DELETE FROM scan_rows WHERE user_id=?", (u["id"],))
        if not keep_meta:
            c.execute("UPDATE scan_meta SET job='', date=? WHERE user_id=?", (today(), u["id"]))
        c.commit()

    def _scan_raw(self, u):
        return [(r["id"], r["bc"], r["qty"]) for r in self.conn().execute("SELECT id,bc,qty FROM scan_rows WHERE user_id=? ORDER BY id", (u["id"],))]

    def scan_view(self, u, limit=2000):
        meta = self.scan_meta(u)
        dq = to_num(self.get("defqty"), 1)
        raw = self._scan_raw(u)
        cmap = self.col_map()[0]
        tot = {}
        for _, bc, q in raw:
            tot[bc] = tot.get(bc, 0) + (dq if q is None else q)
        cache = {}
        rows = []
        n_missing = n_digit = 0
        for i, (rid, bc, q) in enumerate(raw, 1):
            if bc not in cache:
                cache[bc] = self.lookup(bc, meta["mode"], cmap)
            info = cache[bc]
            bad = self.check_digits(bc)
            status = "자리수" if bad else ("정상" if info["found"] else "자료 없음")
            if bad:
                n_digit += 1
            if not info["found"]:
                n_missing += 1
            diff = None
            if info["src"] == "DB" and is_num(info["qty"]):
                diff = tot[bc] - to_num(info["qty"])
            rows.append({"id": rid, "no": i, "bc": bc, "qty": q, "name": info["name"], "status": status, "dbqty": info["qty"] if info["src"] == "DB" else None,
                         "total": tot[bc], "diff": diff, "price": info["price"], "src": info["src"]})
        qty_sum = sum(dq if q is None else q for _, _, q in raw)
        rows.reverse()
        return {"meta": meta, "rows": rows[:limit], "n": len(raw), "kinds": len(tot), "qty": qty_sum, "n_missing": n_missing, "n_digit": n_digit,
                "db_count": self.conn().execute("SELECT COUNT(*) FROM db_rows").fetchone()[0],
                "master_count": self.conn().execute("SELECT COUNT(*) FROM master").fetchone()[0]}

    # ------------------------------------------------------------ result (aggregate)
    def result(self, u):
        meta = self.scan_meta(u)
        dq = to_num(self.get("defqty"), 1)
        cmap = self.col_map()[0]
        order = []
        agg = {}
        for _, bc, q in self._scan_raw(u):
            if bc not in agg:
                agg[bc] = 0
                order.append(bc)
            agg[bc] += dq if q is None else q
        rows = []
        tot_amt = 0
        miss = bad_n = 0
        for i, bc in enumerate(order, 1):
            info = self.lookup(bc, meta["mode"], cmap)
            bad = self.check_digits(bc)
            status = "자리수" if bad else ("정상" if info["found"] else "자료 없음")
            cost = to_num(info["cost"], 0) if is_num(info["cost"]) else None
            amt = round(agg[bc] * cost, 2) if cost is not None else 0
            if amt == int(amt):
                amt = int(amt)
            tot_amt += amt
            miss += 0 if info["found"] else 1
            bad_n += 1 if bad else 0
            rows.append({"no": i, "bc": bc, "name": info["name"], "spec": info["spec"], "qty": agg[bc], "cost": info["cost"], "price": info["price"],
                         "amount": amt, "status": status, "found": info["found"]})
        return {"meta": meta, "rows": rows, "kinds": len(rows), "qty": sum(r["qty"] for r in rows), "amount": tot_amt, "n_missing": miss, "n_digit": bad_n}

    def result_xlsx(self, u):
        r = self.result(u)
        m = r["meta"]
        head = [["집계결과"], ["작업명", m["job"] or "(작업명 없음)", "작업일자", m["date"], "작업자", m["worker"]],
                ["상품 종류", r["kinds"], "총 수량", r["qty"], "입고금액 합계", r["amount"]], [],
                ["순번", "바코드", "상품명", "규격", "수량 합계", "입고단가", "판매가", "입고금액", "상태"]]
        body = [[x["no"], x["bc"], x["name"], x["spec"], x["qty"], to_num(x["cost"], None) if is_num(x["cost"]) else None,
                 to_num(x["price"], None) if is_num(x["price"]) else None, x["amount"], x["status"]] for x in r["rows"]]
        return xlsxio.build_xlsx([{"name": "집계결과", "rows": head + body, "widths": [7, 20, 36, 14, 10, 12, 12, 14, 12], "text_cols": [1], "header_rows": 5}])

    # ------------------------------------------------------------ upload files (Symphony)
    def clean_name(self, t):
        return re.sub(r'[\\/:*?"<>|]', "", t).strip()

    def upload_preview(self, u):
        r = self.result(u)
        rows = []
        for x in r["rows"]:
            rows.append({"bc": x["bc"], "qty": x["qty"], "cost": x["cost"] if is_num(x["cost"]) else None})
        return {"rows": rows, "n": len(rows)}

    def upload_xlsx(self, u, with_cost):
        r = self.result(u)
        if not r["rows"]:
            raise AppError("업로드할 내용이 없습니다. 먼저 스캔해 주세요.")
        hdr = ["바코드", "수량", "매입가"] if with_cost else ["바코드", "수량"]
        body = []
        for x in r["rows"]:
            row = [x["bc"], x["qty"]]
            if with_cost:
                row.append(to_num(x["cost"], None) if is_num(x["cost"]) else None)
            body.append(row)
        data = xlsxio.build_xlsx([{"name": "심포니업로드", "rows": [hdr] + body, "widths": [22, 10, 12] if with_cost else [22, 10]}])
        m = r["meta"]
        fn = "심포니업로드" + ("_매입가포함" if with_cost else "")
        job = self.clean_name(m["job"])
        if job:
            fn += "_" + job
        fn += "_" + (m["date"] or today()).replace("-", "") + ".xlsx"
        return fn, data

    # ------------------------------------------------------------ save work to storage
    def work_key(self, meta):
        return "%s | %s" % (meta["date"] or today(), meta["job"].strip())

    def save_work(self, u, d):
        meta = self.scan_meta(u)
        res = self.result(u)
        if not res["rows"]:
            raise AppError("저장할 스캔 내용이 없습니다.")
        job = meta["job"].strip()
        if not job:
            raise AppError("작업명을 먼저 입력하세요.")
        dt = meta["date"] or today()
        key = "%s | %s" % (dt, job)
        wk = meta["worker"].strip()
        c = self.conn()
        exists = c.execute("SELECT 1 FROM worklist WHERE wkey=?", (key,)).fetchone()
        if exists and not d.get("replace"):
            return {"need": "replace", "message": "'%s' 작업이 이미 저장되어 있습니다. 바꿔서 저장할까요?\n(이전 내용은 보관함 수량에서 빼고 새로 저장합니다)" % key}
        if res["n_missing"] and not d.get("ok_unreg"):
            return {"need": "unreg", "message": "자료에 없는 바코드가 %d종류 있습니다. 그대로 저장할까요?" % res["n_missing"]}
        overwrite = (self.get("store_mode") == "덮어쓰기")
        team = name = pos = ""
        for usr in c.execute("SELECT * FROM users"):
            if self.label_of(usr) == wk:
                team, name, pos = usr["team"], usr["name"], usr["pos"]
        with self.lock:
            if exists:
                self._remove_work(key, overwrite)
            logs = []
            tq = ta = 0
            for x in res["rows"]:
                nm = x["name"] if x["found"] else ""
                cost = to_num(x["cost"], None) if is_num(x["cost"]) else None
                price = to_num(x["price"], None) if is_num(x["price"]) else None
                amt = x["amount"]
                tq += x["qty"]
                ta += amt
                logs.append((key, dt, job, x["bc"], nm, x["spec"], x["qty"], cost, price, amt, wk))
                r = c.execute("SELECT * FROM store WHERE bc=?", (x["bc"],)).fetchone()
                if r:
                    newtot = x["qty"] if overwrite else to_num(r["total_qty"], 0) + x["qty"]
                    c.execute("UPDATE store SET name=?, spec=?, cost=?, price=?, total_qty=?, last_qty=?, last_date=?, last_job=?, cnt=? WHERE bc=?",
                              (nm or r["name"], x["spec"] or r["spec"], cost if cost is not None else r["cost"], price if price is not None else r["price"],
                               newtot, x["qty"], dt, job, to_num(r["cnt"], 0) + 1, x["bc"]))
                else:
                    c.execute("INSERT INTO store VALUES(?,?,?,?,?,?,?,?,?,?,?)", (x["bc"], nm, x["spec"], cost, price, x["qty"], x["qty"], dt, job, 1, dt))
            c.executemany("INSERT INTO worklog(wkey,date,job,bc,name,spec,qty,cost,price,amount,worker) VALUES(?,?,?,?,?,?,?,?,?,?,?)", logs)
            c.execute("INSERT INTO worklist VALUES(?,?,?,?,?,?,?,?,?,?,?,?)", (key, dt, job, res["kinds"], tq, ta, len(logs), now(), team, name, pos, wk))
            c.commit()
            if d.get("clear"):
                self.scan_clear(u)
        return {"ok": True, "key": key, "n": len(logs), "store_total": c.execute("SELECT COUNT(*) FROM store").fetchone()[0]}

    def _remove_work(self, key, overwrite):
        """take a saved work out of the storage totals (the work log lines of that work are the source of truth)"""
        c = self.conn()
        lines = c.execute("SELECT bc, qty, date FROM worklog WHERE wkey=?", (key,)).fetchall()
        for ln in lines:
            r = c.execute("SELECT * FROM store WHERE bc=?", (ln["bc"],)).fetchone()
            if not r:
                continue
            cnt = to_num(r["cnt"], 0) - 1
            if cnt <= 0:
                c.execute("DELETE FROM store WHERE bc=?", (ln["bc"],))
                continue
            if overwrite:
                # latest remaining work decides
                prev = c.execute("SELECT qty,date,job FROM worklog WHERE bc=? AND wkey<>? ORDER BY date DESC, id DESC LIMIT 1", (ln["bc"], key)).fetchone()
                if prev:
                    c.execute("UPDATE store SET total_qty=?, last_qty=?, last_date=?, last_job=?, cnt=? WHERE bc=?", (prev["qty"], prev["qty"], prev["date"], prev["job"], cnt, ln["bc"]))
                else:
                    c.execute("UPDATE store SET cnt=? WHERE bc=?", (cnt, ln["bc"]))
            else:
                prev = c.execute("SELECT qty,date,job FROM worklog WHERE bc=? AND wkey<>? ORDER BY date DESC, id DESC LIMIT 1", (ln["bc"], key)).fetchone()
                tq = to_num(r["total_qty"], 0) - to_num(ln["qty"], 0)
                if prev:
                    c.execute("UPDATE store SET total_qty=?, last_qty=?, last_date=?, last_job=?, cnt=? WHERE bc=?", (tq, prev["qty"], prev["date"], prev["job"], cnt, ln["bc"]))
                else:
                    c.execute("UPDATE store SET total_qty=?, cnt=? WHERE bc=?", (tq, cnt, ln["bc"]))
        c.execute("DELETE FROM worklog WHERE wkey=?", (key,))
        c.execute("DELETE FROM worklist WHERE wkey=?", (key,))
        c.commit()

    def work_list(self, worker=None):
        q = "SELECT * FROM worklist"
        a = []
        if worker:
            q += " WHERE worker=?"
            a.append(worker)
        q += " ORDER BY date DESC, saved_at DESC"
        return [dict(r) for r in self.conn().execute(q, a)]

    def work_view(self, key):
        c = self.conn()
        w = c.execute("SELECT * FROM worklist WHERE wkey=?", (key,)).fetchone()
        if not w:
            raise AppError("선택한 작업을 찾을 수 없습니다.")
        rows = [dict(r) for r in c.execute("SELECT bc,name,spec,qty,cost,price,amount FROM worklog WHERE wkey=? ORDER BY id", (key,))]
        return {"work": dict(w), "rows": rows}

    def load_work(self, u, key, replace_ok=False):
        v = self.work_view(key)
        n = self.conn().execute("SELECT COUNT(*) FROM scan_rows WHERE user_id=?", (u["id"],)).fetchone()[0]
        if n and not replace_ok:
            return {"need": "replace", "message": "스캔입력에 이미 %d줄이 있습니다. 지우고 '%s' 작업을 불러올까요?" % (n, key)}
        c = self.conn()
        c.execute("DELETE FROM scan_rows WHERE user_id=?", (u["id"],))
        c.executemany("INSERT INTO scan_rows(user_id,bc,qty) VALUES(?,?,?)", [(u["id"], r["bc"], r["qty"]) for r in v["rows"]])
        self.scan_meta(u)
        w = v["work"]
        c.execute("UPDATE scan_meta SET job=?, date=?, worker=? WHERE user_id=?", (w["job"], w["date"], w["worker"], u["id"]))
        c.commit()
        return {"ok": True, "n": len(v["rows"])}

    def delete_work(self, u, key):
        w = self.conn().execute("SELECT * FROM worklist WHERE wkey=?", (key,)).fetchone()
        if not w:
            raise AppError("선택한 작업을 찾을 수 없습니다.")
        if u["role"] != "admin" and (w["worker"] or "") != self.label_of(u):
            raise AppError("다른 작업자의 작업은 삭제할 수 없습니다. (관리자 또는 작업한 본인만 삭제 가능)", 403)
        with self.lock:
            self._remove_work(key, self.get("store_mode") == "덮어쓰기")
        return {"ok": True}

    # ------------------------------------------------------------ searches
    def search_store(self, kw, limit=300):
        kw = kw.strip()
        if not kw:
            return {"rows": [], "count": 0, "qty": 0}
        like = "%" + kw.replace("%", "").replace("_", "") + "%"
        c = self.conn()
        rows = c.execute("SELECT * FROM store WHERE bc LIKE ? OR name LIKE ? OR spec LIKE ? ORDER BY bc LIMIT ?", (like, like, like, limit)).fetchall()
        cnt = c.execute("SELECT COUNT(*), COALESCE(SUM(total_qty),0) FROM store WHERE bc LIKE ? OR name LIKE ? OR spec LIKE ?", (like, like, like)).fetchone()
        return {"rows": [dict(r) for r in rows], "count": cnt[0], "qty": cnt[1]}

    def search_log(self, kw="", d1="", d2="", worker="", limit=1000):
        kw = kw.strip()
        if not (kw or d1 or d2 or worker):
            raise AppError("검색어·기간·작업자 중 하나 이상을 정하세요.")
        where, a = [], []
        if kw:
            like = "%" + kw + "%"
            where.append("(bc LIKE ? OR name LIKE ? OR job LIKE ? OR spec LIKE ?)")
            a += [like] * 4
        if d1:
            where.append("date >= ?")
            a.append(d1)
        if d2:
            where.append("date <= ?")
            a.append(d2)
        if worker:
            where.append("worker = ?")
            a.append(worker)
        w = " AND ".join(where)
        c = self.conn()
        rows = c.execute("SELECT * FROM worklog WHERE %s ORDER BY date DESC, id DESC LIMIT ?" % w, a + [limit]).fetchall()
        cnt = c.execute("SELECT COUNT(*), COALESCE(SUM(qty),0) FROM worklog WHERE %s" % w, a).fetchone()
        return {"rows": [dict(r) for r in rows], "count": cnt[0], "qty": cnt[1]}

    # ------------------------------------------------------------ edit product (DB_backup) / price lookup
    def edit_lookup(self, bc):
        bc = bc.strip()
        if not bc:
            raise AppError("바코드를 입력하세요.")
        r = self.master_find(bc)
        out = {"bc": bc, "digit_bad": self.check_digits(bc), "exists": bool(r)}
        if r:
            out["item"] = r
        else:
            info = self.db_find(bc)
            out["hint"] = {"name": info["name"], "spec": info["spec"], "cost": info["cost"], "price": info["price"]} if info else None
        return out

    def edit_save(self, d):
        bc = str(d.get("bc", "")).strip()
        if not bc:
            raise AppError("바코드를 입력하세요.")
        c = self.conn()
        vals = {}
        for k in ("name", "spec"):
            vals[k] = str(d.get(k, "") or "").strip()
        for k in ("cost", "price", "cons") + tuple("p%d" % i for i in range(1, 11)):
            v = d.get(k)
            if v in (None, ""):
                vals[k] = None
            else:
                if not is_num(v):
                    raise AppError("가격·수량 칸에는 숫자만 입력할 수 있습니다.")
                vals[k] = to_num(v)
        r = c.execute("SELECT bc FROM master WHERE bc=?", (bc,)).fetchone()
        if r:
            sets = ",".join("%s=?" % k for k in vals)
            c.execute("UPDATE master SET %s, last_updated=? WHERE bc=?" % sets, list(vals.values()) + [today(), bc])
        else:
            ks = ["bc"] + list(vals) + ["first_saved", "last_updated"]
            c.execute("INSERT INTO master(%s) VALUES(%s)" % (",".join(ks), ",".join("?" * len(ks))), [bc] + list(vals.values()) + [today(), today()])
        c.commit()
        return {"ok": True, "created": not r}

    def price_lookup(self, bc, kind=None):
        bc = bc.strip()
        if not bc:
            raise AppError("바코드를 입력하세요.")
        kind = kind if kind in ("판매가", "입고단가") + tuple(PRICE_NAMES) else self.get("price_kind")
        out = {"bc": bc, "digit_bad": self.check_digits(bc), "found": False, "name": "", "price": None, "kind": kind, "src": ""}
        cm, cols = self.col_map()
        info = self.db_find(bc, cm)
        price = None
        if info:
            out.update(found=True, name=info["name"], src="DB", dups=info.get("dups", 1))
            rl = self.dup_rule()
            if info.get("dups", 1) > 1 and 0 <= rl[0] < len(info["row"]):
                out["dup_val"] = cell_text(info["row"][rl[0]])
            if kind == "입고단가":
                price = info["cost"]
            elif kind == "판매가":
                price = info["price"]
            else:
                j = next((i for i, c in enumerate(cols) if norm(c) == norm(kind)), -1)
                price = info["row"][j] if 0 <= j < len(info["row"]) else None
        if price in (None, ""):
            m = self.master_find(bc)
            if m:
                if not out["found"]:
                    out.update(found=True, name=m["name"] or "", src="백업")
                key = {"입고단가": "cost", "판매가": "price", "소비자가": "cons"}.get(kind) or ("p" + kind.split()[1])
                price = m.get(key)
        out["price"] = price
        return out

    # ------------------------------------------------------------ grids (editable tables)
    def grid_def(self, table):
        if table == "db":
            return self.db_cols(), None
        if table == "master":
            return MASTER_COLS, MASTER_FIELDS
        if table == "store":
            return STORE_COLS, STORE_FIELDS
        if table == "log":
            return LOG_COLS, LOG_FIELDS
        if table == "list":
            return LIST_COLS, LIST_FIELDS
        raise AppError("알 수 없는 표입니다.")

    def grid_page(self, table, q="", page=1, size=100, sort=None, desc=False):
        c = self.conn()
        cols, fields = self.grid_def(table)
        q = (q or "").strip()
        size = max(10, min(int(size), 500))
        page = max(1, int(page))
        off = (page - 1) * size
        like = "%" + q.replace("%", "").replace("_", "") + "%"
        if table == "db":
            w = " WHERE d LIKE ?" if q else ""
            a = [like] if q else []
            total = c.execute("SELECT COUNT(*) FROM db_rows" + w, a).fetchone()[0]
            rows = [{"id": r["id"], "v": json.loads(r["d"])} for r in c.execute("SELECT id,d FROM db_rows%s ORDER BY id LIMIT ? OFFSET ?" % w, a + [size, off])]
            ncol = len(cols)
            for r in rows:
                r["v"] = (r["v"] + [None] * ncol)[:ncol]
            return {"cols": cols, "rows": rows, "total": total, "page": page, "size": size}
        tbl = {"master": "master", "store": "store", "log": "worklog", "list": "worklist"}[table]
        keycol = {"master": "bc", "store": "bc", "log": "id", "list": "wkey"}[table]
        sel = ",".join(fields)
        where, a = "", []
        if q:
            sc = {"master": ["bc", "name", "spec"], "store": ["bc", "name", "spec", "last_job"], "log": ["wkey", "bc", "name", "worker"], "list": ["wkey", "worker"]}[table]
            where = " WHERE " + " OR ".join("%s LIKE ?" % x for x in sc)
            a = [like] * len(sc)
        order = {"master": "rowid", "store": "rowid", "log": "id DESC", "list": "date DESC, saved_at DESC"}[table]
        if sort in fields:
            order = "%s %s" % (sort, "DESC" if desc else "ASC")
        total = c.execute("SELECT COUNT(*) FROM %s%s" % (tbl, where), a).fetchone()[0]
        rows = [{"id": r["__k"], "v": [r[f] for f in fields]} for r in
                c.execute("SELECT %s, %s AS __k FROM %s%s ORDER BY %s LIMIT ? OFFSET ?" % (sel, keycol, tbl, where, order), a + [size, off])]
        return {"cols": cols, "rows": rows, "total": total, "page": page, "size": size}

    def grid_update(self, table, updates, u):
        """updates: [{id, col(index), value}]"""
        c = self.conn()
        cols, fields = self.grid_def(table)
        if table in ("store", "log", "list") and u["role"] != "admin":
            raise AppError("이 표는 관리자만 고칠 수 있습니다.", 403)
        if table == "list":
            raise AppError("작업목록은 직접 고칠 수 없습니다. 작업 삭제 기능을 이용하세요.")
        n = 0
        with self.lock:
            if table == "db":
                cm = self.col_map()[0]
                touched = {}
                for up in updates:
                    rid, ci, val = up["id"], int(up["col"]), up["value"]
                    if ci < 0 or ci >= len(cols):
                        continue
                    if rid not in touched:
                        r = c.execute("SELECT d FROM db_rows WHERE id=?", (rid,)).fetchone()
                        if not r:
                            continue
                        d = json.loads(r[0])
                        d = (d + [None] * len(cols))[:len(cols)]
                        touched[rid] = d
                    v2 = self._cellval(val)
                    if isinstance(v2, str) and ci not in (cm["bc"], cm["name"], cm["spec"]) and is_num(v2) and not (len(v2) > 1 and v2.startswith("0") and not v2.startswith("0.")):
                        v2 = to_num(v2)
                    touched[rid][ci] = v2
                for rid, d in touched.items():
                    bc = bc_text(d[cm["bc"]]) if cm["bc"] >= 0 else ""
                    if cm["bc"] >= 0:
                        d[cm["bc"]] = bc
                    c.execute("UPDATE db_rows SET bc=?, d=? WHERE id=?", (bc, json.dumps(d, ensure_ascii=False), rid))
                    n += 1
            else:
                tbl = {"master": "master", "store": "store", "log": "worklog"}[table]
                keycol = {"master": "bc", "store": "bc", "log": "id"}[table]
                numeric = {"master": {"cost", "price", "cons"} | {"p%d" % i for i in range(1, 11)}, "store": {"cost", "price", "total_qty", "last_qty", "cnt"},
                           "log": {"qty", "cost", "price", "amount"}}[table]
                for up in updates:
                    ci = int(up["col"])
                    if ci < 0 or ci >= len(fields):
                        continue
                    f = fields[ci]
                    val = up["value"]
                    if table == "master" and f in ("first_saved", "last_updated"):
                        continue
                    if f in numeric:
                        if val in (None, ""):
                            val = None
                        elif not is_num(val):
                            raise AppError("'%s' 칸에는 숫자만 입력할 수 있습니다." % cols[ci])
                        else:
                            val = to_num(val)
                    else:
                        val = "" if val is None else str(val).strip()
                    if table == "master" and f == "bc":
                        if not val:
                            raise AppError("바코드를 비울 수 없습니다.")
                        if c.execute("SELECT 1 FROM master WHERE bc=? AND bc<>?", (val, up["id"])).fetchone():
                            raise AppError("이미 있는 바코드입니다: " + val)
                    c.execute("UPDATE %s SET %s=? WHERE %s=?" % (tbl, f, keycol), (val, up["id"]))
                    if table == "master" and f != "bc":
                        c.execute("UPDATE master SET last_updated=? WHERE bc=?", (today(), up["id"]))
                    n += 1
            c.commit()
        return {"updated": n}

    def _cellval(self, v):
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return v
        s = str(v)
        if s == "":
            return None
        return s

    def grid_add(self, table, u):
        c = self.conn()
        if table == "db":
            cols = self.db_cols()
            if not cols:
                raise AppError("DB에 열(제목)이 없습니다. 먼저 [엑셀 파일 불러오기]나 붙여넣기로 제목줄이 있는 자료를 넣으세요.")
            cur = c.execute("INSERT INTO db_rows(bc,d) VALUES('',?)", (json.dumps([None] * len(cols)),))
            c.commit()
            return {"id": cur.lastrowid}
        if table == "master":
            k = "__new__%d" % int(datetime.datetime.now().timestamp() * 1000)
            c.execute("INSERT INTO master(bc, first_saved, last_updated) VALUES(?,?,?)", (k, today(), today()))
            c.commit()
            return {"id": k}
        raise AppError("이 표에는 줄을 추가할 수 없습니다.")

    def grid_delete(self, table, ids, u):
        c = self.conn()
        if table in ("store", "log", "list") and u["role"] != "admin":
            raise AppError("이 표는 관리자만 고칠 수 있습니다.", 403)
        if table == "list":
            raise AppError("작업목록은 [작업 삭제]로 지우세요.")
        tbl = {"db": ("db_rows", "id"), "master": ("master", "bc"), "store": ("store", "bc"), "log": ("worklog", "id")}[table]
        c.executemany("DELETE FROM %s WHERE %s=?" % tbl, [(i,) for i in ids])
        c.commit()
        return {"deleted": len(ids)}

    # ------------------------------------------------------------ DB import (paste / xlsx)
    def _hdr_row(self, rows):
        """pick the header row (first 10 rows) with the most known names; returns index"""
        known = {norm(x) for x in self.db_cols()} | {norm(self.get("map_" + k)) for k in ("bc", "name", "spec", "cost", "price", "qty")} | {norm(x) for x in MASTER_COLS}
        best, bi = 0, 0
        for i, r in enumerate(rows[:10]):
            n = sum(1 for x in r if x not in (None, "") and norm(x) in known)
            if norm(self.get("map_bc")) in [norm(x) for x in r if x not in (None, "")]:
                n += 1000
            if n > best:
                best, bi = n, i
        if best < 1000 and best < 2:
            raise AppError("제목줄에서 '%s' 열을 찾지 못했습니다. 엑셀의 제목줄(바코드, 상품명 …)부터 선택해서 붙여넣으세요." % self.get("map_bc"))
        return bi

    def db_import_rows(self, hdr, rows_iter, mode="add", add_new_cols=True):
        """hdr: list of header texts; rows_iter: iterable of lists. mode add|replace"""
        c = self.conn()
        with self.lock:
            cols = self.db_cols()
            if mode == "replace" or not cols:
                c.execute("DELETE FROM db_rows")
                cols = [str(h).strip() if h not in (None, "") else "" for h in hdr]
                # drop trailing empty headers
                while cols and not cols[-1]:
                    cols.pop()
                tgt = list(range(len(cols)))
                badcols = []
                self.put("db_cols", json.dumps(cols, ensure_ascii=False))
            else:
                idx = {norm(x): i for i, x in enumerate(cols)}
                tgt = []
                badcols = []
                for h in hdr:
                    k = norm(h)
                    if not k:
                        tgt.append(-1)
                    elif k in idx:
                        tgt.append(idx[k])
                    elif add_new_cols:
                        cols.append(str(h).strip())
                        idx[k] = len(cols) - 1
                        tgt.append(idx[k])
                        badcols.append(str(h).strip())
                    else:
                        tgt.append(-1)
                        badcols.append(str(h).strip())
                if len(cols) != len(self.db_cols()):
                    self.put("db_cols", json.dumps(cols, ensure_ascii=False))
                    # widen existing rows lazily (grid pads missing cells)
            cm = self.col_map()[0]
            ncol = len(cols)
            bci = cm["bc"]
            if bci < 0:
                raise AppError("DB 제목에서 '%s' 열을 찾지 못했습니다. 설정에서 바코드 열 이름을 확인하세요." % self.get("map_bc"))
            added = skipped = 0
            batch = []
            for r in rows_iter:
                d = [None] * ncol
                for j, v in enumerate(r):
                    if j < len(tgt) and tgt[j] >= 0 and v not in (None, ""):
                        d[tgt[j]] = v if isinstance(v, (int, float)) else str(v)
                bc = bc_text(d[bci])
                if not bc:
                    skipped += 1
                    continue
                d[bci] = bc
                batch.append((bc, json.dumps(d, ensure_ascii=False)))
                added += 1
                if len(batch) >= 20000:
                    c.executemany("INSERT INTO db_rows(bc,d) VALUES(?,?)", batch)
                    batch = []
            if batch:
                c.executemany("INSERT INTO db_rows(bc,d) VALUES(?,?)", batch)
            c.commit()
        return {"added": added, "skipped": skipped, "new_cols": badcols, "cols": cols}

    def db_import_paste(self, text, mode="add"):
        lines = [ln for ln in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
        rows = [[(x if x != "" else None) for x in ln.split("\t")] for ln in lines if ln.strip()]
        if len(rows) < 2:
            raise AppError("붙여넣은 내용이 없습니다. 제목줄을 포함해서 복사해 붙여넣으세요.")
        hi = self._hdr_row(rows)
        return self.db_import_rows(rows[hi], (self._numify(r) for r in rows[hi + 1:]), mode)

    def _numify(self, r):
        out = []
        for v in r:
            if isinstance(v, str):
                s = v.replace(",", "").strip()
                if re.fullmatch(r"-?\d+(\.\d+)?", s) and not (len(s) > 1 and s.startswith("0") and not s.startswith("0.")) and len(s) < 12:
                    v = to_num(s)
            out.append(v)
        return out

    def db_import_xlsx(self, src, sheet=None, mode="add"):
        wb = xlsxio.Workbook(src)
        try:
            names = wb.sheet_names()
            sheet = sheet if sheet in names else names[0]
            head = []
            gen = wb.rows(sheet)
            for rn, r in gen:
                head.append(r)
                if len(head) >= 10:
                    break
            hi = self._hdr_row(head)

            def rest():
                for r in head[hi + 1:]:
                    yield r
                for rn, r in gen:
                    yield r
            return self.db_import_rows(head[hi], rest(), mode)
        finally:
            wb.close()

    def db_clear(self):
        c = self.conn()
        c.execute("DELETE FROM db_rows")
        c.commit()

    def db_export(self, inline=True):
        cols = self.db_cols()

        def gen():
            yield cols
            for r in self.conn().execute("SELECT d FROM db_rows ORDER BY id"):
                d = json.loads(r[0])
                yield [(cell_text(x) if isinstance(x, str) else x) for x in d]
        return {"name": "DB", "rows": gen(), "inline": True, "text_cols": [self.col_map()[0]["bc"]], "header_rows": 1}

    # ------------------------------------------------------------ master (DB_backup)
    def db_to_master(self):
        """[DB_백업에 저장]: DB rows -> master (same barcode updated, new added)"""
        cm, cols = self.col_map()
        if cm["bc"] < 0:
            raise AppError("DB에 '%s' 열이 없습니다." % self.get("map_bc"))
        nm = {norm(x): i for i, x in enumerate(cols)}
        pi = [nm.get(norm(x), -1) for x in PRICE_NAMES]
        c = self.conn()
        t = today()
        n = new = 0
        before = c.execute("SELECT COUNT(*) FROM master").fetchone()[0]
        batch = []
        skip = self.dup_skip_ids()
        for r in c.execute("SELECT d,id FROM db_rows ORDER BY id"):
            if r[1] in skip:
                continue
            d = json.loads(r[0])

            def g(i):
                if i < 0 or i >= len(d):
                    return None
                v = d[i]
                return None if v in (None, "") else v
            bc = bc_text(g(cm["bc"]))
            if not bc:
                continue

            def num(i):
                v = g(i)
                return to_num(v) if v is not None and is_num(v) else None
            row = [bc, cell_text(g(cm["name"])) or None, cell_text(g(cm["spec"])) or None, num(cm["cost"]), num(cm["price"]), t, t] + [num(i) for i in pi]
            batch.append(row)
            n += 1
            if len(batch) >= 20000:
                self._upsert_master(batch)
                batch = []
        if batch:
            self._upsert_master(batch)
        after = c.execute("SELECT COUNT(*) FROM master").fetchone()[0]
        return {"rows": n, "new": after - before, "updated": n - (after - before), "total": after}

    def _upsert_master(self, batch):
        c = self.conn()
        c.executemany("""INSERT INTO master(bc,name,spec,cost,price,first_saved,last_updated,cons,p1,p2,p3,p4,p5,p6,p7,p8,p9,p10)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(bc) DO UPDATE SET name=COALESCE(excluded.name,name), spec=COALESCE(excluded.spec,spec), cost=COALESCE(excluded.cost,cost),
              price=COALESCE(excluded.price,price), last_updated=excluded.last_updated, cons=COALESCE(excluded.cons,cons),
              p1=COALESCE(excluded.p1,p1),p2=COALESCE(excluded.p2,p2),p3=COALESCE(excluded.p3,p3),p4=COALESCE(excluded.p4,p4),p5=COALESCE(excluded.p5,p5),
              p6=COALESCE(excluded.p6,p6),p7=COALESCE(excluded.p7,p7),p8=COALESCE(excluded.p8,p8),p9=COALESCE(excluded.p9,p9),p10=COALESCE(excluded.p10,p10)""", batch)
        c.commit()

    def master_import_rows(self, hdr, rows_iter, mode="merge"):
        idx = {norm(x): i for i, x in enumerate(MASTER_COLS)}
        tgt = [idx.get(norm(h), -1) for h in hdr]
        if 0 not in tgt:
            raise AppError("제목줄에 '바코드' 열이 없습니다.")
        c = self.conn()
        if mode == "replace":
            c.execute("DELETE FROM master")
        t = today()
        batch = []
        added = skipped = 0
        before = c.execute("SELECT COUNT(*) FROM master").fetchone()[0]
        for r in rows_iter:
            vals = [None] * 18
            for j, v in enumerate(r):
                if j < len(tgt) and tgt[j] >= 0 and v not in (None, ""):
                    vals[tgt[j]] = v
            bc = bc_text(vals[0])
            if not bc:
                skipped += 1
                continue

            def num(v):
                return to_num(v) if v is not None and is_num(v) else None
            row = [bc, cell_text(vals[1]) or None, cell_text(vals[2]) or None, num(vals[3]), num(vals[4]),
                   cell_text(vals[5]) or t, cell_text(vals[6]) or t, num(vals[7])] + [num(vals[8 + i]) for i in range(10)]
            batch.append(row)
            added += 1
            if len(batch) >= 20000:
                self._upsert_master(batch)
                batch = []
        if batch:
            self._upsert_master(batch)
        after = c.execute("SELECT COUNT(*) FROM master").fetchone()[0]
        return {"rows": added, "skipped": skipped, "new": after - before if mode != "replace" else after, "total": after}

    def master_import_xlsx(self, src, sheet=None, mode="merge"):
        wb = xlsxio.Workbook(src)
        try:
            names = wb.sheet_names()
            if sheet not in names:
                sheet = "DB_백업" if "DB_백업" in names else names[0]
            gen = wb.rows(sheet)
            head = None
            for rn, r in gen:
                if any(norm(x) == "바코드" or "바코드" in norm(x) for x in r if x not in (None, "")):
                    head = r
                    break
            if head is None:
                raise AppError("제목줄에 '바코드' 열이 없습니다.")
            head = [("바코드" if "바코드" in norm(x) else x) for x in head]
            return self.master_import_rows(head, gen_vals(gen), mode)
        finally:
            wb.close()

    def master_dedup(self):
        return {"removed": 0, "note": "DB_백업은 바코드가 기본키라서 중복이 생기지 않습니다."}

    def master_export(self):
        def gen():
            yield MASTER_COLS
            for r in self.conn().execute("SELECT " + ",".join(MASTER_FIELDS) + " FROM master ORDER BY rowid"):
                yield list(r)
        return {"name": "DB_백업", "rows": gen(), "inline": True, "text_cols": [0], "header_rows": 1}

    def master_clear(self):
        self.conn().execute("DELETE FROM master")
        self.conn().commit()

    def master_sort(self, key="bc"):
        """rebuild master ordered by barcode"""
        c = self.conn()
        with self.lock:
            rows = c.execute("SELECT * FROM master ORDER BY %s" % ("bc" if key == "bc" else "name")).fetchall()
            c.execute("DELETE FROM master")
            c.executemany("INSERT INTO master VALUES(%s)" % ",".join("?" * 18), [tuple(r) for r in rows])
            c.commit()
        return {"total": len(rows)}

    # ------------------------------------------------------------ mobile file (for the phone app) / import from phone
    def mobile_xlsx(self, include_master=True, dest=None):
        cm, cols = self.col_map()
        nm = {norm(x): i for i, x in enumerate(cols)}
        extra = ["매입사"] + PRICE_NAMES
        ei = [nm.get(norm(x), -1) for x in extra]
        base = [cm[k] for k in ("bc", "name", "spec", "cost", "price", "qty")]
        hdb = ["바코드", "상품명", "규격", "입고단가", "판매가", "입고수량"]
        use_extra = [(h, i) for h, i in zip(extra, ei) if i >= 0]
        hdb += [h for h, _ in use_extra]
        idxs = base + [i for _, i in use_extra]
        n_db = self.conn().execute("SELECT COUNT(*) FROM db_rows").fetchone()[0] - len(self.dup_skip_ids())
        n_bk = self.conn().execute("SELECT COUNT(*) FROM master").fetchone()[0] if include_master else 0
        if n_db + n_bk == 0:
            raise AppError("DB와 DB_백업에 자료가 없어서 모바일용 파일을 만들 수 없습니다.")

        def dbgen():
            yield hdb
            skip = self.dup_skip_ids()
            for r in self.conn().execute("SELECT d,id FROM db_rows ORDER BY id"):
                if r[1] in skip:
                    continue
                d = json.loads(r[0])
                out = []
                for k, i in enumerate(idxs):
                    v = d[i] if 0 <= i < len(d) else None
                    if k in (0, 1, 2):
                        v = cell_text(v)
                    out.append(v)
                if out[0]:
                    yield out

        def bkgen():
            yield ["바코드", "상품명", "규격", "입고단가", "판매가", "소비자가"] + ["판매가 %d" % i for i in range(1, 11)]
            for r in self.conn().execute("SELECT bc,name,spec,cost,price,cons,p1,p2,p3,p4,p5,p6,p7,p8,p9,p10 FROM master ORDER BY rowid"):
                yield list(r)
        scan = [["모바일 스캔 (PC 재고관리에서 생성)"], ["작업명", "", "일자", today(), "작업자", ""], ["※ [바코드] 칸에 스캔(입력)하세요. 작업이 끝나면 PC 재고관리의 [모바일 다운로드]로 읽습니다."],
                ["번호", "바코드 (여기에 입력)", "수량"]]
        sheets = [{"name": "스캔", "rows": scan, "widths": [6, 24, 8], "text_cols": [1], "header_rows": 4},
                  {"name": "DB", "rows": dbgen(), "inline": True, "text_cols": [0, 1, 2], "widths": [16, 30, 11, 11, 11, 11]}]
        if include_master:
            sheets.append({"name": "DB_백업", "rows": bkgen(), "inline": True, "text_cols": [0, 1, 2], "widths": [16, 30, 11, 11, 11, 11]})
        data = xlsxio.build_xlsx(sheets, dest)
        return data, n_db, n_bk

    # ---- 모바일 파일 자동 저장 (예약) ----
    def auto_get(self):
        return {k: self.get(k) for k in ("auto_on", "auto_time", "auto_dir", "auto_prefix", "auto_keep", "auto_master", "auto_last", "auto_msg")}

    def auto_save(self, d):
        t = str(d.get("auto_time", self.get("auto_time"))).strip()
        if not re.match(r"^([01]?\d|2[0-3]):[0-5]\d$", t):
            raise AppError("시간은 06:30 처럼 입력하세요. (24시간 형식)")
        h, m = t.split(":")
        pre = re.sub(r'[\\/:*?"<>|]', "", str(d.get("auto_prefix", "")).strip()) or "재고관리Python_auto"
        keep = str(d.get("auto_keep", "7")).strip()
        if not keep.isdigit():
            raise AppError("보관 개수는 숫자(0 = 지우지 않음)로 입력하세요.")
        dr = str(d.get("auto_dir", "")).strip()
        on = "1" if str(d.get("auto_on", "0")) in ("1", "true", "True") else "0"
        if on == "1":
            if not dr:
                raise AppError("저장할 폴더를 정하세요.")
            try:
                os.makedirs(dr, exist_ok=True)
                tp = os.path.join(dr, ".w%s.tmp" % secrets.token_hex(3))
                open(tp, "wb").close()
                os.remove(tp)
            except OSError as e:
                raise AppError("이 폴더에는 저장할 수 없습니다: %s" % e)
        for k, v in (("auto_on", on), ("auto_time", "%02d:%s" % (int(h), m)), ("auto_dir", dr), ("auto_prefix", pre),
                     ("auto_keep", keep), ("auto_master", "1" if str(d.get("auto_master", "1")) in ("1", "true", "True") else "0")):
            self.put(k, v)
        return self.auto_get()

    def auto_run(self, manual=False):
        """예약 시간이 되었거나 [지금 저장]을 눌렀을 때 모바일 파일을 폴더에 저장. 결과 메시지 반환"""
        dr = self.get("auto_dir")
        today = datetime.date.today().strftime("%Y%m%d")
        try:
            if not dr:
                raise AppError("저장 폴더가 정해지지 않았습니다.")
            os.makedirs(dr, exist_ok=True)
            pre = self.get("auto_prefix") or "재고관리Python_auto"
            dest = os.path.join(dr, "%s_%s.xlsx" % (pre, today))
            tmp = dest + ".part"
            _, n_db, n_bk = self.mobile_xlsx(self.get("auto_master") == "1", tmp)
            os.replace(tmp, dest)
            keep = int(self.get("auto_keep") or 0)
            if keep > 0:
                pat = re.compile("^" + re.escape(pre) + r"_\d{8}\.xlsx$")
                old = sorted(f for f in os.listdir(dr) if pat.match(f))
                for f in old[:-keep]:
                    try:
                        os.remove(os.path.join(dr, f))
                    except OSError:
                        pass
            msg = "%s 저장 완료: %s (DB %s줄, DB_백업 %s줄)" % (now(), dest, format(n_db, ","), format(n_bk, ","))
            ok = True
        except Exception as e:
            msg = "%s 실패: %s" % (now(), getattr(e, "msg", None) or e)
            ok = False
        self.put("auto_msg", msg)
        if ok or not manual:
            self.put("auto_last", datetime.date.today().isoformat())
        return {"ok": ok, "msg": msg}

    def auto_due(self):
        if self.get("auto_on") != "1":
            return False
        n = datetime.datetime.now()
        if self.get("auto_last") == n.date().isoformat():
            return False
        return n.strftime("%H:%M") >= self.get("auto_time")

    @staticmethod
    def job_from_filename(name):
        """스캐너앱 파일 이름 '작업명_20261125_2.xlsx' → (작업명, 'YYYY-MM-DD').  해당 모양이 아니면 ('', '')"""
        base = os.path.basename(str(name or ""))
        base = re.sub(r"\.(xlsx|csv|tsv|txt)$", "", base, flags=re.I).strip()
        m = re.match(r"^(.+?)_(\d{8})_(\d{1,3})$", base)
        if not m:
            return "", ""
        d = m.group(2)
        try:
            datetime.date(int(d[:4]), int(d[4:6]), int(d[6:]))
        except ValueError:
            return "", ""
        return m.group(1).strip(), "%s-%s-%s" % (d[:4], d[4:6], d[6:])

    def scan_import_xlsx(self, u, src, sheet=None, mode="replace", fname=""):
        """read barcodes (+quantity) from a file made by the phone app / Symphony upload file / mobile work file"""
        wb = xlsxio.Workbook(src)
        try:
            names = wb.sheet_names()
            order = ([sheet] if sheet in names else []) + (["스캔"] if "스캔" in names else []) + [n for n in names if n not in ("스캔",)]
            for nm in order:
                got = self._scan_from_sheet(wb, nm)
                if got:
                    break
            else:
                got = []
        finally:
            wb.close()
        if not got:
            raise AppError("가져올 바코드가 없습니다. (파일에서 '바코드' 제목 칸 아래에 바코드가 있어야 합니다)")
        c = self.conn()
        self.scan_meta(u)
        if mode == "replace":
            c.execute("DELETE FROM scan_rows WHERE user_id=?", (u["id"],))
        c.executemany("INSERT INTO scan_rows(user_id,bc,qty) VALUES(?,?,?)", [(u["id"], b, q) for b, q in got["rows"]])
        fjob, fdate = self.job_from_filename(fname)
        job = got.get("job") or fjob                   # 파일 안의 작업명이 우선, 없으면 파일 이름의 작업명
        meta = self.scan_meta(u)
        if job and (mode == "replace" or not (meta["job"] or "").strip()):
            c.execute("UPDATE scan_meta SET job=? WHERE user_id=?", (job, u["id"]))
            if fdate and mode == "replace":
                c.execute("UPDATE scan_meta SET date=? WHERE user_id=?", (fdate, u["id"]))
        c.commit()
        return {"n": len(got["rows"]), "sheet": got["sheet"], "job": job}

    def _scan_from_sheet(self, wb, name):
        rows = []
        for rn, r in wb.rows(name):
            rows.append(r)
            if len(rows) >= 15:
                break
        hr = cb = cq = None
        for i, r in enumerate(rows):
            for j, x in enumerate(r[:12]):
                if x not in (None, "") and "바코드" in str(x):
                    hr, cb = i, j
                    break
            if cb is not None:
                break
        if cb is None:
            if name != "스캔":
                return None
            hr, cb, cq = 3, 1, 2
        else:
            for j in range(cb + 1, min(len(rows[hr]), 12)):
                t = str(rows[hr][j] or "")
                if "수량" in t and "DB" not in t and "누적" not in t:
                    cq = j
                    break
            if cq is None:
                cq = cb + 1
        # data rows: use the full sheet from the header row on
        data = []
        for rn, r in wb.rows(name):
            data.append(r)
        # sanity: barcode column must hold long values, else use the column that does
        samp = data[hr + 1:hr + 31]
        cnt = [0] * 6
        for r in samp:
            for j in range(min(6, len(r))):
                if r[j] not in (None, "") and len(bc_text(r[j])) >= 8:
                    cnt[j] += 1
        if cb < 6 and cnt[cb] == 0 and max(cnt) > 0:
            cb = cnt.index(max(cnt))
            if cq <= cb:
                cq = cb + 1
        out = []
        for r in data[hr + 1:]:
            b = bc_text(r[cb]) if cb < len(r) else ""
            if not b:
                continue
            q = r[cq] if cq < len(r) else None
            out.append((b, to_num(q) if is_num(q) else None))
        if not out:
            return None
        job = ""
        if hr == 3 and cb == 1 and len(data) > 1 and data[1] and len(data[1]) > 1:
            job = str(data[1][1] or "").strip() if name == "스캔" else ""
        return {"rows": out, "sheet": name, "job": job}

    # ------------------------------------------------------------ whole-data backup / restore, reset
    def data_export(self, dest=None):
        def g_store():
            yield STORE_COLS
            for r in self.conn().execute("SELECT %s FROM store" % ",".join(STORE_FIELDS)):
                yield list(r)

        def g_log():
            yield LOG_COLS
            for r in self.conn().execute("SELECT %s FROM worklog ORDER BY id" % ",".join(LOG_FIELDS)):
                yield list(r)

        def g_list():
            yield LIST_COLS
            for r in self.conn().execute("SELECT %s FROM worklist ORDER BY date, saved_at" % ",".join(LIST_FIELDS)):
                yield list(r)
        sheets = [self.db_export(), {"name": "보관함", "rows": g_store(), "inline": True, "text_cols": [0, 1, 2]},
                  {"name": "작업기록", "rows": g_log(), "inline": True, "text_cols": [0, 2, 3, 4, 5]},
                  {"name": "작업목록", "rows": g_list(), "inline": True, "text_cols": [0, 2]}, self.master_export()]
        return xlsxio.build_xlsx(sheets, dest)

    def data_import(self, src):
        wb = xlsxio.Workbook(src)
        out = {}
        c = self.conn()
        try:
            names = wb.sheet_names()
            with self.lock:
                if "DB" in names:
                    rows = wb.rows("DB")
                    try:
                        _, hdr = next(rows)
                    except StopIteration:
                        hdr = None
                    if hdr:
                        out["DB"] = self.db_import_rows(hdr, (r for _, r in rows), "replace")["added"]
                if "DB_백업" in names:
                    rows = wb.rows("DB_백업")
                    _, hdr = next(rows, (0, None))
                    if hdr:
                        out["DB_백업"] = self.master_import_rows(hdr, (r for _, r in rows), "replace")["rows"]
                for nm, tbl, fields in (("보관함", "store", STORE_FIELDS), ("작업기록", "worklog", LOG_FIELDS), ("작업목록", "worklist", LIST_FIELDS)):
                    if nm in names:
                        c.execute("DELETE FROM %s" % tbl)
                        rows = wb.rows(nm)
                        next(rows, None)
                        batch = []
                        for _, r in rows:
                            r = (list(r) + [None] * len(fields))[:len(fields)]
                            batch.append([cell_text(x) if (isinstance(x, (int, float)) and f in ("bc", "wkey", "date", "job", "name", "spec", "worker", "last_date", "last_job", "first_date", "saved_at", "team", "pos")) else x
                                          for f, x in zip(fields, r)])
                        c.executemany("INSERT OR REPLACE INTO %s(%s) VALUES(%s)" % (tbl, ",".join(fields), ",".join("?" * len(fields))), batch)
                        out[nm] = len(batch)
                c.commit()
        finally:
            wb.close()
        if not out:
            raise AppError("이 파일에서 DB·보관함·작업기록·작업목록·DB_백업 시트를 찾지 못했습니다.")
        return out

    def reset_all(self, include_db):
        c = self.conn()
        with self.lock:
            for t in ("store", "worklog", "worklist", "scan_rows"):
                c.execute("DELETE FROM " + t)
            if include_db:
                c.execute("DELETE FROM db_rows")
                c.execute("DELETE FROM master")
            c.commit()
        return {"ok": True}

    def backup_db_file(self, dest_path):
        src = self.conn()
        dst = sqlite3.connect(dest_path)
        src.backup(dst)
        dst.close()

    def counts(self):
        c = self.conn()
        return {t: c.execute("SELECT COUNT(*) FROM %s" % t).fetchone()[0] for t in ("db_rows", "master", "store", "worklog", "worklist", "users")}


def gen_vals(gen):
    for rn, r in gen:
        yield r
