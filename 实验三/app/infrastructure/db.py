# -*- coding: utf-8 -*-
"""SQLite 基础设施：建库、种子数据与仓储。

原型刻意只使用 Python 标准库，保证在无外网、无 Docker 的机房环境也能一键运行。
"""
from __future__ import annotations

import json
import os
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import timedelta
from typing import Any, Iterable, Optional

from ..domain.model import CN_TZ, now

BASE_DIR = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "library.db")

SCHEMA = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS readers (
  reader_id TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  reader_type TEXT NOT NULL,
  status TEXT NOT NULL,
  department TEXT NOT NULL DEFAULT '',
  quota INTEGER NOT NULL DEFAULT 10
);
CREATE TABLE IF NOT EXISTS books (
  isbn TEXT PRIMARY KEY,
  title TEXT NOT NULL,
  author TEXT NOT NULL,
  category TEXT NOT NULL,
  publisher TEXT NOT NULL,
  year INTEGER NOT NULL,
  summary TEXT NOT NULL,
  color TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS copies (
  barcode TEXT PRIMARY KEY,
  isbn TEXT NOT NULL REFERENCES books(isbn),
  location TEXT NOT NULL,
  status TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS loans (
  loan_id TEXT PRIMARY KEY,
  reader_id TEXT NOT NULL REFERENCES readers(reader_id),
  barcode TEXT NOT NULL REFERENCES copies(barcode),
  borrowed_at TEXT NOT NULL,
  due_at TEXT NOT NULL,
  renew_count INTEGER NOT NULL DEFAULT 0,
  status TEXT NOT NULL,
  returned_at TEXT,
  version INTEGER NOT NULL DEFAULT 0
);
CREATE INDEX IF NOT EXISTS idx_loans_reader ON loans(reader_id, status);
CREATE TABLE IF NOT EXISTS reservations (
  reservation_id TEXT PRIMARY KEY,
  reader_id TEXT NOT NULL REFERENCES readers(reader_id),
  isbn TEXT NOT NULL REFERENCES books(isbn),
  created_at TEXT NOT NULL,
  queue_no INTEGER NOT NULL,
  status TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_res_isbn ON reservations(isbn, status);
CREATE TABLE IF NOT EXISTS renewal_requests (
  request_id TEXT PRIMARY KEY,
  idempotency_key TEXT NOT NULL UNIQUE,
  loan_id TEXT NOT NULL,
  reader_id TEXT NOT NULL,
  status TEXT NOT NULL,
  reason_code TEXT NOT NULL,
  old_due_at TEXT NOT NULL,
  new_due_at TEXT,
  rule_version TEXT NOT NULL,
  created_at TEXT NOT NULL,
  decided_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS audit_events (
  event_id TEXT PRIMARY KEY,
  event_type TEXT NOT NULL,
  actor TEXT NOT NULL,
  subject TEXT NOT NULL,
  payload TEXT NOT NULL,
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS outbox (
  event_id TEXT PRIMARY KEY,
  event_type TEXT NOT NULL,
  payload TEXT NOT NULL,
  status TEXT NOT NULL DEFAULT 'PENDING',
  created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS agent_sessions (
  session_id TEXT PRIMARY KEY,
  reader_id TEXT NOT NULL,
  state TEXT NOT NULL,
  pending_action TEXT,
  updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS idempotency (
  key TEXT PRIMARY KEY,
  scope TEXT NOT NULL,
  result_json TEXT NOT NULL,
  created_at TEXT NOT NULL
);
"""


def connect(path: str = DB_PATH) -> sqlite3.Connection:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    conn = sqlite3.connect(path, timeout=10, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


@contextmanager
def transaction(conn: sqlite3.Connection):
    conn.execute("BEGIN IMMEDIATE")
    try:
        yield conn
        conn.execute("COMMIT")
    except Exception:
        conn.execute("ROLLBACK")
        raise


def init_db(reset: bool = False, path: str = DB_PATH) -> None:
    if reset and os.path.exists(path):
        for suffix in ("", "-wal", "-shm"):
            try:
                os.remove(path + suffix)
            except FileNotFoundError:
                pass
    conn = connect(path)
    conn.executescript(SCHEMA)
    count = conn.execute("SELECT COUNT(*) AS n FROM books").fetchone()["n"]
    if count == 0:
        seed(conn)
    conn.close()


def seed(conn: sqlite3.Connection) -> None:
    t = now()
    readers = [
        ("R001", "林知夏", "STUDENT", "NORMAL", "计算机科学与网络工程学院", 10),
        ("R002", "陈屿", "TEACHER", "NORMAL", "地理科学学院", 20),
        ("R003", "周野", "STUDENT", "FROZEN", "计算机科学与网络工程学院", 10),
        ("R004", "苏禾", "STUDENT", "ARREARS", "人文学院", 10),
    ]
    books = [
        ("B001", "百年孤独", "加西亚·马尔克斯", "文学", "南海出版公司", 2017,
         "布恩迪亚家族七代人的传奇，魔幻现实主义文学的代表作。", "#7c5a43"),
        ("B002", "人类简史", "尤瓦尔·赫拉利", "历史", "中信出版社", 2017,
         "从认知革命到科学革命，重新理解人类如何成为地球的主宰。", "#b07a3c"),
        ("B003", "深入理解计算机系统", "Randal E. Bryant", "计算机", "机械工业出版社", 2016,
         "从程序员视角理解计算机系统，贯穿硬件、操作系统与编译。", "#315c52"),
        ("B004", "设计模式", "Erich Gamma 等", "计算机", "机械工业出版社", 2019,
         "可复用面向对象软件的基础，二十三种经典模式的源头。", "#3c5a78"),
        ("B005", "月亮与六便士", "毛姆", "文学", "上海译文出版社", 2018,
         "一个人抛弃体面生活去追逐绘画理想，关于选择与代价。", "#8a4f4a"),
        ("B006", "乡土中国", "费孝通", "社会学", "北京大学出版社", 2012,
         "差序格局、礼治秩序，理解中国基层社会的经典文本。", "#6d6a44"),
        ("B007", "面向对象分析与设计", "Grady Booch 等", "计算机", "人民邮电出版社", 2020,
         "UML 与面向对象建模的系统教材，本课程的参考书之一。", "#4b5d7a"),
        ("B008", "挪威的森林", "村上春树", "文学", "上海译文出版社", 2018,
         "青春、孤独与告别，村上春树最广为人知的长篇小说。", "#5c7360"),
    ]
    copies = [
        ("C001-01", "B001", "三楼文学区 A-03", "AVAILABLE"),
        ("C001-02", "B001", "三楼文学区 A-03", "ON_LOAN"),
        ("C002-01", "B002", "四楼历史区 B-12", "AVAILABLE"),
        ("C002-02", "B002", "四楼历史区 B-12", "AVAILABLE"),
        ("C003-01", "B003", "五楼计算机区 C-07", "ON_LOAN"),
        ("C003-02", "B003", "五楼计算机区 C-07", "ON_LOAN"),
        ("C004-01", "B004", "五楼计算机区 C-02", "AVAILABLE"),
        ("C005-01", "B005", "三楼文学区 A-09", "ON_LOAN"),
        ("C005-02", "B005", "三楼文学区 A-09", "AVAILABLE"),
        ("C006-01", "B006", "四楼社科区 D-01", "AVAILABLE"),
        ("C007-01", "B007", "五楼计算机区 C-01", "ON_LOAN"),
        ("C008-01", "B008", "三楼文学区 A-11", "AVAILABLE"),
    ]
    loans = [
        ("L001", "R001", "C003-01", t - timedelta(days=20), t + timedelta(days=5), 1, "ACTIVE", None, 1),
        ("L002", "R001", "C005-01", t - timedelta(days=35), t - timedelta(days=2), 0, "ACTIVE", None, 0),
        ("L003", "R001", "C001-02", t - timedelta(days=15), t + timedelta(days=10), 1, "ACTIVE", None, 2),
        ("L004", "R002", "C007-01", t - timedelta(days=12), t + timedelta(days=7), 0, "ACTIVE", None, 0),
    ]
    reservations = [
        ("RES001", "R002", "B003", t - timedelta(days=1), 1, "WAITING"),
        ("RES002", "R003", "B005", t - timedelta(hours=8), 1, "WAITING"),
    ]
    audits = [
        ("A001", "LOAN_BORROWED", "R001", "L001", {"barcode": "C003-01"}, t - timedelta(days=20)),
        ("A002", "RENEWAL_APPROVED", "R001", "L001", {"oldDue": str((t + timedelta(days=5)).date())}, t - timedelta(days=6)),
        ("A003", "RESERVATION_CREATED", "R002", "RES001", {"isbn": "B003", "queue": 1}, t - timedelta(days=1)),
    ]
    with transaction(conn):
        conn.executemany("INSERT INTO readers VALUES (?,?,?,?,?,?)", readers)
        conn.executemany("INSERT INTO books VALUES (?,?,?,?,?,?,?,?)", books)
        conn.executemany("INSERT INTO copies VALUES (?,?,?,?)", copies)
        conn.executemany(
            "INSERT INTO loans VALUES (?,?,?,?,?,?,?,?,?)",
            [(a, b, c, d.isoformat(timespec="seconds"), e.isoformat(timespec="seconds"), f, g, h, i)
             for a, b, c, d, e, f, g, h, i in loans],
        )
        conn.executemany(
            "INSERT INTO reservations VALUES (?,?,?,?,?,?)",
            [(a, b, c, d.isoformat(timespec="seconds"), e, f) for a, b, c, d, e, f in reservations],
        )
        conn.executemany(
            "INSERT INTO audit_events VALUES (?,?,?,?,?,?)",
            [(a, b, c, d, json.dumps(e, ensure_ascii=False), f.isoformat(timespec="seconds"))
             for a, b, c, d, e, f in audits],
        )


class Repository:
    def __init__(self, path: str = DB_PATH):
        self.path = path

    @contextmanager
    def connection(self):
        conn = connect(self.path)
        try:
            yield conn
        finally:
            conn.close()

    # ------------------------------------------------------------ readers/books
    def reader(self, conn, reader_id: str) -> Optional[sqlite3.Row]:
        return conn.execute("SELECT * FROM readers WHERE reader_id=?", (reader_id,)).fetchone()

    def book(self, conn, isbn: str) -> Optional[sqlite3.Row]:
        return conn.execute("SELECT * FROM books WHERE isbn=?", (isbn,)).fetchone()

    def books(self, conn, q: str = "", category: str = "") -> list[sqlite3.Row]:
        sql = """
          SELECT b.*,
            (SELECT COUNT(*) FROM copies c WHERE c.isbn=b.isbn AND c.status='AVAILABLE') AS available,
            (SELECT COUNT(*) FROM copies c WHERE c.isbn=b.isbn) AS total_copies
          FROM books b WHERE 1=1
        """
        args: list[Any] = []
        if q:
            sql += " AND (b.title LIKE ? OR b.author LIKE ? OR b.isbn LIKE ?)"
            args += ["%%%s%%" % q, "%%%s%%" % q, "%%%s%%" % q]
        if category:
            sql += " AND b.category=?"
            args.append(category)
        sql += " ORDER BY available DESC, b.title"
        return list(conn.execute(sql, args).fetchall())

    def book_copies(self, conn, isbn: str) -> list[sqlite3.Row]:
        return list(conn.execute("SELECT * FROM copies WHERE isbn=? ORDER BY barcode", (isbn,)).fetchall())

    def categories(self, conn) -> list[str]:
        return [r["category"] for r in conn.execute("SELECT DISTINCT category FROM books ORDER BY category")]

    # ------------------------------------------------------------ loans
    def reader_loans(self, conn, reader_id: str) -> list[sqlite3.Row]:
        return list(conn.execute("""
          SELECT l.*, b.title, b.author, b.isbn, b.color, c.location
          FROM loans l JOIN copies c ON c.barcode=l.barcode JOIN books b ON b.isbn=c.isbn
          WHERE l.reader_id=?
          ORDER BY CASE l.status WHEN 'ACTIVE' THEN 0 ELSE 1 END, l.due_at
        """, (reader_id,)).fetchall())

    def loan_by_barcode(self, conn, reader_id: str, barcode: str) -> Optional[sqlite3.Row]:
        return conn.execute("""
          SELECT l.*, b.title, b.author, b.isbn, c.location
          FROM loans l JOIN copies c ON c.barcode=l.barcode JOIN books b ON b.isbn=c.isbn
          WHERE l.reader_id=? AND l.barcode=? AND l.status='ACTIVE'
          ORDER BY l.borrowed_at DESC LIMIT 1
        """, (reader_id, barcode)).fetchone()

    def loan_by_id(self, conn, loan_id: str) -> Optional[sqlite3.Row]:
        return conn.execute("""
          SELECT l.*, b.title, b.author, b.isbn
          FROM loans l JOIN copies c ON c.barcode=l.barcode JOIN books b ON b.isbn=c.isbn
          WHERE l.loan_id=?
        """, (loan_id,)).fetchone()

    # ------------------------------------------------------------ reservations
    def other_reservations(self, conn, isbn: str, reader_id: str) -> int:
        row = conn.execute("""
          SELECT COUNT(*) AS n FROM reservations
          WHERE isbn=? AND status IN ('WAITING','READY') AND reader_id<>?
        """, (isbn, reader_id)).fetchone()
        return int(row["n"])

    def active_reservation(self, conn, isbn: str, reader_id: str) -> Optional[sqlite3.Row]:
        return conn.execute("""
          SELECT * FROM reservations WHERE isbn=? AND reader_id=? AND status IN ('WAITING','READY')
          LIMIT 1
        """, (isbn, reader_id)).fetchone()

    def reservations(self, conn, reader_id: Optional[str] = None) -> list[sqlite3.Row]:
        sql = """
          SELECT r.*, b.title, b.author, b.color FROM reservations r
          JOIN books b ON b.isbn=r.isbn
        """
        args: list[Any] = []
        if reader_id:
            sql += " WHERE r.reader_id=?"
            args.append(reader_id)
        sql += " ORDER BY r.created_at DESC"
        return list(conn.execute(sql, args).fetchall())

    # ------------------------------------------------------------ audit/dashboard
    def audit(self, conn, limit: int = 30) -> list[sqlite3.Row]:
        return list(conn.execute(
            "SELECT * FROM audit_events ORDER BY created_at DESC LIMIT ?", (limit,)).fetchall())

    def dashboard(self, conn) -> dict:
        one = lambda sql, args=(): conn.execute(sql, args).fetchone()[0]
        return {
            "books": one("SELECT COUNT(*) FROM books"),
            "copies": one("SELECT COUNT(*) FROM copies"),
            "available": one("SELECT COUNT(*) FROM copies WHERE status='AVAILABLE'"),
            "activeLoans": one("SELECT COUNT(*) FROM loans WHERE status='ACTIVE'"),
            "overdue": one("SELECT COUNT(*) FROM loans WHERE status='ACTIVE' AND due_at < ?",
                           (now().isoformat(timespec="seconds"),)),
            "reservations": one("SELECT COUNT(*) FROM reservations WHERE status IN ('WAITING','READY')"),
            "renewalsToday": one("SELECT COUNT(*) FROM renewal_requests WHERE substr(decided_at,1,10)=?",
                                 (now().date().isoformat(),)),
            "rejectedToday": one("""SELECT COUNT(*) FROM renewal_requests
                                    WHERE status='REJECTED' AND substr(decided_at,1,10)=?""",
                                 (now().date().isoformat(),)),
        }

    def records(self, conn, limit: int = 30) -> list[sqlite3.Row]:
        return list(conn.execute("""
          SELECT rr.*, r.name, b.title FROM renewal_requests rr
          JOIN readers r ON r.reader_id=rr.reader_id
          LEFT JOIN loans l ON l.loan_id=rr.loan_id
          LEFT JOIN copies c ON c.barcode=l.barcode
          LEFT JOIN books b ON b.isbn=c.isbn
          ORDER BY rr.decided_at DESC LIMIT ?
        """, (limit,)).fetchall())

    # ------------------------------------------------------------ agent sessions
    def session(self, conn, session_id: str) -> Optional[sqlite3.Row]:
        return conn.execute("SELECT * FROM agent_sessions WHERE session_id=?", (session_id,)).fetchone()

    def save_session(self, conn, session_id: str, reader_id: str, state: str,
                     pending_action: Optional[dict]) -> None:
        conn.execute("""
          INSERT INTO agent_sessions(session_id, reader_id, state, pending_action, updated_at)
          VALUES (?,?,?,?,?)
          ON CONFLICT(session_id) DO UPDATE SET
            state=excluded.state, pending_action=excluded.pending_action, updated_at=excluded.updated_at
        """, (session_id, reader_id, state,
              json.dumps(pending_action, ensure_ascii=False) if pending_action else None,
              now().isoformat(timespec="seconds")))

    # ------------------------------------------------------------ idempotency
    def idem_get(self, conn, key: str, scope: str) -> Optional[dict]:
        row = conn.execute("SELECT * FROM idempotency WHERE key=? AND scope=?", (key, scope)).fetchone()
        return json.loads(row["result_json"]) if row else None

    def idem_put(self, conn, key: str, scope: str, result: dict) -> None:
        conn.execute("INSERT INTO idempotency VALUES (?,?,?,?)",
                     (key, scope, json.dumps(result, ensure_ascii=False),
                      now().isoformat(timespec="seconds")))

    # ------------------------------------------------------------ audit writes
    def write_audit(self, conn, event_type: str, actor: str, subject: str, payload: dict) -> None:
        event_id = "A" + uuid.uuid4().hex[:10].upper()
        created = now().isoformat(timespec="seconds")
        body = json.dumps(payload, ensure_ascii=False)
        conn.execute("INSERT INTO audit_events VALUES (?,?,?,?,?,?)",
                     (event_id, event_type, actor, subject, body, created))
        conn.execute("INSERT INTO outbox(event_id,event_type,payload,status,created_at) VALUES (?,?,?,?,?)",
                     (event_id, event_type, body, "PENDING", created))
