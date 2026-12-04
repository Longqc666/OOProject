# -*- coding: utf-8 -*-
"""应用服务：用例编排、事务边界、幂等与审计。

Web 层与智能体都只能调用这里，不允许直接写数据库；这样“授权与规则”
不会因为入口不同而产生第二套实现。
"""
from __future__ import annotations

import uuid
from datetime import timedelta
from typing import Optional

from ..domain.model import (
    CN_TZ,
    CopyStatus,
    DomainError,
    LoanStatus,
    Reader,
    ReaderStatus,
    ReaderType,
    ReasonCode,
    REASON_TEXT,
    ReservationResult,
    RenewalResult,
    RenewalStatus,
    iso,
    now,
    parse_dt,
)
from ..domain.rules import RenewalPolicy
from ..infrastructure.db import Repository, transaction


def _reader(row) -> Reader:
    return Reader(
        reader_id=row["reader_id"],
        name=row["name"],
        reader_type=ReaderType(row["reader_type"]),
        status=ReaderStatus(row["status"]),
        department=row["department"],
        quota=row["quota"],
    )


def _loan(row):
    from ..domain.model import Loan
    return Loan(
        loan_id=row["loan_id"],
        reader_id=row["reader_id"],
        barcode=row["barcode"],
        borrowed_at=parse_dt(row["borrowed_at"]),
        due_at=parse_dt(row["due_at"]),
        renew_count=row["renew_count"],
        status=LoanStatus(row["status"]),
        returned_at=parse_dt(row["returned_at"]),
        version=row["version"],
    )


class LibraryService:
    def __init__(self, repo: Optional[Repository] = None, policy: Optional[RenewalPolicy] = None):
        self.repo = repo or Repository()
        self.policy = policy or RenewalPolicy()

    # ------------------------------------------------------------ read models
    def get_reader(self, reader_id: str) -> dict:
        with self.repo.connection() as conn:
            row = self.repo.reader(conn, reader_id)
            if not row:
                raise DomainError(ReasonCode.UNAUTHORIZED)
            return dict(row)

    def catalog(self, q: str = "", category: str = "") -> list[dict]:
        with self.repo.connection() as conn:
            rows = self.repo.books(conn, q.strip(), category.strip())
            return [dict(r) for r in rows]

    def categories(self) -> list[str]:
        with self.repo.connection() as conn:
            return self.repo.categories(conn)

    def loans(self, reader_id: str) -> list[dict]:
        with self.repo.connection() as conn:
            rows = self.repo.reader_loans(conn, reader_id)
            result = []
            for r in rows:
                d = dict(r)
                d["overdue"] = r["status"] == "ACTIVE" and parse_dt(r["due_at"]) < now()
                d["renewable"], d["renewReason"] = self._renewable_hint(conn, r)
                result.append(d)
            return result

    def _renewable_hint(self, conn, row) -> tuple[bool, str]:
        reader = _reader(self.repo.reader(conn, row["reader_id"]))
        decision = self.policy.evaluate(
            reader, _loan(row), self.repo.other_reservations(conn, row["isbn"], row["reader_id"]))
        return decision.approved, decision.message

    def account(self, reader_id: str) -> dict:
        with self.repo.connection() as conn:
            reader = self.repo.reader(conn, reader_id)
            if not reader:
                raise DomainError(ReasonCode.UNAUTHORIZED)
            loans = self.repo.reader_loans(conn, reader_id)
            active = [r for r in loans if r["status"] == "ACTIVE"]
            overdue = [r for r in active if parse_dt(r["due_at"]) < now()]
            renewable = sum(1 for r in active if self._renewable_hint(conn, r)[0])
            reservations = self.repo.reservations(conn, reader_id)
            return {
                "reader": dict(reader),
                "stats": {
                    "activeLoans": len(active),
                    "renewable": renewable,
                    "overdue": len(overdue),
                    "reservations": len([r for r in reservations if r["status"] in ("WAITING", "READY")]),
                    "quota": reader["quota"],
                },
            }

    def reservations(self, reader_id: str) -> list[dict]:
        with self.repo.connection() as conn:
            return [dict(r) for r in self.repo.reservations(conn, reader_id)]

    def dashboard(self) -> dict:
        with self.repo.connection() as conn:
            data = self.repo.dashboard(conn)
            data["recentAudit"] = [dict(r) for r in self.repo.audit(conn, 12)]
            data["recentRenewals"] = [dict(r) for r in self.repo.records(conn, 12)]
            data["policy"] = {
                "version": self.policy.version,
                "extendDays": self.policy.extend_days,
                "studentMax": self.policy.max_student,
                "teacherMax": self.policy.max_teacher,
            }
            return data

    # ------------------------------------------------------------ renew (UC-03)
    def renew(self, reader_id: str, barcode: str,
              idempotency_key: Optional[str] = None) -> dict:
        key = idempotency_key or ("renew:" + uuid.uuid4().hex)
        with self.repo.connection() as conn, transaction(conn):
            replay = self.repo.idem_get(conn, key, "renew")
            if replay is not None:
                replay["replayed"] = True
                return replay

            reader_row = self.repo.reader(conn, reader_id)
            if not reader_row:
                raise DomainError(ReasonCode.UNAUTHORIZED)
            reader = _reader(reader_row)
            loan_row = self.repo.loan_by_barcode(conn, reader_id, barcode)
            if loan_row is None:
                # 不属于当前读者，或已归还
                any_loan = conn.execute(
                    "SELECT reader_id FROM loans WHERE barcode=? AND status='ACTIVE' LIMIT 1",
                    (barcode,)).fetchone()
                code = ReasonCode.NOT_OWNER if any_loan else ReasonCode.LOAN_NOT_ACTIVE
                raise DomainError(code)

            loan = _loan(loan_row)
            others = self.repo.other_reservations(conn, loan_row["isbn"], reader_id)
            decision = self.policy.evaluate(reader, loan, others)

            request_id = "RR" + uuid.uuid4().hex[:10].upper()
            decided_at = now().isoformat(timespec="seconds")
            status = RenewalStatus.APPROVED if decision.approved else RenewalStatus.REJECTED
            conn.execute("""
              INSERT INTO renewal_requests
              (request_id,idempotency_key,loan_id,reader_id,status,reason_code,old_due_at,new_due_at,
               rule_version,created_at,decided_at)
              VALUES (?,?,?,?,?,?,?,?,?,?,?)
            """, (request_id, key, loan.loan_id, reader_id, status.value, decision.code.value,
                  iso(decision.old_due_at), iso(decision.new_due_at), self.policy.version,
                  decided_at, decided_at))

            if decision.approved:
                cur = conn.execute("""
                  UPDATE loans SET due_at=?, renew_count=renew_count+1, version=version+1
                  WHERE loan_id=? AND version=? AND status='ACTIVE'
                """, (iso(decision.new_due_at), loan.loan_id, loan.version))
                if cur.rowcount != 1:
                    raise DomainError(ReasonCode.CONFLICT)
                self.repo.write_audit(conn, "RENEWAL_APPROVED", reader_id, request_id, {
                    "loanId": loan.loan_id, "barcode": barcode,
                    "oldDue": iso(decision.old_due_at), "newDue": iso(decision.new_due_at),
                    "ruleVersion": self.policy.version,
                })
            else:
                self.repo.write_audit(conn, "RENEWAL_REJECTED", reader_id, request_id, {
                    "loanId": loan.loan_id, "barcode": barcode,
                    "reason": decision.code.value, "ruleVersion": self.policy.version,
                })

            result = {
                "requestId": request_id,
                "status": status.value,
                "code": decision.code.value,
                "message": decision.message,
                "bookTitle": loan_row["title"],
                "barcode": barcode,
                "oldDueAt": iso(decision.old_due_at),
                "newDueAt": iso(decision.new_due_at),
                "remaining": decision.remaining,
                "replayed": False,
            }
            self.repo.idem_put(conn, key, "renew", result)
            return result

    # ------------------------------------------------------------ reserve
    def reserve(self, reader_id: str, isbn: str,
                idempotency_key: Optional[str] = None) -> dict:
        key = idempotency_key or ("res:" + uuid.uuid4().hex)
        with self.repo.connection() as conn, transaction(conn):
            replay = self.repo.idem_get(conn, key, "reserve")
            if replay is not None:
                replay["replayed"] = True
                return replay
            reader_row = self.repo.reader(conn, reader_id)
            if not reader_row:
                raise DomainError(ReasonCode.UNAUTHORIZED)
            reader = _reader(reader_row)
            if reader.status is not ReaderStatus.NORMAL:
                raise DomainError(ReasonCode.ACCOUNT_FROZEN if reader.status is ReaderStatus.FROZEN
                                  else ReasonCode.ACCOUNT_ARREARS)
            book = self.repo.book(conn, isbn)
            if not book:
                raise DomainError(ReasonCode.BOOK_NOT_FOUND)
            if self.repo.active_reservation(conn, isbn, reader_id):
                raise DomainError(ReasonCode.ALREADY_RESERVED)
            row = conn.execute(
                "SELECT COUNT(*) AS n FROM reservations WHERE isbn=? AND status IN ('WAITING','READY')",
                (isbn,)).fetchone()
            queue_no = int(row["n"]) + 1
            reservation_id = "RES" + uuid.uuid4().hex[:8].upper()
            created = now().isoformat(timespec="seconds")
            conn.execute("INSERT INTO reservations VALUES (?,?,?,?,?,?)",
                         (reservation_id, reader_id, isbn, created, queue_no, "WAITING"))
            self.repo.write_audit(conn, "RESERVATION_CREATED", reader_id, reservation_id,
                                  {"isbn": isbn, "queue": queue_no})
            available = conn.execute(
                "SELECT COUNT(*) AS n FROM copies WHERE isbn=? AND status='AVAILABLE'",
                (isbn,)).fetchone()["n"]
            result = {
                "reservationId": reservation_id,
                "isbn": isbn,
                "queueNo": queue_no,
                "message": ("预约成功，当前排第 %d 位。" % queue_no) +
                           ("馆内已有可借副本，建议直接借阅。" if available else "到馆后会通知你。"),
            }
            self.repo.idem_put(conn, key, "reserve", result)
            return result

    # ------------------------------------------------------------ desk operations
    def borrow(self, reader_id: str, barcode: str) -> dict:
        with self.repo.connection() as conn, transaction(conn):
            reader_row = self.repo.reader(conn, reader_id)
            if not reader_row:
                raise DomainError(ReasonCode.UNAUTHORIZED)
            reader = _reader(reader_row)
            if reader.status is not ReaderStatus.NORMAL:
                raise DomainError(ReasonCode.ACCOUNT_FROZEN if reader.status is ReaderStatus.FROZEN
                                  else ReasonCode.ACCOUNT_ARREARS)
            active = conn.execute(
                "SELECT COUNT(*) AS n FROM loans WHERE reader_id=? AND status='ACTIVE'",
                (reader_id,)).fetchone()["n"]
            if active >= reader.quota:
                raise DomainError(ReasonCode.MAX_RENEWALS, "已达到借阅册数上限")
            copy = conn.execute("SELECT * FROM copies WHERE barcode=?", (barcode,)).fetchone()
            if not copy:
                raise DomainError(ReasonCode.BOOK_NOT_FOUND)
            if copy["status"] != CopyStatus.AVAILABLE.value:
                raise DomainError(ReasonCode.NO_COPY_AVAILABLE)
            t = now()
            loan_id = "L" + uuid.uuid4().hex[:8].upper()
            conn.execute("INSERT INTO loans VALUES (?,?,?,?,?,?,?,?,?)",
                         (loan_id, reader_id, barcode, t.isoformat(timespec="seconds"),
                          (t + timedelta(days=30)).isoformat(timespec="seconds"),
                          0, "ACTIVE", None, 0))
            conn.execute("UPDATE copies SET status='ON_LOAN' WHERE barcode=?", (barcode,))
            self.repo.write_audit(conn, "LOAN_BORROWED", reader_id, loan_id, {"barcode": barcode})
            return {"loanId": loan_id, "dueAt": (t + timedelta(days=30)).isoformat(timespec="seconds")}

    def return_loan(self, reader_id: str, barcode: str) -> dict:
        with self.repo.connection() as conn, transaction(conn):
            row = self.repo.loan_by_barcode(conn, reader_id, barcode)
            if not row:
                raise DomainError(ReasonCode.LOAN_NOT_ACTIVE)
            t = now().isoformat(timespec="seconds")
            conn.execute("UPDATE loans SET status='RETURNED', returned_at=?, version=version+1 WHERE loan_id=?",
                         (t, row["loan_id"]))
            conn.execute("UPDATE copies SET status='AVAILABLE' WHERE barcode=?", (barcode,))
            self.repo.write_audit(conn, "LOAN_RETURNED", reader_id, row["loan_id"], {"barcode": barcode})
            return {"loanId": row["loan_id"], "returnedAt": t}
