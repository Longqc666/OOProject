# -*- coding: utf-8 -*-
"""应用服务集成测试：真实 SQLite、真实事务、真实规则。"""
import os
import tempfile
import unittest

from app.application.library import LibraryService
from app.domain.model import DomainError, ReasonCode
from app.infrastructure.db import Repository, init_db


class ServiceTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.tmp.name, "test.db")
        init_db(reset=True, path=self.path)
        self.repo = Repository(self.path)
        self.service = LibraryService(self.repo)

    def tearDown(self):
        self.tmp.cleanup()

    def test_catalog_and_account(self):
        self.assertGreaterEqual(len(self.service.catalog()), 8)
        account = self.service.account("R001")
        self.assertEqual(account["stats"]["activeLoans"], 3)
        self.assertEqual(account["stats"]["overdue"], 1)

    def test_renew_success_and_audit(self):
        res = self.service.renew("R001", "C001-02", "k-success")
        self.assertEqual(res["status"], "APPROVED")
        self.assertEqual(res["remaining"], 0)
        self.assertEqual(res["bookTitle"], "百年孤独")
        loans = [l for l in self.service.loans("R001") if l["barcode"] == "C001-02"]
        self.assertEqual(loans[0]["renew_count"], 2)
        with self.repo.connection() as conn:
            n = conn.execute("SELECT COUNT(*) FROM audit_events WHERE event_type='RENEWAL_APPROVED'").fetchone()[0]
        self.assertGreaterEqual(n, 2)  # 种子 1 条 + 本次 1 条

    def test_renew_replayed_by_idempotency_key(self):
        first = self.service.renew("R001", "C001-02", "same-key")
        second = self.service.renew("R001", "C001-02", "same-key")
        self.assertFalse(first["replayed"])
        self.assertTrue(second["replayed"])
        self.assertEqual(first["newDueAt"], second["newDueAt"])
        loans = [l for l in self.service.loans("R001") if l["barcode"] == "C001-02"]
        self.assertEqual(loans[0]["renew_count"], 2)

    def test_renew_rejected_by_other_reservation(self):
        res = self.service.renew("R001", "C003-01", "k-res")
        self.assertEqual(res["status"], "REJECTED")
        self.assertEqual(res["code"], ReasonCode.RESERVED_BY_OTHER.value)

    def test_renew_rejected_by_overdue(self):
        res = self.service.renew("R001", "C005-01", "k-overdue")
        self.assertEqual(res["status"], "REJECTED")
        self.assertEqual(res["code"], ReasonCode.OVERDUE.value)

    def test_renew_rejected_for_other_reader(self):
        with self.assertRaises(DomainError) as ctx:
            self.service.renew("R001", "C007-01", "k-owner")
        self.assertEqual(ctx.exception.code, ReasonCode.NOT_OWNER)

    def test_reservation_queue(self):
        res = self.service.reserve("R001", "B003", "k-reserve")
        self.assertEqual(res["queueNo"], 2)
        with self.assertRaises(DomainError) as ctx:
            self.service.reserve("R001", "B003", "k-reserve-2")
        self.assertEqual(ctx.exception.code, ReasonCode.ALREADY_RESERVED)

    def test_frozen_reader_cannot_reserve(self):
        with self.assertRaises(DomainError) as ctx:
            self.service.reserve("R003", "B002", "k-frozen")
        self.assertEqual(ctx.exception.code, ReasonCode.ACCOUNT_FROZEN)

    def test_dashboard_shape(self):
        d = self.service.dashboard()
        for key in ("copies", "activeLoans", "overdue", "reservations", "recentAudit", "policy"):
            self.assertIn(key, d)

    def test_borrow_and_return(self):
        res = self.service.borrow("R001", "C004-01")
        self.assertIn("loanId", res)
        self.service.return_loan("R001", "C004-01")
        with self.repo.connection() as conn:
            copy = conn.execute("SELECT status FROM copies WHERE barcode='C004-01'").fetchone()
        self.assertEqual(copy["status"], "AVAILABLE")


if __name__ == "__main__":
    unittest.main()
