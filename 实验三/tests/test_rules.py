# -*- coding: utf-8 -*-
"""领域规则单元测试：不启动 Web、不访问数据库。"""
import unittest
from datetime import timedelta

from app.domain.model import (
    Loan,
    LoanStatus,
    Reader,
    ReaderStatus,
    ReaderType,
    ReasonCode,
    now,
)
from app.domain.rules import RenewalPolicy


def reader(kind=ReaderType.STUDENT, status=ReaderStatus.NORMAL, rid="R001"):
    return Reader(rid, "测试读者", kind, status)


def loan(days=5, count=0, status=LoanStatus.ACTIVE):
    return Loan("L1", "R001", "C001", now() - timedelta(days=10), now() + timedelta(days=days),
                renew_count=count, status=status)


class RenewalPolicyTest(unittest.TestCase):
    def setUp(self):
        self.policy = RenewalPolicy()

    def test_student_can_renew_and_gets_30_days(self):
        d = self.policy.evaluate(reader(), loan(days=5, count=0), 0)
        self.assertTrue(d.approved)
        self.assertEqual(d.code, ReasonCode.OK)
        self.assertEqual((d.new_due_at - d.old_due_at).days, 30)
        self.assertEqual(d.remaining, 1)

    def test_student_reaches_limit(self):
        d = self.policy.evaluate(reader(), loan(count=2), 0)
        self.assertFalse(d.approved)
        self.assertEqual(d.code, ReasonCode.MAX_RENEWALS)

    def test_teacher_has_higher_limit(self):
        d = self.policy.evaluate(reader(ReaderType.TEACHER), loan(count=2), 0)
        self.assertTrue(d.approved)
        self.assertEqual(d.remaining, 2)

    def test_overdue_is_rejected(self):
        d = self.policy.evaluate(reader(), loan(days=-1), 0)
        self.assertFalse(d.approved)
        self.assertEqual(d.code, ReasonCode.OVERDUE)

    def test_other_reservation_is_rejected(self):
        d = self.policy.evaluate(reader(), loan(), 1)
        self.assertFalse(d.approved)
        self.assertEqual(d.code, ReasonCode.RESERVED_BY_OTHER)

    def test_frozen_and_arrears_are_rejected(self):
        self.assertEqual(self.policy.evaluate(reader(status=ReaderStatus.FROZEN), loan(), 0).code,
                         ReasonCode.ACCOUNT_FROZEN)
        self.assertEqual(self.policy.evaluate(reader(status=ReaderStatus.ARREARS), loan(), 0).code,
                         ReasonCode.ACCOUNT_ARREARS)

    def test_returned_loan_is_rejected(self):
        d = self.policy.evaluate(reader(), loan(status=LoanStatus.RETURNED), 0)
        self.assertFalse(d.approved)
        self.assertEqual(d.code, ReasonCode.LOAN_NOT_ACTIVE)


if __name__ == "__main__":
    unittest.main()
