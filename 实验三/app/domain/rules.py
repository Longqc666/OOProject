# -*- coding: utf-8 -*-
"""续借规则：业务规则的唯一事实源。

规则编号与实验一/二保持一致：
  BR-01 学生最多 2 次、教师最多 5 次
  BR-02 每次顺延 30 天
  BR-03 有其他读者预约时不得续借
  BR-04 已逾期不得续借
  BR-05 续借不改变预约队列位次
  BR-06 冻结/欠费账户不得续借
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Optional

from .model import (
    Loan,
    LoanStatus,
    Reader,
    ReaderStatus,
    ReasonCode,
    REASON_TEXT,
    RenewalDecision,
    now,
)


@dataclass(frozen=True)
class RenewalPolicy:
    version: str = "RENEW-2026.3"
    extend_days: int = 30
    max_student: int = 2
    max_teacher: int = 5

    def max_for(self, reader: Reader) -> int:
        return self.max_teacher if reader.reader_type.value == "TEACHER" else self.max_student

    def evaluate(
        self,
        reader: Reader,
        loan: Loan,
        reservations_by_others: int,
        at: Optional[datetime] = None,
    ) -> RenewalDecision:
        """按“最可行动原因优先”的顺序判定，返回完整结果而不抛异常。"""
        at = at or now()
        limit = self.max_for(reader)
        remaining = max(0, limit - loan.renew_count)

        def reject(code: ReasonCode) -> RenewalDecision:
            return RenewalDecision(False, code, REASON_TEXT[code], loan.due_at, None, remaining)

        if reader.status is ReaderStatus.FROZEN:
            return reject(ReasonCode.ACCOUNT_FROZEN)
        if reader.status is ReaderStatus.ARREARS:
            return reject(ReasonCode.ACCOUNT_ARREARS)
        if loan.reader_id != reader.reader_id:
            return reject(ReasonCode.NOT_OWNER)
        if loan.status is not LoanStatus.ACTIVE:
            return reject(ReasonCode.LOAN_NOT_ACTIVE)
        if loan.is_overdue(at):
            return reject(ReasonCode.OVERDUE)
        if loan.renew_count >= limit:
            return reject(ReasonCode.MAX_RENEWALS)
        if reservations_by_others > 0:
            return reject(ReasonCode.RESERVED_BY_OTHER)

        new_due = loan.due_at + timedelta(days=self.extend_days)
        return RenewalDecision(
            True,
            ReasonCode.OK,
            "续借成功，应还日期已顺延 %d 天" % self.extend_days,
            loan.due_at,
            new_due,
            remaining - 1,
        )
