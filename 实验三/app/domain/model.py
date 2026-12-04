# -*- coding: utf-8 -*-
"""领域模型：不依赖 Web、数据库或大模型，可被纯单元测试直接使用。"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from enum import Enum
from typing import Optional

CN_TZ = timezone(timedelta(hours=8))


def now() -> datetime:
    return datetime.now(CN_TZ)


def iso(dt: Optional[datetime]) -> Optional[str]:
    return dt.isoformat(timespec="seconds") if dt else None


def parse_dt(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    return datetime.fromisoformat(value)


class ReaderType(str, Enum):
    STUDENT = "STUDENT"
    TEACHER = "TEACHER"


class ReaderStatus(str, Enum):
    NORMAL = "NORMAL"
    FROZEN = "FROZEN"
    ARREARS = "ARREARS"


class CopyStatus(str, Enum):
    AVAILABLE = "AVAILABLE"
    ON_LOAN = "ON_LOAN"
    RESERVED = "RESERVED"
    LOST = "LOST"


class LoanStatus(str, Enum):
    ACTIVE = "ACTIVE"
    RETURNED = "RETURNED"
    OVERDUE = "OVERDUE"


class ReservationStatus(str, Enum):
    WAITING = "WAITING"
    READY = "READY"
    FULFILLED = "FULFILLED"
    CANCELLED = "CANCELLED"


class RenewalStatus(str, Enum):
    APPROVED = "APPROVED"
    REJECTED = "REJECTED"
    PENDING_RECONCILE = "PENDING_RECONCILE"


class ReasonCode(str, Enum):
    OK = "OK"
    ACCOUNT_FROZEN = "ACCOUNT_FROZEN"
    ACCOUNT_ARREARS = "ACCOUNT_ARREARS"
    NOT_OWNER = "NOT_OWNER"
    LOAN_NOT_ACTIVE = "LOAN_NOT_ACTIVE"
    OVERDUE = "OVERDUE"
    MAX_RENEWALS = "MAX_RENEWALS"
    RESERVED_BY_OTHER = "RESERVED_BY_OTHER"
    BOOK_NOT_FOUND = "BOOK_NOT_FOUND"
    NO_COPY_AVAILABLE = "NO_COPY_AVAILABLE"
    ALREADY_RESERVED = "ALREADY_RESERVED"
    CONFLICT = "CONFLICT"
    UNAUTHORIZED = "UNAUTHORIZED"


REASON_TEXT = {
    ReasonCode.OK: "可以续借",
    ReasonCode.ACCOUNT_FROZEN: "账户已冻结，请先到服务台解除",
    ReasonCode.ACCOUNT_ARREARS: "账户有欠费，请结清后再续借",
    ReasonCode.NOT_OWNER: "这条借阅记录不属于当前读者",
    ReasonCode.LOAN_NOT_ACTIVE: "该书已归还，无需续借",
    ReasonCode.OVERDUE: "图书已逾期，逾期记录不能续借",
    ReasonCode.MAX_RENEWALS: "已达到续借次数上限",
    ReasonCode.RESERVED_BY_OTHER: "已有其他读者预约，需优先满足预约",
    ReasonCode.BOOK_NOT_FOUND: "没有找到这本书",
    ReasonCode.NO_COPY_AVAILABLE: "暂无可借副本",
    ReasonCode.ALREADY_RESERVED: "你已经预约过这本书",
    ReasonCode.CONFLICT: "记录已被其他操作更新，请刷新后重试",
    ReasonCode.UNAUTHORIZED: "请先登录",
}


@dataclass(frozen=True)
class Reader:
    reader_id: str
    name: str
    reader_type: ReaderType
    status: ReaderStatus
    department: str = ""
    quota: int = 10

    @property
    def max_renewals(self) -> int:
        return 5 if self.reader_type is ReaderType.TEACHER else 2


@dataclass(frozen=True)
class Book:
    isbn: str
    title: str
    author: str
    category: str
    publisher: str
    year: int
    summary: str
    color: str = "#315c52"


@dataclass(frozen=True)
class Copy:
    barcode: str
    isbn: str
    location: str
    status: CopyStatus


@dataclass
class Loan:
    loan_id: str
    reader_id: str
    barcode: str
    borrowed_at: datetime
    due_at: datetime
    renew_count: int = 0
    status: LoanStatus = LoanStatus.ACTIVE
    returned_at: Optional[datetime] = None
    version: int = 0

    def is_overdue(self, at: Optional[datetime] = None) -> bool:
        at = at or now()
        return self.status is not LoanStatus.RETURNED and self.due_at < at


@dataclass(frozen=True)
class Reservation:
    reservation_id: str
    reader_id: str
    isbn: str
    created_at: datetime
    queue_no: int
    status: ReservationStatus = ReservationStatus.WAITING


@dataclass(frozen=True)
class RenewalDecision:
    approved: bool
    code: ReasonCode
    message: str
    old_due_at: Optional[datetime] = None
    new_due_at: Optional[datetime] = None
    remaining: int = 0

    @property
    def ok(self) -> bool:
        return self.approved


@dataclass(frozen=True)
class RenewalResult:
    request_id: str
    status: RenewalStatus
    code: ReasonCode
    message: str
    book_title: str = ""
    old_due_at: Optional[datetime] = None
    new_due_at: Optional[datetime] = None
    remaining: int = 0
    replayed: bool = False


@dataclass
class ReservationResult:
    reservation_id: str
    queue_no: int
    message: str


class DomainError(Exception):
    def __init__(self, code: ReasonCode, message: Optional[str] = None):
        self.code = code
        self.message = message or REASON_TEXT.get(code, "操作失败")
        super().__init__(self.message)


@dataclass
class AssistantReply:
    text: str
    state: str
    intent: str
    tool_calls: list[dict] = field(default_factory=list)
    pending_action: Optional[dict] = None
    citations: list[dict] = field(default_factory=list)
    handoff: bool = False

    def to_dict(self) -> dict:
        return {
            "text": self.text,
            "state": self.state,
            "intent": self.intent,
            "toolCalls": self.tool_calls,
            "pendingAction": self.pending_action,
            "citations": self.citations,
            "handoff": self.handoff,
        }
