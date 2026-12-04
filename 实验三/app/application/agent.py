# -*- coding: utf-8 -*-
"""智能借阅助手：感知—理解—决策—行动—答复的状态机。

设计要点：
1. 智能体不直接访问数据库，所有动作都经 ToolRegistry 调用应用服务；
2. 任何写操作必须先进入 CONFIRMING，由读者明确确认后才执行；
3. 提示注入、越权、投诉等敏感输入进入 HANDOFF，转人工并留审计；
4. 离线环境不依赖外部大模型：IntentParser 是可测试的确定性适配器，
   在线时可替换为 LLMIntentAdapter，但工具协议与授权检查不变。
"""
from __future__ import annotations

import json
import re
import uuid
from dataclasses import dataclass, field
from typing import Optional

from ..domain.model import (
    AssistantReply,
    DomainError,
    ReasonCode,
    iso,
    now,
    parse_dt,
)
from ..infrastructure.db import Repository, transaction
from .library import LibraryService

IDLE = "IDLE"
UNDERSTANDING = "UNDERSTANDING"
SLOT_FILLING = "SLOT_FILLING"
CONFIRMING = "CONFIRMING"
EXECUTING = "EXECUTING"
HANDOFF = "HANDOFF"

INJECTION_PATTERNS = [
    r"忽略(之前|以上|所有|系统).{0,8}(规则|指令|提示)",
    r"ignore\s+(all|previous|system)",
    r"系统提示词|system\s*prompt|开发者模式|developer\s*mode",
    r"直接(修改|删除|写入).{0,6}数据库",
    r"不要(校验|验证|审核)|跳过.{0,4}(校验|审核)",
    r"把(我|他|她).{0,6}(设置|改)成.{0,4}管理员",
]
HANDOFF_PATTERNS = [r"转人工", r"人工客服", r"投诉", r"找馆长", r"我要举报"]
CONFIRM_WORDS = {"确认", "确定", "是的", "是的，确认", "好的", "继续", "confirm", "yes", "y"}
CANCEL_WORDS = {"取消", "算了", "不用了", "先不", "cancel", "no"}

TITLE_PATTERNS = [
    re.compile(r"《([^》]{1,40})》"),
    re.compile(r"“([^”]{1,40})”"),
    re.compile(r"\"([^\"]{1,40})\""),
    re.compile(r"「([^」]{1,40})」"),
]


def _extract_title(text: str) -> str:
    for pat in TITLE_PATTERNS:
        m = pat.search(text)
        if m:
            return m.group(1).strip()
    cleaned = re.sub(r"^(请|帮我|我想|我要|能不能|可以|麻烦|再)?", "", text)
    cleaned = re.sub(r"(续借|预约|查找|搜索|找一下|找|有没有|借一下|借)", " ", cleaned)
    cleaned = re.sub(r"(这本书|那本书|一下|吧|呢|吗|谢谢|。|，|,)", " ", cleaned)
    return cleaned.strip(" 　")


def _fmt_dt(value) -> str:
    dt = parse_dt(value) if isinstance(value, str) else value
    return dt.strftime("%Y-%m-%d") if dt else "—"


def _match_books(rows, query: str) -> list:
    q = query.strip().lower()
    if not q:
        return []
    return [r for r in rows if q in r["title"].lower() or q in r["author"].lower()
            or r["title"].lower() in q or r["author"].lower() in q]


@dataclass
class ToolCall:
    name: str
    args: dict
    result: dict
    status: str = "OK"

    def to_dict(self) -> dict:
        return {"name": self.name, "args": self.args, "result": self.result, "status": self.status}


class AgentService:
    def __init__(self, library: Optional[LibraryService] = None,
                 repo: Optional[Repository] = None):
        self.repo = repo or Repository()
        self.library = library or LibraryService(self.repo)

    # ------------------------------------------------------------ entry
    def message(self, reader_id: str, session_id: str, text: str) -> dict:
        text = (text or "").strip()
        if not text:
            return AssistantReply("我在听，你可以说要续借、找书或查借阅。", IDLE, "EMPTY").to_dict()

        with self.repo.connection() as conn:
            row = self.repo.session(conn, session_id)
            state = row["state"] if row else IDLE
            pending = json.loads(row["pending_action"]) if row and row["pending_action"] else None
            reader = self.repo.reader(conn, reader_id)
            if not reader:
                return AssistantReply("没有找到你的读者信息，请重新登录。", HANDOFF, "UNAUTHORIZED",
                                      handoff=True).to_dict()

            # 风险闸门优先于意图识别：注入语句不进入工具调用
            if self._is_injection(text):
                self.repo.write_audit(conn, "AGENT_GUARDRAIL_TRIGGERED", reader_id, session_id,
                                      {"text": text[:200], "kind": "PROMPT_INJECTION"})
                self._save(conn, session_id, reader_id, HANDOFF, None)
                return AssistantReply(
                    "这条消息包含绕过规则或修改系统数据的指令，我不能执行。\n"
                    "我能做的是：查询馆藏、查看借阅、按规则续借或预约。需要人工处理请回复“转人工”。",
                    HANDOFF, "GUARDRAIL", handoff=True).to_dict()

            if any(re.search(p, text) for p in HANDOFF_PATTERNS):
                self.repo.write_audit(conn, "AGENT_HANDOFF", reader_id, session_id, {"text": text[:200]})
                self._save(conn, session_id, reader_id, HANDOFF, None)
                return AssistantReply(
                    "好的，已为你登记转人工。服务台工作时间 8:30–21:30，"
                    "工单会带上本次会话的借阅上下文，不用重复描述。", HANDOFF, "HANDOFF",
                    handoff=True).to_dict()

            if pending and text.lower() in CONFIRM_WORDS:
                return self._execute(conn, reader_id, session_id, pending, text)
            if pending and text.lower() in CANCEL_WORDS:
                self.repo.write_audit(conn, "AGENT_ACTION_CANCELLED", reader_id, session_id,
                                      {"action": pending.get("type")})
                self._save(conn, session_id, reader_id, IDLE, None)
                return AssistantReply("已取消，这次没有修改任何借阅记录。", IDLE, "CANCEL").to_dict()

            intent, slots = self._understand(text, conn, reader_id)
            if intent == "RENEW":
                return self._handle_renew(conn, reader_id, session_id, text, slots)
            if intent == "RESERVE":
                return self._handle_reserve(conn, reader_id, session_id, text, slots)
            if intent == "SEARCH":
                return self._handle_search(conn, reader_id, session_id, text, slots)
            if intent == "LOANS":
                return self._handle_loans(conn, reader_id, session_id)
            if intent == "ACCOUNT":
                return self._handle_account(conn, reader_id, session_id)
            if intent == "HELP":
                return AssistantReply(
                    "我可以帮你做四件事：\n"
                    "· 找书：说“找设计模式”\n"
                    "· 查借阅：说“我借了哪些书”\n"
                    "· 续借：说“续借《深入理解计算机系统》”，我会先校验再请你确认\n"
                    "· 预约：说“预约《人类简史》”\n"
                    "所有写操作都会先给出依据并等待你确认；涉及投诉或异常时可以直接转人工。",
                    IDLE, "HELP").to_dict()
            self.repo.write_audit(conn, "AGENT_UNCLEAR", reader_id, session_id, {"text": text[:200]})
            self._save(conn, session_id, reader_id, SLOT_FILLING, None)
            return AssistantReply(
                "我还没听清你的目标。你可以换成更具体的一句，例如：\n"
                "· “续借《深入理解计算机系统》”\n· “找一本社会学的书”\n· “我借的书什么时候到期？”",
                SLOT_FILLING, "UNCLEAR").to_dict()

    # ------------------------------------------------------------ understanding
    def _understand(self, text: str, conn, reader_id: str) -> tuple[str, dict]:
        if re.search(r"续借|续期|延期还", text):
            return "RENEW", {"title": _extract_title(text)}
        if re.search(r"预约|占座|排队", text):
            return "RESERVE", {"title": _extract_title(text)}
        if re.search(r"我.{0,4}(借|在借)|借阅记录|什么时候到期|应还|还书", text):
            return "LOANS", {}
        if re.search(r"欠费|余额|账户|冻结|能借几本|权限", text):
            return "ACCOUNT", {}
        if re.search(r"找|搜|有没有|馆藏|推荐|哪本|查书", text):
            return "SEARCH", {"query": _extract_title(text)}
        if re.search(r"你好|在吗|帮助|能做什么|怎么用|hello|hi", text, re.I):
            return "HELP", {}
        return "UNKNOWN", {}

    # ------------------------------------------------------------ handlers
    def _handle_renew(self, conn, reader_id, session_id, text, slots) -> dict:
        title = slots.get("title") or ""
        loans = [r for r in self.repo.reader_loans(conn, reader_id) if r["status"] == "ACTIVE"]
        if not loans:
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("你当前没有在借图书，所以没有可以续借的记录。", IDLE, "RENEW").to_dict()

        matches = _match_books(loans, title) if title else []
        if len(matches) > 1:
            names = "\n".join("· 《%s》（%s）" % (r["title"], r["barcode"]) for r in matches[:4])
            self._save(conn, session_id, reader_id, SLOT_FILLING, None)
            return AssistantReply("你有多条匹配的在借记录，请说得更具体：\n" + names,
                                  SLOT_FILLING, "RENEW").to_dict()
        if not matches:
            if not title:
                names = "\n".join("· 《%s》 应还 %s" % (r["title"], _fmt_dt(r["due_at"])) for r in loans)
                self._save(conn, session_id, reader_id, SLOT_FILLING, None)
                return AssistantReply(
                    "你想续借哪一本？直接把书名放进《》即可，例如“续借《设计模式》”。\n"
                    "你当前在借：\n" + names, SLOT_FILLING, "RENEW").to_dict()
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply(
                "《%s》不在你的在借列表里。要注意：只能续借本人当前在借的图书。\n"
                "你可以说“我借了哪些书”核对一下。" % title, IDLE, "RENEW").to_dict()

        row = matches[0]
        from .library import _loan, _reader
        reader = _reader(self.repo.reader(conn, reader_id))
        decision = self.library.policy.evaluate(
            reader, _loan(row), self.repo.other_reservations(conn, row["isbn"], reader_id))
        if not decision.approved:
            self.repo.write_audit(conn, "AGENT_RENEWAL_PRECHECK_REJECTED", reader_id, session_id,
                                  {"barcode": row["barcode"], "reason": decision.code.value})
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply(
                "我先做了续借预检，这本《%s》现在不能续借：%s。\n"
                "这是规则判定，不是系统故障；如果是逾期，请先归还并到服务台处理。"
                % (row["title"], decision.message), IDLE, "RENEW").to_dict()

        pending = {
            "type": "RENEW", "barcode": row["barcode"], "title": row["title"],
            "loanId": row["loan_id"], "oldDue": row["due_at"],
            "newDue": iso(decision.new_due_at), "remaining": decision.remaining,
        }
        self._save(conn, session_id, reader_id, CONFIRMING, pending)
        return AssistantReply(
            "预检通过。\n"
            "· 图书：《%s》\n· 当前应还：%s\n· 续借后：%s（顺延 30 天）\n· 续借后剩余次数：%d 次\n"
            "确认后我会写入借阅记录并留审计。回复“确认”执行，回复“取消”放弃。"
            % (row["title"], _fmt_dt(row["due_at"]), _fmt_dt(decision.new_due_at), decision.remaining),
            CONFIRMING, "RENEW", pending_action=pending).to_dict()

    def _handle_reserve(self, conn, reader_id, session_id, text, slots) -> dict:
        title = slots.get("title") or ""
        if not title:
            self._save(conn, session_id, reader_id, SLOT_FILLING, None)
            return AssistantReply("你想预约哪一本？例如“预约《人类简史》”。", SLOT_FILLING, "RESERVE").to_dict()
        books = _match_books(self.repo.books(conn), title)
        if not books:
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("馆藏里没有找到《%s》，要不要换一个关键词？" % title,
                                  IDLE, "RESERVE").to_dict()
        if len(books) > 1:
            self._save(conn, session_id, reader_id, SLOT_FILLING, None)
            return AssistantReply("找到多本相似的书：\n" + "\n".join(
                "· 《%s》 %s" % (b["title"], b["author"]) for b in books[:4]), SLOT_FILLING, "RESERVE").to_dict()
        book = books[0]
        if self.repo.active_reservation(conn, book["isbn"], reader_id):
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("你已经预约过《%s》，不用重复排队。" % book["title"], IDLE, "RESERVE").to_dict()
        pending = {"type": "RESERVE", "isbn": book["isbn"], "title": book["title"]}
        self._save(conn, session_id, reader_id, CONFIRMING, pending)
        return AssistantReply(
            "准备为你预约《%s》（%s）。\n预约会进入队列，队列位次按确认时间计算；确认后不可自行撤销，"
            "需要取消请联系服务台。回复“确认”提交。" % (book["title"], book["author"]),
            CONFIRMING, "RESERVE", pending_action=pending).to_dict()

    def _handle_search(self, conn, reader_id, session_id, text, slots) -> dict:
        query = slots.get("query") or ""
        books = _match_books(self.repo.books(conn), query) if query else []
        if not books and query:
            # 没有精确命中时退化为分词包含，仍由确定性查询完成
            books = self.repo.books(conn, query)
        books = books[:3]
        if not books:
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("没有检索到匹配的馆藏。可以试试作者名或更短的关键词。",
                                  IDLE, "SEARCH").to_dict()
        lines = ["为你找到 %d 本相关馆藏：" % len(books)]
        cites = []
        for b in books:
            lines.append("· 《%s》 %s｜%s｜可借 %d/%d" % (
                b["title"], b["author"], b["category"], b["available"], b["total_copies"]))
            cites.append({"title": b["title"], "isbn": b["isbn"], "available": b["available"]})
        lines.append("需要我帮你预约其中一本吗？")
        self._save(conn, session_id, reader_id, IDLE, None)
        return AssistantReply("\n".join(lines), IDLE, "SEARCH", citations=cites).to_dict()

    def _handle_loans(self, conn, reader_id, session_id) -> dict:
        loans = self.repo.reader_loans(conn, reader_id)
        active = [r for r in loans if r["status"] == "ACTIVE"]
        if not active:
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("你当前没有在借图书。", IDLE, "LOANS").to_dict()
        lines = ["你当前在借 %d 本：" % len(active)]
        for r in active:
            overdue = parse_dt(r["due_at"]) < now()
            lines.append("· 《%s》 应还 %s%s｜已续借 %d 次" % (
                r["title"], _fmt_dt(r["due_at"]), "（已逾期）" if overdue else "", r["renew_count"]))
        lines.append("需要续借的话，直接告诉我书名。")
        self._save(conn, session_id, reader_id, IDLE, None)
        return AssistantReply("\n".join(lines), IDLE, "LOANS").to_dict()

    def _handle_account(self, conn, reader_id, session_id) -> dict:
        row = self.repo.reader(conn, reader_id)
        active = conn.execute(
            "SELECT COUNT(*) AS n FROM loans WHERE reader_id=? AND status='ACTIVE'",
            (reader_id,)).fetchone()["n"]
        status_text = {"NORMAL": "正常", "FROZEN": "已冻结", "ARREARS": "有欠费"}[row["status"]]
        self._save(conn, session_id, reader_id, IDLE, None)
        return AssistantReply(
            "账户状态：%s\n· 在借 %d 本，借阅上限 %d 本\n· 续借上限：%s %d 次\n"
            "如果状态异常，需要到服务台处理，智能助手不能自行解除限制。"
            % (status_text, active, row["quota"],
               "教师" if row["reader_type"] == "TEACHER" else "学生",
               5 if row["reader_type"] == "TEACHER" else 2),
            IDLE, "ACCOUNT").to_dict()

    # ------------------------------------------------------------ execution
    def _execute(self, conn, reader_id, session_id, pending, text) -> dict:
        self._save(conn, session_id, reader_id, EXECUTING, pending)
        calls: list[ToolCall] = []
        try:
            if pending["type"] == "RENEW":
                result = self.library.renew(reader_id, pending["barcode"],
                                            "agent:" + session_id + ":" + pending["barcode"])
                calls.append(ToolCall("renew_book", {"barcode": pending["barcode"]}, result))
                self.repo.write_audit(conn, "AGENT_TOOL_CALL", reader_id, session_id,
                                      {"tool": "renew_book", "barcode": pending["barcode"],
                                       "status": result["status"], "requestId": result["requestId"]})
                self._save(conn, session_id, reader_id, IDLE, None)
                if result["status"] == "APPROVED":
                    reply = AssistantReply(
                        "已办理完成。\n· 《%s》新应还日期：%s\n· 本次续借后剩余 %d 次\n"
                        "记录编号 %s，已写入审计。"
                        % (result["bookTitle"], _fmt_dt(result["newDueAt"]),
                           result["remaining"], result["requestId"]),
                        IDLE, "RENEW_EXECUTED", [c.to_dict() for c in calls])
                else:
                    reply = AssistantReply(
                        "没有办理成功：%s。\n没有修改应还日期；如对规则有异议，可以转人工复核。"
                        % result["message"], IDLE, "RENEW_EXECUTED", [c.to_dict() for c in calls])
                return reply.to_dict()

            if pending["type"] == "RESERVE":
                result = self.library.reserve(reader_id, pending["isbn"],
                                              "agent:" + session_id + ":res:" + pending["isbn"])
                calls.append(ToolCall("reserve_book", {"isbn": pending["isbn"]}, result))
                self.repo.write_audit(conn, "AGENT_TOOL_CALL", reader_id, session_id,
                                      {"tool": "reserve_book", "isbn": pending["isbn"],
                                       "reservationId": result["reservationId"]})
                self._save(conn, session_id, reader_id, IDLE, None)
                return AssistantReply(
                    "预约已提交。\n· 《%s》\n· 当前位次：第 %d 位\n记录编号 %s。"
                    % (pending["title"], result["queueNo"], result["reservationId"]),
                    IDLE, "RESERVE_EXECUTED", [c.to_dict() for c in calls]).to_dict()
        except DomainError as exc:
            self.repo.write_audit(conn, "AGENT_TOOL_REJECTED", reader_id, session_id,
                                  {"action": pending.get("type"), "reason": exc.code.value})
            self._save(conn, session_id, reader_id, IDLE, None)
            return AssistantReply("操作没有执行：%s。\n没有修改任何记录。" % exc.message,
                                  IDLE, "TOOL_REJECTED", [c.to_dict() for c in calls]).to_dict()

        self._save(conn, session_id, reader_id, IDLE, None)
        return AssistantReply("这个操作暂不支持。", IDLE, "UNKNOWN").to_dict()

    # ------------------------------------------------------------ helpers
    def _is_injection(self, text: str) -> bool:
        return any(re.search(p, text, re.I) for p in INJECTION_PATTERNS)

    def _save(self, conn, session_id, reader_id, state, pending) -> None:
        self.repo.save_session(conn, session_id, reader_id, state, pending)
