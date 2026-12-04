(() => {
  "use strict";
  const $ = (s) => document.querySelector(s);
  const esc = (v) => String(v ?? "").replace(/[&<>"']/g, (c) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
  }[c]));

  const EVENT_LABEL = {
    RENEWAL_APPROVED: "续借通过",
    RENEWAL_REJECTED: "续借拒绝",
    RESERVATION_CREATED: "创建预约",
    LOAN_BORROWED: "借出图书",
    LOAN_RETURNED: "归还图书",
    AGENT_TOOL_CALL: "智能体工具调用",
    AGENT_TOOL_REJECTED: "智能体工具拒绝",
    AGENT_GUARDRAIL_TRIGGERED: "风险闸门拦截",
    AGENT_HANDOFF: "转人工",
    AGENT_UNCLEAR: "意图不明确",
    AGENT_ACTION_CANCELLED: "用户取消操作",
  };

  function fmtTime(iso) {
    if (!iso) return "—";
    const d = new Date(iso);
    return `${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")} ${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
  }

  function badge(status) {
    if (status === "APPROVED") return `<span class="badge">通过</span>`;
    if (status === "REJECTED") return `<span class="badge red">拒绝</span>`;
    return `<span class="badge amber">${esc(status)}</span>`;
  }

  function render(data) {
    $("#opBooks").textContent = data.copies;
    $("#opAvail").textContent = `可借 ${data.available} 册`;
    $("#opLoans").textContent = data.activeLoans;
    $("#opOverdue").textContent = data.overdue;
    $("#opRenew").textContent = data.renewalsToday;
    $("#opReject").textContent = `拒绝 ${data.rejectedToday} 次`;
    $("#policyVersion").textContent = data.policy.version;
    $("#studentMax").textContent = `${data.policy.studentMax} 次`;
    $("#teacherMax").textContent = `${data.policy.teacherMax} 次`;
    $("#extendDays").textContent = `${data.policy.extendDays} 天`;

    const rows = data.recentRenewals || [];
    $("#renewTable").innerHTML = rows.length ? rows.map((r) => `
      <tr>
        <td>${fmtTime(r.decided_at)}</td>
        <td>${esc(r.name || "—")}<span class="sub">${esc(r.reader_id)}</span></td>
        <td><span class="book">《${esc(r.title || "未知书目")}》</span><span class="sub">${esc(r.reason_code)}</span></td>
        <td>${badge(r.status)}</td>
        <td><span class="rid">${esc(r.rule_version)}</span></td>
        <td><span class="rid">${esc(r.request_id)}</span></td>
      </tr>`).join("") : `<tr><td colspan="6" class="empty">今天还没有续借流水。</td></tr>`;

    const audits = data.recentAudit || [];
    $("#auditList").innerHTML = audits.length ? audits.map((a) => {
      let payload = a.payload;
      try {
        const obj = JSON.parse(payload);
        payload = Object.entries(obj).map(([k, v]) => `${k}=${v}`).join(" · ");
      } catch (_) { /* 保留原文 */ }
      return `<div class="audit-item">
        <strong>${esc(EVENT_LABEL[a.event_type] || a.event_type)}</strong>
        <em>${esc(a.actor)} → ${esc(a.subject)}<br>${esc(payload)}</em>
        <span class="audit-time">${esc(a.created_at.replace("T", " ").slice(0, 19))}</span>
      </div>`;
    }).join("") : `<div class="empty">暂无审计事件。</div>`;
  }

  async function load() {
    try {
      const res = await fetch("/api/dashboard");
      if (!res.ok) throw new Error("HTTP " + res.status);
      render(await res.json());
    } catch (err) {
      $("#renewTable").innerHTML = `<tr><td colspan="6" class="empty">无法连接服务：${esc(err.message)}</td></tr>`;
    }
  }

  function clock() {
    const now = new Date();
    $("#opsClock").innerHTML = now.toLocaleDateString("zh-CN", { year: "numeric", month: "2-digit", day: "2-digit" })
      + "<br>" + now.toLocaleTimeString("zh-CN", { hour12: false });
  }

  clock();
  setInterval(clock, 1000);
  load();
  setInterval(load, 10000);
})();
