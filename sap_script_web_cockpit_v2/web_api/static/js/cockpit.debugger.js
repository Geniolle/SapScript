/* SAP AI Debugger — Cockpit Web Module (Phase 6/7 Hardened Auth + CSRF + Ed25519) */
(function () {
  "use strict";

  let sapDbgSession = {
    authenticated: false,
    username: "",
    role: "",
    csrfToken: "",
  };

  async function sapDbgFetch(url, options) {
    const opts = Object.assign({ credentials: "same-origin" }, options || {});
    opts.headers = Object.assign({}, opts.headers || {});
    if ((opts.method || "GET").toUpperCase() !== "GET" && sapDbgSession.csrfToken) {
      opts.headers["X-CSRF-Token"] = sapDbgSession.csrfToken;
    }
    const resp = await fetch(url, opts);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      throw new Error(data.detail || data.error || "Erro HTTP " + resp.status);
    }
    return data;
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function renderAuthBar() {
    const statusEl = document.getElementById("sap-dbg-auth-status");
    const logoutBtn = document.getElementById("sap-dbg-logout-btn");
    const userInput = document.getElementById("sap-dbg-login-user");
    const secInput = document.getElementById("sap-dbg-login-secret");
    if (!statusEl) return;
    if (sapDbgSession.authenticated) {
      statusEl.innerHTML = `Sessão autenticada: <strong>${escapeHtml(sapDbgSession.username)}</strong> <span style="padding:2px 8px;border-radius:999px;background:#dcfce7;color:#166534;font-weight:600;font-size:11px;">${escapeHtml(sapDbgSession.role)}</span> (Assinatura Ed25519 + CSRF ativos)`;
      if (logoutBtn) logoutBtn.style.display = "inline-flex";
      if (userInput) userInput.style.display = "none";
      if (secInput) secInput.style.display = "none";
    } else {
      statusEl.innerHTML = "Sessão não autenticada. Inicie sessão com credenciais individuais para consultar ou aprovar investigações.";
      if (logoutBtn) logoutBtn.style.display = "none";
      if (userInput) userInput.style.display = "inline-block";
      if (secInput) secInput.style.display = "inline-block";
    }
  }

  async function checkSession() {
    try {
      const me = await sapDbgFetch("/api/sap-debugger/auth/me");
      sapDbgSession = {
        authenticated: true,
        username: me.username || "",
        role: me.role || "",
        csrfToken: me.csrf_token || "",
      };
    } catch (_) {
      sapDbgSession = { authenticated: false, username: "", role: "", csrfToken: "" };
    }
    renderAuthBar();
    return sapDbgSession.authenticated;
  }

  async function loginSapDebugger() {
    const username = (document.getElementById("sap-dbg-login-user")?.value || "").trim();
    const secret = (document.getElementById("sap-dbg-login-secret")?.value || "").trim();
    if (!username || !secret) {
      alert("Indique o utilizador e a credencial individual.");
      return;
    }
    try {
      const data = await sapDbgFetch("/api/sap-debugger/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ username, secret }),
      });
      sapDbgSession = {
        authenticated: true,
        username: data.username || "",
        role: data.role || "",
        csrfToken: data.csrf_token || "",
      };
      if (document.getElementById("sap-dbg-login-secret")) {
        document.getElementById("sap-dbg-login-secret").value = "";
      }
      renderAuthBar();
      await refreshSapDebuggerAll();
    } catch (err) {
      alert("Falha na autenticação: " + err.message);
    }
  }

  async function logoutSapDebugger() {
    try {
      await sapDbgFetch("/api/sap-debugger/auth/logout", { method: "POST" });
    } catch (_) {
      // ignore
    }
    sapDbgSession = { authenticated: false, username: "", role: "", csrfToken: "" };
    renderAuthBar();
    const kpiBox = document.getElementById("sap-dbg-kpis");
    const tbody = document.getElementById("sap-dbg-list-body");
    const panel = document.getElementById("sap-dbg-detail-panel");
    if (kpiBox) kpiBox.innerHTML = "";
    if (tbody) tbody.innerHTML = `<tr><td colspan="6" style="padding:16px;text-align:center;color:#64748b;">Inicie sessão para consultar investigações.</td></tr>`;
    if (panel) panel.style.display = "none";
  }

  async function refreshSapDebuggerDashboard() {
    const kpiBox = document.getElementById("sap-dbg-kpis");
    if (!kpiBox) return;
    try {
      const data = await sapDbgFetch("/api/sap-debugger/dashboard");
      const m = data.metrics || {};
      const cards = [
        ["Abertas", m.open_investigations || 0, "#2563eb"],
        ["Concluídas", m.completed_investigations || 0, "#16a34a"],
        ["Inconclusivas", m.inconclusive_investigations || 0, "#d97706"],
        ["Com Erro", m.failed_investigations || 0, "#dc2626"],
        ["Aprovações Pend.", m.pending_approvals || 0, "#7c3aed"],
        ["Sessões Ativas", m.active_debug_sessions || 0, "#0891b2"],
        ["Limpeza Pend.", m.cleanup_pending_resources || 0, "#e11d48"],
        ["Tempo Médio (s)", m.avg_investigation_seconds || 0, "#475569"],
      ];
      kpiBox.innerHTML = cards
        .map(
          ([label, val, color]) =>
            `<div style="background:#ffffff;border:1px solid #e2e8f0;border-radius:10px;padding:12px 14px;">
              <div style="font-size:11px;font-weight:600;color:#64748b;text-transform:uppercase;">${escapeHtml(label)}</div>
              <div style="font-size:1.35rem;font-weight:700;color:${color};margin-top:4px;">${escapeHtml(val)}</div>
            </div>`
        )
        .join("");
    } catch (err) {
      kpiBox.innerHTML = `<div style="color:#64748b;font-size:12px;">${escapeHtml(err.message)}</div>`;
    }
  }

  async function refreshSapDebuggerList() {
    const tbody = document.getElementById("sap-dbg-list-body");
    if (!tbody) return;
    const params = new URLSearchParams();
    const fSys = document.getElementById("sap-dbg-filter-system")?.value || "";
    const fState = document.getElementById("sap-dbg-filter-state")?.value || "";
    const fMod = document.getElementById("sap-dbg-filter-module")?.value || "";
    const fId = document.getElementById("sap-dbg-filter-id")?.value || "";
    if (fSys) params.set("system", fSys);
    if (fState) params.set("state", fState);
    if (fMod) params.set("module", fMod);
    if (fId) params.set("investigation_id", fId);

    try {
      const data = await sapDbgFetch("/api/sap-debugger/investigations?" + params.toString());
      const rows = data.investigations || [];
      if (!rows.length) {
        tbody.innerHTML = `<tr><td colspan="6" style="padding:16px;text-align:center;color:#64748b;">Nenhuma investigação encontrada.</td></tr>`;
        return;
      }
      tbody.innerHTML = rows
        .map(
          (inv) => `
          <tr style="border-bottom:1px solid #f1f5f9;cursor:pointer;" onclick="window.sapDbgSelectInvestigation('${escapeHtml(inv.investigation_id)}')">
            <td style="padding:10px 12px;font-family:monospace;font-size:12px;">${escapeHtml(inv.investigation_id)}</td>
            <td style="padding:10px 12px;font-weight:600;">${escapeHtml(inv.system)}/${escapeHtml(inv.client)}</td>
            <td style="padding:10px 12px;">${escapeHtml((inv.interpretation || {}).module || "-")}</td>
            <td style="padding:10px 12px;"><span style="padding:2px 8px;border-radius:999px;background:#eef2ff;color:#4338ca;font-size:11px;font-weight:600;">${escapeHtml(inv.state)}</span></td>
            <td style="padding:10px 12px;max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(inv.problem_description)}</td>
            <td style="padding:10px 12px;font-size:11px;color:#64748b;">${escapeHtml((inv.updated_at || "").slice(0, 19).replace("T", " "))}</td>
          </tr>`
        )
        .join("");
    } catch (err) {
      tbody.innerHTML = `<tr><td colspan="6" style="padding:16px;color:#64748b;">${escapeHtml(err.message)}</td></tr>`;
    }
  }

  async function selectInvestigation(invId) {
    const panel = document.getElementById("sap-dbg-detail-panel");
    if (!panel) return;
    panel.style.display = "block";
    panel.innerHTML = `<div style="padding:14px;color:#64748b;">A carregar investigação ${escapeHtml(invId)}...</div>`;
    try {
      const data = await sapDbgFetch("/api/sap-debugger/investigations/" + encodeURIComponent(invId));
      const inv = data.investigation || {};
      const apr = data.approval || null;
      const interp = inv.interpretation || {};
      const timeline = (inv.history || [])
        .map((h) => `<li><code>${escapeHtml(h.timestamp?.slice(11, 19) || "")}</code> <strong>${escapeHtml(h.from)}</strong> → <strong>${escapeHtml(h.to)}</strong> (${escapeHtml(h.reason || "")})</li>`)
        .join("");
      const hyps = (inv.hypotheses || [])
        .map((h) => `<li><strong>${escapeHtml(h.hypothesis_id)}</strong> [${escapeHtml(h.probability)}]: ${escapeHtml(h.description)}</li>`)
        .join("");
      const evs = (inv.evidences || [])
        .map((e) => `<li>[${escapeHtml(e.source)}] ${escapeHtml(e.summary)}</li>`)
        .join("");

      const aprInfo = apr
        ? `<div style="margin-top:8px;padding:8px 10px;border-radius:8px;background:#f0fdf4;border:1px solid #bbf7d0;font-size:12px;">Aprovação <code>${escapeHtml(apr.approval_id)}</code> por <strong>${escapeHtml(apr.approved_by)}</strong> — Algoritmo: <strong>${escapeHtml(apr.signature_algorithm)}</strong> (<code>${escapeHtml(apr.key_id)}</code>)</div>`
        : "";

      panel.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;flex-wrap:wrap;gap:8px;">
          <div>
            <h4 style="margin:0;font-size:1rem;">${escapeHtml(inv.investigation_id)} — ${escapeHtml(inv.system)}/${escapeHtml(inv.client)}</h4>
            <div style="font-size:12px;color:#64748b;margin-top:2px;">Estado: <strong>${escapeHtml(inv.state)}</strong> | Criado por: <strong>${escapeHtml(interp.created_by || "-")}</strong> | Módulo: ${escapeHtml(interp.module || "-")} | Transação: ${escapeHtml(interp.transaction || "-")}</div>
          </div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            ${inv.system !== "PRD" ? `<button type="button" onclick="window.sapDbgApprove('${escapeHtml(inv.investigation_id)}')" style="padding:6px 12px;border-radius:8px;border:1px solid #16a34a;background:#f0fdf4;color:#15803d;cursor:pointer;font-size:12px;font-weight:600;">Aprovar (Ed25519)</button>` : ""}
            <button type="button" onclick="window.sapDbgReject('${escapeHtml(inv.investigation_id)}')" style="padding:6px 12px;border-radius:8px;border:1px solid #dc2626;background:#fef2f2;color:#b91c1c;cursor:pointer;font-size:12px;">Rejeitar</button>
            <button type="button" onclick="window.sapDbgCleanup('${escapeHtml(inv.investigation_id)}')" style="padding:6px 12px;border-radius:8px;border:1px solid #d97706;background:#fffbeb;color:#b45309;cursor:pointer;font-size:12px;">Limpeza</button>
            <button type="button" onclick="window.sapDbgCancel('${escapeHtml(inv.investigation_id)}')" style="padding:6px 12px;border-radius:8px;border:1px solid #cbd5e1;background:#fff;cursor:pointer;font-size:12px;">Cancelar</button>
          </div>
        </div>
        <p style="font-size:13px;color:#1e293b;margin:0 0 8px;">${escapeHtml(inv.problem_description)}</p>
        ${aprInfo}
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:12px;">
          <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:10px;">
            <strong style="font-size:12px;">Hipóteses</strong>
            <ul style="margin:6px 0 0;padding-left:18px;font-size:12px;">${hyps || "<li>Sem hipóteses registadas</li>"}</ul>
          </div>
          <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:10px;">
            <strong style="font-size:12px;">Evidências</strong>
            <ul style="margin:6px 0 0;padding-left:18px;font-size:12px;">${evs || "<li>Sem evidências registadas</li>"}</ul>
          </div>
        </div>
        <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:10px;margin-top:12px;">
          <strong style="font-size:12px;">Timeline de Estados</strong>
          <ul style="margin:6px 0 0;padding-left:18px;font-size:12px;">${timeline || "<li>Estado inicial CREATED</li>"}</ul>
        </div>`;
    } catch (err) {
      panel.innerHTML = `<div style="padding:14px;color:#dc2626;">${escapeHtml(err.message)}</div>`;
    }
  }

  async function createInvestigationFromForm() {
    const desc = (document.getElementById("sap-dbg-new-desc")?.value || "").trim();
    const sys = document.getElementById("sap-dbg-new-system")?.value || "DEV";
    const msgCls = (document.getElementById("sap-dbg-new-msg-class")?.value || "").trim();
    const msgNum = (document.getElementById("sap-dbg-new-msg-num")?.value || "").trim();
    if (desc.length < 5) {
      alert("Descreva o problema SAP (mínimo 5 caracteres).");
      return;
    }
    try {
      await sapDbgFetch("/api/sap-debugger/investigations", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          problem_description: desc,
          system: sys,
          client: "100",
          user: "CSILVA",
          message_class: msgCls || null,
          message_number: msgNum || null,
        }),
      });
      if (document.getElementById("sap-dbg-new-desc")) {
        document.getElementById("sap-dbg-new-desc").value = "";
      }
      await refreshSapDebuggerAll();
    } catch (err) {
      alert("Erro ao criar investigação: " + err.message);
    }
  }

  async function approveInvestigation(invId) {
    try {
      await sapDbgFetch("/api/sap-debugger/investigations/" + encodeURIComponent(invId) + "/approve", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ ttl_minutes: 30, max_steps: 20, max_breakpoints: 5, notes: "Aprovado no Cockpit Web" }),
      });
      await refreshSapDebuggerAll();
      await selectInvestigation(invId);
    } catch (err) {
      alert("Erro ao aprovar: " + err.message);
    }
  }

  async function rejectInvestigation(invId) {
    try {
      await sapDbgFetch("/api/sap-debugger/investigations/" + encodeURIComponent(invId) + "/reject", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ reason: "Rejeitado no Cockpit Web" }),
      });
      await refreshSapDebuggerAll();
      await selectInvestigation(invId);
    } catch (err) {
      alert("Erro ao rejeitar: " + err.message);
    }
  }

  async function cleanupInvestigation(invId) {
    try {
      await sapDbgFetch("/api/sap-debugger/investigations/" + encodeURIComponent(invId) + "/cleanup", {
        method: "POST",
      });
      await refreshSapDebuggerAll();
      await selectInvestigation(invId);
    } catch (err) {
      alert("Erro na limpeza: " + err.message);
    }
  }

  async function cancelInvestigation(invId) {
    try {
      await sapDbgFetch("/api/sap-debugger/investigations/" + encodeURIComponent(invId) + "/cancel", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ reason: "Cancelado no Cockpit Web" }),
      });
      await refreshSapDebuggerAll();
      await selectInvestigation(invId);
    } catch (err) {
      alert("Erro ao cancelar: " + err.message);
    }
  }

  async function refreshSapDebuggerLocksAndAudit() {
    const locksBox = document.getElementById("sap-dbg-locks-box");
    const auditBox = document.getElementById("sap-dbg-audit-box");
    if (locksBox) {
      try {
        const ldata = await sapDbgFetch("/api/sap-debugger/locks");
        const locks = ldata.locks || [];
        locksBox.innerHTML = locks.length
          ? locks
              .slice(0, 10)
              .map(
                (l) =>
                  `<div style="padding:6px 0;border-bottom:1px solid #f1f5f9;"><code>${escapeHtml(l.system)}/${escapeHtml(l.client)}</code> <strong>${escapeHtml(l.technical_user)}</strong> — <span>${escapeHtml(l.state)}</span> (${escapeHtml(l.investigation_id || "-")})</div>`
              )
              .join("")
          : "Sem locks registados.";
      } catch (err) {
        locksBox.innerHTML = `<span style="color:#64748b;">${escapeHtml(err.message)}</span>`;
      }
    }
    if (auditBox) {
      try {
        const adata = await sapDbgFetch("/api/sap-debugger/audit?limit=15");
        const entries = adata.entries || [];
        auditBox.innerHTML = entries.length
          ? entries
              .map(
                (e) =>
                  `<div style="padding:5px 0;border-bottom:1px solid #f1f5f9;"><code>${escapeHtml((e.timestamp || "").slice(11, 19))}</code> <strong>${escapeHtml(e.operation || e.tool_name)}</strong> [${escapeHtml(e.environment || "-")}] — ${escapeHtml(e.result || "")}</div>`
              )
              .join("")
          : "Sem eventos de auditoria.";
      } catch (err) {
        auditBox.innerHTML = `<span style="color:#64748b;">${escapeHtml(err.message)}</span>`;
      }
    }
  }

  async function refreshSapDebuggerAll() {
    const ok = await checkSession();
    if (!ok) return;
    await Promise.all([
      refreshSapDebuggerDashboard(),
      refreshSapDebuggerList(),
      refreshSapDebuggerLocksAndAudit(),
    ]);
  }

  window.sapDbgLogin = loginSapDebugger;
  window.sapDbgLogout = logoutSapDebugger;
  window.refreshSapDebuggerAll = refreshSapDebuggerAll;
  window.sapDbgSelectInvestigation = selectInvestigation;
  window.sapDbgCreateInvestigation = createInvestigationFromForm;
  window.sapDbgApprove = approveInvestigation;
  window.sapDbgReject = rejectInvestigation;
  window.sapDbgCleanup = cleanupInvestigation;
  window.sapDbgCancel = cancelInvestigation;
})();
