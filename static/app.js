(() => {
  "use strict";

  const BLOCK_LABELS = {
    ALL: "All Blocks",
    A: "Block A",
    B: "Block B",
    C: "Block C",
    D: "Block D",
    E: "Block E",
    EWS: "EWS Block",
    F: "Block F",
    G: "Block G",
    H: "Block H",
  };

  const OCC_LABELS = {
    OWNER: "Owner",
    RENTER_FAMILY: "Renter Family",
    BACHELOR: "Bachelor",
    VACANT: "Vacant",
    PENDING: "Pending",
  };

  const state = {
    settings: {},
    summaries: { overall: {}, blocks: [] },
    flats: [],
    lanUrls: [],
    activeBlock: "ALL",
    search: "",
    floorFilter: "ALL",
    occFilter: "ALL",
    maintFilter: "ALL",
    displayMode: window.innerWidth < 700 ? "cards" : "sheet",
    adminPin: "",
    isAdmin: false,
    deferredPrompt: null,
    editingCell: null,
  };

  const $ = (id) => document.getElementById(id);

  function esc(val) {
    if (val === null || val === undefined) return "";
    return String(val)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(msg, isError = false) {
    const t = $("toast");
    t.textContent = msg;
    t.style.background = isError ? "#b91c1c" : "#0f172a";
    t.classList.remove("hidden");
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => t.classList.add("hidden"), 2800);
  }

  async function api(url, opts = {}) {
    const headers = Object.assign({ "Content-Type": "application/json" }, opts.headers || {});
    if (state.adminPin) {
      headers["X-Admin-Pin"] = state.adminPin;
    }
    const res = await fetch(url, Object.assign({}, opts, { headers }));
    const contentType = res.headers.get("content-type") || "";
    if (contentType.includes("application/json")) {
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      return data;
    }
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res;
  }

  function extractPhones(raw) {
    if (!raw) return [];
    const text = String(raw);
    const results = [];
    // Split multiple numbers separated by comma/slash/semicolon or whitespace after 10+ digits,
    // while keeping single space-grouped numbers like "98265 90805" or "724 088 9708" intact.
    const tokens = text
      .replace(/\b(\d{10,12})\s+(?=\d)/g, "$1,")
      .split(/[,;/|\n]+/);

    for (const tok of tokens) {
      let d = tok.replace(/[^\d]/g, "");
      if (!d) continue;
      if (d.length === 12 && d.startsWith("91")) d = d.slice(2);
      if (d.length === 11 && d.startsWith("0")) d = d.slice(1);
      if (/^[6-9]\d{9}$/.test(d)) {
        results.push(d);
      } else {
        const collapsed = tok.replace(/(\d)\s+(?=\d)/g, "$1").match(/[6-9]\d{9}/g);
        if (collapsed) results.push(...collapsed);
      }
    }
    return [...new Set(results)];
  }

  function getPreferredBaseUrl() {
    const origin = window.location.origin;
    if (!origin.includes("localhost") && !origin.includes("127.0.0.1")) {
      return origin;
    }
    return state.lanUrls[0] || origin;
  }

  function getLiveShareLink(block = state.activeBlock) {
    const base = getPreferredBaseUrl();
    const params = new URLSearchParams();
    if (block && block !== "ALL") params.set("block", block);
    params.set("mode", "view");
    return `${base}/?${params.toString()}`;
  }

  function setAdminMode(enabled, pin = "") {
    state.isAdmin = enabled;
    state.adminPin = enabled ? pin : "";
    if (enabled && pin) {
      localStorage.setItem("colonysheet_pin", pin);
    } else if (!enabled) {
      localStorage.removeItem("colonysheet_pin");
    }
    document.body.classList.toggle("readonly-mode", !enabled);

    const badge = $("modeBadge");
    badge.textContent = enabled ? "Admin Edit" : "View-Only";
    badge.className = `pill ${enabled ? "pill-admin" : "pill-view"}`;

    $("btnAdminAuth").textContent = enabled ? "🔓 Lock Admin" : "🔒 Admin Unlock";
    $("editHintText").textContent = enabled
      ? "Admin unlocked: Click any cell to edit inline, or click Status pill to mark Paid/Pending."
      : "Read-only view. Unlock Admin to edit cells inline.";
    renderData();
  }

  async function init() {
    const params = new URLSearchParams(window.location.search);
    const urlBlock = (params.get("block") || "ALL").toUpperCase();
    const forceView = params.get("mode") === "view";
    state.activeBlock = urlBlock;

    updateDisplayToggleUI();
    bindEvents();
    registerPwa();

    const savedPin = !forceView ? localStorage.getItem("colonysheet_pin") || "" : "";
    if (savedPin) {
      try {
        await api("/api/auth/verify", {
          method: "POST",
          body: JSON.stringify({ pin: savedPin }),
        });
        state.adminPin = savedPin;
        state.isAdmin = true;
      } catch {
        localStorage.removeItem("colonysheet_pin");
      }
    }

    await loadBootstrap();
    setAdminMode(state.isAdmin, state.adminPin);
  }

  async function loadBootstrap() {
    try {
      const data = await api("/api/bootstrap?block=ALL");
      state.settings = data.settings || {};
      state.summaries = data.summaries || { overall: {}, blocks: [] };
      state.flats = data.flats || [];
      state.lanUrls = data.lan_urls || [];

      $("societyHeading").textContent =
        state.settings.society_name || "Ma Kaushlya Vihar Kamal Vihar Sec-1 Raipur";
      $("colonyTitle").textContent = state.settings.colony_name || "Colony Flat & Maintenance Sheet";
      $("monthBadge").textContent = state.settings.current_month || "";

      const lanText = state.lanUrls.length
        ? `Mobile Wi-Fi Link: ${state.lanUrls[0]}  |  ${state.flats.length} Flats`
        : `${state.flats.length} Flats loaded`;
      $("lanHint").textContent = lanText;
      state.cloudSync = data.cloud_sync || {};
      renderExcelSyncBadge(data.excel_sync, state.cloudSync);

      renderTabs();
      renderKPIs();
      renderData();
    } catch (err) {
      showToast(`Load error: ${err.message}`, true);
    }
  }

  function renderExcelSyncBadge(sync, cloud = state.cloudSync) {
    const el = $("excelSyncBadge");
    if (!el) return;
    if (sync && sync.error) {
      el.textContent = `⚠ ${sync.error}`;
      el.style.color = "#b91c1c";
      return;
    }
    const cloudTxt =
      cloud && cloud.enabled
        ? cloud.error
          ? ` · ⚠ Cloud: ${cloud.error}`
          : ` · ☁ GitHub Sync ON`
        : "";
    if (!sync || !sync.enabled) {
      el.textContent = `📊 SQLite + Excel Export${cloudTxt}`;
      return;
    }
    el.textContent = `📊 Auto-Synced Excel: ${sync.master_file || "Colony_Master_Database.xlsx"}${cloudTxt}`;
    el.style.color = cloud && cloud.error ? "#b91c1c" : "#0f766e";
  }

  function renderTabs() {
    const container = $("blockTabs");
    const overall = state.summaries.overall || {};
    const blocks = state.summaries.blocks || [];

    let html = `<button class="block-tab ${state.activeBlock === "ALL" ? "active" : ""}" data-block="ALL">
      All Blocks <span class="tab-cnt">${overall.total || 0}</span>
    </button>`;

    for (const b of blocks) {
      const label = BLOCK_LABELS[b.block] || `Block ${b.block}`;
      html += `<button class="block-tab ${state.activeBlock === b.block ? "active" : ""}" data-block="${esc(b.block)}">
        ${esc(label)} <span class="tab-cnt">${b.total}</span>
      </button>`;
    }
    container.innerHTML = html;

    container.querySelectorAll(".block-tab").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.activeBlock = btn.dataset.block;
        renderTabs();
        renderKPIs();
        renderData();
      });
    });
  }

  function getActiveSummary() {
    if (state.activeBlock === "ALL") return state.summaries.overall || {};
    const found = (state.summaries.blocks || []).find((b) => b.block === state.activeBlock);
    return found || state.summaries.overall || {};
  }

  function renderKPIs() {
    const s = getActiveSummary();
    $("kpiTotal").textContent = s.total || 0;
    $("chipOcc").textContent = `${s.occupied || 0} Occ`;
    $("chipVac").textContent = `${s.vacant || 0} Vac`;
    $("kpiOwner").textContent = s.owner || 0;
    $("kpiRenter").textContent = s.renter_family || 0;
    $("kpiBachelor").textContent = s.bachelor || 0;
    $("kpiVacant").textContent = s.vacant || 0;
    $("kpiPaid").textContent = `₹${(s.collected_amount || 0).toLocaleString("en-IN")}`;
    $("kpiPaidCnt").textContent = `${s.maint_paid_count || 0} flats`;
    $("kpiPending").textContent = `₹${(s.pending_amount || 0).toLocaleString("en-IN")}`;
    $("kpiPendingCnt").textContent = `${s.maint_pending_count || 0} flats`;
    updateKpiActiveState();
  }

  function updateKpiActiveState() {
    document.querySelectorAll(".kpi-card[data-kpi]").forEach((card) => {
      const kpi = card.dataset.kpi;
      let isActive = false;
      if (kpi === "ALL") {
        isActive = state.occFilter === "ALL" && state.maintFilter === "ALL";
      } else if (kpi.startsWith("occ:")) {
        isActive = state.occFilter === kpi.slice(4) && state.maintFilter === "ALL";
      } else if (kpi.startsWith("maint:")) {
        isActive = state.maintFilter === kpi.slice(6) && state.occFilter === "ALL";
      }
      card.classList.toggle("active", isActive);
    });
    $("chipOcc").classList.toggle("active", state.occFilter === "OCCUPIED");
    $("chipVac").classList.toggle("active", state.occFilter === "VACANT");
  }

  function applyKpiFilter(spec) {
    if (spec === "ALL") {
      state.occFilter = "ALL";
      state.maintFilter = "ALL";
    } else if (spec.startsWith("occ:")) {
      const target = spec.slice(4);
      const already = state.occFilter === target && state.maintFilter === "ALL";
      state.occFilter = already ? "ALL" : target;
      state.maintFilter = "ALL";
    } else if (spec.startsWith("maint:")) {
      const target = spec.slice(6);
      const already = state.maintFilter === target && state.occFilter === "ALL";
      state.maintFilter = already ? "ALL" : target;
      state.occFilter = "ALL";
    }
    $("occFilter").value = state.occFilter;
    $("maintFilter").value = state.maintFilter;
    updateKpiActiveState();
    renderData();
  }

  function getFilteredFlats() {
    const q = state.search.trim().toLowerCase();
    return state.flats.filter((f) => {
      if (state.activeBlock !== "ALL" && f.block !== state.activeBlock) return false;
      if (state.floorFilter !== "ALL" && String(f.floor) !== state.floorFilter) return false;
      if (state.occFilter === "OCCUPIED") {
        if (f.occupancy_type === "VACANT") return false;
      } else if (state.occFilter !== "ALL" && f.occupancy_type !== state.occFilter) {
        return false;
      }
      if (state.maintFilter !== "ALL" && f.maintenance_status !== state.maintFilter) return false;
      if (q) {
        const hay = [
          f.flat_no,
          f.flat_owner,
          f.owner_mobile,
          f.renter_family,
          f.family_mobile,
          f.renter_bachelor,
          f.bachelor_mobile,
          f.car,
          f.bike,
          f.remarks,
        ]
          .join(" ")
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }

  function updateDisplayToggleUI() {
    $("btnModeSheet").classList.toggle("active", state.displayMode === "sheet");
    $("btnModeCards").classList.toggle("active", state.displayMode === "cards");
    $("sheetView").classList.toggle("hidden", state.displayMode !== "sheet");
    $("cardsView").classList.toggle("hidden", state.displayMode !== "cards");
  }

  function renderData() {
    const rows = getFilteredFlats();
    $("rowCountText").textContent = `Showing ${rows.length} flats (${BLOCK_LABELS[state.activeBlock] || state.activeBlock})`;

    if (state.displayMode === "sheet") {
      renderSheetTable(rows);
    } else {
      renderCards(rows);
    }
  }

  function editableCell(flat, field, value, extraClass = "") {
    const disp = value === null || value === undefined || value === "" ? "" : String(value);
    return `<td class="editable-cell ${extraClass}" data-id="${flat.id}" data-field="${field}" title="${esc(disp)}">${esc(disp)}</td>`;
  }

  function renderSheetTable(rows) {
    const tbody = $("sheetBody");
    if (!rows.length) {
      tbody.innerHTML = `<tr><td colspan="23" style="text-align:center;padding:24px;color:#64748b;">No flats match your filters.</td></tr>`;
      return;
    }

    const html = rows
      .map((f) => {
        const occBadge = `<span class="badge badge-${esc(f.occupancy_type)}">${esc(
          OCC_LABELS[f.occupancy_type] || f.occupancy_type
        )}</span>`;
        const statusBtn = `<button type="button" class="status-btn status-${esc(
          f.maintenance_status
        )}" data-action="toggle-status" data-id="${f.id}">${esc(f.maintenance_status)}</button>`;

        const editOrViewBtn = state.isAdmin
          ? `<button type="button" class="mini-btn mini-btn-edit" data-action="edit" data-id="${f.id}" title="Edit / Update Flat">✏ Edit</button>`
          : `<button type="button" class="mini-btn mini-btn-view" data-action="edit" data-id="${f.id}" title="View Flat Details (Read-Only)">👁 View</button>`;

        return `<tr class="occ-${esc(f.occupancy_type)}" data-row-id="${f.id}">
          <td class="sticky-col">${esc(f.sl)}</td>
          <td class="sticky-col-2 flat-link" data-action="edit" data-id="${f.id}" title="${state.isAdmin ? "Click to Edit / Update" : "Click to View"} ${esc(f.flat_no)}">${esc(f.flat_no)}</td>
          <td class="editable-cell" data-id="${f.id}" data-field="occupancy_type">${occBadge}</td>
          <td>${statusBtn}</td>
          ${editableCell(f, "maintenance_amount", f.maintenance_amount)}
          ${editableCell(f, "pending_months", f.pending_months)}
          <td>
            <div class="row-actions">
              ${editOrViewBtn}
              <button type="button" class="mini-btn mini-btn-wa" data-action="wa" data-id="${f.id}" title="Send WhatsApp Reminder / Receipt">💬 WA</button>
            </div>
          </td>
          ${editableCell(f, "flat_owner", f.flat_owner)}
          ${editableCell(f, "owner_mobile", f.owner_mobile)}
          ${editableCell(f, "renter_family", f.renter_family)}
          ${editableCell(f, "no_of_family", f.no_of_family || "")}
          ${editableCell(f, "family_mobile", f.family_mobile)}
          ${editableCell(f, "renter_bachelor", f.renter_bachelor)}
          ${editableCell(f, "bachelor_mobile", f.bachelor_mobile)}
          ${editableCell(f, "no_of_bachelor", f.no_of_bachelor || "")}
          ${editableCell(f, "main_by_owner", f.main_by_owner)}
          ${editableCell(f, "main_by_renter", f.main_by_renter)}
          ${editableCell(f, "pets", f.pets)}
          ${editableCell(f, "car", f.car)}
          ${editableCell(f, "bike", f.bike)}
          ${editableCell(f, "paid_date", f.paid_date)}
          ${editableCell(f, "payment_mode", f.payment_mode)}
          ${editableCell(f, "remarks", f.remarks)}
        </tr>`;
      })
      .join("");

    tbody.innerHTML = html;
  }

  function renderCards(rows) {
    const grid = $("cardsView");
    if (!rows.length) {
      grid.innerHTML = `<div style="grid-column:1/-1;text-align:center;padding:30px;color:#64748b;">No flats match your filters.</div>`;
      return;
    }

    grid.innerHTML = rows
      .map((f) => {
        const resident = f.renter_family || f.renter_bachelor || "";
        const famMob = f.family_mobile || f.bachelor_mobile || "";
        const vehicles = [f.car && f.car !== "NO" ? `🚗 ${f.car}` : "", f.bike && f.bike !== "NO" ? `🏍 ${f.bike}` : ""]
          .filter(Boolean)
          .join(" · ");
        const totalDue = (f.maintenance_amount || 0) * Math.max(1, f.pending_months || 1);

        return `<article class="flat-card occ-${esc(f.occupancy_type)}">
          <div class="card-top">
            <div>
              <span class="card-flat">${esc(f.flat_no)}</span>
              <span class="badge badge-${esc(f.occupancy_type)}">${esc(OCC_LABELS[f.occupancy_type] || f.occupancy_type)}</span>
            </div>
            <button type="button" class="status-btn status-${esc(f.maintenance_status)}" data-action="toggle-status" data-id="${f.id}">
              ${esc(f.maintenance_status)} ${f.maintenance_status === "PENDING" ? `· ₹${totalDue}` : f.maintenance_status === "PAID" ? `· ₹${f.maintenance_amount}` : ""}
            </button>
          </div>
          <div class="card-rows">
            <div class="card-line"><span class="lbl">Owner</span><strong>${esc(f.flat_owner || "—")}</strong></div>
            ${f.owner_mobile ? `<div class="card-line"><span class="lbl">Owner Mob</span><span>${esc(f.owner_mobile)}</span></div>` : ""}
            ${resident ? `<div class="card-line"><span class="lbl">Renter</span><span>${esc(resident)}</span></div>` : ""}
            ${famMob ? `<div class="card-line"><span class="lbl">Renter Mob</span><span>${esc(famMob)}</span></div>` : ""}
            ${vehicles ? `<div class="card-line"><span class="lbl">Vehicle</span><span>${esc(vehicles)}</span></div>` : ""}
          </div>
          ${f.remarks ? `<div class="card-rem">${esc(f.remarks)}</div>` : ""}
          <div class="card-actions">
            ${
              state.isAdmin
                ? `<button type="button" class="btn btn-sm btn-primary" data-action="edit" data-id="${f.id}">✏ Edit / Update</button>`
                : `<button type="button" class="btn btn-sm btn-outline" data-action="edit" data-id="${f.id}">👁 View Details</button>`
            }
            <button type="button" class="btn btn-sm btn-whatsapp" data-action="wa" data-id="${f.id}">💬 WhatsApp</button>
          </div>
        </article>`;
      })
      .join("");
  }

  function getFlatById(id) {
    return state.flats.find((f) => String(f.id) === String(id));
  }

  async function patchFlat(id, payload) {
    const wrapper = $("sheetView");
    const st = wrapper.scrollTop;
    const sl = wrapper.scrollLeft;

    const data = await api(`/api/flats/${id}`, {
      method: "PATCH",
      body: JSON.stringify(payload),
    });
    const idx = state.flats.findIndex((f) => f.id === data.flat.id);
    if (idx !== -1) state.flats[idx] = data.flat;
    state.summaries = data.summaries;
    renderTabs();
    renderKPIs();
    renderData();
    wrapper.scrollTop = st;
    wrapper.scrollLeft = sl;
    showToast(`Saved ${data.flat.flat_no}`);
  }

  async function toggleStatusQuick(flatId) {
    if (!state.isAdmin) {
      showToast("View-Only mode: status change karne ke liye 🔒 Admin Unlock karein.");
      return;
    }
    const f = getFlatById(flatId);
    if (!f) return;
    const nextMap = { PENDING: "PAID", PAID: "PENDING", EXEMPT: "PENDING" };
    const nextStatus = nextMap[f.maintenance_status] || "PAID";
    try {
      await patchFlat(flatId, { maintenance_status: nextStatus });
    } catch (err) {
      showToast(err.message, true);
    }
  }

  function startInlineEdit(td) {
    if (!state.isAdmin) return;
    if (td.querySelector("input, select")) return;
    const id = Number(td.dataset.id);
    const field = td.dataset.field;
    const flat = getFlatById(id);
    if (!flat) return;

    const currentVal = flat[field] ?? "";
    td.innerHTML = "";

    let editor;
    if (field === "occupancy_type") {
      editor = document.createElement("select");
      editor.className = "cell-select";
      for (const [k, label] of Object.entries(OCC_LABELS)) {
        const opt = document.createElement("option");
        opt.value = k;
        opt.textContent = label;
        if (k === currentVal) opt.selected = true;
        editor.appendChild(opt);
      }
    } else if (field === "payment_mode") {
      editor = document.createElement("select");
      editor.className = "cell-select";
      for (const optVal of ["", "UPI", "Cash", "Bank", "Cheque"]) {
        const opt = document.createElement("option");
        opt.value = optVal;
        opt.textContent = optVal || "(None)";
        if (optVal === currentVal) opt.selected = true;
        editor.appendChild(opt);
      }
    } else {
      editor = document.createElement("input");
      editor.className = "cell-input";
      const numFields = ["no_of_family", "no_of_bachelor", "maintenance_amount", "pending_months"];
      editor.type = numFields.includes(field) ? "number" : "text";
      editor.value = currentVal;
    }

    td.appendChild(editor);
    editor.focus();
    if (editor.select) editor.select();

    let done = false;
    const commit = async (moveNext = false) => {
      if (done) return;
      done = true;
      const newVal = editor.value;
      if (String(newVal) === String(currentVal)) {
        renderData();
        return;
      }
      try {
        await patchFlat(id, { [field]: newVal });
        if (moveNext) {
          const nextTd = document.querySelector(`td[data-id="${id}"][data-field="${field}"]`)?.nextElementSibling;
          if (nextTd && nextTd.classList.contains("editable-cell")) {
            startInlineEdit(nextTd);
          }
        }
      } catch (err) {
        showToast(err.message, true);
        renderData();
      }
    };

    editor.addEventListener("blur", () => commit(false));
    editor.addEventListener("change", () => {
      if (editor.tagName === "SELECT") commit(false);
    });
    editor.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commit(false);
      } else if (e.key === "Tab") {
        e.preventDefault();
        commit(true);
      } else if (e.key === "Escape") {
        done = true;
        renderData();
      }
    });
  }

  function openModal(title, bodyHtml) {
    $("modalTitle").textContent = title;
    $("modalBody").innerHTML = bodyHtml;
    $("modalBackdrop").classList.remove("hidden");
  }

  function closeModal() {
    $("modalBackdrop").classList.add("hidden");
  }

  function openPinModal(onSuccess = null) {
    openModal(
      "Unlock Admin Edit Mode",
      `<form id="pinForm">
        <div class="form-field">
          <label>Enter Admin PIN (default: 1234)</label>
          <input id="pinInput" type="password" inputmode="numeric" placeholder="Enter PIN" required autofocus />
        </div>
        <div class="modal-footer">
          <button type="button" class="btn btn-outline" id="cancelModalBtn">Cancel</button>
          <button type="submit" class="btn btn-primary">Unlock</button>
        </div>
      </form>`
    );
    $("cancelModalBtn").onclick = closeModal;
    $("pinForm").onsubmit = async (e) => {
      e.preventDefault();
      const pin = $("pinInput").value.trim();
      try {
        await api("/api/auth/verify", {
          method: "POST",
          body: JSON.stringify({ pin }),
        });
        closeModal();
        setAdminMode(true, pin);
        showToast("Admin mode unlocked!");
        if (typeof onSuccess === "function") onSuccess();
      } catch {
        showToast("Invalid Admin PIN", true);
      }
    };
  }

  function buildFlatWhatsAppMessage(flat) {
    const byRenter = Boolean(flat.main_by_renter && !flat.main_by_owner);
    const payerName = byRenter
      ? flat.renter_family || flat.renter_bachelor || flat.flat_owner || "Resident"
      : flat.flat_owner || flat.renter_family || "Resident";
    const totalAmt = (flat.maintenance_amount || 0) * Math.max(1, flat.pending_months || 1);
    const month = state.settings.current_month || flat.billing_month || "";
    const upi = (state.settings.upi_id || "").trim();
    const upiLine = upi && flat.maintenance_status === "PENDING" ? `UPI ID: ${upi}` : "";

    if (flat.maintenance_status === "PAID") {
      return (
        `Namaste ${payerName} ji,\n` +
        `Flat *${flat.flat_no}* (Block ${flat.block}) ka *${month}* ka maintenance *PAID (₹${flat.maintenance_amount})* update ho gaya hai. Dhanyavaad!`
      );
    }

    const tpl = state.settings.whatsapp_template || "";
    if (tpl) {
      return tpl
        .replace(/\{name\}/g, payerName)
        .replace(/\{flat_no\}/g, flat.flat_no)
        .replace(/\{block\}/g, flat.block)
        .replace(/\{month\}/g, month)
        .replace(/\{status\}/g, flat.maintenance_status)
        .replace(/\{amount\}/g, String(totalAmt))
        .replace(/\{pending_months\}/g, String(flat.pending_months || 1))
        .replace(/\{upi_line\}/g, upiLine)
        .replace(/Live Colony Sheet:\s*\{link\}/gi, "")
        .replace(/\{link\}/g, "")
        .trim();
    }

    return (
      `Namaste ${payerName} ji,\n` +
      `Flat *${flat.flat_no}* ka *${month}* ka maintenance *₹${totalAmt}* pending hai.` +
      (upiLine ? `\n${upiLine}` : "")
    );
  }

  function openFlatWhatsAppModal(flatId) {
    const flat = getFlatById(flatId);
    if (!flat) return;

    const ownerPhones = extractPhones(flat.owner_mobile);
    const renterPhones = extractPhones(`${flat.family_mobile || ""} ${flat.bachelor_mobile || ""}`);
    const defaultMsg = buildFlatWhatsAppMessage(flat);

    const phoneButtons = [];
    ownerPhones.forEach((p) => {
      phoneButtons.push(
        `<button type="button" class="btn btn-whatsapp btn-sm wa-send-btn" data-phone="${p}">📲 Owner: ${p}</button>`
      );
    });
    renterPhones.forEach((p) => {
      phoneButtons.push(
        `<button type="button" class="btn btn-whatsapp btn-sm wa-send-btn" data-phone="${p}">📲 Renter: ${p}</button>`
      );
    });

    openModal(
      `WhatsApp — ${flat.flat_no}`,
      `<div style="margin-bottom:10px;font-size:13px;color:#475569;line-height:1.5;">
        <div>
          Owner: <strong>${esc(flat.flat_owner || "—")}</strong>
          ${flat.owner_mobile ? ` · Mob: <strong>${esc(flat.owner_mobile)}</strong>` : ""}
        </div>
        ${
          flat.renter_family || flat.renter_bachelor
            ? `<div>Renter: <strong>${esc(flat.renter_family || flat.renter_bachelor)}</strong>${
                flat.family_mobile || flat.bachelor_mobile
                  ? ` · Mob: <strong>${esc(flat.family_mobile || flat.bachelor_mobile)}</strong>`
                  : ""
              }</div>`
            : ""
        }
        ${
          !ownerPhones.length && flat.owner_mobile && !["NA", "?"].includes(flat.owner_mobile.trim().toUpperCase())
            ? `<div style="color:#b91c1c;font-size:12px;margin-top:2px;">⚠ Owner number "${esc(flat.owner_mobile)}" 10 digit ka nahi hai — Edit karke check karein.</div>`
            : ""
        }
      </div>
      <textarea id="waFlatMsg" class="wa-preview">${esc(defaultMsg)}</textarea>
      <div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:12px;">
        ${phoneButtons.join("")}
        <button type="button" class="btn btn-outline btn-sm" id="waPickChatBtn">💬 Pick WhatsApp Chat/Group</button>
        <button type="button" class="btn btn-outline btn-sm" id="waCopyFlatBtn">📋 Copy Message</button>
      </div>`
    );

    $("waCopyFlatBtn").onclick = async () => {
      await navigator.clipboard.writeText($("waFlatMsg").value);
      showToast("Message copied!");
    };
    $("waPickChatBtn").onclick = () => {
      const txt = encodeURIComponent($("waFlatMsg").value);
      window.open(`https://wa.me/?text=${txt}`, "_blank");
    };
    document.querySelectorAll(".wa-send-btn").forEach((b) => {
      b.onclick = () => {
        const txt = encodeURIComponent($("waFlatMsg").value);
        window.open(`https://wa.me/91${b.dataset.phone}?text=${txt}`, "_blank");
      };
    });
  }

  function buildBlockSummaryText(kind) {
    const block = state.activeBlock;
    const blockLabel = BLOCK_LABELS[block] || `Block ${block}`;
    const s = getActiveSummary();
    const month = state.settings.current_month || "";
    const link = getLiveShareLink(block);
    const filtered = state.flats.filter((f) => block === "ALL" || f.block === block);
    const pendingList = filtered.filter((f) => f.maintenance_status === "PENDING");

    const fullColonyHeader = [state.settings.society_name, state.settings.colony_name || "Colony Sheet"]
      .filter(Boolean)
      .join(" — ");

    if (kind === "link") {
      return (
        `*${fullColonyHeader}* (${blockLabel})\n` +
        `Month: ${month}\n` +
        `Is link par click karke aap apna Flat aur Maintenance status live dekh sakte hain (Google Sheet jaisa):\n` +
        `${link}`
      );
    }

    if (kind === "pending") {
      const lines = pendingList.slice(0, 60).map((f) => {
        const amt = (f.maintenance_amount || 0) * Math.max(1, f.pending_months || 1);
        const who = f.renter_family || f.flat_owner || "";
        return `• ${f.flat_no} (${who}) — ₹${amt}`;
      });
      const extra = pendingList.length > 60 ? `\n...and ${pendingList.length - 60} more` : "";
      return (
        `*${state.settings.society_name || ""}*\n` +
        `*${blockLabel} — Maintenance Pending List (${month})*\n` +
        `Total Pending Flats: ${pendingList.length} | Total Due: ₹${(s.pending_amount || 0).toLocaleString("en-IN")}\n\n` +
        lines.join("\n") +
        extra
      );
    }

    return (
      `*${fullColonyHeader} — ${blockLabel} (${month})*\n` +
      `Total Flats: ${s.total || 0} (Owner: ${s.owner || 0}, Renter Family: ${s.renter_family || 0}, Bachelor: ${s.bachelor || 0}, Vacant: ${s.vacant || 0})\n` +
      `Maint. Paid: ${s.maint_paid_count || 0} flats (₹${(s.collected_amount || 0).toLocaleString("en-IN")})\n` +
      `Maint. Pending: ${s.maint_pending_count || 0} flats (₹${(s.pending_amount || 0).toLocaleString("en-IN")})`
    );
  }

  function openShareCenterModal() {
    const link = getLiveShareLink(state.activeBlock);
    openModal(
      "Share on WhatsApp (Google Sheet Style)",
      `<div class="share-box">
        <strong style="font-size:13px;">Live View-Only Colony Link</strong>
        <div style="font-size:12px;color:#475569;margin-top:2px;">
          Colony members is link se sirf data dekh aur search kar sakte hain (edit nahi kar sakte).
        </div>
        <div class="share-url-row">
          <input id="shareLinkInput" type="text" readonly value="${esc(link)}" />
          <button type="button" class="btn btn-outline btn-sm" id="copyLinkBtn">Copy Link</button>
        </div>
      </div>

      <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px;">
        <button type="button" class="btn btn-outline btn-sm share-tpl-btn" data-kind="summary">📊 Block Summary</button>
        <button type="button" class="btn btn-outline btn-sm share-tpl-btn" data-kind="pending">⏳ Pending Flats List</button>
        <button type="button" class="btn btn-outline btn-sm share-tpl-btn" data-kind="link">🔗 Only Link Message</button>
      </div>

      <textarea id="waGroupText" class="wa-preview">${esc(buildBlockSummaryText("summary"))}</textarea>

      <div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:12px;">
        <button type="button" class="btn btn-whatsapp" id="shareWaGroupBtn">💬 Send to WhatsApp</button>
        <button type="button" class="btn btn-primary" id="shareExcelFileBtn">📎 Share Excel (.xlsx)</button>
        <button type="button" class="btn btn-outline" id="copyWaGroupBtn">📋 Copy Text</button>
      </div>`
    );

    $("copyLinkBtn").onclick = async () => {
      await navigator.clipboard.writeText($("shareLinkInput").value);
      showToast("Live link copied!");
    };
    document.querySelectorAll(".share-tpl-btn").forEach((b) => {
      b.onclick = () => {
        $("waGroupText").value = buildBlockSummaryText(b.dataset.kind);
      };
    });
    $("copyWaGroupBtn").onclick = async () => {
      await navigator.clipboard.writeText($("waGroupText").value);
      showToast("WhatsApp message copied!");
    };
    $("shareWaGroupBtn").onclick = () => {
      const txt = encodeURIComponent($("waGroupText").value);
      window.open(`https://wa.me/?text=${txt}`, "_blank");
    };
    $("shareExcelFileBtn").onclick = async () => {
      const exportUrl = `/api/export/excel?block=${encodeURIComponent(state.activeBlock)}`;
      try {
        const resp = await fetch(exportUrl);
        const blob = await resp.blob();
        const file = new File([blob], `colony_flats_${state.activeBlock}.xlsx`, {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        if (navigator.canShare && navigator.canShare({ files: [file] })) {
          await navigator.share({
            title: `Colony Sheet (${state.activeBlock})`,
            text: `Updated Colony Flat & Maintenance Excel (${state.activeBlock})`,
            files: [file],
          });
          return;
        }
      } catch {
        // Fallback to direct download
      }
      window.location.href = exportUrl;
      showToast("Excel downloaded! Attach it in WhatsApp.");
    };
  }

  function openFlatFormModal(flat = null) {
    const isNew = !flat;
    const readOnly = !isNew && !state.isAdmin;
    const f = flat || {
      block: state.activeBlock === "ALL" ? "A" : state.activeBlock,
      floor: 1,
      sl: "",
      flat_no: "",
      occupancy_type: "OWNER",
      maintenance_status: "PENDING",
      maintenance_amount: Number(state.settings.default_maintenance || 500),
      pending_months: 1,
      flat_owner: "",
      owner_mobile: "",
      renter_family: "",
      no_of_family: 0,
      family_mobile: "",
      renter_bachelor: "",
      bachelor_mobile: "",
      no_of_bachelor: 0,
      main_by_owner: "",
      main_by_renter: "",
      pets: "NO",
      car: "NO",
      bike: "NO",
      paid_date: "",
      payment_mode: "",
      remarks: "",
    };

    const modalTitle = isNew
      ? "Add New Flat"
      : readOnly
        ? `Flat Details (View-Only) — ${f.flat_no}`
        : `Edit Flat — ${f.flat_no}`;

    openModal(
      modalTitle,
      `<form id="flatEditForm">
        <div class="form-grid">
          <div class="form-field">
            <label>Flat No.*</label>
            <input name="flat_no" value="${esc(f.flat_no)}" ${isNew ? "required" : "disabled"} placeholder="e.g. A-101" />
          </div>
          <div class="form-field">
            <label>Block / Floor</label>
            <div style="display:flex;gap:6px;">
              <select name="block" style="flex:1;" ${isNew ? "" : "disabled"}>
                ${["A", "B", "C", "D", "E", "EWS", "F", "G", "H"]
                  .map((b) => `<option value="${b}" ${f.block === b ? "selected" : ""}>${b}</option>`)
                  .join("")}
              </select>
              <input type="number" name="floor" value="${esc(f.floor || 1)}" min="1" max="20" style="width:74px;" title="Floor" ${isNew ? "" : "disabled"} />
            </div>
          </div>
          <div class="form-field">
            <label>Occupancy Type</label>
            <select name="occupancy_type">
              ${Object.entries(OCC_LABELS)
                .map(([k, lbl]) => `<option value="${k}" ${f.occupancy_type === k ? "selected" : ""}>${lbl}</option>`)
                .join("")}
            </select>
          </div>
          <div class="form-field">
            <label>Maint. Status</label>
            <select name="maintenance_status">
              <option value="PENDING" ${f.maintenance_status === "PENDING" ? "selected" : ""}>PENDING</option>
              <option value="PAID" ${f.maintenance_status === "PAID" ? "selected" : ""}>PAID</option>
              <option value="EXEMPT" ${f.maintenance_status === "EXEMPT" ? "selected" : ""}>EXEMPT (Vacant)</option>
            </select>
          </div>
          <div class="form-field">
            <label>Monthly Amount (₹)</label>
            <input type="number" name="maintenance_amount" value="${esc(f.maintenance_amount)}" />
          </div>
          <div class="form-field">
            <label>Pending Months</label>
            <input type="number" name="pending_months" value="${esc(f.pending_months)}" />
          </div>
          <div class="form-field">
            <label>Flat Owner</label>
            <input name="flat_owner" value="${esc(f.flat_owner)}" />
          </div>
          <div class="form-field">
            <label>Owner Mobile</label>
            <input name="owner_mobile" value="${esc(f.owner_mobile)}" />
          </div>
          <div class="form-field">
            <label>Renter (Family)</label>
            <input name="renter_family" value="${esc(f.renter_family)}" />
          </div>
          <div class="form-field">
            <label>Family Mobile</label>
            <input name="family_mobile" value="${esc(f.family_mobile)}" />
          </div>
          <div class="form-field">
            <label>No. of Family</label>
            <input type="number" name="no_of_family" value="${esc(f.no_of_family || 0)}" />
          </div>
          <div class="form-field">
            <label>Renter (Bachelor)</label>
            <input name="renter_bachelor" value="${esc(f.renter_bachelor)}" />
          </div>
          <div class="form-field">
            <label>Bachelor Mobile</label>
            <input name="bachelor_mobile" value="${esc(f.bachelor_mobile)}" />
          </div>
          <div class="form-field">
            <label>No. of Bachelor</label>
            <input type="number" name="no_of_bachelor" value="${esc(f.no_of_bachelor || 0)}" />
          </div>
          <div class="form-field">
            <label>Main. by Owner</label>
            <input name="main_by_owner" value="${esc(f.main_by_owner)}" />
          </div>
          <div class="form-field">
            <label>Main. by Renter</label>
            <input name="main_by_renter" value="${esc(f.main_by_renter)}" />
          </div>
          <div class="form-field">
            <label>Car</label>
            <input name="car" value="${esc(f.car)}" />
          </div>
          <div class="form-field">
            <label>Bike</label>
            <input name="bike" value="${esc(f.bike)}" />
          </div>
          <div class="form-field">
            <label>Pets</label>
            <input name="pets" value="${esc(f.pets)}" />
          </div>
          <div class="form-field">
            <label>Paid Date / Mode</label>
            <div style="display:flex;gap:6px;">
              <input type="date" name="paid_date" value="${esc(f.paid_date)}" style="flex:1;" />
              <select name="payment_mode" style="width:90px;">
                ${["", "UPI", "Cash", "Bank", "Cheque"]
                  .map((m) => `<option value="${m}" ${f.payment_mode === m ? "selected" : ""}>${m || "Mode"}</option>`)
                  .join("")}
              </select>
            </div>
          </div>
          <div class="form-field full">
            <label>Remarks / Notes</label>
            <textarea name="remarks" rows="2">${esc(f.remarks)}</textarea>
          </div>
        </div>
        <div class="modal-footer">
          ${
            readOnly
              ? `<button type="button" class="btn btn-outline" id="cancelFlatBtn">Close</button>
                 <button type="button" class="btn btn-primary" id="unlockToEditBtn">🔒 Unlock Admin to Edit</button>`
              : `${!isNew ? `<button type="button" class="btn btn-danger" id="deleteFlatBtn" style="margin-right:auto;">Delete</button>` : ""}
                 ${!isNew ? `<button type="button" class="btn btn-vacant" id="clearVacantBtn" title="Saara data blank karke Vacant mark karein">🧹 Clear (Make Vacant)</button>` : ""}
                 <button type="button" class="btn btn-outline" id="cancelFlatBtn">Cancel</button>
                 <button type="submit" class="btn btn-primary">${isNew ? "Add Flat" : "Update Flat"}</button>`
          }
        </div>
      </form>`
    );

    $("cancelFlatBtn").onclick = closeModal;
    if (readOnly) {
      document.querySelectorAll("#flatEditForm input, #flatEditForm select, #flatEditForm textarea").forEach((el) => {
        el.disabled = true;
      });
      if ($("unlockToEditBtn")) {
        $("unlockToEditBtn").onclick = () => openPinModal(() => openFlatFormModal(f));
      }
      return;
    }
    if (!isNew && $("clearVacantBtn")) {
      $("clearVacantBtn").onclick = () => {
        const form = $("flatEditForm");
        if (!form) return;
        const blankFields = [
          "flat_owner",
          "owner_mobile",
          "renter_family",
          "family_mobile",
          "renter_bachelor",
          "bachelor_mobile",
          "main_by_owner",
          "main_by_renter",
          "car",
          "bike",
          "pets",
          "paid_date",
          "payment_mode",
          "remarks",
        ];
        blankFields.forEach((name) => {
          if (form.elements[name]) form.elements[name].value = "";
        });
        ["no_of_family", "no_of_bachelor", "maintenance_amount", "pending_months"].forEach((name) => {
          if (form.elements[name]) form.elements[name].value = "0";
        });
        if (form.elements.occupancy_type) form.elements.occupancy_type.value = "VACANT";
        if (form.elements.maintenance_status) form.elements.maintenance_status.value = "EXEMPT";

        const pinEl = $("formPinInput");
        if (state.isAdmin || (pinEl && pinEl.value.trim())) {
          form.requestSubmit();
        } else {
          showToast("Data cleared & set to Vacant! PIN daalkar Update Flat dabayein.");
          if (pinEl) pinEl.focus();
        }
      };
    }
    if (!isNew && state.isAdmin && $("deleteFlatBtn")) {
      $("deleteFlatBtn").onclick = async () => {
        if (!confirm(`Delete flat ${f.flat_no}?`)) return;
        try {
          await api(`/api/flats/${f.id}`, { method: "DELETE" });
          closeModal();
          await loadBootstrap();
          showToast(`Deleted ${f.flat_no}`);
        } catch (err) {
          showToast(err.message, true);
        }
      };
    }

    $("flatEditForm").onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const payload = Object.fromEntries(fd.entries());
      try {
        if (!state.isAdmin) {
          const pin = ($("formPinInput")?.value || "").trim();
          if (!pin) {
            showToast("Please enter Admin PIN (default: 1234)", true);
            return;
          }
          await api("/api/auth/verify", {
            method: "POST",
            body: JSON.stringify({ pin }),
          });
          state.adminPin = pin;
          state.isAdmin = true;
          localStorage.setItem("colonysheet_pin", pin);
        }

        if (isNew) {
          await api("/api/flats", { method: "POST", body: JSON.stringify(payload) });
          closeModal();
          await loadBootstrap();
          setAdminMode(true, state.adminPin);
          showToast(`Added ${payload.flat_no}`);
        } else {
          await patchFlat(f.id, payload);
          closeModal();
          setAdminMode(true, state.adminPin);
        }
      } catch (err) {
        showToast(err.message, true);
      }
    };
  }

  async function openSettingsModal() {
    let logsHtml = "<div style='color:#64748b;font-size:12px;'>Loading logs...</div>";
    try {
      const logRes = await api("/api/audit?limit=15");
      logsHtml = logRes.logs.length
        ? logRes.logs
            .map(
              (l) =>
                `<div style="font-size:12px;border-bottom:1px solid #e2e8f0;padding:4px 0;">
                  <strong>${esc(l.flat_no)}</strong> · ${esc(l.field_name)}:
                  <span style="color:#b91c1c;">${esc(l.old_value || "∅")}</span> →
                  <span style="color:#15803d;">${esc(l.new_value || "∅")}</span>
                  <span style="color:#64748b;float:right;">${esc(l.changed_at)}</span>
                </div>`
            )
            .join("")
        : "<div style='color:#64748b;font-size:12px;'>No edits logged yet.</div>";
    } catch {}

    openModal(
      "Colony Settings & Monthly Tools",
      `<form id="settingsForm">
        <div class="form-grid">
          <div class="form-field full">
            <label>Society Heading (Above Sheet Title)</label>
            <input name="society_name" value="${esc(state.settings.society_name || "")}" />
          </div>
          <div class="form-field full">
            <label>Sheet Title</label>
            <input name="colony_name" value="${esc(state.settings.colony_name || "")}" />
          </div>
          <div class="form-field">
            <label>Current Billing Month (YYYY-MM)</label>
            <input name="current_month" value="${esc(state.settings.current_month || "")}" placeholder="2026-11" />
          </div>
          <div class="form-field">
            <label>Colony UPI ID (included in WhatsApp reminders)</label>
            <input name="upi_id" value="${esc(state.settings.upi_id || "")}" placeholder="colony@upi" />
          </div>
          <div class="form-field">
            <label>Default Monthly Maintenance (₹)</label>
            <input type="number" id="rateAmountInput" name="default_maintenance" value="${esc(state.settings.default_maintenance || 500)}" />
          </div>
          <div class="form-field">
            <label>New Admin PIN (leave blank to keep)</label>
            <input type="password" name="admin_pin" placeholder="Min 4 digits" />
          </div>
          <div class="form-field full">
            <label>WhatsApp Reminder Template</label>
            <textarea name="whatsapp_template" rows="3">${esc(state.settings.whatsapp_template || "")}</textarea>
          </div>
        </div>
        <div class="modal-footer">
          <button type="submit" class="btn btn-primary">Save Settings</button>
        </div>
      </form>

      <hr style="border:none;border-top:1px solid #e2e8f0;margin:14px 0;" />
      <h3 style="margin:0 0 8px;font-size:14px;">Bulk Monthly &amp; Live Excel Sync</h3>
      <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:8px;">
        <button type="button" class="btn btn-outline btn-sm" id="applyRateAllBtn">💰 Apply Rate to Active Flats</button>
        <button type="button" class="btn btn-outline btn-sm" id="newMonthBtn">📅 Start Next Billing Month</button>
        <button type="button" class="btn btn-outline btn-sm" id="syncExcelNowBtn">💾 Sync DB → Excel Now</button>
        <button type="button" class="btn btn-outline btn-sm" id="reloadExcelBtn">🔄 Reload Excel → App</button>
        ${
          state.cloudSync && state.cloudSync.enabled
            ? `<button type="button" class="btn btn-outline btn-sm" id="syncCloudNowBtn">☁ Backup to GitHub Now</button>`
            : ""
        }
      </div>
      <div style="font-size:11px;color:#475569;margin-bottom:14px;">
        Har edit automatically <strong>Colony_Master_Database.xlsx</strong> aur <strong>Synced_Block_Excels/</strong> mein save hota hai. Agar aapne PC par Excel directly edit ki hai toh "Reload Excel → App" dabayein.
        ${
          state.cloudSync && state.cloudSync.enabled
            ? `<br/>☁ <strong>Cloud Backup ON:</strong> Branch <code>${esc(state.cloudSync.branch || "colony-data")}</code> (${esc(state.cloudSync.last_synced || "active")})`
            : `<br/>☁ <strong>Cloud Backup:</strong> Render par permanent data ke liye <code>GITHUB_TOKEN</code> env variable set karein.`
        }
      </div>

      <h3 style="margin:0 0 6px;font-size:14px;">Recent Changes</h3>
      <div style="max-height:160px;overflow-y:auto;">${logsHtml}</div>`
    );

    $("settingsForm").onsubmit = async (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const payload = Object.fromEntries(fd.entries());
      if (!payload.admin_pin) delete payload.admin_pin;
      try {
        const res = await api("/api/settings", { method: "POST", body: JSON.stringify(payload) });
        if (payload.admin_pin) setAdminMode(true, payload.admin_pin);
        state.settings = res.settings;
        $("societyHeading").textContent = state.settings.society_name || "";
        $("colonyTitle").textContent = state.settings.colony_name || "";
        $("monthBadge").textContent = state.settings.current_month;
        showToast("Settings saved!");
        closeModal();
      } catch (err) {
        showToast(err.message, true);
      }
    };

    $("applyRateAllBtn").onclick = async () => {
      const amt = Number($("rateAmountInput").value || 500);
      if (!confirm(`Set monthly maintenance to ₹${amt} for all occupied flats in ${state.activeBlock}?`)) return;
      try {
        await api("/api/bulk/set-rate", {
          method: "POST",
          body: JSON.stringify({ amount: amt, block: state.activeBlock }),
        });
        await loadBootstrap();
        closeModal();
        showToast(`Updated rate to ₹${amt}`);
      } catch (err) {
        showToast(err.message, true);
      }
    };

    $("newMonthBtn").onclick = async () => {
      const cur = state.settings.current_month || new Date().toISOString().slice(0, 7);
      const next = prompt("Enter new billing month (YYYY-MM):", cur);
      if (!next) return;
      if (!confirm(`Mark active flats as PENDING for ${next}? Unpaid flats will add +1 due month.`)) return;
      try {
        await api("/api/bulk/new-month", { method: "POST", body: JSON.stringify({ month: next }) });
        await loadBootstrap();
        closeModal();
        showToast(`Rolled over to ${next}`);
      } catch (err) {
        showToast(err.message, true);
      }
    };

    $("syncExcelNowBtn").onclick = async () => {
      try {
        const res = await api("/api/sync/excel-now", { method: "POST", body: "{}" });
        state.cloudSync = res.cloud_sync || state.cloudSync;
        renderExcelSyncBadge(res.excel_sync, state.cloudSync);
        if (res.excel_sync && res.excel_sync.error) {
          showToast(res.excel_sync.error, true);
        } else {
          showToast("Colony_Master_Database.xlsx & block Excels synced!");
        }
      } catch (err) {
        showToast(err.message, true);
      }
    };

    if ($("syncCloudNowBtn")) {
      $("syncCloudNowBtn").onclick = async () => {
        try {
          const res = await api("/api/sync/cloud-now", { method: "POST", body: "{}" });
          state.cloudSync = res.cloud_sync || {};
          renderExcelSyncBadge(null, state.cloudSync);
          if (state.cloudSync.error) {
            showToast(state.cloudSync.error, true);
          } else {
            showToast("Backup pushed to GitHub colony-data branch!");
          }
        } catch (err) {
          showToast(err.message, true);
        }
      };
    }

    $("reloadExcelBtn").onclick = async () => {
      if (!confirm("Colony_Master_Database.xlsx se latest changes app mein load karein?")) return;
      try {
        const res = await api("/api/sync/reload-master", { method: "POST", body: "{}" });
        await loadBootstrap();
        closeModal();
        showToast(`Reloaded ${res.parsed} flats from Excel!`);
      } catch (err) {
        showToast(err.message, true);
      }
    };
  }

  function handleExcelUpload(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async () => {
      try {
        const blockHint = state.activeBlock === "ALL" ? "" : state.activeBlock;
        const res = await api("/api/import/excel", {
          method: "POST",
          body: JSON.stringify({
            filename: file.name,
            content_base64: reader.result,
            block_hint: blockHint,
            preserve_maintenance: true,
          }),
        });
        await loadBootstrap();
        showToast(`Imported ${res.parsed} flats (New: ${res.stats.inserted}, Updated: ${res.stats.updated})`);
      } catch (err) {
        showToast(`Import failed: ${err.message}`, true);
      }
    };
    reader.readAsDataURL(file);
  }

  function bindEvents() {
    $("searchInput").addEventListener("input", (e) => {
      state.search = e.target.value;
      renderData();
    });
    $("floorFilter").addEventListener("change", (e) => {
      state.floorFilter = e.target.value;
      renderData();
    });
    $("occFilter").addEventListener("change", (e) => {
      state.occFilter = e.target.value;
      updateKpiActiveState();
      renderData();
    });
    $("maintFilter").addEventListener("change", (e) => {
      state.maintFilter = e.target.value;
      updateKpiActiveState();
      renderData();
    });

    // Clickable KPI summary cards & Occ/Vac chips
    $("kpiStrip").addEventListener("click", (e) => {
      const chip = e.target.closest("[data-kpi-sub]");
      if (chip) {
        e.stopPropagation();
        applyKpiFilter(chip.dataset.kpiSub);
        return;
      }
      const card = e.target.closest(".kpi-card[data-kpi]");
      if (card) {
        applyKpiFilter(card.dataset.kpi);
      }
    });
    $("kpiStrip").addEventListener("keydown", (e) => {
      if (e.key !== "Enter" && e.key !== " ") return;
      const card = e.target.closest(".kpi-card[data-kpi]");
      if (card) {
        e.preventDefault();
        applyKpiFilter(card.dataset.kpi);
      }
    });

    $("btnModeSheet").addEventListener("click", () => {
      state.displayMode = "sheet";
      updateDisplayToggleUI();
      renderData();
    });
    $("btnModeCards").addEventListener("click", () => {
      state.displayMode = "cards";
      updateDisplayToggleUI();
      renderData();
    });

    $("btnAdminAuth").addEventListener("click", () => {
      if (state.isAdmin) {
        setAdminMode(false);
        showToast("Admin mode locked.");
      } else {
        openPinModal();
      }
    });

    $("btnShareCenter").addEventListener("click", openShareCenterModal);
    $("btnExportExcel").addEventListener("click", () => {
      window.location.href = `/api/export/excel?block=${encodeURIComponent(state.activeBlock)}`;
    });

    $("btnImportExcel").addEventListener("click", () => {
      $("excelFileInput").value = "";
      $("excelFileInput").click();
    });
    $("excelFileInput").addEventListener("change", (e) => {
      if (e.target.files && e.target.files[0]) {
        handleExcelUpload(e.target.files[0]);
      }
    });

    $("btnAddFlat").addEventListener("click", () => openFlatFormModal(null));
    $("btnSettings").addEventListener("click", openSettingsModal);
    $("modalClose").addEventListener("click", closeModal);
    $("modalBackdrop").addEventListener("click", (e) => {
      if (e.target === $("modalBackdrop")) closeModal();
    });

    // Delegate table & card clicks
    const handleRowAction = (e) => {
      const btn = e.target.closest("[data-action]");
      if (btn) {
        const action = btn.dataset.action;
        const id = btn.dataset.id;
        if (action === "toggle-status") toggleStatusQuick(id);
        else if (action === "wa") openFlatWhatsAppModal(id);
        else if (action === "edit") {
          const flat = getFlatById(id);
          if (flat) openFlatFormModal(flat);
        }
        return;
      }
      const td = e.target.closest("td.editable-cell");
      if (td) startInlineEdit(td);
    };

    $("sheetBody").addEventListener("click", handleRowAction);
    $("cardsView").addEventListener("click", handleRowAction);
  }

  function registerPwa() {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("/sw.js").catch(() => {});
    }
    window.addEventListener("beforeinstallprompt", (e) => {
      e.preventDefault();
      state.deferredPrompt = e;
      $("btnInstallPwa").classList.remove("hidden");
    });
    $("btnInstallPwa").addEventListener("click", async () => {
      if (!state.deferredPrompt) return;
      state.deferredPrompt.prompt();
      await state.deferredPrompt.userChoice;
      state.deferredPrompt = null;
      $("btnInstallPwa").classList.add("hidden");
    });
  }

  init();
})();
