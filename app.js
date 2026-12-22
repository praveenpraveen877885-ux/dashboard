let store = { statuses: [], priorities: [], departments: [], employees: [], tasks: [] };
let sortState = { key: "id", dir: "asc" };

const STATUS_COLORS = {
  "Not Started": "#94a3b8",
  "In Progress": "#3b82f6",
  "In Review": "#8b5cf6",
  "Blocked": "#ef4444",
  "Completed": "#10b981",
  "Cancelled": "#cbd5e1"
};

const PRIORITY_COLORS = {
  "Critical": "#ef4444",
  "High": "#f97316",
  "Medium": "#eab308",
  "Low": "#22c55e"
};

function todayStr() {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function daysBetween(dateA, dateB) {
  const a = new Date(dateA + "T00:00:00");
  const b = new Date(dateB + "T00:00:00");
  return Math.round((b - a) / 86400000);
}

function getDept(empName) {
  const emp = store.employees.find(e => e.name === empName);
  return emp ? emp.department : "";
}

function getScheduleHealth(task) {
  if (task.status === "Completed") return { label: "On Track", cls: "pill-ontrack", daysText: "Done" };
  if (task.status === "Cancelled") return { label: "Cancelled", cls: "pill-cancelled", daysText: "Cancelled" };
  if (!task.dueDate) return { label: "No Due Date", cls: "pill-notstarted", daysText: "-" };
  const diff = daysBetween(todayStr(), task.dueDate);
  if (diff < 0) return { label: "Overdue", cls: "pill-overdue", daysText: `${diff}d` };
  if (diff <= 3) return { label: "Due Soon", cls: "pill-duesoon", daysText: `${diff}d` };
  return { label: "On Track", cls: "pill-ontrack", daysText: `${diff}d` };
}

function pillClass(val) {
  return "pill-" + String(val || "").toLowerCase().replace(/[^a-z]/g, "");
}

function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showToast(msg) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.hidden = false;
  clearTimeout(el._timer);
  el._timer = setTimeout(() => { el.hidden = true; }, 2400);
}

let staticMode = false;
const STORAGE_KEY = "taskpulse_store_v1";

function saveLocalStore() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(store));
}

async function loadData() {
  try {
    const res = await fetch("/api/data");
    if (!res.ok) throw new Error("No API");
    store = await res.json();
    staticMode = false;
  } catch {
    staticMode = true;
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      store = JSON.parse(saved);
    } else {
      const res = await fetch("data.json");
      store = await res.json();
      saveLocalStore();
    }
  }
  populateDropdowns();
  renderAll();
}

function populateDropdowns() {
  const fillSelect = (id, items, placeholder) => {
    const sel = document.getElementById(id);
    const cur = sel.value;
    sel.innerHTML = placeholder ? `<option value="">${placeholder}</option>` : "";
    items.forEach(v => {
      const opt = document.createElement("option");
      opt.value = v;
      opt.textContent = v;
      sel.appendChild(opt);
    });
    if (cur && items.includes(cur)) sel.value = cur;
  };

  const empNames = store.employees.map(e => e.name);
  fillSelect("filterStatus", store.statuses, "All Statuses");
  fillSelect("filterPriority", store.priorities, "All Priorities");
  fillSelect("filterDept", store.departments, "All Departments");
  fillSelect("filterAssignee", empNames, "All Assignees");

  fillSelect("taskAssignee", empNames, "");
  fillSelect("taskPriority", store.priorities, "");
  fillSelect("taskStatus", store.statuses, "");
  fillSelect("empDept", store.departments, "");
}

function renderAll() {
  renderDashboard();
  renderTracker();
  renderTeam();
}

function renderDashboard() {
  const tasks = store.tasks;
  const total = tasks.length;
  const completed = tasks.filter(t => t.status === "Completed").length;
  const inProgress = tasks.filter(t => t.status === "In Progress").length;
  const overdue = tasks.filter(t => getScheduleHealth(t).label === "Overdue").length;
  const rate = total ? ((completed / total) * 100).toFixed(1) + "%" : "0.0%";
  const estHours = tasks.reduce((s, t) => s + (Number(t.estHours) || 0), 0);

  const kpis = [
    { label: "Total Tasks", val: total, sub: `${tasks.filter(t => t.status === "Blocked").length} blocked`, cls: "" },
    { label: "Completed", val: completed, sub: "Delivered tasks", cls: "green" },
    { label: "In Progress", val: inProgress, sub: `${tasks.filter(t => t.status === "In Review").length} in review`, cls: "blue" },
    { label: "Overdue Tasks", val: overdue, sub: "Needs attention", cls: "red" },
    { label: "Completion Rate", val: rate, sub: "Overall progress", cls: "indigo" },
    { label: "Total Est. Hours", val: estHours.toFixed(1), sub: "Planned effort", cls: "amber" }
  ];

  document.getElementById("kpiGrid").innerHTML = kpis.map(k => `
    <div class="kpi-card ${k.cls}">
      <div class="kpi-label">${k.label}</div>
      <div class="kpi-value">${k.val}</div>
      <div class="kpi-sub">${k.sub}</div>
    </div>
  `).join("");

  renderStatusChart();
  renderPriorityChart();
  renderWorkloadChart();
  renderDeptTable();
  renderEmpMatrix();
}

function renderStatusChart() {
  const counts = store.statuses.map(s => ({
    label: s,
    count: store.tasks.filter(t => t.status === s).length,
    color: STATUS_COLORS[s] || "#64748b"
  }));
  const max = Math.max(1, ...counts.map(c => c.count));
  const w = 520, h = 210, padB = 34, padT = 22, barW = 46, gap = 30;
  const bars = counts.map((c, i) => {
    const x = 32 + i * (barW + gap);
    const barH = Math.round(((h - padB - padT) * c.count) / max);
    const y = h - padB - barH;
    return `
      <rect x="${x}" y="${y}" width="${barW}" height="${barH}" rx="5" fill="${c.color}"/>
      <text x="${x + barW / 2}" y="${y - 6}" text-anchor="middle" font-size="12" font-weight="700" fill="#0f172a">${c.count}</text>
      <text x="${x + barW / 2}" y="${h - 12}" text-anchor="middle" font-size="11" fill="#475569">${esc(c.label)}</text>
    `;
  }).join("");
  document.getElementById("chartStatus").innerHTML = `<svg viewBox="0 0 ${w} ${h}" width="100%" height="220">${bars}</svg>`;
}

function renderPriorityChart() {
  const items = store.priorities.map(p => ({
    label: p,
    count: store.tasks.filter(t => t.priority === p).length,
    color: PRIORITY_COLORS[p] || "#94a3b8"
  }));
  const total = items.reduce((s, i) => s + i.count, 0) || 1;
  const r = 68, cx = 110, cy = 105, circ = 2 * Math.PI * r;
  let offset = 0;
  const arcs = items.map(it => {
    const len = (it.count / total) * circ;
    const el = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${it.color}" stroke-width="26"
      stroke-dasharray="${len} ${circ - len}" stroke-dashoffset="${-offset}" transform="rotate(-90 ${cx} ${cy})"/>`;
    offset += len;
    return el;
  }).join("");

  const legend = items.map((it, idx) => `
    <g transform="translate(220, ${42 + idx * 32})">
      <rect width="12" height="12" rx="3" fill="${it.color}"/>
      <text x="20" y="11" font-size="12" font-weight="600" fill="#0f172a">${esc(it.label)}</text>
      <text x="120" y="11" font-size="12" fill="#64748b">${it.count} (${((it.count / total) * 100).toFixed(0)}%)</text>
    </g>
  `).join("");

  document.getElementById("chartPriority").innerHTML = `
    <svg viewBox="0 0 420 210" width="100%" height="220">
      ${arcs}
      <text x="${cx}" y="${cy - 2}" text-anchor="middle" font-size="22" font-weight="800" fill="#0f172a">${store.tasks.length}</text>
      <text x="${cx}" y="${cy + 16}" text-anchor="middle" font-size="11" fill="#64748b">Tasks</text>
      ${legend}
    </svg>`;
}

function renderWorkloadChart() {
  const rows = store.employees.map(e => ({
    name: e.name,
    assigned: store.tasks.filter(t => t.assignedTo === e.name).length,
    completed: store.tasks.filter(t => t.assignedTo === e.name && t.status === "Completed").length
  }));
  const max = Math.max(1, ...rows.map(r => r.assigned));
  const rowH = 28, leftW = 140, chartW = 720, h = rows.length * rowH + 34;
  const bars = rows.map((r, i) => {
    const y = 10 + i * rowH;
    const wA = Math.round((chartW * r.assigned) / max);
    const wC = Math.round((chartW * r.completed) / max);
    return `
      <text x="${leftW - 10}" y="${y + 15}" text-anchor="end" font-size="12" fill="#334155">${esc(r.name)}</text>
      <rect x="${leftW}" y="${y + 2}" width="${wA}" height="10" rx="3" fill="#6366f1"/>
      <text x="${leftW + wA + 6}" y="${y + 11}" font-size="10" font-weight="700" fill="#4f46e5">${r.assigned}</text>
      <rect x="${leftW}" y="${y + 14}" width="${wC}" height="10" rx="3" fill="#10b981"/>
      <text x="${leftW + wC + 6}" y="${y + 22}" font-size="10" font-weight="700" fill="#059669">${r.completed}</text>
    `;
  }).join("");

  document.getElementById("chartWorkload").innerHTML = `
    <svg viewBox="0 0 920 ${h}" width="100%" height="${h}">
      ${bars}
      <g transform="translate(${leftW}, ${h - 16})">
        <rect width="12" height="10" rx="2" fill="#6366f1"/><text x="16" y="9" font-size="11" fill="#475569">Assigned</text>
        <rect x="90" width="12" height="10" rx="2" fill="#10b981"/><text x="106" y="9" font-size="11" fill="#475569">Completed</text>
      </g>
    </svg>`;
}

function renderDeptTable() {
  const rows = store.departments.map(d => {
    const dt = store.tasks.filter(t => getDept(t.assignedTo) === d);
    const comp = dt.filter(t => t.status === "Completed").length;
    const prog = dt.filter(t => t.status === "In Progress").length;
    const over = dt.filter(t => getScheduleHealth(t).label === "Overdue").length;
    const pct = dt.length ? ((comp / dt.length) * 100).toFixed(1) + "%" : "0.0%";
    return `<tr><td><strong>${esc(d)}</strong></td><td class="num">${dt.length}</td><td class="num">${comp}</td><td class="num">${prog}</td><td class="num">${over}</td><td class="num">${pct}</td></tr>`;
  }).join("");
  document.getElementById("deptTable").innerHTML = `
    <thead><tr><th>Department</th><th class="num">Total</th><th class="num">Completed</th><th class="num">In Progress</th><th class="num">Overdue</th><th class="num">Completion</th></tr></thead>
    <tbody>${rows}</tbody>`;
}

function renderEmpMatrix() {
  const rows = store.employees.map(e => {
    const et = store.tasks.filter(t => t.assignedTo === e.name);
    const comp = et.filter(t => t.status === "Completed").length;
    const over = et.filter(t => getScheduleHealth(t).label === "Overdue").length;
    const est = et.reduce((s, t) => s + (Number(t.estHours) || 0), 0);
    const act = et.reduce((s, t) => s + (Number(t.actualHours) || 0), 0);
    const pct = et.length ? ((comp / et.length) * 100).toFixed(0) + "%" : "0%";
    return `<tr>
      <td><strong>${esc(e.name)}</strong><br><span style="color:var(--muted);font-size:11px">${esc(e.role)}</span></td>
      <td>${esc(e.department)}</td>
      <td class="num">${et.length}</td>
      <td class="num">${comp}</td>
      <td class="num">${over}</td>
      <td class="num">${est.toFixed(1)}h</td>
      <td class="num">${act.toFixed(1)}h</td>
      <td class="num">${pct}</td>
    </tr>`;
  }).join("");
  document.getElementById("empMatrixTable").innerHTML = `
    <thead><tr><th>Employee</th><th>Dept</th><th class="num">Assigned</th><th class="num">Done</th><th class="num">Overdue</th><th class="num">Est.</th><th class="num">Actual</th><th class="num">Rate</th></tr></thead>
    <tbody>${rows}</tbody>`;
}

function renderTracker() {
  const q = document.getElementById("searchInput").value.trim().toLowerCase();
  const fStatus = document.getElementById("filterStatus").value;
  const fPrio = document.getElementById("filterPriority").value;
  const fDept = document.getElementById("filterDept").value;
  const fEmp = document.getElementById("filterAssignee").value;

  let list = store.tasks.filter(t => {
    const dept = getDept(t.assignedTo);
    if (fStatus && t.status !== fStatus) return false;
    if (fPrio && t.priority !== fPrio) return false;
    if (fDept && dept !== fDept) return false;
    if (fEmp && t.assignedTo !== fEmp) return false;
    if (q) {
      const hay = `${t.id} ${t.title} ${t.category} ${t.assignedTo} ${dept} ${t.notes}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  list.sort((a, b) => {
    let va = a[sortState.key] ?? "";
    let vb = b[sortState.key] ?? "";
    if (sortState.key === "department") { va = getDept(a.assignedTo); vb = getDept(b.assignedTo); }
    if (typeof va === "number" && typeof vb === "number") return sortState.dir === "asc" ? va - vb : vb - va;
    return sortState.dir === "asc" ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
  });

  const cols = [
    ["id", "ID"], ["title", "Task Title"], ["assignedTo", "Assignee"], ["department", "Dept"],
    ["priority", "Priority"], ["status", "Status"], ["dueDate", "Due Date"],
    ["", "Days Left"], ["estHours", "Est. Hrs"], ["pctComplete", "Progress"], ["", "Health"], ["", "Actions"]
  ];
  const thead = cols.map(([k, label]) =>
    k ? `<th class="sortable" data-sort="${k}">${label}${sortState.key === k ? (sortState.dir === "asc" ? " ▲" : " ▼") : ""}</th>`
      : `<th>${label}</th>`
  ).join("");

  const tbody = list.map(t => {
    const health = getScheduleHealth(t);
    const dept = getDept(t.assignedTo);
    const statusOpts = store.statuses.map(s => `<option value="${esc(s)}" ${t.status === s ? "selected" : ""}>${esc(s)}</option>`).join("");
    return `<tr>
      <td class="nowrap"><strong>${esc(t.id)}</strong></td>
      <td><div><strong>${esc(t.title)}</strong></div><div style="font-size:11px;color:var(--muted)">${esc(t.category)}</div></td>
      <td class="nowrap">${esc(t.assignedTo)}</td>
      <td class="nowrap">${esc(dept)}</td>
      <td><span class="pill ${pillClass(t.priority)}">${esc(t.priority)}</span></td>
      <td><select class="inline-select" data-inline-status="${esc(t.id)}">${statusOpts}</select></td>
      <td class="nowrap">${esc(t.dueDate)}</td>
      <td class="center">${esc(health.daysText)}</td>
      <td class="num">${Number(t.estHours || 0).toFixed(1)}</td>
      <td><div class="progress-track"><div class="progress-fill" style="width:${t.pctComplete || 0}%"></div></div>${t.pctComplete || 0}%</td>
      <td><span class="pill ${health.cls}">${esc(health.label)}</span></td>
      <td style="white-space:nowrap">
        <button class="btn btn-ghost btn-sm" data-edit="${esc(t.id)}">Edit</button>
        <button class="btn btn-danger btn-sm" data-del="${esc(t.id)}">Del</button>
      </td>
    </tr>`;
  }).join("");

  document.getElementById("taskTable").innerHTML = `
    <thead><tr>${thead}</tr></thead>
    <tbody>${tbody || `<tr><td colspan="12" class="center" style="padding:24px;color:var(--muted)">No matching tasks found.</td></tr>`}</tbody>`;
}

function renderTeam() {
  const rows = store.employees.map(e => {
    const openHrs = store.tasks
      .filter(t => t.assignedTo === e.name && t.status !== "Completed" && t.status !== "Cancelled")
      .reduce((s, t) => s + (Number(t.estHours) || 0), 0);
    return `<tr>
      <td><strong>${esc(e.name)}</strong></td>
      <td>${esc(e.role)}</td>
      <td>${esc(e.department)}</td>
      <td class="num">${e.capacity}h</td>
      <td class="num">${openHrs.toFixed(1)}h</td>
      <td class="center"><button class="btn btn-danger btn-sm" data-del-emp="${esc(e.name)}">Remove</button></td>
    </tr>`;
  }).join("");
  document.getElementById("teamTable").innerHTML = `
    <thead><tr><th>Name</th><th>Role</th><th>Department</th><th class="num">Capacity</th><th class="num">Active Load</th><th class="center">Action</th></tr></thead>
    <tbody>${rows}</tbody>`;
}

function openTaskModal(task = null) {
  document.getElementById("modalTitle").textContent = task ? `Edit Task (${task.id})` : "New Task";
  document.getElementById("taskId").value = task ? task.id : "";
  document.getElementById("taskTitle").value = task ? task.title : "";
  document.getElementById("taskCategory").value = task ? task.category : "";
  document.getElementById("taskAssignee").value = task ? task.assignedTo : (store.employees[0]?.name || "");
  document.getElementById("taskPriority").value = task ? task.priority : "Medium";
  document.getElementById("taskStatus").value = task ? task.status : "Not Started";
  document.getElementById("taskStart").value = task ? task.startDate : todayStr();
  document.getElementById("taskDue").value = task ? task.dueDate : todayStr();
  document.getElementById("taskEst").value = task ? task.estHours : 8;
  document.getElementById("taskActual").value = task ? task.actualHours : 0;
  document.getElementById("taskPct").value = task ? task.pctComplete : 0;
  document.getElementById("taskNotes").value = task ? task.notes : "";
  document.getElementById("taskModal").hidden = false;
}

function closeTaskModal() {
  document.getElementById("taskModal").hidden = true;
}

async function saveTask(taskObj) {
  if (staticMode) {
    const idx = store.tasks.findIndex(t => t.id === taskObj.id);
    if (idx >= 0) {
      store.tasks[idx] = taskObj;
    } else {
      if (!taskObj.id) {
        const maxNum = store.tasks.reduce((m, t) => {
          const match = String(t.id).match(/TSK-(\d+)/);
          return match ? Math.max(m, Number(match[1])) : m;
        }, 0);
        taskObj.id = `TSK-${String(maxNum + 1).padStart(3, "0")}`;
      }
      store.tasks.push(taskObj);
    }
    saveLocalStore();
    populateDropdowns();
    renderAll();
    showToast("Task saved");
    return;
  }
  await fetch("/api/tasks", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(taskObj)
  });
  await loadData();
  showToast("Task saved");
}

document.addEventListener("DOMContentLoaded", () => {
  // Tab switching
  document.querySelectorAll(".nav-tab").forEach(btn => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".nav-tab").forEach(b => b.classList.remove("active"));
      document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
      btn.classList.add("active");
      document.getElementById("tab-" + btn.dataset.tab).classList.add("active");
    });
  });

  // Filters
  ["searchInput", "filterStatus", "filterPriority", "filterDept", "filterAssignee"].forEach(id => {
    document.getElementById(id).addEventListener("input", renderTracker);
  });
  document.getElementById("btnClearFilters").addEventListener("click", () => {
    document.getElementById("searchInput").value = "";
    ["filterStatus", "filterPriority", "filterDept", "filterAssignee"].forEach(id => {
      document.getElementById(id).value = "";
    });
    renderTracker();
  });

  // Modal
  document.getElementById("btnNewTask").addEventListener("click", () => openTaskModal(null));
  document.getElementById("btnCloseModal").addEventListener("click", closeTaskModal);
  document.getElementById("btnCancelModal").addEventListener("click", closeTaskModal);
  document.getElementById("taskForm").addEventListener("submit", async e => {
    e.preventDefault();
    const status = document.getElementById("taskStatus").value;
    let pct = Number(document.getElementById("taskPct").value) || 0;
    if (status === "Completed") pct = 100;
    const obj = {
      id: document.getElementById("taskId").value.trim(),
      title: document.getElementById("taskTitle").value.trim(),
      category: document.getElementById("taskCategory").value.trim(),
      assignedTo: document.getElementById("taskAssignee").value,
      priority: document.getElementById("taskPriority").value,
      status,
      startDate: document.getElementById("taskStart").value,
      dueDate: document.getElementById("taskDue").value,
      estHours: Number(document.getElementById("taskEst").value) || 0,
      actualHours: Number(document.getElementById("taskActual").value) || 0,
      pctComplete: pct,
      notes: document.getElementById("taskNotes").value.trim()
    };
    closeTaskModal();
    await saveTask(obj);
  });

  // Table delegation (sort, inline status, edit, delete)
  document.getElementById("taskTable").addEventListener("click", async e => {
    const th = e.target.closest("th[data-sort]");
    if (th) {
      const k = th.dataset.sort;
      sortState.dir = (sortState.key === k && sortState.dir === "asc") ? "desc" : "asc";
      sortState.key = k;
      renderTracker();
      return;
    }
    const editBtn = e.target.closest("[data-edit]");
    if (editBtn) {
      const t = store.tasks.find(x => x.id === editBtn.dataset.edit);
      if (t) openTaskModal(t);
      return;
    }
    const delBtn = e.target.closest("[data-del]");
    if (delBtn) {
      if (staticMode) {
        store.tasks = store.tasks.filter(t => t.id !== delBtn.dataset.del);
        saveLocalStore();
        populateDropdowns();
        renderAll();
      } else {
        await fetch(`/api/tasks?id=${encodeURIComponent(delBtn.dataset.del)}`, { method: "DELETE" });
        await loadData();
      }
      showToast("Task deleted");
    }
  });

  document.getElementById("taskTable").addEventListener("change", async e => {
    const sel = e.target.closest("[data-inline-status]");
    if (!sel) return;
    const t = store.tasks.find(x => x.id === sel.dataset.inlineStatus);
    if (!t) return;
    const updated = { ...t, status: sel.value };
    if (sel.value === "Completed") updated.pctComplete = 100;
    await saveTask(updated);
  });

  // Team form & delete
  document.getElementById("employeeForm").addEventListener("submit", async e => {
    e.preventDefault();
    const emp = {
      name: document.getElementById("empName").value.trim(),
      role: document.getElementById("empRole").value.trim(),
      department: document.getElementById("empDept").value,
      capacity: Number(document.getElementById("empCap").value) || 40
    };
    if (staticMode) {
      const idx = store.employees.findIndex(x => x.name === emp.name);
      if (idx >= 0) store.employees[idx] = emp;
      else store.employees.push(emp);
      saveLocalStore();
      populateDropdowns();
      renderAll();
    } else {
      await fetch("/api/employees", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(emp)
      });
      await loadData();
    }
    e.target.reset();
    showToast("Team member saved");
  });

  document.getElementById("teamTable").addEventListener("click", async e => {
    const btn = e.target.closest("[data-del-emp]");
    if (!btn) return;
    if (staticMode) {
      store.employees = store.employees.filter(x => x.name !== btn.dataset.delEmp);
      saveLocalStore();
      populateDropdowns();
      renderAll();
    } else {
      await fetch(`/api/employees?name=${encodeURIComponent(btn.dataset.delEmp)}`, { method: "DELETE" });
      await loadData();
    }
    showToast("Team member removed");
  });

  const exportLink = document.querySelector('a[href="/api/export-csv"]');
  if (exportLink) {
    exportLink.addEventListener("click", e => {
      if (!staticMode) return;
      e.preventDefault();
      const csvEsc = v => {
        const s = String(v ?? "");
        return (s.includes('"') || s.includes(",") || s.includes("\n")) ? `"${s.replace(/"/g, '""')}"` : s;
      };
      const lines = ["Task ID,Task Title,Category,Assigned To,Department,Priority,Status,Start Date,Due Date,Est. Hours,Actual Hours,% Complete,Notes"];
      store.tasks.forEach(t => {
        lines.push([t.id, t.title, t.category, t.assignedTo, getDept(t.assignedTo), t.priority, t.status, t.startDate, t.dueDate, t.estHours, t.actualHours, `${t.pctComplete}%`, t.notes].map(csvEsc).join(","));
      });
      const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Employee_Task_Tracker.csv";
      a.click();
      URL.revokeObjectURL(url);
    });
  }

  loadData();
});
