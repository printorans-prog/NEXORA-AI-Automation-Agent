// Front-end logic for NEXORA AI.
//   Phase 1: "Run automation"  -> POST /api/clean
//   Phase 2: "Run AI agent"    -> POST /api/agent/run   (plain-English instruction)
// Everything that comes from the file or from the AI is written with textContent
// (never innerHTML), so it cannot inject HTML into the page.

const fileInput = document.getElementById("file");
const runBtn = document.getElementById("run");
const agentBtn = document.getElementById("run-agent");
const instruction = document.getElementById("instruction");
const drop = document.getElementById("drop");
const message = document.getElementById("message");
const agentResults = document.getElementById("agent-results");
const results = document.getElementById("results");

// ---------- small helpers ----------
function showMessage(text, kind) {
  message.textContent = text;
  message.className = "message " + kind;
  message.hidden = false;
}

function cell(tag, text, cls) {
  const el = document.createElement(tag);
  el.textContent = text;
  if (cls) el.className = cls;
  return el;
}

function pill(text, kind) {
  return cell("span", text, "pill " + kind);
}

const fmt = n => Number(n).toLocaleString(undefined, { maximumFractionDigits: 2 });

function updateButtons() {
  const hasFile = fileInput.files.length > 0;
  runBtn.disabled = !hasFile;
  agentBtn.disabled = !(hasFile && instruction.value.trim().length > 0);
}

// ---------- file picking ----------
function pickFile(file) {
  if (!file) return;
  document.getElementById("drop-title").textContent = file.name;
  document.getElementById("drop-sub").textContent = (file.size / 1024).toFixed(1) + " KB - ready";
  message.hidden = true;
  updateButtons();
}

fileInput.addEventListener("change", () => pickFile(fileInput.files[0]));
["dragover", "dragenter"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", e => {
  if (e.dataTransfer.files.length) { fileInput.files = e.dataTransfer.files; pickFile(fileInput.files[0]); }
});

// ---------- instruction box ----------
instruction.addEventListener("input", () => {
  document.getElementById("char-count").textContent = instruction.value.length + " / " + instruction.maxLength;
  updateButtons();
});
document.querySelectorAll(".chip").forEach(chip => chip.addEventListener("click", () => {
  instruction.value = chip.textContent;
  instruction.dispatchEvent(new Event("input"));
}));

// ---------- planner badge (Claude vs mock) ----------
fetch("/api/agent/status").then(r => r.json()).then(s => {
  const badge = document.getElementById("mode-badge");
  badge.textContent = s.mode === "claude" ? "Claude connected (" + s.model + ")" : "Mock mode - no API key";
  badge.title = s.message;
  badge.classList.add(s.mode === "claude" ? "live" : "mock");
}).catch(() => { document.getElementById("mode-badge").textContent = "Status unavailable"; });

// ---------- Phase 1: one-click clean ----------
runBtn.addEventListener("click", async () => {
  const body = new FormData();
  body.append("file", fileInput.files[0]);
  setBusy(runBtn, "Running...", true);
  showMessage("Cleaning your file...", "info");
  agentResults.hidden = true;
  try {
    const res = await fetch("/api/clean", { method: "POST", body });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Request failed");
    render(data);
    message.hidden = true;
  } catch (err) {
    results.hidden = true;
    showMessage(err.message, "error");
  } finally {
    setBusy(runBtn, "Run automation", false);
  }
});

// ---------- Phase 2: AI agent ----------
agentBtn.addEventListener("click", async () => {
  const body = new FormData();
  body.append("file", fileInput.files[0]);
  body.append("instruction", instruction.value.trim());
  setBusy(agentBtn, "Agent working...", true);
  showMessage("The agent is planning and running your instruction...", "info");
  try {
    const res = await fetch("/api/agent/run", { method: "POST", body });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Request failed");
    renderAgent(data);
    if (data.output_file) render(data); else results.hidden = true;
    message.hidden = true;
    agentResults.scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (err) {
    agentResults.hidden = true;
    results.hidden = true;
    showMessage(err.message, "error");
  } finally {
    setBusy(agentBtn, "Run AI agent", false);
  }
});

function setBusy(btn, label, busy) {
  btn.textContent = label;
  if (busy) { btn.disabled = true; } else { updateButtons(); }
}

const STATUS_TEXT = { success: "Success", partial: "Partly done", failed: "Failed", no_plan: "Nothing to run" };
const STEP_NAMES = { load_and_prepare: "Load & prepare file", export_workbook: "Export workbook" };

function setRows(tableId, rows) {
  document.querySelector("#" + tableId + " tbody").replaceChildren(...rows);
}

function renderAgent(d) {
  // --- header: status, planner, warning
  const status = document.getElementById("run-status");
  status.textContent = STATUS_TEXT[d.status] || d.status;
  status.className = "pill " + d.status;
  const p = d.planner;
  document.getElementById("planner-line").textContent =
    "Planner: " + (p.mode === "claude" ? "Claude (" + p.model + ")" : "built-in mock planner") +
    " - planned in " + p.duration_ms + " ms - total run " + d.duration_ms + " ms";
  const warn = document.getElementById("planner-warning");
  warn.hidden = !p.warning;
  if (p.warning) warn.textContent = p.warning;

  // --- plan
  document.getElementById("plan-summary").textContent = d.plan.summary || "";
  const un = document.getElementById("plan-unsupported");
  const unText = d.plan.error || d.plan.unsupported || (d.status === "no_plan" ? "No supported operation was found in this instruction." : "");
  un.hidden = !unText;
  un.textContent = unText;

  setRows("plan-table", d.plan.operations.map(op => {
    const tr = document.createElement("tr");
    const tool = document.createElement("td");
    tool.append(cell("code", op.tool || "(none)"));
    if (op.reason) tool.append(cell("span", op.reason, "reason"));
    const args = Object.keys(op.args || {}).length ? JSON.stringify(op.args) : "-";
    const verdict = document.createElement("td");
    verdict.append(pill(op.status, op.status));
    if (op.status === "rejected") verdict.append(cell("span", op.message, "reason"));
    tr.append(cell("td", op.index), tool, cell("td", args), verdict);
    return tr;
  }));
  document.getElementById("raw-plan").textContent = JSON.stringify(d.plan.raw, null, 2);

  // --- execution
  setRows("exec-table", d.execution.map(step => {
    const tr = document.createElement("tr");
    if (step.system) tr.className = "sys";
    const name = document.createElement("td");
    name.append(step.system ? document.createTextNode(STEP_NAMES[step.tool] || step.tool) : cell("code", step.tool));
    tr.append(cell("td", step.system ? "-" : step.index), name,
              (() => { const td = document.createElement("td"); td.append(pill(step.status, step.status)); return td; })(),
              cell("td", step.duration_ms + " ms", "num"), cell("td", step.message));
    return tr;
  }));

  renderSummaries(d.summaries || []);
  agentResults.hidden = false;
}

function renderSummaries(list) {
  document.getElementById("summaries").replaceChildren(...list.map(s => {
    const card = document.createElement("div");
    card.className = "card";
    card.append(cell("h2", "3. Result: " + s.title));
    const table = document.createElement("table");
    const head = document.createElement("tr");
    s.headers.forEach(h => head.append(cell("th", h, h === "Share" || h.startsWith("Total") || h === "Rows" ? "num" : "")));
    if (s.kind === "group") head.append(cell("th", ""));
    const thead = document.createElement("thead");
    thead.append(head);
    const body = document.createElement("tbody");

    if (s.kind === "overall") {
      s.rows.forEach(([label, value]) => {
        const tr = document.createElement("tr");
        tr.append(cell("td", label), cell("td", fmt(value), "num"));
        body.append(tr);
      });
    } else {
      const addRow = (row, cls) => {
        const [label, total, count, share] = row;
        const tr = document.createElement("tr");
        if (cls) tr.className = cls;
        const bar = document.createElement("td");
        const track = document.createElement("div");
        track.className = "bar";
        const fill = document.createElement("i");
        fill.style.width = Math.max(0, Math.min(100, Number(share) * 100)) + "%";
        track.append(fill);
        bar.append(track);
        tr.append(cell("td", label), cell("td", fmt(total), "num"), cell("td", fmt(count), "num"),
                  cell("td", (Number(share) * 100).toFixed(1) + "%", "num"), cls ? cell("td", "") : bar);
        body.append(tr);
      };
      s.rows.forEach(r => addRow(r));
      if (s.other) addRow(s.other);
      addRow(s.total, "total");
    }
    table.append(thead, body);
    const wrap = document.createElement("div");
    wrap.className = "scroll";
    wrap.append(table);
    card.append(wrap);
    s.notes.forEach(n => card.append(cell("p", n, "notes")));
    return card;
  }));
}

// ---------- shared results (stats, log, preview, download) ----------
function render(d) {
  const s = d.stats;
  const cards = [
    [s.rows_in, "Rows in"], [s.rows_out, "Rows out"],
    [s.duplicates_removed, "Duplicates removed"], [s.empty_rows_removed, "Empty rows removed"],
    [s.missing_filled, "Missing values filled"], [s.fixes_total, "Total fixes"],
  ];
  document.getElementById("stats").replaceChildren(...cards.map(([n, label]) => {
    const div = document.createElement("div");
    div.className = "stat";
    div.append(cell("b", n), cell("span", label));
    return div;
  }));

  const logRows = d.log.length ? d.log : [{ step: "Nothing to fix", detail: "File was already clean", count: 0 }];
  document.querySelector("#log-table tbody").replaceChildren(...logRows.map(item => {
    const tr = document.createElement("tr");
    tr.append(cell("td", item.step), cell("td", item.detail), cell("td", item.count, "num"));
    return tr;
  }));

  const head = document.querySelector("#preview-table thead");
  const hr = document.createElement("tr");
  d.preview_columns.forEach(c => hr.append(cell("th", c)));
  head.replaceChildren(hr);
  document.querySelector("#preview-table tbody").replaceChildren(...d.preview_rows.map(row => {
    const tr = document.createElement("tr");
    row.forEach(v => tr.append(cell("td", v)));
    return tr;
  }));

  document.getElementById("download").href = d.download_url;
  results.hidden = false;
}
