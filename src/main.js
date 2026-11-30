import "./style.css";
import { todayIso, inclusiveDays, formatCn } from "./lib/dates.js";
import { applyDatesToReason, buildReason } from "./lib/reason.js";
import { review, exportableRows, formatHours, groupByReason, parseHours, roundHours } from "./lib/validate.js";
import { parseWorkbook } from "./lib/parseSheet.js";
import { buildXls } from "./lib/xls.js";
import { buildDocx, letterLines } from "./lib/docx.js";
import { sampleRows } from "./lib/sample.js";
import JSZip from "jszip";

const ORG_KEY = "zyh-hours-org";
const DEFAULT_ORG = {
  name: "中原工学院青总软件学院支队",
  admin: "吴奇正",
  phone: "13373944688",
  region: "河南省郑州市中原区",
  date: todayIso(),
};

const state = {
  rows: [],
  review: review([]),
  allowExport: false,
};

const $ = (id) => document.getElementById(id);

function loadOrg() {
  try {
    const saved = JSON.parse(localStorage.getItem(ORG_KEY) || "null");
    return { ...DEFAULT_ORG, ...(saved || {}), date: saved?.date || todayIso() };
  } catch {
    return { ...DEFAULT_ORG };
  }
}

function saveOrg() {
  const org = currentOrg();
  localStorage.setItem(ORG_KEY, JSON.stringify(org));
  renderLetter();
}

function currentOrg() {
  return {
    name: $("orgName").value.trim(),
    admin: $("orgAdmin").value.trim(),
    phone: $("orgPhone").value.trim(),
    region: $("orgRegion").value.trim(),
    date: $("orgDate").value,
  };
}

function blankRow() {
  return {
    name: "",
    volunteerId: "",
    numericId: false,
    hours: "",
    start: "",
    end: "",
    place: "",
    content: "",
    reason: "",
    reasonMode: "auto",
    checked: false,
  };
}

function selectedRows() {
  const picked = state.rows.filter((row) => row.checked);
  return picked.length ? picked : state.rows;
}

function download(bytes, filename, mime) {
  const blob = new Blob([bytes], { type: mime });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}

function shortLabel(reason, index) {
  const text = String(reason || "")
    .replace(/^\d{4}年\d{1,2}月\d{1,2}日(至\d{4}年\d{1,2}月\d{1,2}日)?/, "")
    .replace(/[\\/:*?"<>|\s]/g, "")
    .slice(0, 16);
  return `${index + 1}-${text || "活动"}`;
}

function statusText(row, issues) {
  const hours = parseHours(row.hours);
  const dates = row.start && row.end ? { start: row.start, end: row.end } : null;
  const parsedHours = hours && !Number.isNaN(hours) ? roundHours(hours) : null;
  let summary = "";
  if (parsedHours && dates) {
    const days = inclusiveDays(dates.start, dates.end);
    if (days) summary = `日均 ${(parsedHours / days).toFixed(2)} 小时，最多 ${formatHours(days * 8)} 小时`;
  }
  const error = issues.find((item) => item.level === "error");
  const warn = issues.find((item) => item.level === "warn");
  if (error) return { cls: "bad", text: error.text };
  if (warn) return { cls: "mid", text: warn.text };
  return { cls: "ok", text: summary || "可以通过" };
}

function render() {
  state.review = review(state.rows);
  renderStats();
  renderIssues();
  renderRows();
  renderLetter();
  $("empty").hidden = state.rows.length > 0;
  $("batchHint").textContent = selectedRows().length === state.rows.length ? `未勾选时写入全部 ${state.rows.length} 行` : `写入勾选的 ${selectedRows().length} 行`;
}

function renderStats() {
  const { records, people, hours, errors, warnings } = state.review.summary;
  const cards = [
    ["记录", records, ""],
    ["志愿者", people, ""],
    ["总时长", formatHours(hours) || "0", ""],
    ["错误", errors, errors ? "error" : ""],
    ["提醒", warnings, warnings ? "warn" : ""],
  ];
  $("stats").innerHTML = cards
    .map(([label, value, cls]) => `<div class="stat ${cls}"><strong>${value}</strong><span>${label}</span></div>`)
    .join("");
}

function renderIssues() {
  const box = $("issues");
  box.innerHTML = "";
  const items = [];
  state.review.issues.forEach((list, index) => {
    list.forEach((item) => items.push({ index, item }));
  });
  items.slice(0, 8).forEach(({ index, item }) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = `issue${item.level === "warn" ? " warn" : ""}`;
    button.textContent = `第 ${index + 1} 行 ${state.rows[index].name || ""}：${item.text}`;
    button.addEventListener("click", () => {
      const row = document.querySelector(`tr[data-i="${index}"]`);
      row?.scrollIntoView({ block: "center", behavior: "smooth" });
      row?.querySelector("input, textarea")?.focus();
    });
    box.appendChild(button);
  });
  if (items.length > 8) {
    const more = document.createElement("p");
    more.className = "hint";
    more.textContent = `还有 ${items.length - 8} 条，勾选「只看有问题的行」后在表格里改。`;
    box.appendChild(more);
  }
}

function renderRows() {
  const body = $("rows");
  const only = $("problemsOnly").checked;
  body.innerHTML = "";
  state.rows.forEach((row, index) => {
    const issues = state.review.issues[index];
    const hasError = issues.some((item) => item.level === "error");
    const hasWarn = issues.some((item) => item.level === "warn");
    if (only && !hasError && !hasWarn) return;
    const tr = document.createElement("tr");
    tr.dataset.i = String(index);
    tr.className = hasError ? "row-error" : hasWarn ? "row-warn" : "";
    const status = statusText(row, issues);
    tr.innerHTML = `
      <td><input type="checkbox" data-k="checked" ${row.checked ? "checked" : ""} aria-label="选择第 ${index + 1} 行" /></td>
      <td>${index + 1}</td>
      <td><input class="name" data-k="name" value="${escapeAttr(row.name)}" /></td>
      <td><input class="id" data-k="volunteerId" value="${escapeAttr(row.volunteerId)}" /></td>
      <td><input class="hours" data-k="hours" inputmode="decimal" value="${escapeAttr(row.hours)}" /></td>
      <td><input class="date" data-k="start" type="date" value="${escapeAttr(row.start)}" /></td>
      <td><input class="date" data-k="end" type="date" value="${escapeAttr(row.end)}" /></td>
      <td><textarea data-k="reason">${escapeText(shownReason(row))}</textarea></td>
      <td class="status"><div class="${status.cls}">${escapeText(status.text)}</div></td>
      <td><button type="button" class="ghost icon-btn" data-k="delete">删除</button></td>`;
    body.appendChild(tr);
  });
}

function shownReason(row) {
  if (row.reasonMode === "auto") return buildReason(row) || row.reason || "";
  return row.reason || "";
}

function escapeAttr(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;");
}

function escapeText(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;");
}

function renderLetter() {
  const box = $("letter");
  const note = $("exportNote");
  const { errors } = state.review.summary;
  if (!state.rows.length) {
    box.hidden = true;
    note.textContent = "";
    return;
  }
  const org = currentOrg();
  const rows = exportableRows(state.rows);
  box.hidden = false;
  box.textContent = letterLines(org, rows).join("\n");
  const missing = ["name", "admin", "phone", "region", "date"].filter((key) => !org[key]);
  if (errors && !state.allowExport) {
    note.textContent = `还有 ${errors} 行错误。改完再下载，志愿汇才不容易退回。若仍要下载，再点一次同一个按钮。`;
  } else if (missing.length) {
    note.textContent = "担保书还差组织名称、管理员、电话、省市区或日期。导入表可以先下。";
  } else if (state.review.summary.warnings) {
    note.textContent = `有 ${state.review.summary.warnings} 行提醒。导入表可以下载，卡在 8 小时边上的建议先改日期或时长。`;
  } else {
    note.textContent = "当前没有错误。下载的两份文件使用同一批人数和总时长。";
  }
}

function updateRowFromInput(index, key, target) {
  const row = state.rows[index];
  if (!row) return;
  if (key === "checked") {
    row.checked = target.checked;
    $("batchHint").textContent = selectedRows().length === state.rows.length ? `未勾选时写入全部 ${state.rows.length} 行` : `写入勾选的 ${selectedRows().length} 行`;
    return;
  }
  if (key === "delete") return;
  const value = target.value;
  if (key === "volunteerId") row.numericId = false;
  row[key] = value;
  if ((key === "start" || key === "end") && row.start && row.end) {
    const base = row.reasonMode === "auto" ? buildReason(row) || row.reason : row.reason;
    row.reason = applyDatesToReason(base, row.start, row.end);
    row.reasonMode = "custom";
    const area = document.querySelector(`tr[data-i="${index}"] textarea`);
    if (area && document.activeElement !== area) area.value = row.reason;
  }
  if (key === "reason") row.reasonMode = "custom";
  state.allowExport = false;
  state.review = review(state.rows);
  const issues = state.review.issues[index];
  const tr = document.querySelector(`tr[data-i="${index}"]`);
  if (tr) {
    const hasError = issues.some((item) => item.level === "error");
    const hasWarn = issues.some((item) => item.level === "warn");
    tr.className = hasError ? "row-error" : hasWarn ? "row-warn" : "";
    const status = statusText(row, issues);
    const cell = tr.querySelector(".status div");
    cell.className = status.cls;
    cell.textContent = status.text;
  }
  renderStats();
  renderIssues();
  renderLetter();
}

function orgReady() {
  const org = currentOrg();
  return ["name", "admin", "phone", "region", "date"].every((key) => org[key]);
}

function guardExport() {
  const errors = state.review.summary.errors;
  if (errors && !state.allowExport) {
    state.allowExport = true;
    renderLetter();
    return false;
  }
  state.allowExport = false;
  return true;
}

async function saveXls(rows, filename) {
  const prepared = exportableRows(rows);
  download(buildXls(prepared), filename, "application/vnd.ms-excel");
}

async function saveDocx(rows, filename) {
  if (!orgReady()) {
    $("exportNote").textContent = "请先补全担保组织资料和日期，再下载担保书。";
    $("orgName").focus();
    return false;
  }
  const bytes = await buildDocx(currentOrg(), exportableRows(rows));
  download(bytes, filename, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  return true;
}

function bind() {
  const org = loadOrg();
  $("orgName").value = org.name;
  $("orgAdmin").value = org.admin;
  $("orgPhone").value = org.phone;
  $("orgRegion").value = org.region;
  $("orgDate").value = org.date;
  ["orgName", "orgAdmin", "orgPhone", "orgRegion", "orgDate"].forEach((id) => {
    $(id).addEventListener("change", saveOrg);
    $(id).addEventListener("input", saveOrg);
  });

  $("file").addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    const parsed = parseWorkbook(await file.arrayBuffer());
    $("importError").hidden = !parsed.error;
    $("importError").textContent = parsed.error || "";
    if (parsed.rows.length) {
      state.rows = parsed.rows.map((row) => ({ ...blankRow(), ...row }));
      state.allowExport = false;
      render();
    }
  });

  $("sample").addEventListener("click", () => {
    state.rows = sampleRows().map((row) => ({ ...blankRow(), ...row }));
    state.allowExport = false;
    $("importError").hidden = true;
    render();
  });

  $("clear").addEventListener("click", () => {
    state.rows = [];
    state.allowExport = false;
    render();
  });

  $("addRow").addEventListener("click", () => {
    state.rows.push(blankRow());
    render();
  });

  $("problemsOnly").addEventListener("change", renderRows);
  $("checkAll").addEventListener("change", () => {
    const on = $("checkAll").checked;
    state.rows.forEach((row) => {
      row.checked = on;
    });
    render();
  });

  $("rows").addEventListener("input", (event) => {
    const key = event.target.dataset.k;
    const tr = event.target.closest("tr");
    if (!key || !tr || key === "checked") return;
    updateRowFromInput(Number(tr.dataset.i), key, event.target);
  });
  $("rows").addEventListener("change", (event) => {
    const key = event.target.dataset.k;
    const tr = event.target.closest("tr");
    if (!key || !tr) return;
    updateRowFromInput(Number(tr.dataset.i), key, event.target);
  });
  $("rows").addEventListener("click", (event) => {
    const button = event.target.closest("button[data-k='delete']");
    const tr = button?.closest("tr");
    if (!tr) return;
    state.rows.splice(Number(tr.dataset.i), 1);
    state.allowExport = false;
    render();
  });

  $("applyBatch").addEventListener("click", () => {
    const start = $("batchStart").value;
    const end = $("batchEnd").value;
    const place = $("batchPlace").value.trim();
    const content = $("batchContent").value.trim();
    if (!start && !end && !place && !content) {
      $("batchHint").textContent = "先填日期，或同时填服务对象和具体内容。";
      return;
    }
    selectedRows().forEach((row) => {
      if (start) row.start = start;
      if (end) row.end = end;
      if (place) row.place = place;
      if (content) row.content = content;
      if (place && content && row.start && row.end) {
        row.reason = buildReason(row);
        row.reasonMode = "auto";
      } else if (row.start && row.end) {
        const base = row.reasonMode === "auto" ? buildReason(row) || row.reason : row.reason;
        row.reason = applyDatesToReason(base, row.start, row.end);
        row.reasonMode = "custom";
      }
    });
    state.allowExport = false;
    render();
  });

  $("saveXls").addEventListener("click", () => {
    if (!state.rows.length || !guardExport()) return;
    saveXls(state.rows, "志愿者荣誉时数导入表.xls");
  });
  $("saveDocx").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    await saveDocx(state.rows, "组织添加荣誉时数担保书.docx");
  });
  $("saveBoth").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    await saveXls(state.rows, "志愿者荣誉时数导入表.xls");
    await saveDocx(state.rows, "组织添加荣誉时数担保书.docx");
  });
  $("saveSplit").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    const groups = groupByReason(state.rows);
    if (groups.length < 2) {
      $("exportNote").textContent = "当前只有一种补录原因，不用拆开。";
      return;
    }
    if (!orgReady()) {
      $("exportNote").textContent = "拆开下载里包含每份活动的担保书，请先补全组织资料。";
      return;
    }
    const zip = new JSZip();
    const org = currentOrg();
    for (let i = 0; i < groups.length; i += 1) {
      const label = shortLabel(groups[i].reason, i);
      const raw = groups[i].rows.map((row) => state.rows[row.index]);
      zip.file(`${label}-导入表.xls`, buildXls(exportableRows(raw)));
      zip.file(`${label}-担保书.docx`, await buildDocx(org, exportableRows(raw)));
    }
    download(await zip.generateAsync({ type: "uint8array" }), "按活动拆分的导入表和担保书.zip", "application/zip");
  });
}

bind();
render();
