import "./style.css";
import { todayIso, inclusiveDays, formatCn } from "./lib/dates.js";
import { applyDatesToReason, buildReason, exportedReason } from "./lib/reason.js";
import { review, exportableRows, formatHours, groupByReason, parseHours, roundHours, ISSUE_KINDS } from "./lib/validate.js";
import { parseRoster, parseWorkbook } from "./lib/parseSheet.js";
import { rosterNewcomers } from "./lib/roster.js";
import * as XLSX from "xlsx";
import { buildXls } from "./lib/xls.js";
import { buildDocx, letterLines } from "./lib/docx.js";
import { sampleRoster, sampleRows } from "./lib/sample.js";
import { bindLedger } from "./ledgerPage.js";
import { adoptRecoveryHash, canRegister, currentEmail, pullDocs, pushDraft, pushLedger, pushOrg, pushRoster, sendPasswordReset, signIn, signOut, signUp, updatePassword } from "./lib/cloud.js";
import { bindBoard } from "./boardPage.js";
import { bindOrg } from "./orgPage.js";
import JSZip from "jszip";

const ORG_KEY = "zyh-hours-org";
const REMEMBER_KEY = "zyh-login-email";
const ROSTER_KEY = "zyh-roster";
const GUEST_ROSTER_KEY = "zyh-guest-roster";
const GUEST_DRAFT_KEY = "zyh-guest-draft";
const DEFAULT_ORG = {
  name: "中原工学院青总软件学院支队",
  admin: "",
  phone: "",
  region: "河南省郑州市中原区",
  date: todayIso(),
};

const OFFICE_CONTACT = {
  admin: "吴奇正",
  phone: "13373944688",
};

const state = {
  rows: [],
  roster: [],
  rosterSource: "",
  sheetSource: "",
  review: review([]),
  allowExport: false,
};

let cloudOn = false;
let officeEmail = "";
let suppressCloud = false;
let draftTimer = 0;
let orgTimer = 0;
let authMode = "login";
let resettingPassword = false;
let currentView = "review";
let returnView = "review";

const $ = (id) => document.getElementById(id);

function loadOrg() {
  let saved = null;
  try {
    saved = JSON.parse(localStorage.getItem(ORG_KEY) || "null");
  } catch {
    saved = null;
  }
  const org = {
    name: saved?.name || DEFAULT_ORG.name,
    admin: saved?.admin || "",
    phone: saved?.phone || "",
    region: saved?.region || DEFAULT_ORG.region,
    date: saved?.date || todayIso(),
  };
  if (!cloudOn && org.admin === OFFICE_CONTACT.admin && org.phone === OFFICE_CONTACT.phone) {
    org.admin = "";
    org.phone = "";
    localStorage.setItem(ORG_KEY, JSON.stringify(org));
  }
  return org;
}

function hideOfficeContact() {
  if ($("orgAdmin").value.trim() !== OFFICE_CONTACT.admin || $("orgPhone").value.trim() !== OFFICE_CONTACT.phone) return;
  suppressCloud = true;
  $("orgAdmin").value = "";
  $("orgPhone").value = "";
  localStorage.setItem(ORG_KEY, JSON.stringify(currentOrg()));
  renderLetter();
  suppressCloud = false;
}

function saveOrg() {
  const org = currentOrg();
  localStorage.setItem(ORG_KEY, JSON.stringify(org));
  renderLetter();
  if (!cloudOn || suppressCloud) return;
  clearTimeout(orgTimer);
  orgTimer = setTimeout(() => {
    pushOrg(currentOrg()).catch(showCloudError);
  }, 600);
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
  const errors = issues.filter((item) => item.level === "error");
  const warns = issues.filter((item) => item.level === "warn");
  if (errors.length) return { cls: "bad", text: errors.map((item) => item.text).join("；") };
  if (warns.length) return { cls: "mid", text: warns.map((item) => item.text).join("；") };
  return { cls: "ok", text: summary || "可以通过" };
}

function selectedKind() {
  return $("issueKind")?.value || "";
}

function matchingIssues(issues) {
  const kind = selectedKind();
  return kind ? issues.filter((item) => item.kind === kind) : issues;
}

function rowVisible(issues) {
  const matched = matchingIssues(issues);
  if (selectedKind()) return matched.length > 0;
  if ($("problemsOnly").checked) return issues.some((item) => item.level === "error" || item.level === "warn");
  return true;
}

function render() {
  state.review = review(state.rows, state.roster);
  renderStats();
  renderKindFilter();
  renderIssues();
  renderRows();
  renderLetter();
  renderRosterStatus();
  renderMissingAction();
  $("empty").hidden = state.rows.length > 0;
  $("batchHint").textContent = selectedRows().length === state.rows.length ? `未勾选时写入全部 ${state.rows.length} 行` : `写入勾选的 ${selectedRows().length} 行`;
  scheduleDraft();
}

function renderKindFilter() {
  const select = $("issueKind");
  if (!select) return;
  const counts = new Map();
  state.review.issues.forEach((list) => {
    const seen = new Set();
    list.forEach((item) => {
      if (!item.kind || seen.has(item.kind)) return;
      seen.add(item.kind);
      counts.set(item.kind, (counts.get(item.kind) || 0) + 1);
    });
  });
  const current = select.value;
  select.replaceChildren();
  const all = document.createElement("option");
  all.value = "";
  all.textContent = "全部问题";
  select.appendChild(all);
  ISSUE_KINDS.forEach((kind) => {
    const count = counts.get(kind.id) || 0;
    if (!count) return;
    const option = document.createElement("option");
    option.value = kind.id;
    option.textContent = `${kind.label}（${count} 行）`;
    select.appendChild(option);
  });
  select.value = [...select.options].some((option) => option.value === current) ? current : "";
}

function renderMissingAction() {
  const button = $("addMissing");
  if (!button) return;
  if (state.rosterSource !== "file") {
    button.disabled = true;
    button.textContent = "把都不在名单的同学加入名单";
    return;
  }
  const count = rosterNewcomers(state.rows, state.roster).length;
  button.disabled = count === 0;
  button.textContent = count ? `把 ${count} 位都不在名单的同学加入名单` : "没有可加入名单的新同学";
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
    matchingIssues(list).forEach((item) => items.push({ index, item }));
  });
  items.sort((left, right) => Number(isRosterIssue(right.item)) - Number(isRosterIssue(left.item)));
  items.slice(0, 8).forEach(({ index, item }) => {
    const line = document.createElement("div");
    line.className = "issue-line";
    const button = document.createElement("button");
    button.type = "button";
    button.className = `issue${item.level === "warn" ? " warn" : ""}`;
    button.textContent = `第 ${index + 1} 行 ${state.rows[index].name || ""}：${item.text}`;
    button.addEventListener("click", () => {
      const row = document.querySelector(`tr[data-i="${index}"]`);
      row?.scrollIntoView({ block: "center", behavior: "smooth" });
      row?.querySelector("input, textarea")?.focus();
    });
    line.appendChild(button);
    appendFixes(line, index, [item]);
    box.appendChild(line);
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
  body.innerHTML = "";
  state.rows.forEach((row, index) => {
    const issues = state.review.issues[index];
    const hasError = issues.some((item) => item.level === "error");
    const hasWarn = issues.some((item) => item.level === "warn");
    if (!rowVisible(issues)) return;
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
      <td class="status"></td>
      <td><button type="button" class="ghost icon-btn" data-k="delete">删除</button></td>`;
    paintStatus(tr.querySelector(".status"), index);
    body.appendChild(tr);
  });
}

function isRosterIssue(item) {
  return /组织名单|身份证号|志愿汇名单|名单里|名单上/.test(item.text);
}

function paintStatus(cell, index) {
  const issues = state.review.issues[index] || [];
  const status = statusText(state.rows[index], issues);
  cell.innerHTML = "";
  const text = document.createElement("div");
  text.className = status.cls;
  text.textContent = status.text;
  cell.appendChild(text);
  appendFixes(cell, index, issues);
}

function appendFixes(parent, index, issues) {
  const seen = new Set();
  issues.forEach((item) => {
    (item.fixes || []).forEach((fix) => {
      const key = `${fix.label}|${fix.name || ""}|${fix.volunteerId || ""}`;
      if (seen.has(key)) return;
      seen.add(key);
      const button = document.createElement("button");
      button.type = "button";
      button.className = "ghost icon-btn fix";
      button.textContent = fix.label;
      button.addEventListener("click", (event) => {
        event.stopPropagation();
        applyFix(index, fix);
      });
      parent.appendChild(button);
    });
  });
}

function applyFix(index, fix) {
  const row = state.rows[index];
  if (!row) return;
  if (fix.addToRoster) {
    addPeopleToRoster([{ name: String(row.name || "").trim(), volunteerId: String(row.volunteerId || "").trim() }]);
    return;
  }
  if (fix.name) row.name = fix.name;
  if (fix.volunteerId) {
    row.volunteerId = fix.volunteerId;
    row.numericId = false;
  }
  state.allowExport = false;
  render();
}

function addPeopleToRoster(people) {
  const incoming = rosterNewcomers(people, state.rosterSource === "file" ? state.roster : []);
  const note = $("reviewActionNote");
  if (state.rosterSource !== "file") {
    note.textContent = "请先导入志愿汇组织名单。只有姓名和志愿者编号都不在这份名单里，才能加入。";
    return;
  }
  if (!incoming.length) {
    note.textContent = "这几位不能直接加入名单。姓名对不上、编号对不上，或姓名写法接近已有同学的，请到志愿汇查询。";
    return;
  }
  const merged = unionPeople(state.roster, incoming);
  saveRoster(merged);
  note.textContent = `已把 ${incoming.length} 位姓名和编号都不在名单里的同学加入名单。其余对不上的，请到志愿汇查询后再改。`;
}

function exportProblemRows() {
  const note = $("reviewActionNote");
  const kind = selectedKind();
  const kindLabel = ISSUE_KINDS.find((item) => item.id === kind)?.label || "全部问题";
  const body = [];
  state.rows.forEach((row, index) => {
    const issues = matchingIssues(state.review.issues[index] || []).filter((item) => item.level === "error" || item.level === "warn");
    if (!issues.length) return;
    body.push([
      index + 1,
      row.name || "",
      row.volunteerId || "",
      row.hours ?? "",
      row.start || "",
      row.end || "",
      shownReason(row),
      issues.map((item) => ISSUE_KINDS.find((kindItem) => kindItem.id === item.kind)?.label || "其他").join("；"),
      issues.map((item) => item.text).join("；"),
    ]);
  });
  if (!body.length) {
    note.textContent = kind ? `当前「${kindLabel}」没有可导出的行。` : "当前没有有问题的行。";
    return;
  }
  const header = ["序号", "姓名", "志愿者编号", "时长", "开始", "结束", "补录原因", "问题分类", "问题情况"];
  const sheet = XLSX.utils.aoa_to_sheet([header, ...body]);
  body.forEach((line, index) => {
    const cell = XLSX.utils.encode_cell({ r: index + 1, c: 2 });
    sheet[cell] = { t: "s", v: String(line[2] ?? "") };
  });
  sheet["!cols"] = header.map((title, index) => ({ wch: index >= 6 ? 36 : Math.max(title.length * 2, 12) }));
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, "有问题的同学");
  download(
    XLSX.write(book, { type: "array", bookType: "xlsx" }),
    "有问题的同学.xlsx",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  );
  note.textContent = `已导出 ${body.length} 行，分类是「${kindLabel}」。志愿者编号按文本保存。`;
}

function renderRosterStatus() {
  const status = $("rosterStatus");
  if (!status) return;
  if (state.rosterSource === "file") {
    status.textContent = `已载入志愿汇名单 ${state.roster.length} 人。姓名和编号按这份名单核对。`;
  } else if (state.rosterSource === "sample") {
    status.textContent = `正在用 ${state.roster.length} 人的示例名单。正式审核前请导入志愿汇导出的全体成员表。`;
  } else {
    status.textContent = "还没有组织名单。导入后才能查出写错编号、填成身份证号，以及没加入组织的同学。";
  }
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
  if (state.sheetSource !== "sample") state.sheetSource = "file";
  state.allowExport = false;
  scheduleDraft();
  state.review = review(state.rows, state.roster);
  const issues = state.review.issues[index];
  const tr = document.querySelector(`tr[data-i="${index}"]`);
  if (tr) {
    const hasError = issues.some((item) => item.level === "error");
    const hasWarn = issues.some((item) => item.level === "warn");
    tr.className = hasError ? "row-error" : hasWarn ? "row-warn" : "";
    paintStatus(tr.querySelector(".status"), index);
  }
  renderStats();
  renderKindFilter();
  renderIssues();
  renderLetter();
  renderMissingAction();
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
      state.sheetSource = "file";
      state.allowExport = false;
      render();
    }
  });

  $("sample").addEventListener("click", () => {
    state.rows = sampleRows().map((row) => ({ ...blankRow(), ...row }));
    state.sheetSource = "sample";
    if (state.rosterSource !== "file") {
      state.roster = sampleRoster();
      state.rosterSource = "sample";
    }
    state.allowExport = false;
    $("importError").hidden = true;
    render();
  });

  $("rosterFile").addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    const parsed = parseRoster(await file.arrayBuffer());
    $("rosterError").hidden = !parsed.error;
    $("rosterError").textContent = parsed.error || "";
    if (parsed.people.length) {
      const incoming = parsed.people.map((person) => ({ name: person.name, volunteerId: person.volunteerId }));
      if (cloudOn) {
        pushRoster(incoming).then((people) => applyRoster(people)).catch(showCloudError);
      } else {
        applyRoster(unionPeople(state.rosterSource === "file" ? state.roster : [], incoming));
      }
      state.allowExport = false;
    }
  });

  $("clearRoster").addEventListener("click", () => {
    clearSavedRoster();
    $("rosterError").hidden = true;
  });

  $("clear").addEventListener("click", () => {
    const wasFile = state.sheetSource === "file";
    state.rows = [];
    state.sheetSource = wasFile ? "file" : "";
    state.allowExport = false;
    render();
  });

  $("addRow").addEventListener("click", () => {
    state.rows.push(blankRow());
    if (state.sheetSource !== "sample") state.sheetSource = "file";
    render();
  });

  $("problemsOnly").addEventListener("change", () => {
    renderIssues();
    renderRows();
  });
  $("issueKind").addEventListener("change", () => {
    renderIssues();
    renderRows();
  });
  $("exportProblems").addEventListener("click", exportProblemRows);
  $("addMissing").addEventListener("click", () => {
    addPeopleToRoster(state.rows);
  });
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
    noteLedger(ledger.rememberRows(rowsForLedger(state.rows), { letterDate: $("orgDate").value }));
  });
  $("saveDocx").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    await saveDocx(state.rows, "组织添加荣誉时数担保书.docx");
  });
  $("saveBoth").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    await saveXls(state.rows, "志愿者荣誉时数导入表.xls");
    await saveDocx(state.rows, "组织添加荣誉时数担保书.docx");
    noteLedger(ledger.rememberRows(rowsForLedger(state.rows), { letterDate: $("orgDate").value }));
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
    noteLedger(ledger.rememberRows(rowsForLedger(state.rows), { letterDate: $("orgDate").value }));
  });
  $("ledgerLetterDate").value = $("orgDate").value;
  $("orgDate").addEventListener("change", () => {
    if (!$("ledgerLetterDate").dataset.touched) $("ledgerLetterDate").value = $("orgDate").value;
  });
  $("ledgerLetterDate").addEventListener("input", () => {
    $("ledgerLetterDate").dataset.touched = "1";
  });
  $("ledgerPhoto").addEventListener("change", () => {
    const file = $("ledgerPhoto").files?.[0];
    $("ledgerPhotoName").textContent = file ? `已选 ${file.name}。点「加入台账」时一起保存，不选也可以。` : "";
  });
  $("rememberLedger").addEventListener("click", async () => {
    if (!state.rows.length || !guardExport()) return;
    const file = $("ledgerPhoto").files?.[0];
    let photo = "";
    if (file) {
      try {
        photo = await ledger.compressPhoto(file);
      } catch (error) {
        $("exportNote").textContent = error.message || "这张照片没有加上。";
        return;
      }
    }
    noteLedger(ledger.rememberRows(rowsForLedger(state.rows), {
      label: "加入台账",
      photo,
      letterDate: $("ledgerLetterDate").value || $("orgDate").value,
    }));
    if (photo) {
      $("ledgerPhoto").value = "";
      $("ledgerPhotoName").textContent = "";
    }
  });
}

function rowsForLedger(rows) {
  return rows.map((row) => ({
    name: row.name,
    volunteerId: row.volunteerId,
    numericId: row.numericId,
    hours: row.hours,
    reason: exportedReason(row),
    start: row.start,
    end: row.end,
  }));
}

function noteLedger(text) {
  if (!text) return;
  const note = $("exportNote");
  note.textContent = note.textContent ? `${note.textContent} ${text}` : text;
}

function unionPeople(base, extra) {
  const byId = new Map();
  base.forEach((person) => byId.set(person.volunteerId, { name: person.name, volunteerId: person.volunteerId }));
  extra.forEach((person) => byId.set(person.volunteerId, { name: person.name, volunteerId: person.volunteerId }));
  return [...byId.values()];
}

function loadRoster() {
  localStorage.removeItem(ROSTER_KEY);
  try {
    const saved = JSON.parse(localStorage.getItem(GUEST_ROSTER_KEY) || "null");
    state.roster = Array.isArray(saved) ? saved : [];
    state.rosterSource = state.roster.length ? "file" : "";
  } catch {
    state.roster = [];
    state.rosterSource = "";
  }
}

function stashGuestDraft() {
  if (state.sheetSource === "file" && state.rows.length) localStorage.setItem(GUEST_DRAFT_KEY, JSON.stringify(slimRows()));
}

function restoreGuestDraft() {
  try {
    const saved = JSON.parse(localStorage.getItem(GUEST_DRAFT_KEY) || "null");
    applyDraft(Array.isArray(saved) ? saved : []);
  } catch {
    applyDraft([]);
  }
}

const VIEW_COPY = {
  review: {
    eyebrow: "导入前审核",
    title: "导入审核 · 志愿时长",
    lead: "导入部门交来的表，改掉每天超过 8 小时、缺少日期、姓名和志愿者编号对不上的记录，再下载导入表和担保书。游客的表留在这台浏览器；登录后看到的是办公室云端的那一份。",
  },
  ledger: {
    eyebrow: "学年统计",
    title: "学年汇总 · 志愿时长",
    lead: "按志愿者编号加总。学年时长和三下乡分开，也可以看某一段时间新增了多少。游客和管理员各看各的台账。",
  },
  board: {
    eyebrow: "数据面板",
    title: "数据面板 · 志愿时长",
    lead: "看每个人已经录入的时长，并标出当前审核表里已经加过的记录，以及台账中时长相同、日期重叠的条目。",
  },
  login: {
    eyebrow: "账号",
    title: "登录 · 志愿时长",
    lead: "登录或注册后，审核表、名单和学年台账存在云端。不登录也可以继续使用，只是换电脑要重新准备数据。",
  },
  org: {
    eyebrow: "组织管理",
    title: "组织管理 · 志愿时长",
    lead: "添加管理员和学生名单。",
  },
};

function showView(name) {
  const view = VIEW_COPY[name] ? name : "review";
  currentView = view;
  document.querySelectorAll(".view").forEach((node) => {
    node.hidden = node.id !== `view-${view}`;
  });
  document.querySelectorAll(".nav-item").forEach((button) => {
    const on = button.dataset.view === view;
    if (on) button.setAttribute("aria-current", "page");
    else button.removeAttribute("aria-current");
  });
  $("pageTitle").textContent = VIEW_COPY[view].title.replace(" · 志愿时长", "");
  document.querySelector(".top").hidden = view === "login";
  document.querySelector("footer").hidden = view === "login";
  document.querySelector(".workspace").classList.toggle("login-scene", view === "login");
  document.title = VIEW_COPY[view].title;
  if (location.hash !== `#${view}`) history.replaceState(null, "", `#${view}`);
  if (view === "board") board.render();
  if (view === "org") {
    try {
      org.render();
    } catch (error) {
      $("memberStatus").textContent = error.message;
    }
  }
}

function slimRows() {
  return state.rows.map((row) => ({
    name: row.name,
    volunteerId: row.volunteerId,
    numericId: row.numericId,
    hours: row.hours,
    start: row.start,
    end: row.end,
    place: row.place,
    content: row.content,
    reason: row.reason,
    reasonMode: row.reasonMode,
    checked: false,
  }));
}

function showCloudError() {
  $("navStatus").textContent = "云端这次没有保存成功，请再试一次。";
}

function scheduleDraft() {
  if (!cloudOn || suppressCloud || state.sheetSource !== "file") return;
  clearTimeout(draftTimer);
  draftTimer = setTimeout(() => {
    pushDraft(slimRows()).catch(showCloudError);
  }, 700);
}

function paintAuthMode() {
  const register = authMode === "register";
  $("confirmWrap").hidden = !register;
  $("modeRegister").hidden = register;
  $("modeLogin").hidden = !register;
  $("rememberWrap").hidden = register;
  $("forgotPassword").hidden = register;
  $("loginHeading").textContent = register ? "欢迎注册" : "欢迎登录";
  $("authSlogan").textContent = "奉献、友爱、互助、进步";
  $("loginSubmit").textContent = register ? "注册" : "登录";
  $("loginPassword").autocomplete = register ? "new-password" : "current-password";
  $("authLead").hidden = !register;
  $("authLead").textContent = register
    ? "只有组织管理里已经添加的邮箱可以注册。密码至少 6 位。注册后打开邮箱里的验证信，再回来登录。"
    : "";
}

function rememberEmail(email) {
  if ($("rememberAccount").checked) localStorage.setItem(REMEMBER_KEY, email);
  else localStorage.removeItem(REMEMBER_KEY);
}

function paintAccount(email) {
  officeEmail = email || "";
  cloudOn = Boolean(email);
  $("navMode").textContent = email ? email : "游客模式";
  $("navLogin").hidden = cloudOn;
  $("navLogout").hidden = !cloudOn;
  $("navOrg").hidden = !cloudOn;
  if (!cloudOn && currentView === "org") showView("review");
  $("loginForm").hidden = cloudOn || resettingPassword;
  $("newPasswordForm").hidden = !resettingPassword;
  $("loggedBox").hidden = !cloudOn || resettingPassword;
  $("loggedText").textContent = email ? `已登录 ${email}。审核表、名单和学年台账会跟着这个账号走。` : "";
  if (!email) {
    $("navStatus").textContent = "";
    hideOfficeContact();
  }
}

function applyOrg(org) {
  suppressCloud = true;
  $("orgName").value = org.name || DEFAULT_ORG.name;
  $("orgAdmin").value = org.admin || DEFAULT_ORG.admin;
  $("orgPhone").value = org.phone || DEFAULT_ORG.phone;
  $("orgRegion").value = org.region || DEFAULT_ORG.region;
  $("orgDate").value = org.date || todayIso();
  localStorage.setItem(ORG_KEY, JSON.stringify(currentOrg()));
  renderLetter();
  suppressCloud = false;
}

function applyDraft(rows) {
  suppressCloud = true;
  state.rows = rows.map((row) => ({ ...blankRow(), ...row, checked: false }));
  state.sheetSource = state.rows.length ? "file" : "";
  state.allowExport = false;
  render();
  suppressCloud = false;
}

function applyRoster(people) {
  state.roster = people;
  state.rosterSource = people.length ? "file" : "";
  if (!cloudOn) {
    if (people.length) localStorage.setItem(GUEST_ROSTER_KEY, JSON.stringify(people));
    else localStorage.removeItem(GUEST_ROSTER_KEY);
  }
  render();
}

function saveRoster(people) {
  applyRoster(people);
  if (cloudOn) pushRoster(people, { replace: true }).catch(showCloudError);
  if (currentView === "board") board.render();
}

function clearSavedRoster() {
  saveRoster([]);
  state.allowExport = false;
}

async function syncFromCloud() {
  const docs = await pullDocs();
  ledger.setOffice(true);
  ledger.replaceFromCloud(Array.isArray(docs.ledger) ? docs.ledger : []);
  applyRoster(Array.isArray(docs.roster) ? docs.roster : []);

  const local = currentOrg();
  const remote = docs.org && typeof docs.org === "object" ? docs.org : {};
  const merged = {
    name: local.name || remote.name || DEFAULT_ORG.name,
    region: local.region || remote.region || DEFAULT_ORG.region,
    date: local.date || remote.date || todayIso(),
    admin: local.admin || remote.admin || OFFICE_CONTACT.admin,
    phone: local.phone || remote.phone || OFFICE_CONTACT.phone,
  };
  applyOrg(merged);
  await pushOrg(merged);

  if (Array.isArray(docs.draft) && docs.draft.length) applyDraft(docs.draft);
  else applyDraft([]);
}

async function enterOffice(email) {
  $("loginPassword").value = "";
  $("loginPassword2").value = "";
  stashGuestDraft();
  paintAccount(email);
  ledger.setOffice(true);
  $("navStatus").textContent = "正在同步云端…";
  await syncFromCloud();
  $("navStatus").textContent = "";
  paintAccount(email);
  if (currentView === "board") board.render();
  if (currentView === "org") org.render();
  showView(returnView === "login" ? "review" : returnView);
}

function bindAccount() {
  $("modeLogin").addEventListener("click", () => {
    authMode = "login";
    paintAuthMode();
  });
  $("modeRegister").addEventListener("click", () => {
    authMode = "register";
    paintAuthMode();
  });
  $("continueGuest").addEventListener("click", () => showView(returnView === "login" ? "review" : returnView));
  $("backToWork").addEventListener("click", () => showView(returnView === "login" ? "review" : returnView));
  $("loginForm").addEventListener("submit", async (event) => {
    event.preventDefault();
    const password = $("loginPassword").value;
    if (authMode === "register") {
      if (password.length < 6) {
        $("accountStatus").textContent = "密码至少要 6 位。";
        return;
      }
      if (password !== $("loginPassword2").value) {
        $("accountStatus").textContent = "两次输入的密码不一致。";
        return;
      }
    }
    $("loginSubmit").disabled = true;
    $("accountStatus").textContent = authMode === "register" ? "正在注册…" : "正在登录…";
    try {
      if (authMode === "register") {
        const allowed = await canRegister($("loginEmail").value);
        if (!allowed) {
          $("accountStatus").textContent = "这个邮箱还不是管理员。请让现有管理员先在「组织管理」里添加。";
          return;
        }
        const result = await signUp($("loginEmail").value, password);
        if (!result.session) {
          authMode = "login";
          paintAuthMode();
          $("accountStatus").textContent = "注册成功。请到邮箱打开验证信，然后再登录。";
          return;
        }
        rememberEmail(result.email);
        await enterOffice(result.email);
        return;
      }
      const email = await signIn($("loginEmail").value, password);
      rememberEmail(email);
      await enterOffice(email);
    } catch (error) {
      $("accountStatus").textContent = error.message || "没有成功，请再试一次。";
    } finally {
      $("loginSubmit").disabled = false;
    }
  });
  async function logout() {
    await signOut();
    paintAccount("");
    ledger.setOffice(false);
    ledger.loadGuest();
    loadRoster();
    restoreGuestDraft();
    $("accountStatus").textContent = "已退出。现在只显示这台浏览器自己的数据，办公室的名单和台账要登录后才看得到。";
    if (currentView === "board") board.render();
    if (currentView === "org") org.render();
  }
  $("forgotPassword").addEventListener("click", async () => {
    const email = $("loginEmail").value.trim();
    if (!email) {
      $("accountStatus").textContent = "先填写账号，再发送重置邮件。";
      return;
    }
    $("forgotPassword").disabled = true;
    $("accountStatus").textContent = "正在发送重置邮件…";
    try {
      await sendPasswordReset(email);
      $("accountStatus").textContent = "重置链接已发到这个邮箱。打开邮件后，回到这里设置新密码。";
    } catch (error) {
      $("accountStatus").textContent = error.message || "重置邮件没有发出，请再试一次。";
    } finally {
      $("forgotPassword").disabled = false;
    }
  });
  $("newPasswordForm").addEventListener("submit", async (event) => {
    event.preventDefault();
    const password = $("newPassword").value;
    if (password.length < 6) {
      $("resetStatus").textContent = "密码至少要 6 位。";
      return;
    }
    if (password !== $("newPassword2").value) {
      $("resetStatus").textContent = "两次输入的密码不一致。";
      return;
    }
    $("savePassword").disabled = true;
    $("resetStatus").textContent = "正在保存…";
    try {
      await updatePassword(password);
      const email = await currentEmail();
      resettingPassword = false;
      $("newPassword").value = "";
      $("newPassword2").value = "";
      rememberEmail(email);
      await enterOffice(email);
    } catch (error) {
      $("resetStatus").textContent = error.message || "新密码没有保存，请再试一次。";
    } finally {
      $("savePassword").disabled = false;
    }
  });
  $("logout").addEventListener("click", logout);
  $("navLogout").addEventListener("click", logout);
  const savedEmail = localStorage.getItem(REMEMBER_KEY) || "";
  if (savedEmail) $("loginEmail").value = savedEmail;
  paintAuthMode();
}

async function bootCloud(recoveryReady) {
  if (recoveryReady) {
    try {
      resettingPassword = await recoveryReady;
      if (resettingPassword) {
        showView("login");
        $("loginHeading").textContent = "设置新密码";
        $("authSlogan").textContent = "为这个账号设置一个新密码。";
        paintAccount(await currentEmail());
        return;
      }
    } catch (error) {
      showView("login");
      $("accountStatus").textContent = error.message || "这个重置链接已经失效，请重新发送。";
      return;
    }
  }
  try {
    const email = await currentEmail();
    paintAccount(email);
    if (!email) return;
    ledger.setOffice(true);
    await syncFromCloud();
    paintAccount(email);
  } catch {
    ledger.setOffice(false);
    ledger.loadGuest();
    loadRoster();
    $("accountStatus").textContent = "云端这次没有连上。先显示这台浏览器自己的数据，稍后再登录。";
  }
}

loadRoster();
const org = bindOrg({
  cloudOn: () => cloudOn,
  currentEmail: () => officeEmail,
  getRoster: () => (state.rosterSource === "file" ? state.roster : []),
  saveRoster,
  clearRoster: clearSavedRoster,
});
const board = bindBoard({
  getReviewRows: () => (state.sheetSource === "sample" ? [] : state.rows),
  getLedger: () => ledger.getRecords(),
  getRosterCount: () => (state.rosterSource === "file" ? state.roster.length : 0),
  cloudOn: () => cloudOn,
});
const ledger = bindLedger({
  getReviewRows: () => state.rows,
  onPersist: (records, options) => {
    if (!cloudOn) return;
    pushLedger(records, options).then((merged) => {
      if (merged.length !== records.length) ledger.replaceFromCloud(merged);
      if (currentView === "board") board.render();
    }).catch(showCloudError);
  },
  cloudNote: () => (cloudOn ? "云端也记下了，换电脑登录后还能看到。" : "先记在这台浏览器，不会进办公室的云端。"),
  getActor: () => officeEmail || "游客",
});
bind();
bindAccount();
document.querySelectorAll(".nav-item").forEach((button) => {
  button.addEventListener("click", () => {
    if (!button.dataset.view) return;
    if (button.dataset.view === "login" && currentView !== "login") returnView = currentView;
    showView(button.dataset.view);
  });
});
window.addEventListener("hashchange", () => {
  if (location.hash.includes("type=recovery")) return;
  showView(location.hash.slice(1));
});
const openingRecovery = location.hash.includes("type=recovery");
const recoveryReady = openingRecovery ? adoptRecoveryHash() : null;
showView(openingRecovery ? "login" : (location.hash.slice(1) || "review"));
render();
bootCloud(recoveryReady);
