import * as XLSX from "xlsx";
import { parseDatesFromText, toIso } from "./dates.js";
import { reasonRemainder } from "./reason.js";

const ALIASES = {
  name: ["志愿者姓名", "姓名", "名字"],
  id: ["志愿者编号", "志愿编号", "编号"],
  hours: ["荣誉时数值", "荣誉时数", "荣誉时长", "服务时长", "时长", "时数"],
  reason: ["补录原因", "录入原因", "添加原因", "事由", "原因"],
  start: ["开始日期", "起始日期", "服务开始", "开始时间", "开始"],
  end: ["结束日期", "截止日期", "服务结束", "结束时间", "结束"],
  place: ["服务对象", "服务领域", "活动名称", "服务地点", "地点"],
  content: ["具体内容", "工作内容", "服务内容"],
};

function norm(value) {
  return String(value ?? "")
    .replace(/\s+/g, "")
    .replace(/\*/g, "")
    .replace(/[（(].*$/, "");
}

function cellText(cell) {
  if (!cell) return "";
  if (cell.t === "s" || cell.t === "str" || cell.t === "inlineStr") return String(cell.v ?? "").trim();
  if (typeof cell.w === "string" && cell.w.trim()) return cell.w.trim();
  if (cell.v == null) return "";
  return String(cell.v).trim();
}

function matchHeader(texts) {
  const used = new Set();
  const map = {};
  const norms = texts.map(norm);
  Object.entries(ALIASES).forEach(([key, aliases]) => {
    const ordered = [...aliases].sort((a, b) => norm(b).length - norm(a).length);
    const idx = norms.findIndex((text, index) => !used.has(index) && ordered.some((alias) => text.includes(norm(alias))));
    if (idx >= 0) {
      map[key] = idx;
      used.add(idx);
    }
  });
  return map;
}

function excelSerialToIso(value) {
  if (typeof value !== "number" || value < 20000 || value > 80000) return "";
  const utc = Date.UTC(1899, 11, 30) + Math.round(value) * 86400000;
  const dt = new Date(utc);
  return toIso(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}

function readDate(cell) {
  const text = cellText(cell);
  if (!text && !cell) return "";
  const parsed = parseDatesFromText(text);
  if (parsed && parsed.start === parsed.end) return parsed.start;
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
  if (iso) return toIso(iso[1], iso[2], iso[3]);
  if (cell && cell.t === "n") return excelSerialToIso(cell.v);
  return "";
}

function readId(cell) {
  if (!cell) return { id: "", numeric: false };
  if (cell.t === "n") {
    const shown = typeof cell.w === "string" ? cell.w.trim() : String(cell.v);
    return { id: shown.replace(/\.0$/, ""), numeric: true };
  }
  const id = cellText(cell).replace(/\s+/g, "");
  if (/e\+/i.test(id)) return { id, numeric: true };
  return { id, numeric: false };
}

function readHours(cell) {
  if (!cell) return "";
  if (cell.t === "n") {
    if (typeof cell.w === "string" && cell.w.trim() && !/e/i.test(cell.w)) return cell.w.trim();
    return String(cell.v);
  }
  return cellText(cell);
}

export function parseWorkbook(input) {
  const data = input instanceof ArrayBuffer ? new Uint8Array(input) : input;
  const workbook = XLSX.read(data, { type: "array", cellDates: false });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet || !sheet["!ref"]) return { rows: [], error: "这张表是空的。" };

  const range = XLSX.utils.decode_range(sheet["!ref"]);
  const grid = [];
  for (let r = range.s.r; r <= range.e.r; r += 1) {
    const row = [];
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      row.push(sheet[XLSX.utils.encode_cell({ r, c })] || null);
    }
    grid.push(row);
  }

  let headerIdx = -1;
  let colMap = null;
  for (let r = 0; r < Math.min(grid.length, 20); r += 1) {
    const map = matchHeader(grid[r].map(cellText));
    if (map.name != null && (map.id != null || map.hours != null)) {
      headerIdx = r;
      colMap = map;
      break;
    }
  }
  if (headerIdx < 0) {
    return { rows: [], error: "没有找到表头。表头里需要有「姓名」，以及「志愿者编号」或「时长」。" };
  }

  const rows = [];
  for (let r = headerIdx + 1; r < grid.length; r += 1) {
    const take = (key) => {
      const col = colMap[key];
      if (col == null) return null;
      return grid[r][col];
    };
    const name = cellText(take("name"));
    const idInfo = readId(take("id"));
    const hours = readHours(take("hours"));
    const reason = cellText(take("reason"));
    const start = readDate(take("start"));
    const end = readDate(take("end"));
    const place = cellText(take("place"));
    const content = cellText(take("content"));
    if (![name, idInfo.id, hours, reason, start, end, place, content].some(Boolean)) continue;

    const parsed = parseDatesFromText(reason);
    rows.push({
      name,
      volunteerId: idInfo.id,
      numericId: idInfo.numeric,
      hours,
      start: start || parsed?.start || "",
      end: end || parsed?.end || "",
      place,
      content: content || (parsed ? reasonRemainder(reason) : ""),
      reason,
      reasonMode: reason ? "custom" : "auto",
    });
  }

  if (!rows.length) return { rows: [], error: "表头下面没有数据。" };
  return { rows, error: "" };
}
