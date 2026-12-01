import * as XLSX from "xlsx";
import { parseDatesFromText, todayIso } from "./dates.js";
import { parseHours, roundHours } from "./validate.js";

const HEADER_ALIASES = {
  name: ["志愿者姓名", "姓名", "名字"],
  id: ["志愿者编号", "志愿编号", "编号"],
  hours: ["荣誉时数值", "荣誉时数", "荣誉时长", "服务时长", "时长", "时数"],
  reason: ["补录原因", "录入原因", "添加原因", "事由", "原因", "备注"],
  start: ["开始日期", "起始日期", "服务开始", "开始时间", "开始"],
  end: ["结束日期", "截止日期", "服务结束", "结束时间", "结束"],
};

function compact(value) {
  return String(value ?? "")
    .replace(/\s+/g, "")
    .replace(/\*/g, "")
    .replace(/[（(].*$/, "");
}

function cents(hours) {
  return Math.round(roundHours(hours) * 100);
}

function fromCents(value) {
  return value / 100;
}

export function schoolYearRange(today = todayIso()) {
  const year = Number(String(today).slice(0, 4));
  const startThis = `${year}-09-10`;
  const endPrev = `${year}-06-01`;
  if (today >= startThis) return { start: startThis, end: `${year + 1}-06-01` };
  if (today <= endPrev) return { start: `${year - 1}-09-10`, end: endPrev };
  return { start: `${year - 1}-09-10`, end: endPrev };
}

export function overlaps(start, end, rangeStart, rangeEnd) {
  if (!start || !end || !rangeStart || !rangeEnd) return false;
  if (end < start || rangeEnd < rangeStart) return false;
  return start <= rangeEnd && end >= rangeStart;
}

export function isSanxiaxiang(reason) {
  return String(reason || "").includes("三下乡");
}

function datesOf(record) {
  const parsed = parseDatesFromText(record.reason);
  if (parsed) return { start: parsed.start, end: parsed.end };
  if (record.start && record.end) return { start: record.start, end: record.end };
  return null;
}

export function recordKey(record) {
  const dates = datesOf(record);
  return [
    record.volunteerId,
    cents(record.hours),
    String(record.reason || "").replace(/\s+/g, ""),
    dates?.start || "",
    dates?.end || "",
  ].join("|");
}

function cleanName(name) {
  return String(name || "")
    .trim()
    .replace(/^\d+[.、\s]+/, "");
}

function toRecord(raw) {
  const name = cleanName(raw.name);
  const volunteerId = String(raw.volunteerId || "").replace(/\s+/g, "");
  const hours = parseHours(raw.hours);
  if (!name || !/^\d{18}$/.test(volunteerId) || hours == null || Number.isNaN(hours) || hours <= 0) return null;
  const reason = String(raw.reason || "").trim();
  const parsed = parseDatesFromText(reason);
  const start = parsed?.start || raw.start || "";
  const end = parsed?.end || raw.end || start || "";
  return {
    name,
    volunteerId,
    hours: roundHours(hours),
    reason,
    start: end ? start : "",
    end: start ? end : "",
  };
}

function mapHeader(cells) {
  const used = new Set();
  const map = {};
  const norms = cells.map(compact);
  Object.entries(HEADER_ALIASES).forEach(([key, aliases]) => {
    const ordered = [...aliases].sort((a, b) => compact(b).length - compact(a).length);
    const idx = norms.findIndex((text, index) => !used.has(index) && text && !text.includes("身份证") && ordered.some((alias) => text.includes(compact(alias))));
    if (idx >= 0) {
      map[key] = idx;
      used.add(idx);
    }
  });
  if (map.name == null || map.id == null || map.hours == null) return null;
  return map;
}

function parseTable(header, body) {
  const map = mapHeader(header);
  if (!map) return null;
  const records = [];
  let skipped = 0;
  body.forEach((cells) => {
    if (!cells.some(Boolean)) return;
    if (mapHeader(cells)) return;
    const record = toRecord({
      name: cells[map.name],
      volunteerId: cells[map.id],
      hours: cells[map.hours],
      reason: map.reason == null ? "" : cells[map.reason],
      start: map.start == null ? "" : cells[map.start],
      end: map.end == null ? "" : cells[map.end],
    });
    if (record) records.push(record);
    else if (cells.some(Boolean)) skipped += 1;
  });
  return { records, skipped };
}

function parseLooseLine(line) {
  const text = line.replace(/\t/g, " ").replace(/\s+/g, " ").trim();
  const patterns = [
    /^(.+?)\s+(\d{18})\s+(\d+(?:\.\d+)?)\s+(.+)$/,
    /^(\d{18})\s+(\S+)\s+(\d+(?:\.\d+)?)\s+(.+)$/,
  ];
  const named = patterns[0].exec(text);
  if (named) {
    return toRecord({ name: named[1], volunteerId: named[2], hours: named[3], reason: named[4] });
  }
  const numbered = patterns[1].exec(text);
  if (numbered) {
    return toRecord({ name: numbered[2], volunteerId: numbered[1], hours: numbered[3], reason: numbered[4] });
  }
  return null;
}

function splitLine(line) {
  if (line.includes("\t")) return line.split("\t").map((cell) => cell.trim());
  if (/\s{2,}/.test(line)) return line.split(/\s{2,}/).map((cell) => cell.trim());
  return [line.trim()];
}

export function parseLedgerText(text) {
  const lines = String(text || "")
    .replace(/\r/g, "")
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);
  if (!lines.length) return { records: [], error: "没有贴进内容。", skipped: 0 };

  const rows = lines.map(splitLine);
  const headerIdx = rows.findIndex((cells) => mapHeader(cells));
  if (headerIdx >= 0) {
    const parsed = parseTable(rows[headerIdx], rows.slice(headerIdx + 1));
    if (!parsed.records.length) {
      return { records: [], error: "表头认出来了，但下面没有可用的姓名、编号和时长。", skipped: parsed.skipped };
    }
    const error = parsed.skipped ? `有 ${parsed.skipped} 行没有同时读出姓名、18 位编号和时长，已跳过。` : "";
    return { records: parsed.records, error, skipped: parsed.skipped };
  }

  const records = [];
  let skipped = 0;
  lines.forEach((line) => {
    const record = parseLooseLine(line);
    if (record) records.push(record);
    else skipped += 1;
  });
  if (!records.length) {
    return { records: [], error: "没有识别出姓名、18 位编号和时长。请连表头一起复制。", skipped };
  }
  const error = skipped ? `有 ${skipped} 行没识别，已跳过。` : "";
  return { records, error, skipped };
}

export function fromSheetRows(rows) {
  const records = [];
  let skipped = 0;
  (rows || []).forEach((row) => {
    if (row.numericId) {
      skipped += 1;
      return;
    }
    const record = toRecord(row);
    if (record) records.push(record);
    else skipped += 1;
  });
  return { records, skipped };
}

export function mergeRecords(existing, incoming) {
  const seen = new Set((existing || []).map(recordKey));
  const records = [...(existing || [])];
  let added = 0;
  let duplicate = 0;
  (incoming || []).forEach((record) => {
    const key = recordKey(record);
    if (seen.has(key)) {
      duplicate += 1;
      return;
    }
    seen.add(key);
    records.push(record);
    added += 1;
  });
  return { records, added, duplicate };
}

function pickName(records) {
  const counts = new Map();
  records.forEach((record) => {
    counts.set(record.name, (counts.get(record.name) || 0) + 1);
  });
  const ranked = [...counts.entries()].sort((a, b) => b[1] - a[1] || b[0].length - a[0].length);
  return { name: ranked[0][0], extra: ranked.slice(1).map(([name]) => name) };
}

function classify(record, yearStart, yearEnd) {
  if (isSanxiaxiang(record.reason)) return "sanxia";
  const dates = datesOf(record);
  if (!dates) return "undated";
  if (overlaps(dates.start, dates.end, yearStart, yearEnd)) {
    const crosses = dates.start < yearStart || dates.end > yearEnd;
    return crosses ? "year-cross" : "year";
  }
  return "outside";
}

export function summarize(records, yearStart, yearEnd, periodStart = "", periodEnd = "") {
  const groups = new Map();
  const details = [];
  const totals = { year: 0, sanxia: 0, period: 0, outside: 0, undated: 0, crossed: 0, periodCrossed: 0 };
  const periodReady = Boolean(periodStart && periodEnd && periodEnd >= periodStart);

  (records || []).forEach((record) => {
    const kind = classify(record, yearStart, yearEnd);
    const amount = cents(record.hours);
    const dates = datesOf(record);
    const inPeriod = periodReady && dates && overlaps(dates.start, dates.end, periodStart, periodEnd);
    if (!groups.has(record.volunteerId)) groups.set(record.volunteerId, []);
    groups.get(record.volunteerId).push(record);
    if (kind === "sanxia") totals.sanxia += amount;
    else if (kind === "undated") totals.undated += amount;
    else if (kind === "outside") totals.outside += amount;
    else totals.year += amount;
    if (kind === "year-cross") totals.crossed += 1;
    if (inPeriod) {
      totals.period += amount;
      if (dates.start < periodStart || dates.end > periodEnd) totals.periodCrossed += 1;
    }
    details.push({ ...record, kind, inPeriod: Boolean(inPeriod) });
  });

  const people = [...groups.entries()]
    .map(([volunteerId, list]) => {
      const nameInfo = pickName(list);
      const bucket = { year: 0, sanxia: 0, period: 0, outside: 0, undated: 0 };
      list.forEach((record) => {
        const kind = classify(record, yearStart, yearEnd);
        const amount = cents(record.hours);
        if (kind === "sanxia") bucket.sanxia += amount;
        else if (kind === "undated") bucket.undated += amount;
        else if (kind === "outside") bucket.outside += amount;
        else bucket.year += amount;
        const dates = datesOf(record);
        if (periodReady && dates && overlaps(dates.start, dates.end, periodStart, periodEnd)) bucket.period += amount;
      });
      return {
        volunteerId,
        name: nameInfo.name,
        extraNames: nameInfo.extra,
        yearHours: fromCents(bucket.year),
        sanxiaHours: fromCents(bucket.sanxia),
        periodHours: fromCents(bucket.period),
        outsideHours: fromCents(bucket.outside),
        undatedHours: fromCents(bucket.undated),
        count: list.length,
      };
    })
    .sort((a, b) => a.volunteerId.localeCompare(b.volunteerId) || a.name.localeCompare(b.name, "zh"));

  return {
    people,
    details,
    periodReady,
    totals: {
      records: records.length,
      people: people.length,
      yearHours: fromCents(totals.year),
      sanxiaHours: fromCents(totals.sanxia),
      periodHours: fromCents(totals.period),
      outsideHours: fromCents(totals.outside),
      undatedHours: fromCents(totals.undated),
      crossed: totals.crossed,
      periodCrossed: totals.periodCrossed,
    },
  };
}

const KIND_LABEL = {
  year: "学年",
  "year-cross": "学年（跨出边界，整段计入）",
  sanxia: "三下乡",
  outside: "学年外其他",
  undated: "日期未识别",
};

function textCell(value) {
  return { t: "s", v: String(value ?? "") };
}

function numberCell(value) {
  return { t: "n", v: value, z: "0" };
}

function hoursCell(value) {
  const rounded = Math.round(Number(value) * 100) / 100;
  return { t: "n", v: Number.isFinite(rounded) ? rounded : 0, z: "0.00" };
}

function writeSheet(header, rows) {
  const sheet = {};
  const width = header.length;
  header.forEach((title, column) => {
    sheet[XLSX.utils.encode_cell({ r: 0, c: column })] = textCell(title);
  });
  rows.forEach((row, index) => {
    row.forEach((value, column) => {
      const cell = value && value.t ? value : textCell(value);
      sheet[XLSX.utils.encode_cell({ r: index + 1, c: column })] = cell;
    });
  });
  sheet["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length, c: width - 1 } });
  sheet["!cols"] = header.map((title) => ({ wch: Math.max(title.length * 2, 12) }));
  return sheet;
}

export function buildLedgerXlsx(summary) {
  const peopleHeader = ["序号", "姓名", "志愿者编号", "学年时长（不含三下乡）", "三下乡时长", "所选时段时长", "学年外其他时长", "日期未识别", "记录条数", "姓名不一致"];
  const peopleRows = summary.people.map((person, index) => [
    numberCell(index + 1),
    textCell(person.name),
    textCell(person.volunteerId),
    hoursCell(person.yearHours),
    hoursCell(person.sanxiaHours),
    summary.periodReady ? hoursCell(person.periodHours) : textCell(""),
    hoursCell(person.outsideHours),
    hoursCell(person.undatedHours),
    numberCell(person.count),
    textCell(person.extraNames.join("、")),
  ]);
  const detailHeader = ["姓名", "志愿者编号", "时长", "开始", "结束", "归类", "计入所选时段", "补录原因"];
  const detailRows = summary.details.map((record) => [
    textCell(record.name),
    textCell(record.volunteerId),
    hoursCell(record.hours),
    textCell(record.start),
    textCell(record.end),
    textCell(KIND_LABEL[record.kind] || record.kind),
    textCell(record.inPeriod ? "是" : ""),
    textCell(record.reason),
  ]);
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, writeSheet(peopleHeader, peopleRows), "每人汇总");
  XLSX.utils.book_append_sheet(book, writeSheet(detailHeader, detailRows), "明细");
  return XLSX.write(book, { type: "array", bookType: "xlsx" });
}
