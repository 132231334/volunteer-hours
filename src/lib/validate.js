import {
  formatCn,
  inclusiveDays,
  dayDiff,
  minInclusiveDays,
  suggestEnd,
  suggestEndByGap,
  parseDatesFromText,
} from "./dates.js";
import { exportedReason, reasonRemainder } from "./reason.js";
import { indexRoster, rosterIssues } from "./roster.js";

export function roundHours(n) {
  return Math.round(n * 100) / 100;
}

export function parseHours(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : NaN;
  const s = String(value ?? "")
    .trim()
    .replace(/小时/g, "")
    .replace(/,/g, "")
    .replace(/，/g, "");
  if (!s) return null;
  if (!/^\d+(\.\d+)?$/.test(s)) return NaN;
  return Number(s);
}

export function formatHours(n) {
  if (!Number.isFinite(n)) return "";
  return roundHours(n).toFixed(2);
}

function push(list, level, text, kind) {
  list.push({ level, text, kind });
}

export const ISSUE_KINDS = [
  { id: "name-empty", label: "姓名为空" },
  { id: "id-bad", label: "编号不合格" },
  { id: "hours", label: "时长有问题" },
  { id: "no-date", label: "没有起止日期" },
  { id: "date-order", label: "日期先后不对" },
  { id: "over-eight", label: "超过每天 8 小时" },
  { id: "reason-short", label: "补录原因不完整" },
  { id: "date-mismatch", label: "日期不一致" },
  { id: "id-name-mismatch", label: "编号和姓名对不上" },
  { id: "name-in-roster", label: "姓名在名单、编号不对" },
  { id: "name-similar", label: "姓名可能写错" },
  { id: "not-in-roster", label: "姓名和编号都不在名单" },
  { id: "duplicate-name", label: "同一编号不同姓名" },
  { id: "duplicate-row", label: "同一人同一事由" },
  { id: "duplicate-id", label: "同一编号多条活动" },
];

export function effectiveDates(row) {
  const reason = exportedReason(row);
  const parsed = parseDatesFromText(reason);
  if (parsed) return { ...parsed, source: "reason" };
  if (row.start && row.end) return { start: row.start, end: row.end, source: "fields" };
  return null;
}

function rowIssues(row) {
  const issues = [];
  const name = String(row.name || "").trim();
  const id = String(row.volunteerId || "").trim();
  if (!name) push(issues, "error", "姓名是空的。", "name-empty");

  if (row.numericId) {
    push(issues, "error", "志愿者编号在原表里被存成了数字，18 位已经不准。请在 Excel 把这一列设成文本，重新填写后再导入。", "id-bad");
  } else if (!/^\d{18}$/.test(id)) {
    push(issues, "error", `志愿者编号需要 18 位数字，现在是「${id || "空"}」。`, "id-bad");
  }

  const hoursRaw = parseHours(row.hours);
  let hours = null;
  if (hoursRaw == null || Number.isNaN(hoursRaw) || hoursRaw <= 0) {
    push(issues, "error", "时长要填大于 0 的数字，单位是小时。", "hours");
  } else {
    hours = roundHours(hoursRaw);
    const text = String(row.hours ?? "").trim();
    if (/^\d+\.\d{3,}$/.test(text)) {
      push(issues, "warn", `时长最多保留两位小数，导出时会写成 ${formatHours(hours)}。`, "hours");
    }
  }

  const reason = exportedReason(row);
  const dates = effectiveDates(row);
  if (!dates) {
    const need = hours ? minInclusiveDays(hours) : null;
    push(
      issues,
      "error",
      need
        ? `补录原因里没有起止日期，志愿汇无法按每天 8 小时核算。${formatHours(hours)} 小时至少要连续 ${need} 天。`
        : "补录原因里没有起止日期。请写成「2026年3月1日至2026年6月30日参与……，……」。",
      "no-date",
    );
  } else if (dayDiff(dates.start, dates.end) < 0) {
    push(issues, "error", "结束日期比开始日期还早。", "date-order");
  } else if (hours) {
    const days = inclusiveDays(dates.start, dates.end);
    const max = days * 8;
    const avg = hours / days;
    if (hours > max + 1e-6) {
      const endHint = dates.start ? suggestEnd(dates.start, hours) : "";
      push(
        issues,
        "error",
        `日均 ${avg.toFixed(2)} 小时（${formatCn(dates.start)}至${formatCn(dates.end)}，含头尾 ${days} 天），超过 8 小时。这段日期最多 ${formatHours(max)} 小时${endHint ? `；要保留 ${formatHours(hours)} 小时，结束日期需不早于 ${formatCn(endHint)}` : ""}。`,
        "over-eight",
      );
    } else {
      const gap = dayDiff(dates.start, dates.end);
      if (gap >= 1 && hours / gap > 8 + 1e-6) {
        const later = suggestEndByGap(dates.start, hours);
        push(
          issues,
          "warn",
          `含头尾 ${days} 天没有超过 8 小时。若平台不把开始当天算进去，按 ${gap} 天算是日均 ${(hours / gap).toFixed(2)} 小时，会被退回。结束日期可改到 ${formatCn(later)}，或把时长减到 ${formatHours(gap * 8)} 小时以内。`,
          "over-eight",
        );
      }
      const rest = reasonRemainder(reason);
      if (rest.length < 6) {
        push(issues, "warn", "补录原因建议写成：起止日期 + 参与 + 服务对象/领域 + ， + 具体内容。", "reason-short");
      }
    }
  }

  if (dates && row.start && row.end && (row.start !== dates.start || row.end !== dates.end)) {
    push(issues, "warn", "上面的日期和补录原因里的日期不一致。导出以补录原因为准，请改原因或重新选择日期。", "date-mismatch");
  }

  return issues;
}

export function review(rows, rosterPeople = []) {
  const roster = indexRoster(rosterPeople);
  const issues = rows.map((row) => [...rowIssues(row), ...rosterIssues(row, roster)]);
  const byId = new Map();
  rows.forEach((row, index) => {
    const id = String(row.volunteerId || "").trim();
    if (!/^\d{18}$/.test(id) || row.numericId) return;
    if (!byId.has(id)) byId.set(id, []);
    byId.get(id).push(index);
  });

  for (const indexes of byId.values()) {
    if (indexes.length < 2) continue;
    const names = new Set(indexes.map((i) => String(rows[i].name || "").trim()).filter(Boolean));
    const reasons = indexes.map((i) => exportedReason(rows[i]));
    for (const index of indexes) {
      const others = indexes.filter((i) => i !== index).map((i) => i + 1);
      if (names.size > 1) {
        push(issues[index], "error", `这个编号对应了不同姓名（${[...names].join("、")}），请核对第 ${others.join("、")} 行。`, "duplicate-name");
      }
      const same = indexes.filter((i) => i !== index && reasons[indexes.indexOf(i)] === reasons[indexes.indexOf(index)]);
      if (same.length) {
        push(issues[index], "error", `和第 ${same.map((i) => i + 1).join("、")} 行是同一位志愿者、同一条事由，请删掉多出来的一条。`, "duplicate-row");
      } else if (names.size === 1) {
        push(
          issues[index],
          "warn",
          `这个编号还有第 ${others.join("、")} 行的其他活动。志愿汇一次导入可能不收重复编号，可按活动拆开下载。`,
          "duplicate-id",
        );
      }
    }
  }

  let errors = 0;
  let warnings = 0;
  issues.forEach((list) => {
    if (list.some((item) => item.level === "error")) errors += 1;
    else if (list.some((item) => item.level === "warn")) warnings += 1;
  });

  const idSet = new Set();
  let hourCents = 0;
  rows.forEach((row) => {
    const id = String(row.volunteerId || "").trim();
    if (id) idSet.add(id);
    const hours = parseHours(row.hours);
    if (hours && !Number.isNaN(hours) && hours > 0) hourCents += Math.round(roundHours(hours) * 100);
  });

  return {
    issues,
    summary: {
      records: rows.length,
      people: idSet.size,
      hours: hourCents / 100,
      errors,
      warnings,
    },
  };
}

export function exportableRows(rows) {
  return rows.map((row, index) => {
    const hours = parseHours(row.hours);
    return {
      index,
      name: String(row.name || "").trim(),
      volunteerId: String(row.volunteerId || "").trim(),
      hours: hours == null || Number.isNaN(hours) ? 0 : roundHours(hours),
      reason: exportedReason(row),
    };
  });
}

export function groupByReason(rows) {
  const groups = [];
  const map = new Map();
  exportableRows(rows).forEach((row) => {
    const key = row.reason || "（未填写事由）";
    if (!map.has(key)) {
      const group = { reason: key, rows: [] };
      map.set(key, group);
      groups.push(group);
    }
    map.get(key).rows.push(row);
  });
  return groups;
}
