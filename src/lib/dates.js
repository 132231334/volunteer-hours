export function todayIso() {
  const d = new Date();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${d.getFullYear()}-${m}-${day}`;
}

export function pad(n) {
  return String(n).padStart(2, "0");
}

export function toIso(year, month, day) {
  const y = Number(year);
  const m = Number(month);
  const d = Number(day);
  if (!y || !m || !d) return "";
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) {
    return "";
  }
  return `${y}-${pad(m)}-${pad(d)}`;
}

export function parseIso(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || "");
  if (!m) return null;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return dt;
}

export function formatCn(iso) {
  const dt = parseIso(iso);
  if (!dt) return "";
  return `${dt.getUTCFullYear()}年${dt.getUTCMonth() + 1}月${dt.getUTCDate()}日`;
}

export function addDays(iso, days) {
  const dt = parseIso(iso);
  if (!dt) return "";
  dt.setUTCDate(dt.getUTCDate() + days);
  return toIso(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}

export function dayDiff(start, end) {
  const a = parseIso(start);
  const b = parseIso(end);
  if (!a || !b) return null;
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

/** 含开始日、含结束日。 */
export function inclusiveDays(start, end) {
  const diff = dayDiff(start, end);
  if (diff == null || diff < 0) return null;
  return diff + 1;
}

export function minInclusiveDays(hours) {
  if (!Number.isFinite(hours) || hours <= 0) return null;
  return Math.ceil(hours / 8 - 1e-9);
}

export function suggestEnd(start, hours) {
  const need = minInclusiveDays(hours);
  if (!need || !parseIso(start)) return "";
  return addDays(start, need - 1);
}

/** 平台若只算间隔、不把开始当天算进分母，需要的结束日期。 */
export function suggestEndByGap(start, hours) {
  const need = minInclusiveDays(hours);
  if (!need || !parseIso(start)) return "";
  return addDays(start, need);
}

const RANGE_CN =
  /(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*[至到～~\-—–]\s*(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*日/;
const RANGE_NUM =
  /(\d{4})[./-](\d{1,2})[./-](\d{1,2})\s*[至到～~\-—–]\s*(?:(\d{4})[./-])?(\d{1,2})[./-](\d{1,2})/;
const ONE_CN = /(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/;
const ONE_NUM = /(\d{4})[./-](\d{1,2})[./-](\d{1,2})/;

function resolveEndYear(y1, m1, y2, m2) {
  if (y2) return Number(y2);
  if (Number(m2) < Number(m1)) return Number(y1) + 1;
  return Number(y1);
}

export function parseDatesFromText(text) {
  const source = String(text || "");
  const range = RANGE_CN.exec(source) || RANGE_NUM.exec(source);
  if (range) {
    const y1 = Number(range[1]);
    const m1 = Number(range[2]);
    const d1 = Number(range[3]);
    const y2 = resolveEndYear(y1, m1, range[4], range[5]);
    const start = toIso(y1, m1, d1);
    const end = toIso(y2, range[5], range[6]);
    if (start && end) {
      return { start, end, index: range.index, length: range[0].length };
    }
  }
  const one = ONE_CN.exec(source) || ONE_NUM.exec(source);
  if (one) {
    const start = toIso(one[1], one[2], one[3]);
    if (start) return { start, end: start, index: one.index, length: one[0].length };
  }
  return null;
}
