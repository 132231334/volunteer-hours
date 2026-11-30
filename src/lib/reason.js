import { formatCn, parseDatesFromText } from "./dates.js";

const VAGUE =
  /^(?:\d{4}\s*年\s*)?(?:(?:春|夏|秋|冬)\s*季(?:\s*学期)?|(?:上|下)\s*半\s*年|(?:寒|暑)\s*假)/;

export function periodText(start, end) {
  if (!start || !end) return "";
  if (start === end) return formatCn(start);
  return `${formatCn(start)}至${formatCn(end)}`;
}

export function buildReason(row) {
  const period = periodText(row.start, row.end);
  const place = (row.place || "").trim();
  const content = (row.content || "").trim();
  if (!period || (!place && !content)) return "";
  if (place && content) return `${period}参与${place}，${content}`;
  if (place) return `${period}参与${place}`;
  return `${period}参与${content}`;
}

function joinPeriod(period, rest) {
  const body = String(rest || "").replace(/^[，,。；;\s]+/, "");
  if (!body) return period;
  if (/^(参与|在|于|协助|参加)/.test(body)) return period + body;
  return `${period}参与${body}`;
}

/** 只替换原因里的时间，保留后面的活动描述。 */
export function applyDatesToReason(reason, start, end) {
  const period = periodText(start, end);
  if (!period) return String(reason || "").trim();
  const text = String(reason || "").trim();
  const parsed = parseDatesFromText(text);
  if (parsed) {
    return (text.slice(0, parsed.index) + period + text.slice(parsed.index + parsed.length)).trim();
  }
  const vague = VAGUE.exec(text);
  if (vague) return joinPeriod(period, text.slice(vague[0].length));
  if (!text) return period;
  return joinPeriod(period, text);
}

export function exportedReason(row) {
  if (row.reasonMode === "auto") {
    const built = buildReason(row);
    if (built) return built;
  }
  return String(row.reason || "").trim();
}

export function reasonRemainder(reason) {
  const text = String(reason || "").trim();
  const parsed = parseDatesFromText(text);
  if (!parsed) return text;
  return (text.slice(0, parsed.index) + text.slice(parsed.index + parsed.length))
    .replace(/^[在参与于，,。；;\s]+/, "")
    .replace(/[。；;\s]+$/, "")
    .trim();
}
