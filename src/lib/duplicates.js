import { parseDatesFromText } from "./dates.js";
import { fromSheetRows, isSanxiaxiang, overlaps, recordKey } from "./ledger.js";
import { roundHours } from "./validate.js";

function span(record) {
  const parsed = parseDatesFromText(record.reason);
  if (parsed) return parsed;
  if (record.start && record.end) return { start: record.start, end: record.end };
  return null;
}

function sameHours(left, right) {
  return Math.round(roundHours(left.hours) * 100) === Math.round(roundHours(right.hours) * 100);
}

function lineOf(record) {
  const dates = span(record);
  const when = dates ? `${dates.start} 至 ${dates.end}` : "没有读出日期";
  return `${record.name} ${record.volunteerId} ${record.hours} 小时，${when}：${record.reason || "原因是空的"}`;
}

export function monthBuckets(records, rangeStart, rangeEnd) {
  const bars = [];
  if (!rangeStart || !rangeEnd || rangeEnd < rangeStart) return bars;
  let year = Number(String(rangeStart).slice(0, 4));
  let month = Number(String(rangeStart).slice(5, 7));
  const endKey = String(rangeEnd).slice(0, 7);
  while (`${year}-${String(month).padStart(2, "0")}` <= endKey) {
    bars.push({ key: `${year}-${String(month).padStart(2, "0")}`, label: `${month}月`, hours: 0 });
    month += 1;
    if (month === 13) {
      month = 1;
      year += 1;
    }
  }
  (records || []).forEach((record) => {
    if (isSanxiaxiang(record.reason)) return;
    const key = String(record.start || "").slice(0, 7);
    const bar = bars.find((item) => item.key === key);
    if (!bar) return;
    bar.hours = Math.round((bar.hours + Number(record.hours || 0)) * 100) / 100;
  });
  return bars;
}

export function boardReport(records, reviewRows) {
  const list = Array.isArray(records) ? records : [];
  const byKey = new Map();
  list.forEach((record) => {
    const key = recordKey(record);
    if (!byKey.has(key)) byKey.set(key, []);
    byKey.get(key).push(record);
  });

  const exact = [...byKey.values()].filter((group) => group.length > 1).map((group) => ({
    text: `${group[0].name} 有 ${group.length} 条完全相同的记录。${lineOf(group[0])}`,
    volunteerId: group[0].volunteerId,
  }));

  const near = [];
  const byPerson = new Map();
  list.forEach((record) => {
    if (!byPerson.has(record.volunteerId)) byPerson.set(record.volunteerId, []);
    byPerson.get(record.volunteerId).push(record);
  });
  byPerson.forEach((rows) => {
    for (let i = 0; i < rows.length; i += 1) {
      for (let j = i + 1; j < rows.length; j += 1) {
        if (recordKey(rows[i]) === recordKey(rows[j])) continue;
        if (!sameHours(rows[i], rows[j])) continue;
        const left = span(rows[i]);
        const right = span(rows[j]);
        if (!left || !right || !overlaps(left.start, left.end, right.start, right.end)) continue;
        near.push({
          volunteerId: rows[i].volunteerId,
          text: `${rows[i].name} 有两条 ${rows[i].hours} 小时且日期重叠的记录。一条是「${rows[i].reason || "原因是空的"}」，另一条是「${rows[j].reason || "原因是空的"}」。`,
        });
      }
    }
  });

  const incoming = fromSheetRows(reviewRows || []).records;
  const seenIncoming = new Map();
  const repeatedInSheet = [];
  incoming.forEach((record) => {
    const key = recordKey(record);
    if (seenIncoming.has(key)) repeatedInSheet.push(record);
    else seenIncoming.set(key, record);
  });
  const already = incoming.filter((record) => byKey.has(recordKey(record)));

  const flagged = new Set([
    ...exact.map((item) => item.volunteerId),
    ...near.map((item) => item.volunteerId),
    ...already.map((record) => record.volunteerId),
    ...repeatedInSheet.map((record) => record.volunteerId),
  ]);

  const people = [...byPerson.values()]
    .map((rows) => {
      const cents = rows.reduce((sum, record) => sum + Math.round(roundHours(record.hours) * 100), 0);
      return {
        name: rows[0].name,
        volunteerId: rows[0].volunteerId,
        count: rows.length,
        hours: cents / 100,
        repeat: flagged.has(rows[0].volunteerId),
      };
    })
    .sort((left, right) => left.volunteerId.localeCompare(right.volunteerId));

  return {
    people,
    exact,
    near,
    already: already.map(lineOf),
    repeatedInSheet: repeatedInSheet.map(lineOf),
    totals: {
      people: people.length,
      records: list.length,
      hours: people.reduce((sum, person) => sum + Math.round(person.hours * 100), 0) / 100,
      repeats: exact.length + near.length + already.length + repeatedInSheet.length,
    },
  };
}
