export function normName(name) {
  return String(name ?? "")
    .trim()
    .replace(/[（(].*?[）)]/g, "")
    .replace(/[\s·•．.・]/g, "");
}

export function looksLikeNationalId(id) {
  const text = String(id ?? "").trim().toUpperCase();
  if (!/^\d{17}[\dX]$/.test(text)) return false;
  const year = Number(text.slice(6, 10));
  const month = Number(text.slice(10, 12));
  const day = Number(text.slice(12, 14));
  if (year < 1990 || year > 2015) return false;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return false;
  const weights = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
  const codes = "10X98765432";
  let sum = 0;
  for (let i = 0; i < 17; i += 1) sum += Number(text[i]) * weights[i];
  return codes[sum % 11] === text[17];
}

export function indexRoster(people) {
  const byId = new Map();
  const byName = new Map();
  (people || []).forEach((person) => {
    const volunteerId = String(person.volunteerId || "").trim();
    const name = String(person.name || "").trim();
    if (!/^\d{18}$/.test(volunteerId) || !name || person.numericId) return;
    if (!byId.has(volunteerId)) byId.set(volunteerId, name);
    const key = normName(name);
    if (!key) return;
    if (!byName.has(key)) byName.set(key, []);
    const list = byName.get(key);
    if (!list.some((item) => item.volunteerId === volunteerId)) list.push({ name, volunteerId });
  });
  return { byId, byName, count: byId.size };
}

function editDistance(left, right) {
  if (Math.abs(left.length - right.length) > 1) return 2;
  const rows = left.length + 1;
  const cols = right.length + 1;
  const dp = Array.from({ length: rows }, () => new Array(cols).fill(0));
  for (let i = 0; i < rows; i += 1) dp[i][0] = i;
  for (let j = 0; j < cols; j += 1) dp[0][j] = j;
  for (let i = 1; i < rows; i += 1) {
    for (let j = 1; j < cols; j += 1) {
      const cost = left[i - 1] === right[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[left.length][right.length];
}

function closePeople(nameKey, roster) {
  if (nameKey.length < 2) return [];
  const found = [];
  const seen = new Set();
  roster.byName.forEach((people, key) => {
    if (editDistance(nameKey, key) !== 1) return;
    people.forEach((person) => {
      if (seen.has(person.volunteerId)) return;
      seen.add(person.volunteerId);
      found.push(person);
    });
  });
  return found.length <= 3 ? found : [];
}

export function rosterNewcomers(rows, people) {
  const roster = indexRoster(people);
  if (!roster.count) return [];
  const seen = new Set();
  const found = [];
  (rows || []).forEach((row) => {
    const name = String(row.name || "").trim();
    const id = String(row.volunteerId || "").trim();
    if (!name || row.numericId || !/^\d{18}$/.test(id) || looksLikeNationalId(id)) return;
    if (roster.byId.has(id)) return;
    const key = normName(name);
    if (!key || roster.byName.has(key) || closePeople(key, roster).length) return;
    if (seen.has(id)) return;
    seen.add(id);
    found.push({ name, volunteerId: id });
  });
  return found;
}

export function rosterIssues(row, roster) {
  if (!roster?.count) return [];
  const name = String(row.name || "").trim();
  const id = String(row.volunteerId || "").trim();
  if (row.numericId || !/^\d{18}$/.test(id)) return [];

  const key = normName(name);
  const official = roster.byId.get(id);
  if (official) {
    if (normName(official) !== key) {
      return [{
        level: "error",
        kind: "id-name-mismatch",
        text: `这个编号在志愿汇名单里是「${official}」，和表上的「${name || "空"}」不一致。请到志愿汇平台核对，不要把这行当成新同学加入名单。`,
        fixes: [{ label: `改为「${official}」`, name: official }],
      }];
    }
    if (official !== name && name) {
      return [{
        level: "warn",
        kind: "id-name-mismatch",
        text: `姓名和名单写法略有差别，名单上是「${official}」。请到志愿汇核对后再改。`,
        fixes: [{ label: `改为「${official}」`, name: official }],
      }];
    }
    return [];
  }

  const idHint = looksLikeNationalId(id)
    ? "这是身份证号，不是志愿汇的志愿者编号。"
    : "这个编号不在志愿汇组织名单里。";
  const sameName = key ? roster.byName.get(key) || [] : [];

  if (sameName.length === 1) {
    const person = sameName[0];
    return [{
      level: "error",
      kind: "name-in-roster",
      text: `${idHint}按姓名核对，志愿汇里「${person.name}」的编号是 ${person.volunteerId}。请到志愿汇确认是不是这位同学，确认后再改编号。`,
      fixes: [{ label: "改成名单上的编号", volunteerId: person.volunteerId, name: person.name }],
    }];
  }

  if (sameName.length > 1) {
    return [{
      level: "error",
      kind: "name-in-roster",
      text: `${idHint}名单里有 ${sameName.length} 位「${sameName[0].name}」，不能判断是哪一位。请到志愿汇查询后再点正确的编号。`,
      fixes: sameName.map((person) => ({
        label: person.volunteerId,
        volunteerId: person.volunteerId,
        name: person.name,
      })),
    }];
  }

  const close = closePeople(key, roster);
  if (close.length) {
    return [{
      level: "error",
      kind: "name-similar",
      text: `${idHint}名单里没有完全相同的「${name}」，写法接近的是${close.map((person) => `「${person.name}」`).join("、")}。请到志愿汇查询，不要直接加入名单。`,
      fixes: close.map((person) => ({
        label: `改成「${person.name}」`,
        volunteerId: person.volunteerId,
        name: person.name,
      })),
    }];
  }

  const canAdd = Boolean(name) && !looksLikeNationalId(id);
  return [{
    level: "error",
    kind: "not-in-roster",
    text: canAdd
      ? `${idHint}姓名和编号都不在志愿汇名单里。同学还没加入志愿汇组织的话，可以加入名单。`
      : `${idHint}名单里也没有「${name || "这个姓名"}」。这不是可以直接加入名单的志愿者编号，请到志愿汇查询正确编号。`,
    fixes: canAdd ? [{ label: "加入名单", addToRoster: true }] : [],
  }];
}
