import { boardReport, monthBuckets } from "./lib/duplicates.js";
import { schoolYearRange, summarize } from "./lib/ledger.js";

function addLine(box, text, warn) {
  const line = document.createElement("p");
  line.className = warn ? "hint repeat-line" : "hint";
  line.textContent = text;
  box.appendChild(line);
}

function hoursText(value) {
  const number = Math.round(Number(value) * 100) / 100;
  return Number.isFinite(number) ? number.toFixed(2) : "0.00";
}

function fillCards(node, cards) {
  node.replaceChildren();
  cards.forEach(([label, value, note, cls]) => {
    const card = document.createElement("div");
    card.className = cls ? `dash-card ${cls}` : "dash-card";
    const strong = document.createElement("strong");
    strong.textContent = hoursText(value);
    const span = document.createElement("span");
    span.textContent = label;
    card.append(strong, span);
    if (note) {
      const small = document.createElement("small");
      small.textContent = note;
      card.append(small);
    }
    node.append(card);
  });
}

export function bindBoard({ getReviewRows, getLedger, getRosterCount, cloudOn }) {
  const $ = (id) => document.getElementById(id);

  function render() {
    const records = getLedger();
    const reviewRows = getReviewRows();
    const report = boardReport(records, reviewRows);
    const year = schoolYearRange();
    const summary = summarize(records, year.start, year.end);
    const withYear = summary.people.filter((person) => person.yearHours > 0).length;
    const onlyRepeat = $("boardRepeatOnly").checked;
    const people = onlyRepeat ? report.people.filter((person) => person.repeat) : report.people;

    fillCards($("boardStats"), [
      ["已录入人数", report.totals.people, "按志愿者编号计"],
      ["台账条数", report.totals.records, ""],
      ["累计时长", report.totals.hours, "小时"],
      ["疑似重复", report.totals.repeats, "完全相同或日期重叠", report.totals.repeats ? "warn" : ""],
    ]);
    $("boardYear").textContent = `本学年 ${year.start} 至 ${year.end}。学年时长不含三下乡；一条记录只要和学年有交集，整段时长都计入。`;
    fillCards($("boardYearStats"), [
      ["学年时长", summary.totals.yearHours, `${withYear} 人，不含三下乡`],
      ["三下乡", summary.totals.sanxiaHours, "小时，单独统计"],
      ["学年外其他", summary.totals.outsideHours, "小时"],
      ["日期未识别", summary.totals.undatedHours, "小时，未计入学年", summary.totals.undatedHours ? "warn" : ""],
    ]);

    const months = monthBuckets(records, year.start, year.end);
    const peak = Math.max(1, ...months.map((item) => item.hours));
    const chart = $("boardMonths");
    chart.replaceChildren();
    if (!months.some((item) => item.hours > 0)) {
      const empty = document.createElement("p");
      empty.className = "empty";
      empty.textContent = "本学年还没有能按月份画出的时长。";
      chart.append(empty);
    } else {
      months.forEach((item) => {
        const col = document.createElement("div");
        col.className = "month-col";
        const bar = document.createElement("i");
        bar.style.height = `${Math.max(item.hours ? 4 : 0, Math.round((item.hours / peak) * 120))}px`;
        bar.title = `${item.key} ${hoursText(item.hours)} 小时`;
        const label = document.createElement("b");
        label.textContent = item.label;
        col.append(bar, label);
        chart.append(col);
      });
    }

    const ranked = [...summary.people].filter((person) => person.yearHours > 0).sort((left, right) => right.yearHours - left.yearHours || left.volunteerId.localeCompare(right.volunteerId)).slice(0, 10);
    const rank = $("boardRank");
    rank.replaceChildren();
    ranked.forEach((person, index) => {
      const li = document.createElement("li");
      const no = document.createElement("span");
      no.className = "rank-no";
      no.textContent = String(index + 1);
      const name = document.createElement("span");
      name.textContent = person.name;
      const hours = document.createElement("span");
      hours.className = "rank-hours";
      hours.textContent = `${hoursText(person.yearHours)} 小时`;
      li.append(no, name, hours);
      rank.append(li);
    });
    $("boardRankEmpty").hidden = ranked.length > 0;

    const box = $("boardAlerts");
    box.replaceChildren();
    if (!report.totals.records && !report.already.length && !report.repeatedInSheet.length) {
      addLine(box, "还没有台账。下载导入表，或在学年汇总里贴进志愿汇记录之后，这里就能看出谁已经加过。");
    }
    if (report.already.length) {
      addLine(box, `当前审核表里有 ${report.already.length} 条和台账完全相同，这些时长已经加过，再导入就是重复。`, true);
      report.already.slice(0, 8).forEach((text) => addLine(box, text, true));
    }
    if (report.repeatedInSheet.length) {
      addLine(box, `当前审核表自己有 ${report.repeatedInSheet.length} 条互相重复。`, true);
      report.repeatedInSheet.slice(0, 6).forEach((text) => addLine(box, text, true));
    }
    if (report.exact.length) {
      addLine(box, `台账里有 ${report.exact.length} 组完全相同的记录。`, true);
      report.exact.slice(0, 6).forEach((item) => addLine(box, item.text, true));
    }
    if (report.near.length) {
      addLine(box, `台账里有 ${report.near.length} 组时长相同、日期又重叠的记录，可能是不同组织各交了一次。`, true);
      report.near.slice(0, 6).forEach((item) => addLine(box, item.text, true));
    }
    if (report.totals.records && !report.totals.repeats) {
      addLine(box, "当前审核表和台账之间没有对上完全相同的记录，台账里也没有时长相同且日期重叠的两条。");
    }

    const body = $("boardRows");
    body.replaceChildren();
    people.forEach((person, index) => {
      const tr = document.createElement("tr");
      if (person.repeat) tr.className = "row-warn";
      [index + 1, person.name, person.volunteerId, person.count, person.hours, person.repeat ? "有重复" : ""].forEach((value, column) => {
        const td = document.createElement("td");
        td.textContent = String(value);
        if (column === 2) td.className = "id";
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    $("boardEmpty").hidden = people.length > 0;
    $("boardEmpty").textContent = onlyRepeat ? "没有标出重复的人。" : "还没有可显示的人。";
    const reviewCount = reviewRows.length;
    const rosterCount = getRosterCount();
    $("boardScope").textContent = cloudOn()
      ? `看的是办公室共用的云端台账。名单 ${rosterCount} 人，当前审核表 ${reviewCount} 行。`
      : `游客模式，只看这台浏览器自己的台账和名单。名单 ${rosterCount} 人，当前审核表 ${reviewCount} 行。办公室的数据要登录后才出现。`;
  }

  $("boardRepeatOnly").addEventListener("change", render);
  return { render };
}
