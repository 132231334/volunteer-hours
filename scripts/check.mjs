import fs from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { parseWorkbook, parseRoster } from "../src/lib/parseSheet.js";
import { review, exportableRows, groupByReason } from "../src/lib/validate.js";
import { buildXls } from "../src/lib/xls.js";
import { buildDocx, letterLines } from "../src/lib/docx.js";
import { inclusiveDays, parseDatesFromText } from "../src/lib/dates.js";
import { applyDatesToReason } from "../src/lib/reason.js";
import { looksLikeNationalId } from "../src/lib/roster.js";
import { mergeRecords, parseLedgerText, schoolYearRange, summarize, buildLedgerXlsx } from "../src/lib/ledger.js";
import { boardReport, monthBuckets } from "../src/lib/duplicates.js";
import * as XLSX from "xlsx";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const source = "D:\\03_学生工作\\团委\\补录志愿服务时长\\26.10.26志愿时长补录.xls";
const outDir = path.join(root, "tmp");
fs.mkdirSync(outDir, { recursive: true });

function assert(cond, message) {
  if (!cond) throw new Error(message);
}

const parsedDates = parseDatesFromText("2026年9月14日至10月1日在鲲鹏书院参与整理");
assert(parsedDates.start === "2026-09-14" && parsedDates.end === "2026-10-01", "日期区间解析错误");
assert(inclusiveDays("2026-07-25", "2026-08-16") === 23, "含头尾天数应为 23");
const rewritten = applyDatesToReason("2026年春季学期实验中心管理员志愿活动，认真值班、参加培训等任务", "2026-03-02", "2026-07-10");
assert(rewritten.startsWith("2026年3月2日至2026年7月10日参与实验中心"), `日期改写不对：${rewritten}`);
assert(looksLikeNationalId("411521001117627294") === false, "真实志愿者编号不应被当成身份证号");
const repeatReport = boardReport(
  [
    { name: "周宁", volunteerId: "000000000000000002", hours: 8, reason: "2026年9月14日至2026年9月15日参与实验中心，值班", start: "2026-09-14", end: "2026-09-15" },
    { name: "周宁", volunteerId: "000000000000000002", hours: 8, reason: "2026年9月14日至2026年9月15日参与实验中心，值班", start: "2026-09-14", end: "2026-09-15" },
  ],
  [{ name: "周宁", volunteerId: "000000000000000002", hours: 8, reason: "2026年9月14日至2026年9月15日参与实验中心，值班", start: "2026-09-14", end: "2026-09-15" }],
);
assert(repeatReport.already.length === 1, "审核表里已经录入过的记录应被标出");
assert(repeatReport.exact.length === 1, "台账里完全相同的两条应被标出");
assert(repeatReport.people[0].repeat, "有重复的人应被标出");
const nationalId = "410102200503151232";
assert(looksLikeNationalId(nationalId), "示例身份证号应能识别");
assert(schoolYearRange("2026-12-01").start === "2026-09-10" && schoolYearRange("2026-12-01").end === "2027-06-01", "学年中应统计当年 9 月 10 日到次年 6 月 1 日");
assert(schoolYearRange("2026-07-15").start === "2025-09-10" && schoolYearRange("2026-07-15").end === "2026-06-01", "暑假应统计刚结束的学年");
const months = monthBuckets(
  [
    { hours: 40, reason: "值班", start: "2026-09-14" },
    { hours: 5, reason: "三下乡", start: "2026-09-20" },
  ],
  "2026-09-10",
  "2027-06-01",
);
assert(months.length === 10 && months[0].key === "2026-09" && months[0].hours === 40 && months.at(-1).key === "2027-06", "月份图应按学年列出，并排除三下乡");

const ledgerText = [
  "姓名\t志愿者编号\t荣誉时长\t补录原因",
  "周宁\t000000000000000002\t40\t2026年9月14日至2026年10月1日参与实验中心管理员志愿活动，认真值班",
  "周宁\t000000000000000002\t16\t2026年11月1日至2026年11月2日参与实验中心，整理材料",
  "周宁\t000000000000000002\t24\t2026年7月10日至2026年7月12日参与三下乡社会实践，走访农户",
  "陈晨\t000000000000000009\t8\t2027年3月2日参与鲲鹏书院，整理团关系材料",
  "林可\t000000000000000004\t10\t寒假志愿活动，整理图书",
  "志小汇\t000000000000000001\t12\t2026年8月1日至2026年8月3日参与社区服务，整理档案",
  "周宁\t000000000000000002\t40\t2026年9月14日至2026年10月1日参与实验中心管理员志愿活动，认真值班",
].join("\n");
const ledgerParsed = parseLedgerText(ledgerText);
assert(ledgerParsed.records.length === 7, `台账应读出 7 条，实际 ${ledgerParsed.records.length}`);
const looseLedger = parseLedgerText("周宁 000000000000000002 16 2026年11月1日至2026年11月2日参与实验中心，整理材料");
assert(looseLedger.records.length === 1 && looseLedger.records[0].hours === 16, "没有表头的粘贴行也应能识别");
const ledgerMerged = mergeRecords([], ledgerParsed.records);
assert(ledgerMerged.added === 6 && ledgerMerged.duplicate === 1, "同一条贴两次应只保留一条");
const ledgerSummary = summarize(ledgerMerged.records, "2026-09-10", "2027-06-01", "2026-09-10", "2027-01-31");
const zhou = ledgerSummary.people.find((person) => person.name === "周宁");
assert(zhou.yearHours === 56 && zhou.sanxiaHours === 24 && zhou.periodHours === 56, `周宁学年、三下乡或秋季时长不对：${JSON.stringify(zhou)}`);
assert(ledgerSummary.people.find((person) => person.name === "陈晨").periodHours === 0, "春季记录不应计入秋季");
assert(ledgerSummary.totals.yearHours === 64, `学年合计应为 64，实际 ${ledgerSummary.totals.yearHours}`);
assert(ledgerSummary.totals.sanxiaHours === 24, "三下乡应单独为 24");
assert(ledgerSummary.totals.outsideHours === 12, "暑假非三下乡应算学年外");
assert(ledgerSummary.totals.undatedHours === 10, "没有日期的时长应单独列出");
assert(ledgerSummary.totals.yearHours + ledgerSummary.totals.sanxiaHours + ledgerSummary.totals.outsideHours + ledgerSummary.totals.undatedHours === 110, "四类时长应覆盖全部记录");
const crossing = summarize(
  parseLedgerText("周宁\t000000000000000002\t8\t2026年6月1日至2026年9月20日参与实验中心，整理值班记录").records,
  "2026-09-10",
  "2027-06-01",
);
assert(crossing.totals.yearHours === 8 && crossing.totals.crossed === 1, "跨出学年边界的整段时长应计入，并标出条数");
const ledgerBook = XLSX.read(buildLedgerXlsx(ledgerSummary), { type: "array" });
const idCell = ledgerBook.Sheets["每人汇总"].C2;
assert(idCell.t === "s" && idCell.v === "000000000000000001", "汇总表里的志愿者编号必须保持文本");

function cleanRow(over) {
  return {
    name: "周宁",
    volunteerId: "000000000000000002",
    hours: "8",
    start: "2026-03-02",
    end: "2026-03-02",
    reason: "2026年3月2日参与实验中心管理员志愿活动，认真值班",
    reasonMode: "custom",
    ...over,
  };
}
const rosterPeople = [
  { name: "周宁", volunteerId: "000000000000000002" },
  { name: "陈晨", volunteerId: "000000000000000009" },
  { name: "陈晨", volunteerId: "000000000000000008" },
  { name: "志小汇", volunteerId: "411521001117627294" },
  { name: "林珂", volunteerId: "000000000000000007" },
];
const matched = review([cleanRow()], rosterPeople);
assert(!matched.issues[0].some((item) => /志愿汇|身份证/.test(item.text)), "姓名和编号都对上时不应报名单错误");
const wrongName = review([cleanRow({ name: "周某" })], rosterPeople);
assert(wrongName.issues[0].some((item) => item.level === "error" && item.text.includes("周宁") && item.fixes?.[0]?.name === "周宁"), "编号对上但姓名不同时应改成名单姓名");
const wrongId = review([cleanRow({ name: "周宁", volunteerId: "000000000000000003" })], rosterPeople);
assert(wrongId.issues[0].some((item) => item.text.includes("000000000000000002") && item.fixes?.[0]?.volunteerId === "000000000000000002"), "姓名唯一但编号不对时应给出名单编号");
const duplicates = review([cleanRow({ name: "陈晨", volunteerId: "000000000000000003" })], rosterPeople);
assert(duplicates.issues[0].some((item) => item.fixes?.length === 2), "同名多人时应列出每个编号，不能自动选");
const cardCase = review([cleanRow({ name: "林可", volunteerId: nationalId })], rosterPeople);
assert(cardCase.issues[0].some((item) => item.text.includes("身份证号") && item.text.includes("林珂")), "身份证号且姓名接近时应同时说明");
const absent = review([cleanRow({ name: "赵六", volunteerId: "000000000000000006" })], rosterPeople);
assert(absent.issues[0].some((item) => item.kind === "not-in-roster" && item.fixes?.[0]?.addToRoster), "姓名和编号都不在名单里才可以加入名单");
assert(!wrongName.issues[0].some((item) => item.fixes?.some((fix) => fix.addToRoster)), "编号对上但姓名不对时不能加入名单");
assert(!duplicates.issues[0].some((item) => item.fixes?.some((fix) => fix.addToRoster)), "重名时不能加入名单");
assert(!cardCase.issues[0].some((item) => item.fixes?.some((fix) => fix.addToRoster)), "姓名接近已有同学时不能加入名单");
const withoutRoster = review([cleanRow({ name: "赵六", volunteerId: "000000000000000006" })]);
assert(!withoutRoster.issues[0].some((item) => /志愿汇名单|身份证/.test(item.text)), "没导入名单时不做姓名编号核对");

const rosterBook = XLSX.utils.book_new();
const rosterSheet = XLSX.utils.aoa_to_sheet([
  ["姓名", "志愿者编号", "身份证号"],
  ["周宁", "000000000000000002", "410102200503151232"],
  ["坏编号", 123456789012345680, ""],
]);
rosterSheet.B2 = { t: "s", v: "000000000000000002" };
XLSX.utils.book_append_sheet(rosterBook, rosterSheet, "成员");
const rosterParsed = parseRoster(XLSX.write(rosterBook, { type: "array", bookType: "xlsx" }));
assert(rosterParsed.people.length === 1 && rosterParsed.people[0].name === "周宁", "名单应读出文本编号，并跳过被存成数字的编号");
assert(rosterParsed.numeric === 1, "被存成数字的编号应单独计数");

const parsed = parseWorkbook(fs.readFileSync(source));
assert(!parsed.error, parsed.error);
assert(parsed.rows.length === 135, `应读到 135 行，实际 ${parsed.rows.length}`);
const result = review(parsed.rows);
const missing = result.issues.filter((list) => list.some((item) => item.text.includes("没有起止日期"))).length;
assert(missing === 107, `缺少日期应为 107，实际 ${missing}`);
const borderline = parsed.rows.findIndex((row) => Number(row.hours) === 180);
assert(borderline >= 0, "没有找到 180 小时的边界记录");
assert(result.issues[borderline].some((item) => item.level === "warn" && item.text.includes("不把开始当天")), "180 小时应提示间隔算法可能超限");
assert(result.summary.hours === 12409.05, `总时长应为 12409.05，实际 ${result.summary.hours}`);
assert(result.summary.people === 122, `去重人数应为 122，实际 ${result.summary.people}`);
assert(result.summary.errors > 0, "这批数据应有错误");

const prepared = exportableRows(parsed.rows);
const xls = buildXls(prepared);
const xlsPath = path.join(outDir, "roundtrip.xls");
fs.writeFileSync(xlsPath, xls);
const org = {
  name: "中原工学院青总软件学院支队",
  admin: "吴奇正",
  phone: "13373944688",
  region: "河南省郑州市中原区",
  date: "2026-10-26",
};
const lines = letterLines(org, prepared);
assert(lines.some((line) => line.includes("黎悦等122位志愿者")), lines.find((line) => line.startsWith("志愿者姓名")) || "没有姓名行");
assert(lines.some((line) => line.includes("等122人")), "编号行人数不对");
assert(lines.some((line) => line.includes("黎悦等107人")), "春季学期分组人数不对");
assert(lines.some((line) => line.includes("12409.05")), "担保书总时长不对");
const docx = await buildDocx(org, prepared);
const docxPath = path.join(outDir, "letter.docx");
fs.writeFileSync(docxPath, docx);
assert(groupByReason(parsed.rows).length === 5, "应分成 5 个活动");

const verify = spawnSync(
  "python",
  [
    "-c",
    `
import xlrd
from docx import Document
p = r"${xlsPath.replace(/\\/g, "\\\\")}"
book = xlrd.open_workbook(p, formatting_info=True)
sh = book.sheet_by_index(0)
assert sh.nrows == 138, sh.nrows
assert "志愿者荣誉时数导入模板" in str(sh.cell_value(0,0))
assert (0, 1, 0, 5) in sh.merged_cells and (1, 2, 0, 5) in sh.merged_cells
note = book.font_list[book.xf_list[sh.cell_xf_index(1, 0)].font_index]
assert book.colour_map[note.colour_index][0] > 180
head = book.xf_list[sh.cell_xf_index(2, 0)]
assert head.background.pattern_colour_index == 48
assert sh.colinfo_map[4].width > 20000
assert sh.cell_value(2,1).startswith("姓名")
assert sh.cell_value(3,1) == "黎悦"
assert sh.cell_type(3, 2) == xlrd.XL_CELL_TEXT
assert str(sh.cell_value(3,2)).replace(".0","") == "411521001117627294"
assert abs(float(sh.cell_value(3,3)) - 131) < 1e-6
assert "春季学期" in str(sh.cell_value(3,4))
doc = Document(r"${docxPath.replace(/\\/g, "\\\\")}")
text = "\\n".join(par.text for par in doc.paragraphs)
assert "12409.05" in text
assert "黎悦等122位志愿者" in text
assert "志愿汇" in text
assert any(run.underline for par in doc.paragraphs for run in par.runs if run.text.strip())
print("verified", sh.nrows)
`,
  ],
  { encoding: "utf-8" },
);
if (verify.status !== 0) {
  console.error(verify.stdout);
  console.error(verify.stderr);
  process.exit(verify.status || 1);
}
console.log(verify.stdout.trim());
console.log(`rows ${parsed.rows.length} errors ${result.summary.errors} warnings ${result.summary.warnings}`);
