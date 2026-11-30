import fs from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { parseWorkbook } from "../src/lib/parseSheet.js";
import { review, exportableRows, groupByReason } from "../src/lib/validate.js";
import { buildXls } from "../src/lib/xls.js";
import { buildDocx, letterLines } from "../src/lib/docx.js";
import { inclusiveDays, parseDatesFromText } from "../src/lib/dates.js";
import { applyDatesToReason } from "../src/lib/reason.js";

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
sh = xlrd.open_workbook(p).sheet_by_index(0)
assert sh.nrows == 138, sh.nrows
assert "志愿者荣誉时数导入模板" in str(sh.cell_value(0,0))
assert sh.cell_value(2,1).startswith("姓名")
assert sh.cell_value(3,1) == "黎悦"
assert str(sh.cell_value(3,2)).replace(".0","") == "411521001117627294"
assert abs(float(sh.cell_value(3,3)) - 131) < 1e-6
assert "春季学期" in str(sh.cell_value(3,4))
doc = Document(r"${docxPath.replace(/\\/g, "\\\\")}")
text = "\\n".join(par.text for par in doc.paragraphs)
assert "12409.05" in text
assert "黎悦等122位志愿者" in text
assert "志愿汇" in text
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
