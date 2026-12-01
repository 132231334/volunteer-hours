import JSZip from "jszip";
import { formatCn } from "./dates.js";
import { formatHours, groupByReason } from "./validate.js";

function escapeXml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function plain(text, size = 18) {
  return { text, size };
}

function filled(text, size = 15) {
  return { text, size, underline: true };
}

function dateRuns(iso, size = 16) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ""));
  if (!match) return [plain(formatCn(iso), size)];
  return [
    filled(match[1], size),
    plain("年", size),
    filled(String(Number(match[2])), size),
    plain("月", size),
    filled(String(Number(match[3])), size),
    plain("日", size),
  ];
}

function letterParagraphs(org, rows) {
  if (!rows.length) return [];
  const seen = new Set();
  const people = [];
  rows.forEach((row) => {
    const id = row.volunteerId;
    if (!seen.has(id)) {
      seen.add(id);
      people.push(row);
    }
  });
  const count = people.length;
  const first = people[0];
  const reasonText = groupByReason(rows)
    .map((group) => {
      const who = group.rows.length === 1 ? group.rows[0].name : `${group.rows[0].name}等${group.rows.length}人`;
      const reason = group.reason.replace(/[。；;\s]+$/g, "");
      if (/^参与/.test(reason)) return `${who}${reason}`;
      return `${who}于${reason}`;
    })
    .join("；");
  let cents = 0;
  rows.forEach((row) => {
    cents += Math.round(row.hours * 100);
  });

  return [
    { align: "center", firstLine: 840, runs: [plain("组织添加荣誉时数担保书", 21)] },
    { runs: [plain("担保组织：")] },
    { firstLine: 360, runs: [plain("组织名称： "), filled(org.name || "")] },
    { firstLine: 360, runs: [plain("管理员姓名:\t"), filled(org.admin || "")] },
    { firstLine: 482, runs: [plain("联系电话：\t"), filled(org.phone || "")] },
    { firstLine: 397, runs: [plain("组织所在省市区：\t"), filled(org.region || "")] },
    { runs: [plain("被担保志愿者：")] },
    { firstLine: 360, runs: [plain("志愿者姓名："), filled(`${first.name}等${count}位志愿者`)] },
    { firstLine: 360, runs: [plain("志愿者编号 ："), filled(`${first.volunteerId}等${count}人(详见导入表格)`)] },
    { firstLine: 360, runs: [plain("添加荣誉时数的具体理由："), filled(`${reasonText}。`)] },
    { firstLine: 540, runs: [plain("本次共计添加荣誉时长"), filled(formatHours(cents / 100), 18), plain("小时；")] },
    { firstLine: 360, runs: [plain("担保组织郑重承诺:")] },
    { firstLine: 360, runs: [plain("1.已对本次申请添加的荣誉时数信息进行了严格审核,保证其真实性、准确性和完整性。")] },
    { firstLine: 360, runs: [plain("2.如该时数记录在平台公示或后续任何环节受到质疑或志愿者本人否认，担保组织承诺在收到平台通知后3个工作日内，提供充分、有效的证明材料进行解释和澄清。")] },
    { firstLine: 360, runs: [plain("3.若担保组织未能按时提供有效解释或经平台审查认定该时长存在虚假、夸大、重复计算等违规情形，担保组织自愿承担由此产生的一切后果。平台有权撤销该时数记录，并根据平台规则对担保组织和相关责任人采取包括但不限于以下措施:暂停或取消组织在平台的相关权限、在平台公示违规行为、记录信用黑名单。")] },
    { runs: [plain("此致")] },
    { firstLine: 360, runs: [plain("“志愿汇”平台运营方")] },
    { align: "center", left: 4410, runs: [plain("管理员签名：", 16)] },
    { align: "right", runs: [plain("担保组织: ", 16), filled(org.name || "", 16)] },
    { align: "right", runs: dateRuns(org.date) },
    { align: "right", runs: [plain("", 16)] },
    { align: "right", left: 4410, runs: [plain("担保组织：（盖章）", 16)] },
    { align: "right", left: 4410, firstLine: 160, runs: dateRuns(org.date) },
  ];
}

export function letterLines(org, rows) {
  return letterParagraphs(org, rows).map((paragraph) => paragraph.runs.map((run) => run.text).join(""));
}

function runXml(run) {
  const size = run.size || 18;
  const underline = run.underline ? `<w:u w:val="single"/>` : "";
  return `<w:r><w:rPr>${underline}<w:rFonts w:ascii="等线" w:hAnsi="等线" w:eastAsia="等线"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr><w:t xml:space="preserve">${escapeXml(run.text)}</w:t></w:r>`;
}

function paragraphXml(paragraph) {
  const align = paragraph.align ? `<w:jc w:val="${paragraph.align}"/>` : "";
  const indent = [
    paragraph.left == null ? "" : `w:left="${paragraph.left}"`,
    paragraph.firstLine == null ? "" : `w:firstLine="${paragraph.firstLine}"`,
  ].filter(Boolean).join(" ");
  const ind = indent ? `<w:ind ${indent}/>` : "";
  const runs = paragraph.runs.map((run) => runXml(run)).join("");
  return `<w:p><w:pPr>${align}${ind}<w:spacing w:line="420" w:lineRule="exact"/></w:pPr>${runs}</w:p>`;
}

export async function buildDocx(org, rows) {
  const body = letterParagraphs(org, rows).map(paragraphXml).join("");
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1213" w:right="1800" w:bottom="1100" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file("word/document.xml", document);
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`,
  );
  return zip.generateAsync({ type: "uint8array" });
}
