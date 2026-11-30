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

export function letterLines(org, rows) {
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
  const nameLine = count === 1 ? `志愿者姓名：${first.name}` : `志愿者姓名：${first.name}等${count}位志愿者`;
  const idLine = count === 1 ? `志愿者编号：${first.volunteerId}(详见导入表格)` : `志愿者编号：${first.volunteerId}等${count}人(详见导入表格)`;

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
  const date = formatCn(org.date);

  return [
    "组织添加荣誉时数担保书",
    "担保组织：",
    `组织名称：${org.name || ""}`,
    `管理员姓名：${org.admin || ""}`,
    `联系电话：${org.phone || ""}`,
    `组织所在省市区：${org.region || ""}`,
    "被担保志愿者：",
    nameLine,
    idLine,
    `添加荣誉时数的具体理由：${reasonText}。`,
    `本次共计添加荣誉时长${formatHours(cents / 100)}小时；`,
    "担保组织郑重承诺:",
    "1.已对本次申请添加的荣誉时数信息进行了严格审核,保证其真实性、准确性和完整性。",
    "2.如该时数记录在平台公示或后续任何环节受到质疑或志愿者本人否认，担保组织承诺在收到平台通知后3个工作日内，提供充分、有效的证明材料进行解释和澄清。",
    "3.若担保组织未能按时提供有效解释或经平台审查认定该时长存在虚假、夸大、重复计算等违规情形，担保组织自愿承担由此产生的一切后果。平台有权撤销该时数记录，并根据平台规则对担保组织和相关责任人采取包括但不限于以下措施:暂停或取消组织在平台的相关权限、在平台公示违规行为、记录信用黑名单。",
    "此致",
    "“志愿汇”平台运营方",
    "管理员签名：",
    `担保组织: ${org.name || ""}`,
    date,
    "",
    "担保组织：（盖章）",
    date,
  ];
}

function paragraph(text, title) {
  const size = title ? 36 : 24;
  const align = title ? `<w:jc w:val="center"/>` : "";
  const bold = title ? "<w:b/>" : "";
  const spacing = title ? `w:before="120" w:after="280"` : `w:after="80" w:line="360" w:lineRule="auto"`;
  return `<w:p><w:pPr>${align}<w:spacing ${spacing}/></w:pPr><w:r><w:rPr>${bold}<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr><w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

export async function buildDocx(org, rows) {
  const body = letterLines(org, rows)
    .map((line, index) => paragraph(line, index === 0))
    .join("");
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1800" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`;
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
