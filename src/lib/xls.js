import { TEMPLATE_BOF, TEMPLATE_COLS, TEMPLATE_PREFIX, TEMPLATE_SETUP, TEMPLATE_TAIL } from "./xlsParts.js";

const HOURS_HEADER = "荣誉时数值*\n（单位：小时，请直接填写数字）";
const XF_TITLE = 109;
const XF_TITLE_END = 110;
const XF_NOTE = 111;
const XF_NOTE_END = 112;
const XF_HEAD = 113;
const XF_HEAD_HOURS = 114;
const XF_HEAD_REASON = 115;
const XF_TEXT = 117;
const XF_NUMBER = 118;
const SST_LIMIT = 8224;

function b64(value) {
  const bin = atob(value);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
  return out;
}

const TEMPLATE_HEAD = b64(TEMPLATE_PREFIX);
const SHEET_BOF = b64(TEMPLATE_BOF);
const SHEET_SETUP = b64(TEMPLATE_SETUP);
const SHEET_COLS = b64(TEMPLATE_COLS);
const WORKBOOK_TAIL = b64(TEMPLATE_TAIL);

function concat(parts) {
  let len = 0;
  parts.forEach((part) => {
    len += part.length;
  });
  const out = new Uint8Array(len);
  let offset = 0;
  parts.forEach((part) => {
    out.set(part, offset);
    offset += part.length;
  });
  return out;
}

function record(type, payload) {
  const out = new Uint8Array(4 + payload.length);
  const view = new DataView(out.buffer);
  view.setUint16(0, type, true);
  view.setUint16(2, payload.length, true);
  out.set(payload, 4);
  return out;
}

function setU16(buf, offset, n) {
  new DataView(buf.buffer, buf.byteOffset, buf.byteLength).setUint16(offset, n, true);
}

function setU32(buf, offset, n) {
  new DataView(buf.buffer, buf.byteOffset, buf.byteLength).setUint32(offset, n, true);
}

function encodeString(text) {
  const value = String(text ?? "");
  let high = false;
  for (let i = 0; i < value.length; i += 1) {
    if (value.charCodeAt(i) > 255) {
      high = true;
      break;
    }
  }
  const out = new Uint8Array(3 + (high ? value.length * 2 : value.length));
  setU16(out, 0, value.length);
  out[2] = high ? 1 : 0;
  if (high) {
    for (let i = 0; i < value.length; i += 1) {
      const code = value.charCodeAt(i);
      out[3 + i * 2] = code & 255;
      out[4 + i * 2] = code >> 8;
    }
  } else {
    for (let i = 0; i < value.length; i += 1) out[3 + i] = value.charCodeAt(i);
  }
  return out;
}

function buildSst(strings) {
  const items = strings.map(encodeString);
  const chunks = [];
  let current = [new Uint8Array(8)];
  const head = new DataView(current[0].buffer);
  head.setUint32(0, strings.length, true);
  head.setUint32(4, strings.length, true);
  let used = 8;
  let first = true;

  function flush() {
    const payloadLen = current.reduce((sum, part) => sum + part.length, 0);
    const rec = new Uint8Array(4 + payloadLen);
    const view = new DataView(rec.buffer);
    view.setUint16(0, first ? 0x00fc : 0x003c, true);
    view.setUint16(2, payloadLen, true);
    let offset = 4;
    current.forEach((part) => {
      rec.set(part, offset);
      offset += part.length;
    });
    chunks.push(rec);
    current = [];
    used = 0;
    first = false;
  }

  items.forEach((item) => {
    if (item.length > SST_LIMIT) {
      throw new Error("有一条补录原因过长，请缩短到几百字以内。");
    }
    if (used + item.length > SST_LIMIT) flush();
    current.push(item);
    used += item.length;
  });
  if (current.length) flush();
  return concat(chunks);
}

function label(row, col, sstIndex, xf) {
  const payload = new Uint8Array(10);
  const view = new DataView(payload.buffer);
  view.setUint16(0, row, true);
  view.setUint16(2, col, true);
  view.setUint16(4, xf, true);
  view.setUint32(6, sstIndex, true);
  return record(0x00fd, payload);
}

function number(row, col, value, xf) {
  const payload = new Uint8Array(14);
  const view = new DataView(payload.buffer);
  view.setUint16(0, row, true);
  view.setUint16(2, col, true);
  view.setUint16(4, xf, true);
  view.setFloat64(6, value, true);
  return record(0x0203, payload);
}

function blank(row, col, xf) {
  const payload = new Uint8Array(6);
  const view = new DataView(payload.buffer);
  view.setUint16(0, row, true);
  view.setUint16(2, col, true);
  view.setUint16(4, xf, true);
  return record(0x0201, payload);
}

function mergeCells() {
  const payload = new Uint8Array(18);
  const view = new DataView(payload.buffer);
  view.setUint16(0, 2, true);
  view.setUint16(2, 0, true);
  view.setUint16(4, 0, true);
  view.setUint16(6, 0, true);
  view.setUint16(8, 4, true);
  view.setUint16(10, 1, true);
  view.setUint16(12, 1, true);
  view.setUint16(14, 0, true);
  view.setUint16(16, 4, true);
  return record(0x00e5, payload);
}

function rowRecord(row, height) {
  const payload = new Uint8Array(16);
  const view = new DataView(payload.buffer);
  view.setUint16(0, row, true);
  view.setUint16(2, 0, true);
  view.setUint16(4, 5, true);
  view.setUint16(6, height, true);
  view.setUint16(12, 0x0100, true);
  view.setUint16(14, 0x000f, true);
  return record(0x0208, payload);
}

function dimensions(rowCount) {
  const payload = new Uint8Array(14);
  const view = new DataView(payload.buffer);
  view.setUint32(0, 0, true);
  view.setUint32(4, 3 + rowCount, true);
  view.setUint16(8, 0, true);
  view.setUint16(10, 5, true);
  return record(0x0200, payload);
}

function boundsheet(offset) {
  const name = "Sheet1";
  const payload = new Uint8Array(8 + name.length * 2);
  const view = new DataView(payload.buffer);
  view.setUint32(0, offset, true);
  payload[6] = name.length;
  payload[7] = 1;
  for (let i = 0; i < name.length; i += 1) payload[8 + i * 2] = name.charCodeAt(i);
  return record(0x0085, payload);
}

function writeName(entry, offset, name) {
  for (let i = 0; i < name.length; i += 1) {
    const code = name.charCodeAt(i);
    entry[offset + i * 2] = code & 255;
    entry[offset + i * 2 + 1] = code >> 8;
  }
  setU16(entry, offset + 64, (name.length + 1) * 2);
}

function buildCfb(stream) {
  const sector = 512;
  const paddedLen = Math.max(4096, Math.ceil(stream.length / sector) * sector);
  const padded = new Uint8Array(paddedLen);
  padded.set(stream);
  const dataSectors = paddedLen / sector;
  let fatCount = 1;
  while (Math.ceil((dataSectors + fatCount + 1) / 128) > fatCount) fatCount += 1;
  if (fatCount > 109) throw new Error("表格太大，请拆开后再导出。");

  const fatStart = dataSectors;
  const dirStart = dataSectors + fatCount;
  const fat = new Uint32Array(fatCount * 128);
  fat.fill(0xffffffff);
  for (let i = 0; i < dataSectors - 1; i += 1) fat[i] = i + 1;
  fat[dataSectors - 1] = 0xfffffffe;
  for (let i = 0; i < fatCount; i += 1) fat[fatStart + i] = 0xfffffffd;
  fat[dirStart] = 0xfffffffe;

  const header = new Uint8Array(sector);
  header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  setU16(header, 0x18, 0x003e);
  setU16(header, 0x1a, 0x0003);
  setU16(header, 0x1c, 0xfffe);
  setU16(header, 0x1e, 9);
  setU16(header, 0x20, 6);
  setU32(header, 0x2c, fatCount);
  setU32(header, 0x30, dirStart);
  setU32(header, 0x38, 4096);
  setU32(header, 0x3c, 0xfffffffe);
  setU32(header, 0x44, 0xfffffffe);
  for (let i = 0; i < 109; i += 1) setU32(header, 0x4c + i * 4, 0xffffffff);
  for (let i = 0; i < fatCount; i += 1) setU32(header, 0x4c + i * 4, fatStart + i);

  const dir = new Uint8Array(sector);
  writeName(dir, 0, "Root Entry");
  dir[66] = 5;
  dir[67] = 1;
  setU32(dir, 68, 0xffffffff);
  setU32(dir, 72, 0xffffffff);
  setU32(dir, 76, 1);
  setU32(dir, 116, 0xfffffffe);
  writeName(dir, 128, "Workbook");
  dir[128 + 66] = 2;
  dir[128 + 67] = 1;
  setU32(dir, 128 + 68, 0xffffffff);
  setU32(dir, 128 + 72, 0xffffffff);
  setU32(dir, 128 + 76, 0xffffffff);
  setU32(dir, 128 + 116, 0);
  setU32(dir, 128 + 120, paddedLen);

  const fatBytes = new Uint8Array(fat.buffer);
  const out = new Uint8Array(sector + paddedLen + fatBytes.length + sector);
  out.set(header, 0);
  out.set(padded, sector);
  out.set(fatBytes, sector + paddedLen);
  out.set(dir, sector + paddedLen + fatBytes.length);
  return out;
}

export function buildXls(rows) {
  const strings = ["志愿者荣誉时数导入模板", "导入说明：带*的单元格必填；", "序号", "姓名*", "志愿者编号*", HOURS_HEADER, "补录原因*"];
  rows.forEach((row) => {
    strings.push(row.name, row.volunteerId, row.reason);
  });
  const sst = buildSst(strings);
  const headerXf = [XF_HEAD, XF_HEAD, XF_HEAD, XF_HEAD_HOURS, XF_HEAD_REASON];
  const sheet = [SHEET_BOF, SHEET_SETUP, SHEET_COLS, dimensions(rows.length)];
  sheet.push(rowRecord(0, 402), label(0, 0, 0, XF_TITLE));
  sheet.push(blank(0, 1, XF_TITLE), blank(0, 2, XF_TITLE), blank(0, 3, XF_TITLE), blank(0, 4, XF_TITLE_END));
  sheet.push(rowRecord(1, 285), label(1, 0, 1, XF_NOTE));
  sheet.push(blank(1, 1, XF_NOTE), blank(1, 2, XF_NOTE), blank(1, 3, XF_NOTE), blank(1, 4, XF_NOTE_END));
  sheet.push(rowRecord(2, 566));
  for (let col = 0; col < 5; col += 1) sheet.push(label(2, col, 2 + col, headerXf[col]));

  let sstIndex = 7;
  rows.forEach((row, index) => {
    const r = 3 + index;
    sheet.push(rowRecord(r, 300));
    sheet.push(number(r, 0, index + 1, XF_NUMBER));
    sheet.push(label(r, 1, sstIndex, XF_TEXT));
    sstIndex += 1;
    sheet.push(label(r, 2, sstIndex, XF_TEXT));
    sstIndex += 1;
    sheet.push(number(r, 3, row.hours, XF_NUMBER));
    sheet.push(label(r, 4, sstIndex, XF_TEXT));
    sstIndex += 1;
  });
  sheet.push(mergeCells(), record(0x000a, new Uint8Array(0)));

  const sheetBytes = concat(sheet);
  const workbookEof = record(0x000a, new Uint8Array(0));
  const sheetRecord = boundsheet(0);
  const offset = TEMPLATE_HEAD.length + sheetRecord.length + WORKBOOK_TAIL.length + sst.length + workbookEof.length;
  const stream = concat([TEMPLATE_HEAD, boundsheet(offset), WORKBOOK_TAIL, sst, workbookEof, sheetBytes]);
  return buildCfb(stream);
}
