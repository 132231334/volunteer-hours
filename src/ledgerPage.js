import { parseWorkbook } from "./lib/parseSheet.js";
import { formatHours } from "./lib/validate.js";
import {
  buildLedgerXlsx,
  fromSheetRows,
  mergeRecords,
  parseLedgerText,
  recordKey,
  schoolYearRange,
  summarize,
} from "./lib/ledger.js";

const LEDGER_KEY = "zyh-ledger";
const GUEST_LEDGER_KEY = "zyh-guest-ledger";

function download(bytes, filename, mime) {
  const blob = new Blob([bytes], { type: mime });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 1000);
}

function sampleRecords() {
  return parseLedgerText(
    [
      "姓名\t志愿者编号\t荣誉时长\t补录原因",
      "周宁\t000000000000000002\t40\t2026年9月14日至2026年10月1日参与实验中心管理员志愿活动，认真值班",
      "周宁\t000000000000000002\t16\t2026年11月1日至2026年11月2日参与实验中心，整理材料",
      "周宁\t000000000000000002\t24\t2026年7月10日至2026年7月12日参与三下乡社会实践，走访农户",
      "陈晨\t000000000000000009\t8\t2027年3月2日参与鲲鹏书院，整理团关系材料",
      "林可\t000000000000000004\t10\t寒假志愿活动，整理图书",
      "志小汇\t000000000000000001\t12\t2026年8月1日至2026年8月3日参与社区服务，整理档案",
    ].join("\n"),
  ).records;
}

function stamp(records, label, actor) {
  const batchId = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
  const batchAt = new Date().toISOString();
  const batchBy = actor || "这台浏览器";
  return records.map((record) => ({ ...record, batchId, batchAt, batchBy, batchLabel: label }));
}

export async function compressPhoto(file) {
  if (!file || !String(file.type || "").startsWith("image/")) {
    throw new Error("担保书照片请选图片文件。");
  }
  const bitmap = await createImageBitmap(file);
  const max = 1400;
  const scale = Math.min(1, max / Math.max(bitmap.width, bitmap.height));
  const width = Math.max(1, Math.round(bitmap.width * scale));
  const height = Math.max(1, Math.round(bitmap.height * scale));
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  canvas.getContext("2d").drawImage(bitmap, 0, 0, width, height);
  bitmap.close?.();
  const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/jpeg", 0.72));
  if (!blob) throw new Error("这张照片没有处理成功，请换一张再试。");
  if (blob.size > 700 * 1024) throw new Error("这张照片压缩后仍然太大，请换一张较小的。");
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    binary += String.fromCharCode(...bytes.subarray(i, i + step));
  }
  return `data:image/jpeg;base64,${btoa(binary)}`;
}

function clock(iso) {
  const date = new Date(iso || "");
  if (Number.isNaN(date.getTime())) return "";
  const pad = (value) => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

export function bindLedger({ getReviewRows, onPersist, cloudNote, getActor }) {
  const $ = (id) => document.getElementById(id);
  const state = { records: [], source: "", office: false, clearArmed: false, armedBatch: "", armedPartial: "", armedKeys: [] };
  const year = schoolYearRange();
  $("yearStart").value = year.start;
  $("yearEnd").value = year.end;

  function writeLocal() {
    if (state.office) return true;
    try {
      if (state.source === "file") localStorage.setItem(GUEST_LEDGER_KEY, JSON.stringify(state.records));
      else localStorage.removeItem(GUEST_LEDGER_KEY);
    } catch {
      $("ledgerNote").textContent = "这次的台账已经能统计，但这台浏览器存不下。关闭页面前请先下载汇总表。";
      return false;
    }
    return true;
  }

  function persist(options) {
    if (state.source !== "file") return;
    if (!writeLocal()) return;
    onPersist?.(state.records, options);
  }

  function addRecords(incoming, note, label) {
    const merged = mergeRecords(state.records, stamp(incoming, label, getActor?.()));
    state.records = merged.records;
    state.source = "file";
    state.clearArmed = false;
    state.armedBatch = "";
    state.armedPartial = "";
    state.armedKeys = [];
    persist();
    $("ledgerNote").textContent = `${note}新加入 ${merged.added} 条，跳过重复 ${merged.duplicate} 条。现在共 ${merged.records.length} 条。这次导入可以在下面整批删掉，或勾掉其中几条。`;
    render();
  }

  function removeRecords(predicate, note) {
    state.records = state.records.filter((record) => !predicate(record));
    state.clearArmed = false;
    state.armedBatch = "";
    state.armedPartial = "";
    state.armedKeys = [];
    if (!state.records.length) {
      state.source = "file";
      persist({ replace: true });
      state.source = "";
    } else {
      if (state.source !== "file") state.source = "file";
      persist({ replace: true });
    }
    $("ledgerNote").textContent = note;
    render();
  }

  function render() {
    const summary = summarize(state.records, $("yearStart").value, $("yearEnd").value, $("periodStart").value, $("periodEnd").value);
    const cards = [
      ["记录", summary.totals.records, ""],
      ["志愿者", summary.totals.people, ""],
      ["学年时长", formatHours(summary.totals.yearHours), ""],
      ["三下乡", formatHours(summary.totals.sanxiaHours), ""],
      ["所选时段", summary.periodReady ? formatHours(summary.totals.periodHours) : "—", ""],
      ["未识别日期", formatHours(summary.totals.undatedHours), summary.totals.undatedHours ? "warn" : ""],
    ];
    $("ledgerStats").innerHTML = cards
      .map(([label, value, cls]) => `<div class="stat ${cls}"><strong>${value}</strong><span>${label}</span></div>`)
      .join("");

    const onlyUndated = $("ledgerUndatedOnly").checked;
    const people = onlyUndated ? summary.people.filter((person) => person.undatedHours > 0) : summary.people;
    const body = $("ledgerRows");
    body.innerHTML = "";
    people.forEach((person, index) => {
      const tr = document.createElement("tr");
      const name = person.extraNames.length ? `${person.name}（另有：${person.extraNames.join("、")}）` : person.name;
      const cells = [
        index + 1,
        name,
        person.volunteerId,
        formatHours(person.yearHours),
        formatHours(person.sanxiaHours),
        summary.periodReady ? formatHours(person.periodHours) : "—",
        formatHours(person.outsideHours),
        formatHours(person.undatedHours),
        person.count,
      ];
      cells.forEach((value, column) => {
        const td = document.createElement("td");
        td.textContent = String(value);
        if (column === 2) td.className = "id";
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    $("ledgerEmpty").hidden = people.length > 0;

    const undated = summary.details.filter((record) => record.kind === "undated");
    const box = $("ledgerUndatedList");
    box.innerHTML = "";
    if (undated.length) {
      const title = document.createElement("p");
      title.className = "hint";
      title.textContent = `有 ${undated.length} 条没有读出起止日期，没有计入学年、三下乡或所选时段。`;
      box.appendChild(title);
      undated.slice(0, 12).forEach((record) => {
        const line = document.createElement("p");
        line.className = "hint";
        line.textContent = `${record.name} ${record.volunteerId} ${record.hours} 小时：${record.reason || "原因是空的"}`;
        box.appendChild(line);
      });
      if (undated.length > 12) {
        const more = document.createElement("p");
        more.className = "hint";
        more.textContent = `还有 ${undated.length - 12} 条，下载的明细表里有全部。`;
        box.appendChild(more);
      }
    }

    const bits = [];
    if (summary.totals.crossed) bits.push(`有 ${summary.totals.crossed} 条日期跨出了学年边界，整段时长都计入了学年。`);
    if (summary.periodReady && summary.totals.periodCrossed) bits.push(`有 ${summary.totals.periodCrossed} 条跨出了所选时段，整段时长都计入了这个时段。`);
    $("ledgerRule").textContent = bits.join("");
    state.summary = summary;
    renderBatches();
  }

  function renderBatches() {
    const box = $("ledgerBatches");
    box.replaceChildren();
    if (!state.records.length || state.source === "sample") return;
    const groups = new Map();
    state.records.forEach((record) => {
      const id = record.batchId || "";
      if (!groups.has(id)) {
        groups.set(id, {
          id,
          at: record.batchAt || "",
          by: record.batchBy || "",
          label: record.batchLabel || "",
          records: [],
        });
      }
      groups.get(id).records.push(record);
      if (record.batchPhoto) groups.get(id).photo = record.batchPhoto;
      if (record.batchLetterDate) groups.get(id).letterDate = record.batchLetterDate;
    });
    const list = [...groups.values()].sort((left, right) => (right.at || "").localeCompare(left.at || ""));
    list.forEach((group) => {
      const card = document.createElement("div");
      card.className = "batch-card";
      const head = document.createElement("div");
      head.className = "import-row";
      const title = document.createElement("span");
      const hours = group.records.reduce((sum, record) => sum + Math.round(Number(record.hours) * 100), 0) / 100;
      const who = group.by ? `${group.by} ` : "";
      const when = clock(group.at);
      title.textContent = group.id
        ? `${when} ${who}${group.label || "导入"}，${group.records.length} 条，${hours} 小时`
        : `更早的导入，当时没有分开记。共 ${group.records.length} 条，${hours} 小时`;
      const drop = document.createElement("button");
      drop.type = "button";
      drop.className = "ghost";
      drop.textContent = state.armedBatch === (group.id || "older") ? "再点一次删除整次" : "删除这次导入";
      drop.addEventListener("click", () => {
        const key = group.id || "older";
        if (state.armedBatch !== key) {
          state.armedBatch = key;
          $("ledgerNote").textContent = "再点一次「删除这次导入」，这批记录会从这台浏览器和云端去掉，其他次导入还在。";
          render();
          return;
        }
        removeRecords(
          (record) => (record.batchId || "") === group.id,
          group.id ? "这次导入已删除，统计里不再计入。" : "更早的那一批已删除。",
        );
      });
      head.append(title, drop);
      card.append(head);
      if (group.id) card.append(renderLetter(group));

      const lines = document.createElement("div");
      lines.className = "batch-lines";
      group.records.forEach((record) => {
        const line = document.createElement("label");
        line.className = "batch-line";
        const boxInput = document.createElement("input");
        boxInput.type = "checkbox";
        boxInput.dataset.key = recordKey(record);
        boxInput.checked = state.armedPartial === (group.id || "older") && (state.armedKeys || []).includes(recordKey(record));
        const text = document.createElement("span");
        text.textContent = `${record.name} ${record.volunteerId} ${record.hours} 小时 ${record.reason || ""}`;
        line.append(boxInput, text);
        lines.append(line);
      });
      const partial = document.createElement("button");
      partial.type = "button";
      partial.className = "ghost";
      const partialKey = group.id || "older";
      partial.textContent = state.armedPartial === partialKey ? "再点一次删除选中" : "删除选中的行";
      partial.addEventListener("click", () => {
        if (state.armedPartial === partialKey && state.armedKeys?.length) {
          const dropKeys = new Set(state.armedKeys);
          const count = dropKeys.size;
          removeRecords((record) => dropKeys.has(recordKey(record)), `已去掉 ${count} 条，统计已按剩下的记录重算。`);
          return;
        }
        const keys = [...lines.querySelectorAll("input:checked")].map((input) => input.dataset.key);
        if (!keys.length) {
          $("ledgerNote").textContent = "先勾选要从统计里去掉的行。";
          return;
        }
        state.armedPartial = partialKey;
        state.armedKeys = keys;
        $("ledgerNote").textContent = `再点一次「删除选中的行」，会去掉 ${keys.length} 条。`;
        render();
      });
      card.append(lines, partial);
      box.append(card);
    });
  }

  function setPeriod(start, end) {
    $("periodStart").value = start;
    $("periodEnd").value = end;
    render();
  }

  $("ledgerAdd").addEventListener("click", () => {
    const parsed = parseLedgerText($("ledgerPaste").value);
    $("ledgerError").hidden = !parsed.error;
    $("ledgerError").textContent = parsed.error || "";
    if (!parsed.records.length) return;
    addRecords(parsed.records, "", "粘贴加入");
    $("ledgerPaste").value = "";
  });

  $("ledgerFile").addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;
    const parsed = parseWorkbook(await file.arrayBuffer());
    if (!parsed.rows.length) {
      $("ledgerError").hidden = false;
      $("ledgerError").textContent = parsed.error || "这张表里没有可以计入的记录。";
      return;
    }
    const converted = fromSheetRows(parsed.rows);
    $("ledgerError").hidden = !converted.skipped;
    $("ledgerError").textContent = converted.skipped ? `有 ${converted.skipped} 行缺少姓名、有效编号或时长，没有计入。` : "";
    if (converted.records.length) addRecords(converted.records, "", "Excel 加入");
  });

  $("ledgerFromReview").addEventListener("click", () => {
    const converted = fromSheetRows(getReviewRows());
    if (!converted.records.length) {
      $("ledgerNote").textContent = "当前审核表里没有能计入的记录。编号需要是 18 位文本，时长要大于 0。";
      return;
    }
    addRecords(converted.records, "", "当前审核表");
  });

  $("ledgerSample").addEventListener("click", () => {
    if (state.source === "file" && state.records.length) {
      $("ledgerNote").textContent = "已经有台账，示例不会覆盖。要看示例，先清空台账。";
      return;
    }
    state.records = sampleRecords();
    state.source = "sample";
    state.clearArmed = false;
    $("yearStart").value = "2026-09-10";
    $("yearEnd").value = "2027-06-01";
    $("ledgerError").hidden = true;
    $("ledgerNote").textContent = "这是示例台账，没有保存。周宁的三下乡在学年外面，林可没有日期，志小汇是暑假里的其他活动。";
    render();
  });

  $("ledgerClear").addEventListener("click", () => {
    if (!state.records.length) return;
    if (!state.clearArmed) {
      state.clearArmed = true;
      $("ledgerNote").textContent = "再点一次「清空台账」，已保存的导入记录会从这台浏览器和云端删掉。";
      return;
    }
    state.records = [];
    state.source = "file";
    state.clearArmed = false;
    persist({ replace: true });
    state.source = "";
    $("ledgerNote").textContent = "台账已清空。";
    render();
  });

  $("ledgerDownload").addEventListener("click", () => {
    if (!state.records.length) {
      $("ledgerNote").textContent = "还没有台账，先贴进志愿汇的导入记录。";
      return;
    }
    const yearName = `${$("yearStart").value.slice(0, 4)}-${$("yearEnd").value.slice(0, 4)}`;
    download(
      buildLedgerXlsx(state.summary),
      `${yearName}学年志愿时长汇总.xlsx`,
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
  });

  ["yearStart", "yearEnd", "periodStart", "periodEnd"].forEach((id) => {
    $(id).addEventListener("change", render);
  });
  $("ledgerUndatedOnly").addEventListener("change", render);
  $("periodAutumn").addEventListener("click", () => {
    const startYear = Number($("yearStart").value.slice(0, 4));
    if (!startYear) return;
    setPeriod(`${startYear}-09-10`, `${startYear + 1}-01-31`);
  });
  $("periodSpring").addEventListener("click", () => {
    const endYear = Number($("yearEnd").value.slice(0, 4));
    if (!endYear) return;
    setPeriod(`${endYear}-02-01`, `${endYear}-06-01`);
  });

  function readGuestRecords() {
    const legacy = localStorage.getItem(LEDGER_KEY);
    if (legacy != null && !localStorage.getItem(GUEST_LEDGER_KEY)) {
      try {
        const rows = JSON.parse(legacy);
        const guest = Array.isArray(rows) ? rows.filter((row) => row.batchBy === "游客") : [];
        if (guest.length) localStorage.setItem(GUEST_LEDGER_KEY, JSON.stringify(guest));
      } catch {
        localStorage.removeItem(GUEST_LEDGER_KEY);
      }
    }
    localStorage.removeItem(LEDGER_KEY);
    try {
      const saved = JSON.parse(localStorage.getItem(GUEST_LEDGER_KEY) || "null");
      return Array.isArray(saved) ? saved : [];
    } catch {
      return [];
    }
  }

  function showRecords(records) {
    state.records = records;
    state.source = records.length ? "file" : "";
    state.clearArmed = false;
    state.armedBatch = "";
    state.armedPartial = "";
    state.armedKeys = [];
    render();
  }

  showRecords(readGuestRecords());
  $("letterViewer").addEventListener("click", (event) => {
    if (event.target === $("letterViewer") || event.target.id === "letterViewerClose") {
      $("letterViewer").hidden = true;
      $("letterViewerImage").removeAttribute("src");
    }
  });

  function renderLetter(group) {
    const row = document.createElement("div");
    row.className = "batch-letter";
    if (group.photo) {
      const thumb = document.createElement("button");
      thumb.type = "button";
      thumb.className = "batch-photo";
      thumb.title = "点开查看担保书";
      const img = document.createElement("img");
      img.alt = "担保书照片";
      img.src = group.photo;
      thumb.append(img);
      thumb.addEventListener("click", () => openLetter(group.photo));
      row.append(thumb);
    }
    const meta = document.createElement("div");
    meta.className = "batch-letter-meta";
    const dateLabel = document.createElement("label");
    dateLabel.className = "letter-date";
    dateLabel.append("担保日期");
    const dateInput = document.createElement("input");
    dateInput.type = "date";
    dateInput.value = group.letterDate || "";
    dateInput.addEventListener("change", () => {
      saveBatchLetter(group.id, { letterDate: dateInput.value }, "担保日期已记在这次导入上。");
    });
    dateLabel.append(dateInput);
    meta.append(dateLabel);
    if (group.photo) {
      const view = document.createElement("button");
      view.type = "button";
      view.className = "ghost";
      view.textContent = "查看";
      view.addEventListener("click", () => openLetter(group.photo));
      meta.append(view);
    }
    const replace = document.createElement("label");
    replace.className = "file quiet";
    replace.textContent = group.photo ? "换一张" : "补担保书照片";
    const photoInput = document.createElement("input");
    photoInput.type = "file";
    photoInput.accept = "image/*";
    photoInput.addEventListener("change", async () => {
      const file = photoInput.files?.[0];
      photoInput.value = "";
      if (!file) return;
      try {
        const photo = await compressPhoto(file);
        saveBatchLetter(group.id, { photo }, group.photo ? "已换成新的担保书照片。" : "担保书照片已放在这次导入上。");
      } catch (error) {
        $("ledgerNote").textContent = error.message || "这张照片没有加上。";
      }
    });
    replace.append(photoInput);
    meta.append(replace);
    if (group.photo) {
      const remove = document.createElement("button");
      remove.type = "button";
      remove.className = "ghost";
      remove.textContent = "去掉照片";
      remove.addEventListener("click", () => {
        saveBatchLetter(group.id, { photo: "" }, "这张担保书照片已去掉，可以重新上传。担保日期还留着。");
      });
      meta.append(remove);
    }
    row.append(meta);
    return row;
  }

  function openLetter(src) {
    $("letterViewerImage").src = src;
    $("letterViewer").hidden = false;
  }

  function writeBatchMeta(records, batchId, meta) {
    if (!batchId) return records;
    let photo;
    let letterDate;
    records.forEach((record) => {
      if (record.batchId !== batchId) return;
      if (photo === undefined && record.batchPhoto) photo = record.batchPhoto;
      if (letterDate === undefined && record.batchLetterDate) letterDate = record.batchLetterDate;
    });
    if ("photo" in meta) photo = meta.photo || "";
    if ("letterDate" in meta) letterDate = meta.letterDate || "";
    let placed = false;
    return records.map((record) => {
      if (record.batchId !== batchId) return record;
      const next = { ...record };
      delete next.batchPhoto;
      delete next.batchLetterDate;
      if (!placed) {
        if (photo) next.batchPhoto = photo;
        if (letterDate) next.batchLetterDate = letterDate;
        placed = true;
      }
      return next;
    });
  }

  function saveBatchLetter(batchId, meta, note) {
    const next = writeBatchMeta(state.records, batchId, meta);
    state.records = next;
    if ("photo" in meta && meta.photo && !writeLocal()) {
      state.records = writeBatchMeta(state.records, batchId, { photo: "" });
      writeLocal();
      persist({ replace: true });
      $("ledgerNote").textContent = "记录还在，但这张担保书照片这台浏览器存不下。";
      render();
      return;
    }
    if (!writeLocal()) return;
    persist({ replace: true });
    $("ledgerNote").textContent = note;
    render();
  }

  function rememberRows(rows, options = {}) {
    const converted = fromSheetRows(rows);
    if (!converted.records.length) return "这张表里没有能记入台账的记录，学年统计时还要再补一次。";
    const label = options.label || "下载导入表";
    const photo = options.photo || "";
    const letterDate = options.letterDate || "";
    const stamped = stamp(converted.records, label, getActor?.());
    const merged = mergeRecords(state.records, stamped);
    let records = merged.records;
    let photoNote = "";
    const targetId = merged.added
      ? stamped[0].batchId
      : state.records.find((record) => stamped.some((item) => recordKey(record) === recordKey(item) && record.batchId))?.batchId;
    if (targetId && (photo || letterDate)) {
      records = writeBatchMeta(records, targetId, {
        ...(photo ? { photo } : {}),
        ...(letterDate ? { letterDate } : {}),
      });
      if (merged.added) photoNote = photo ? "担保书照片和担保日期也放在这一次导入上。" : "担保日期也记在这一次导入上。";
      else photoNote = photo ? "这张表已经在台账里，担保书照片和日期补在原来那一次导入上。" : "这张表已经在台账里，担保日期补在原来那一次导入上。";
    }
    state.records = records;
    state.source = "file";
    state.clearArmed = false;
    if (photo && !writeLocal()) {
      state.records = writeBatchMeta(state.records, targetId, { photo: "" });
      writeLocal();
      photoNote = "记录已经记下，但这张担保书照片太大，这台浏览器没有存下。";
    }
    persist(photo || letterDate ? { replace: true } : undefined);
    render();
    if (!merged.added && !photoNote) return "这张表学年台账里已经有了，没有重复记。";
    if (!merged.added) return photoNote;
    const skipped = converted.skipped ? `，另有 ${converted.skipped} 行因编号或时长不合格没有记入` : "";
    return `已记入学年台账 ${merged.added} 条${skipped}。${photoNote}${cloudNote?.() || "之后在这台浏览器里统计，不用再上传这张表。"}`;
  }

  function replaceFromCloud(records) {
    state.office = true;
    showRecords(Array.isArray(records) ? records : []);
  }

  function setOffice(office) {
    state.office = office;
  }

  function loadGuest() {
    state.office = false;
    showRecords(readGuestRecords());
  }

  return {
    rememberRows,
    compressPhoto,
    getRecords: () => (state.source === "file" ? state.records : []),
    replaceFromCloud,
    setOffice,
    loadGuest,
  };
}
