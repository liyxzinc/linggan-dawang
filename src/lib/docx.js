"use strict";

/**
 * 直接操作 .docx 的 OOXML 包，把一条图文记录追加到 body 末尾。
 * 不重建原文档、不依赖 Word / Python / 网络；保留用户已有的内容和格式。
 */
const JSZip = require("jszip");
const { XMLValidator } = require("fast-xml-parser");

const TWIPS_PER_CM = 360000;
const CONTENT_WIDTH = Math.round(16.3 * TWIPS_PER_CM);
const MAX_IMAGE_HEIGHT = Math.round(20.0 * TWIPS_PER_CM);
const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const COLORS = {
  bug: "B34C34",
  idea: "2F715E",
  heading: "1C1A17",
  body: "2B2722",
  muted: "756D62",
  em: "B34C34",
  rule: "E3DCD1",
  imageFrame: "DCD4C8",
};
const FONT_BODY = "Microsoft YaHei";
const FONT_LATIN = "Georgia";

class DocxError extends Error {
  constructor(code, userMessage, cause) {
    super(userMessage || code);
    this.name = "DocxError";
    this.code = code;
    this.userMessage = userMessage || code;
    this.cause = cause;
  }
}

function normalizeNewlines(s) {
  return String(s == null ? "" : s).replace(/\r\n?/g, "\n");
}

function cleanXmlText(s) {
  // XML 1.0 不允许的控制字符（保留制表、换行）
  return String(s == null ? "" : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
}

function esc(s) {
  return cleanXmlText(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function attrEsc(s) {
  return esc(s).replace(/'/g, "&apos;");
}

function formatTime(iso) {
  const d = iso ? new Date(iso) : new Date();
  if (Number.isNaN(d.getTime())) return "";
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

function validateId(id) {
  if (typeof id !== "string" || !/^[a-zA-Z0-9_-]{4,80}$/.test(id)) {
    throw new DocxError("INVALID_ENTRY", "记录编号无效，无法写入文档。");
  }
  return id;
}

function normalizeEntry(entry) {
  const type = entry && entry.type;
  if (type !== "bug" && type !== "idea") {
    throw new DocxError("INVALID_ENTRY", "记录类型必须是「问题」或「灵感」。");
  }
  const id = validateId(entry.id);
  const note = normalizeNewlines(entry.note || "").replace(/\s+$/g, "");
  const location = normalizeNewlines(entry.location || "").replace(/\s+/g, " ").trim();
  if (type === "idea" && !note.trim()) {
    throw new DocxError("INVALID_ENTRY", "灵感需要写一句说明。");
  }
  const record = {
    id,
    type,
    note,
    location,
    createdAt: entry.createdAt || new Date().toISOString(),
  };
  if (entry.image && Buffer.isBuffer(entry.image) && entry.image.length > 0) {
    const dim = pngSize(entry.image);
    record.image = entry.image;
    record.pngWidth = dim.width;
    record.pngHeight = dim.height;
  }
  return record;
}

/** 读取 PNG 头，返回像素尺寸；不是 PNG 则抛错。 */
function pngSize(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 24) {
    throw new DocxError("INVALID_IMAGE", "截图数据损坏，无法写入。");
  }
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  if (!buf.subarray(0, 8).equals(sig)) {
    throw new DocxError("INVALID_IMAGE", "截图不是 PNG 格式，无法写入。");
  }
  const width = buf.readUInt32BE(16);
  const height = buf.readUInt32BE(20);
  if (!width || !height || width > 20000 || height > 20000) {
    throw new DocxError("INVALID_IMAGE", "截图尺寸异常，无法写入。");
  }
  return { width, height };
}

function imageExtent(pngWidth, pngHeight) {
  let cx = CONTENT_WIDTH;
  let cy = Math.round((cx * pngHeight) / pngWidth);
  if (cy > MAX_IMAGE_HEIGHT) {
    cy = MAX_IMAGE_HEIGHT;
    cx = Math.round((cy * pngWidth) / pngHeight);
  }
  return { cx: Math.max(1, cx), cy: Math.max(1, cy) };
}

function rPr({ bold = false, color = COLORS.body, size = 21, font = FONT_BODY, italic = false } = {}) {
  const fontXml =
    font === FONT_LATIN
      ? `<w:rFonts w:ascii="${FONT_LATIN}" w:hAnsi="${FONT_LATIN}" w:eastAsia="${FONT_BODY}" w:cs="${FONT_LATIN}"/>`
      : `<w:rFonts w:ascii="${FONT_BODY}" w:hAnsi="${FONT_BODY}" w:eastAsia="${FONT_BODY}" w:cs="${FONT_BODY}" w:hint="eastAsia"/>`;
  return `<w:rPr>${fontXml}${bold ? "<w:b/><w:bCs/>" : ""}${italic ? "<w:i/>" : ""}<w:color w:val="${color}"/><w:spacing w:val="0"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>`;
}

function textRun(text, opts = {}) {
  return `<w:r>${rPr(opts)}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
}

/** 多行文字：行间 <w:br/>，制表符转 <w:tab/>，保留空格。 */
function richTextRuns(text, opts = {}) {
  const lines = normalizeNewlines(text).split("\n");
  let out = "";
  for (let li = 0; li < lines.length; li++) {
    if (li > 0) out += `<w:r>${rPr(opts)}<w:br/></w:r>`;
    const parts = lines[li].split("\t");
    for (let pi = 0; pi < parts.length; pi++) {
      if (pi > 0) out += `<w:r>${rPr(opts)}<w:tab/></w:r>`;
      if (parts[pi].length > 0) out += textRun(parts[pi], opts);
    }
  }
  if (text.length === 0) out += `<w:r>${rPr(opts)}<w:t xml:space="preserve"></w:t></w:r>`;
  return out;
}

/** 给记录标题生成连续序号：No. 001、No. 002 …… 超过 999 自然进位。 */
function numberLabel(number) {
  return `No. ${String(number).padStart(3, "0")}`;
}

function recordNumberRuns(number, color) {
  return (
    textRun(numberLabel(number), { bold: true, color, size: 22, font: FONT_LATIN }) +
    textRun("   ", { color: "B9AE9D", size: 19 })
  );
}

function headingXml(entry, bookmarkId, marker, kindLabel, color, number) {
  const time = formatTime(entry.createdAt);
  return (
    `<w:p>` +
    `<w:pPr>` +
    `<w:keepNext/><w:keepLines/>` +
    `<w:pBdr><w:left w:val="single" w:sz="24" w:space="9" w:color="${color}"/></w:pBdr>` +
    `<w:spacing w:before="360" w:after="190" w:line="300" w:lineRule="auto"/>` +
    `<w:ind w:left="190"/>` +
    `<w:outlineLvl w:val="1"/>` +
    `</w:pPr>` +
    `<w:bookmarkStart w:id="${bookmarkId}" w:name="${attrEsc(marker)}"/>` +
    recordNumberRuns(number, color) +
    textRun(kindLabel, { bold: true, color, size: 24 }) +
    textRun("    ·    ", { color: "B9AE9D", size: 19 }) +
    textRun(time, { color: COLORS.muted, size: 19 }) +
    `</w:p>`
  );
}

/* ---------- 记录序号：兼容旧文档，只改动带 linggan_ 书签的标题段落 ---------- */

function decodeXmlText(text) {
  return String(text)
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function headingPlainText(paragraphXml) {
  let text = "";
  paragraphXml.replace(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g, (_, value) => {
    text += decodeXmlText(value);
    return "";
  });
  return text;
}

function isRecordHeading(paragraphXml) {
  return (
    /<w:outlineLvl\b[^>]*\bw:val="1"\s*\/>/.test(paragraphXml) &&
    /<w:bookmarkStart\b[^>]*\bw:name="linggan_[^"]+"[^>]*\/>/.test(paragraphXml)
  );
}

function existingRecordNumber(paragraphXml) {
  const m = /^\s*No\.\s*(\d{1,9})(?!\d)/.exec(headingPlainText(paragraphXml));
  if (!m) return null;
  const n = parseInt(m[1], 10);
  return Number.isSafeInteger(n) && n > 0 ? n : null;
}

function mapRecordHeadings(docXml, mapper) {
  return docXml.replace(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g, (paragraphXml) => {
    if (!isRecordHeading(paragraphXml)) return paragraphXml;
    return mapper(paragraphXml);
  });
}

function addNumberToOldHeading(paragraphXml, number) {
  const bookmark = /<w:bookmarkStart\b[^>]*\bw:name="linggan_[^"]+"[^>]*\/>/.exec(paragraphXml);
  if (!bookmark) return paragraphXml;
  const color = /^\s*灵感/.test(headingPlainText(paragraphXml)) ? COLORS.idea : COLORS.bug;
  const at = bookmark.index + bookmark[0].length;
  return paragraphXml.slice(0, at) + recordNumberRuns(number, color) + paragraphXml.slice(at);
}

/**
 * 给文档里尚未编号的旧记录补号，已有编号保持不动。
 * 新号的起点是现有最大序号，保证已发出去的编号稳定、不重复。
 */
function numberMissingRecords(docXml) {
  let max = 0;
  let total = 0;
  mapRecordHeadings(docXml, (paragraphXml) => {
    total += 1;
    const n = existingRecordNumber(paragraphXml);
    if (n !== null && n > max) max = n;
    return paragraphXml;
  });
  let added = 0;
  let next = max;
  const xml = mapRecordHeadings(docXml, (paragraphXml) => {
    if (existingRecordNumber(paragraphXml) !== null) return paragraphXml;
    next += 1;
    added += 1;
    return addNumberToOldHeading(paragraphXml, next);
  });
  return { xml, total, added, nextNumber: next + 1 };
}

async function readDocxForEdit(docxBuffer) {
  if (!Buffer.isBuffer(docxBuffer) || docxBuffer.length === 0) {
    throw new DocxError("INVALID_DOCX", "目标文件为空或读不到内容。");
  }
  let zip;
  try {
    zip = await JSZip.loadAsync(docxBuffer);
  } catch (err) {
    throw new DocxError(
      "INVALID_DOCX",
      "这个文件不是可读的 .docx（可能已加密、损坏，或其实是旧版 .doc）。请换一个 .docx，或新建一份。",
      err
    );
  }
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new DocxError(
      "INVALID_DOCX",
      "这个文件缺少 Word 正文结构，无法追加。请换一个 .docx，或新建一份。"
    );
  }
  return { zip, docXml: await docFile.async("string") };
}

async function packDocumentXml(zip, docXml) {
  const valid = XMLValidator.validate(docXml);
  if (valid !== true) {
    throw new DocxError(
      "DOCX_WRITE_FAILED",
      "生成的文档内容校验失败，为避免损坏原文件，本次没有写入。原文档未被修改。",
      valid
    );
  }
  zip.file("word/document.xml", docXml, { createFolders: false });
  try {
    return await zip.generateAsync({
      type: "nodebuffer",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  } catch (err) {
    throw new DocxError("DOCX_WRITE_FAILED", "打包文档失败，原文档未被修改。", err);
  }
}

/**
 * 只给旧文档补序号，不追加新记录；已经全部有编号时原样返回，不改写文件。
 * @returns {Promise<{buffer: Buffer, changed: boolean, total: number, added: number, nextNumber: number}>}
 */
async function ensureNumbering(docxBuffer) {
  const { zip, docXml } = await readDocxForEdit(docxBuffer);
  const scan = numberMissingRecords(docXml);
  if (scan.added === 0) {
    return { buffer: docxBuffer, changed: false, total: scan.total, added: 0, nextNumber: scan.nextNumber };
  }
  const out = await packDocumentXml(zip, scan.xml);
  try {
    const check = await JSZip.loadAsync(out);
    const checkXml = await check.file("word/document.xml").async("string");
    if (numberMissingRecords(checkXml).added !== 0) throw new Error("record numbers missing after repack");
  } catch (err) {
    throw new DocxError("DOCX_WRITE_FAILED", "文档写入自检失败，原文档未被修改。", err);
  }
  return { buffer: out, changed: true, total: scan.total, added: scan.added, nextNumber: scan.nextNumber };
}

function imageParagraphXml(relId, cx, cy, docPrId, imageName, descr) {
  return (
    `<w:p>` +
    `<w:pPr>` +
    `<w:keepNext/>` +
    `<w:pBdr>` +
    `<w:top w:val="single" w:sz="4" w:space="7" w:color="${COLORS.imageFrame}"/>` +
    `<w:left w:val="single" w:sz="4" w:space="7" w:color="${COLORS.imageFrame}"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="7" w:color="${COLORS.imageFrame}"/>` +
    `<w:right w:val="single" w:sz="4" w:space="7" w:color="${COLORS.imageFrame}"/>` +
    `</w:pBdr>` +
    `<w:spacing w:before="40" w:after="190" w:line="240" w:lineRule="auto"/>` +
    `</w:pPr>` +
    `<w:r><w:rPr><w:noProof/></w:rPr>` +
    `<w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}" xmlns:r="${NS_R}">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${docPrId}" name="截图 ${docPrId}" descr="${attrEsc(descr)}"/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic>` +
    `<a:graphicData uri="${NS_PIC}">` +
    `<pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="0" name="${attrEsc(imageName)}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${attrEsc(relId)}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr bwMode="auto"><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic>` +
    `</a:graphicData>` +
    `</a:graphic>` +
    `</wp:inline>` +
    `</w:drawing>` +
    `</w:r>` +
    `</w:p>`
  );
}

function noteParagraphXml(note) {
  return (
    `<w:p>` +
    `<w:pPr><w:spacing w:before="40" w:after="130" w:line="340" w:lineRule="auto"/></w:pPr>` +
    richTextRuns(note, { color: COLORS.body, size: 21 }) +
    `</w:p>`
  );
}

function locationParagraphXml(location) {
  return (
    `<w:p>` +
    `<w:pPr><w:spacing w:before="10" w:after="120" w:line="260" w:lineRule="auto"/></w:pPr>` +
    textRun("位置", { bold: true, color: COLORS.muted, size: 17 }) +
    textRun("   " + location, { color: COLORS.muted, size: 17 }) +
    `</w:p>`
  );
}

function separatorXml(bookmarkId) {
  return (
    `<w:p>` +
    `<w:pPr>` +
    `<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="${COLORS.rule}"/></w:pBdr>` +
    `<w:spacing w:before="110" w:after="0" w:line="120" w:lineRule="auto"/>` +
    `</w:pPr>` +
    `<w:bookmarkEnd w:id="${bookmarkId}"/>` +
    `<w:r><w:rPr><w:sz w:val="4"/><w:szCs w:val="4"/></w:rPr><w:t xml:space="preserve"></w:t></w:r>` +
    `</w:p>`
  );
}

function maxNumericAttr(xml, tagRegex) {
  let max = 0;
  let m;
  while ((m = tagRegex.exec(xml)) !== null) {
    const n = parseInt(m[1], 10);
    if (Number.isFinite(n) && n > max) max = n;
  }
  return max;
}

/**
 * 找到一个插入点：body 级 w:sectPr 之前；没有 sectPr 则 </w:body> 之前。
 * 只在满足条件时才改文档；异常文档抛 INVALID_DOCX，绝不硬插。
 */
function findInsertPoint(docXml) {
  const bodyEnd = docXml.lastIndexOf("</w:body>");
  if (bodyEnd < 0) return -1;
  const prefix = docXml.slice(0, bodyEnd);
  const sectStart = prefix.lastIndexOf("<w:sectPr");
  if (sectStart >= 0) {
    const openEnd = prefix.indexOf(">", sectStart);
    if (openEnd < 0) return -1;
    let end;
    if (prefix[openEnd - 1] === "/") {
      end = openEnd + 1;
    } else {
      const close = prefix.indexOf("</w:sectPr>", openEnd);
      if (close < 0) return -1;
      end = close + "</w:sectPr>".length;
    }
    if (!/^\s*$/.test(prefix.slice(end))) {
      // w:sectPr 不是 body 的最后一个元素（异常结构），退回 body 末尾；
      // Word 在 body 末尾缺少 sectPr 时仍可打开，但我们只在确认安全时这样做。
      return bodyEnd;
    }
    return sectStart;
  }
  return bodyEnd;
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * 追加一条记录到 docx Buffer。
 * @param {Buffer} docxBuffer 原 .docx 文件内容
 * @param {object} rawEntry {id,type,note,location,createdAt,image?:Buffer}
 * 旧版记录若还没有序号，会先原地补号，再追加带新序号的记录。
 * @returns {Promise<{buffer: Buffer, duplicate: boolean, marker: string, number?: number, numberedExisting?: number}>}
 */
async function appendEntry(docxBuffer, rawEntry) {
  const entry = normalizeEntry(rawEntry);
  const marker = `linggan_${entry.id}`;
  const kindLabel = entry.type === "bug" ? "问题" : "灵感";
  const color = COLORS[entry.type];

  const { zip, docXml: originalXml } = await readDocxForEdit(docxBuffer);
  const namePattern = new RegExp(`w:name="${escapeRegExp(marker)}"`);
  if (namePattern.test(originalXml)) {
    return { buffer: docxBuffer, duplicate: true, marker };
  }

  // 已有记录（老版本写的或手工清掉了标题文字）先补号；已有编号稳定不变。
  const numbering = numberMissingRecords(originalXml);
  let docXml = numbering.xml;
  const entryNumber = numbering.nextNumber;

  const insertAt = findInsertPoint(docXml);
  if (insertAt < 0) {
    throw new DocxError("INVALID_DOCX", "文档正文结构异常，无法安全追加。请换一个 .docx。");
  }

  const bookmarkId = maxNumericAttr(docXml, /<w:bookmark(?:Start|End)\b[^>]*\bw:id="(\d+)"/g) + 1;
  const docPrId = maxNumericAttr(docXml, /<wp:docPr\b[^>]*\bid="(\d+)"/g) + 1;

  let fragment = headingXml(entry, bookmarkId, marker, kindLabel, color, entryNumber);
  let relId = null;
  let imageName = null;
  if (entry.image) {
    imageName = `linggan_${entry.id}.png`;
    relId = await addImageRelationship(zip, imageName);
    await ensurePngContentType(zip);
    zip.file(`word/media/${imageName}`, entry.image, { binary: true });
    const { cx, cy } = imageExtent(entry.pngWidth, entry.pngHeight);
    fragment += imageParagraphXml(relId, cx, cy, docPrId, imageName, `${kindLabel}截图`);
  }
  if (entry.note.trim().length > 0) {
    fragment += noteParagraphXml(entry.note);
  }
  if (entry.location.length > 0) {
    fragment += locationParagraphXml(entry.location);
  }
  fragment += separatorXml(bookmarkId);

  docXml = docXml.slice(0, insertAt) + fragment + docXml.slice(insertAt);
  const out = await packDocumentXml(zip, docXml);
  // 回读自检：新包必须可解压、正文必须包含本次书签，防止写坏。
  try {
    const check = await JSZip.loadAsync(out);
    const checkXml = await check.file("word/document.xml").async("string");
    if (!namePattern.test(checkXml)) throw new Error("marker missing after repack");
    if (entry.image && !check.file(`word/media/${imageName}`)) throw new Error("image missing after repack");
    if (numberMissingRecords(checkXml).added !== 0) throw new Error("record numbers missing after repack");
  } catch (err) {
    throw new DocxError("DOCX_WRITE_FAILED", "文档写入自检失败，原文档未被修改。", err);
  }
  return {
    buffer: out,
    duplicate: false,
    marker,
    number: entryNumber,
    numberedExisting: numbering.added,
  };
}

async function addImageRelationship(zip, imageName) {
  const relPath = "word/_rels/document.xml.rels";
  const relFile = zip.file(relPath);
  if (!relFile) {
    // 新建一个最小关系文件：rId1 = styles（python-docx 必有 styles），更稳妥的是只放图片关系；
    // 但缺少 relationship manager 可能导致 Word 提示修复，因此这里视为异常文档。
    throw new DocxError("INVALID_DOCX", "文档缺少关系文件，无法安全追加截图。请换一个 .docx。");
  }
  let relXml = await relFile.async("string");
  const maxId = maxNumericAttr(relXml, /\bId="rId(\d+)"/g);
  const relId = `rId${maxId + 1}`;
  if (!/<\/Relationships>\s*$/.test(relXml)) {
    throw new DocxError("INVALID_DOCX", "文档关系结构异常，无法追加截图。请换一个 .docx。");
  }
  const target = `media/${imageName}`;
  if (!relXml.includes(`Target="${target}"`)) {
    const rel = `<Relationship Id="${relId}" Type="${NS_R}/image" Target="${target}"/>\n`;
    relXml = relXml.replace(/<\/Relationships>\s*$/, rel + "</Relationships>");
    zip.file(relPath, relXml, { createFolders: false });
  }
  return relId;
}

async function ensurePngContentType(zip) {
  const path = "[Content_Types].xml";
  const file = zip.file(path);
  if (!file) return; // 极端情况下缺失会由 Word 报错；python-docx 模板/正常 docx 必有
  const types = await file.async("string");
  if (/Extension=["']png["']/i.test(types)) return;
  if (!/<\/Types>\s*$/.test(types)) {
    throw new DocxError("INVALID_DOCX", "文档类型声明异常，无法追加截图。请换一个 .docx。");
  }
  const updated = types.replace(
    /<\/Types>\s*$/,
    '<Default Extension="png" ContentType="image/png"/></Types>'
  );
  zip.file(path, updated, { createFolders: false });
}

module.exports = {
  DocxError,
  appendEntry,
  ensureNumbering,
  numberLabel,
  pngSize,
  formatTime,
  imageExtent,
  normalizeEntry,
  COLORS,
  CONTENT_WIDTH,
  MAX_IMAGE_HEIGHT,
};
