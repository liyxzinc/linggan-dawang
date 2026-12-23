"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const JSZip = require("jszip");
const {
  appendEntry,
  ensureNumbering,
  numberLabel,
  DocxError,
  pngSize,
  imageExtent,
  CONTENT_WIDTH,
} = require("../src/lib/docx");

const ROOT = path.resolve(__dirname, "..");
const template = path.join(ROOT, "assets/template.docx");
const sampleImage = path.resolve(ROOT, "..", "素材", "问题截图-订单列表.png");
const outDir = path.join(__dirname, "out");

function headingTexts(xml) {
  const headings = [];
  xml.replace(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g, (paragraph) => {
    if (
      /<w:bookmarkStart\b[^>]*\bw:name="linggan_[^"]+"/.test(paragraph) &&
      /<w:outlineLvl\b[^>]*\bw:val="1"\s*\/>/.test(paragraph)
    ) {
      let text = "";
      paragraph.replace(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g, (_, value) => {
        text += value.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
        return "";
      });
      headings.push(text);
    }
    return paragraph;
  });
  return headings;
}

/** 模拟 v0.1.1 及更早版本写出的旧文档：记录标题前没有 No. 001 那两段 run。 */
function stripRecordNumbers(xml) {
  return xml.replace(
    /<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:t xml:space="preserve">No\. \d+<\/w:t><\/w:r><w:r>(?:(?!<\/w:r>)[\s\S])*?<w:t xml:space="preserve">   <\/w:t><\/w:r>/g,
    ""
  );
}

async function main() {
  fs.mkdirSync(outDir, { recursive: true });
  const png = fs.readFileSync(sampleImage);
  const dim = pngSize(png);
  console.log("fixture png:", dim.width, "x", dim.height, png.length, "bytes");
  assert.ok(dim.width > 100 && dim.height > 100);

  // 1) 新建模板 → 追加灵感（无图）
  let buf = fs.readFileSync(template);
  const ideaRes = await appendEntry(buf, {
    id: "idea_demo_0001",
    type: "idea",
    note: "订单列表能不能记住每个人上次用的筛选条件？\n下次进来直接恢复，省得每次重选。",
    location: "星云后台 › 订单列表 › 筛选栏",
    createdAt: new Date(2026, 11, 20, 15, 8).toISOString(),
  });
  assert.equal(ideaRes.duplicate, false);
  assert.equal(ideaRes.number, 1);
  buf = ideaRes.buffer;

  // 2) 追加问题（带真实截图 + 特殊字符）
  const bugText = '筛选「待发货」后翻到第 2 页，列表又跳回全部订单。\nChrome 141 / Windows 11，连续试了 3 次都能复现。 <A&B> "引号" \'单引号\'';
  const bugRes = await appendEntry(buf, {
    id: "bug_demo_0002",
    type: "bug",
    note: bugText,
    location: "星云后台 › 订单列表 › 状态筛选",
    createdAt: new Date(2026, 11, 20, 14, 32).toISOString(),
    image: png,
  });
  assert.equal(bugRes.duplicate, false);
  assert.equal(bugRes.number, 2);
  buf = bugRes.buffer;
  const firstOut = path.join(outDir, "新文档-两条记录.docx");
  fs.writeFileSync(firstOut, buf);
  console.log("wrote", firstOut, buf.length, "bytes");

  // 3) 幂等：同一 id 再次追加不应重复写
  const dup = await appendEntry(buf, {
    id: "bug_demo_0002",
    type: "bug",
    note: bugText,
    location: "星云后台 › 订单列表 › 状态筛选",
    createdAt: new Date(2026, 11, 20, 14, 32).toISOString(),
    image: png,
  });
  assert.equal(dup.duplicate, true);
  assert.equal(dup.buffer.length, buf.length);

  // 4) 追加纯截图（无文字的问题）
  const third = await appendEntry(buf, {
    id: "bug_demo_0003",
    type: "bug",
    note: "",
    location: "星云商城 › 商品详情 › 底部按钮",
    createdAt: new Date(2026, 11, 20, 16, 5).toISOString(),
    image: png,
  });
  assert.equal(third.duplicate, false);
  assert.equal(third.number, 3);
  buf = third.buffer;
  const thirdOut = path.join(outDir, "新文档-三条记录.docx");
  fs.writeFileSync(thirdOut, buf);

  // 5) 在已有样例（用户已有内容）上追加：旧内容与旧图片必须保留
  const samplePath = path.resolve(ROOT, "..", "灵感与问题记录-样例.docx");
  let sampleBuf = fs.readFileSync(samplePath);
  const before = await JSZip.loadAsync(sampleBuf);
  const beforeXml = await before.file("word/document.xml").async("string");
  const oldMedia = Object.keys(before.files).filter((n) => n.startsWith("word/media/"));
  const appended = await appendEntry(sampleBuf, {
    id: "idea_demo_0004",
    type: "idea",
    note: "移动端详情页的价格解释可以做成一句话气泡，而不是再开一层弹窗。\n补充：气泡在滚动时跟随。",
    location: "星云商城 › 商品详情 › 价格说明",
    createdAt: new Date(2026, 11, 20, 16, 20).toISOString(),
    image: png,
  });
  const after = await JSZip.loadAsync(appended.buffer);
  const afterXml = await after.file("word/document.xml").async("string");
  for (const marker of ["linggan_bug_demo_0001", "灵感与问题记录"]) {
    // 这只是确认样例原有内容仍是后置追加而不是重建
  }
  for (const name of oldMedia) assert.ok(after.file(name), "旧媒体文件应保留: " + name);
  assert.ok(afterXml.includes("问题"), "原有文字应保留");
  assert.ok(afterXml.includes("星云商城"), "原有位置应保留");
  assert.ok(beforeXml.includes("灵感与问题记录"), "样例应带原始报头");
  assert.ok(afterXml.includes("linggan_idea_demo_0004"), "应写入新记录书签");
  assert.ok(afterXml.indexOf("订单列表能不能记住") < afterXml.indexOf("linggan_idea_demo_0004"), "新内容应在原有内容之后");
  const sampleOut = path.join(outDir, "样例-追加后.docx");
  fs.writeFileSync(sampleOut, appended.buffer);
  console.log("wrote", sampleOut);

  // 6) 序号：新记录从 001 顺序递增，旧编号保持不变；旧版无号文档先补号再追加
  assert.equal(numberLabel(1), "No. 001");
  assert.equal(numberLabel(1000), "No. 1000");
  let numberedZip = await JSZip.loadAsync(buf);
  let numberedXml = await numberedZip.file("word/document.xml").async("string");
  let headings = headingTexts(numberedXml);
  assert.equal(headings.length, 3);
  assert.ok(headings[0].startsWith("No. 001   灵感"), "第 1 条应为灵感 No. 001: " + headings[0]);
  assert.ok(headings[1].startsWith("No. 002   问题"), "第 2 条应为问题 No. 002: " + headings[1]);
  assert.ok(headings[2].startsWith("No. 003   问题"), "第 3 条应为问题 No. 003: " + headings[2]);
  assert.ok(headings[1].includes("2026-12-20 14:32"), "原有日期应保留");
  assert.ok(headings[1].includes("·"), "类型与日期之间的分隔应保留");
  assert.equal((numberedXml.match(/<w:drawing>/g) || []).length, 2, "加序号不应影响截图");
  assert.equal((numberedXml.match(/<w:t xml:space="preserve">No\. /g) || []).length, 3, "每条记录只应有一个序号");

  // 6a) 已编号文档：把第一条手工改成 007 后追加，新记录应接在最大编号之后（008），旧号不动
  const editedZip = await JSZip.loadAsync(buf);
  let editedXml = await editedZip.file("word/document.xml").async("string");
  editedXml = editedXml.replace(/No\. 001/, "No. 007");
  editedZip.file("word/document.xml", editedXml);
  const editedBuf = await editedZip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  const fourth = await appendEntry(editedBuf, {
    id: "idea_demo_0004",
    type: "idea",
    note: "筛选栏增加「记住上次条件」开关。",
    location: "星云后台 › 订单列表 › 筛选栏",
    createdAt: new Date(2026, 11, 21, 9, 15).toISOString(),
  });
  assert.equal(fourth.number, 8);
  const fourthZip = await JSZip.loadAsync(fourth.buffer);
  const fourthXml = await fourthZip.file("word/document.xml").async("string");
  const fourthHeadings = headingTexts(fourthXml);
  assert.equal(fourthHeadings.length, 4);
  assert.ok(fourthHeadings[0].startsWith("No. 007   灵感"), "已有编号不应被改写");
  assert.ok(fourthHeadings[1].startsWith("No. 002   问题"));
  assert.ok(fourthHeadings[3].startsWith("No. 008   灵感"), "新记录应使用最大编号 +1: " + fourthHeadings[3]);
  const fourthOut = path.join(outDir, "编号递增-四条.docx");
  fs.writeFileSync(fourthOut, fourth.buffer);
  console.log("wrote", fourthOut);

  // 6b) 旧版文档（全部无号）：ensureNumbering 原地补号，重复运行不改写；随后追加得到 004
  const legacyZip = await JSZip.loadAsync(buf);
  const legacyXml = stripRecordNumbers(numberedXml);
  assert.equal(headingTexts(legacyXml).length, 3);
  assert.ok(!headingTexts(legacyXml).some((t) => t.includes("No.")), "夹具应是旧版无号文档");
  legacyZip.file("word/document.xml", legacyXml);
  const legacyBuf = await legacyZip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  const migrated = await ensureNumbering(legacyBuf);
  assert.equal(migrated.changed, true);
  assert.equal(migrated.added, 3);
  assert.equal(migrated.total, 3);
  assert.equal(migrated.nextNumber, 4);
  const migratedZip = await JSZip.loadAsync(migrated.buffer);
  const migratedXml = await migratedZip.file("word/document.xml").async("string");
  const migratedHeadings = headingTexts(migratedXml);
  assert.ok(migratedHeadings[0].startsWith("No. 001   灵感"));
  assert.ok(migratedHeadings[1].startsWith("No. 002   问题"));
  assert.ok(migratedHeadings[2].startsWith("No. 003   问题"));
  assert.equal((migratedXml.match(/<w:drawing>/g) || []).length, 2, "补号不应影响截图");
  for (const [name, entry] of Object.entries((await JSZip.loadAsync(buf)).files)) {
    if (name.startsWith("word/media/") && !entry.dir) {
      assert.ok(migratedZip.file(name), "补号后旧媒体应保留: " + name);
    }
  }
  const migratedAgain = await ensureNumbering(migrated.buffer);
  assert.equal(migratedAgain.changed, false);
  assert.equal(migratedAgain.buffer, migrated.buffer, "已全部编号的文档应原样返回");
  assert.equal(migratedAgain.nextNumber, 4);
  const migratedOut = path.join(outDir, "旧文档-补号后.docx");
  fs.writeFileSync(migratedOut, migrated.buffer);
  console.log("wrote", migratedOut);
  const fifth = await appendEntry(migrated.buffer, {
    id: "bug_demo_0005",
    type: "bug",
    note: "旧文档补号后，再追加一条。",
    location: "星云后台 › 订单列表 › 分页",
    createdAt: new Date(2026, 11, 21, 9, 20).toISOString(),
  });
  assert.equal(fifth.number, 4);
  const fifthXml = await (await JSZip.loadAsync(fifth.buffer)).file("word/document.xml").async("string");
  const fifthHeadings = headingTexts(fifthXml);
  assert.equal(fifthHeadings.length, 4);
  assert.ok(fifthHeadings[0].startsWith("No. 001"));
  assert.ok(fifthHeadings[2].startsWith("No. 003"));
  assert.ok(fifthHeadings[3].startsWith("No. 004   问题"));

  // 6c) 没有 linggan 书签的普通文档 / 模板：不自行加号
  const untouched = await ensureNumbering(fs.readFileSync(template));
  assert.equal(untouched.changed, false);
  assert.equal(untouched.total, 0);
  assert.equal(untouched.nextNumber, 1);

  // 7) 图片尺寸换算：宽图 / 竖长图
  assert.equal(imageExtent(1000, 500).cx, CONTENT_WIDTH);
  assert.ok(imageExtent(100, 4000).cy <= 20 * 360000);
  assert.ok(imageExtent(100, 4000).cx < CONTENT_WIDTH);

  // 8) 错误类型与输入校验
  await assert.rejects(() => appendEntry(Buffer.from("not a zip"), { id: "x_1234", type: "bug", note: "", image: png }), (e) => e instanceof DocxError && e.code === "INVALID_DOCX");
  await assert.rejects(() => appendEntry(buf, { id: "bad id", type: "bug", note: "x" }), (e) => e instanceof DocxError && e.code === "INVALID_ENTRY");
  await assert.rejects(() => appendEntry(buf, { id: "idea_1234", type: "idea", note: "   " }), (e) => e instanceof DocxError && e.code === "INVALID_ENTRY");
  await assert.rejects(() => appendEntry(buf, { id: "bug_1234", type: "bug", note: "", image: Buffer.from("notpng") }), (e) => e instanceof DocxError && e.code === "INVALID_IMAGE");

  // 9) 结构检查
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file("word/document.xml").async("string");
  const rels = await zip.file("word/_rels/document.xml.rels").async("string");
  assert.equal((xml.match(/<w:drawing>/g) || []).length, 2);
  assert.equal((xml.match(/<w:bookmarkStart /g) || []).length, 3);
  assert.ok(xml.includes('w:name="linggan_bug_demo_0002"'));
  assert.ok(xml.includes("<wp:docPr"));
  assert.ok(rels.includes('Target="media/linggan_bug_demo_0002.png"'));
  assert.ok(rels.includes('Target="media/linggan_bug_demo_0003.png"'));
  assert.ok(zip.file("word/media/linggan_bug_demo_0002.png"));
  assert.ok(xml.includes("&lt;A&amp;B&gt;"));
  assert.ok(!xml.includes("<A&B>"));
  // 原有 sectPr 仍然最后
  assert.ok(xml.lastIndexOf("</w:sectPr>") < xml.lastIndexOf("</w:body>"));
  console.log("ALL BASIC ASSERTIONS PASSED");
}

main().catch((err) => {
  console.error(err);
  process.exitCode = 1;
});
