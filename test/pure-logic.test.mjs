import test from "node:test";
import assert from "node:assert/strict";

import {
  getExtension,
  stripExtension,
  parseExtensionList,
  buildResourceUrl,
  classifyPreviewKind,
  isRenderableOffice,
  findOfficeFilename,
  formatBytes,
} from "../src/pure.js";

test("getExtension / stripExtension", () => {
  assert.equal(getExtension("报告.docx"), "docx");
  assert.equal(getExtension("DATA.XLSX"), "xlsx");
  assert.equal(getExtension("无扩展名"), "");
  assert.equal(stripExtension("季度报告.docx"), "季度报告");
  assert.equal(stripExtension("无扩展名"), "无扩展名");
});

test("parseExtensionList 兼容中英文逗号、分号、空格与点前缀", () => {
  assert.deepEqual(parseExtensionList("doc, docx，xlsx;ppt  pdf"), ["doc", "docx", "xlsx", "ppt", "pdf"]);
  assert.deepEqual(parseExtensionList(".docx .PDF"), ["docx", "pdf"]);
  assert.deepEqual(parseExtensionList("  "), []);
});

test("buildResourceUrl 生成同源资源直链", () => {
  assert.equal(buildResourceUrl("res_abc123"), "/api/v1/resources/res_abc123/blob");
  assert.equal(buildResourceUrl(" res x "), "/api/v1/resources/res%20x/blob");
  assert.equal(buildResourceUrl(""), null);
  assert.equal(buildResourceUrl(null), null);
});

test("classifyPreviewKind 覆盖 pdf/image/audio/video/text/office/other", () => {
  assert.equal(classifyPreviewKind("a.pdf"), "pdf");
  assert.equal(classifyPreviewKind("a.pdf", "application/pdf"), "pdf");
  assert.equal(classifyPreviewKind("p.png"), "image");
  assert.equal(classifyPreviewKind("x.bin", "image/webp"), "image");
  assert.equal(classifyPreviewKind("a.mp3"), "audio");
  assert.equal(classifyPreviewKind("a.mp4"), "video");
  assert.equal(classifyPreviewKind("a.md"), "text");
  assert.equal(classifyPreviewKind("a.csv"), "text");
  assert.equal(classifyPreviewKind("a.json"), "text");
  assert.equal(classifyPreviewKind("a.docx"), "office");
  assert.equal(classifyPreviewKind("a.xlsx"), "office");
  assert.equal(classifyPreviewKind("a.pptx"), "office");
  assert.equal(classifyPreviewKind("a.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"), "office");
  assert.equal(classifyPreviewKind("a.zip"), "other");
});

test("isRenderableOffice：docx/xlsx/xls/pptx 可渲染，老 doc/ppt 与 odt 不可", () => {
  assert.equal(isRenderableOffice("a.docx"), true);
  assert.equal(isRenderableOffice("a.xlsx"), true);
  assert.equal(isRenderableOffice("a.xls"), true);
  assert.equal(isRenderableOffice("a.pptx"), true);
  assert.equal(isRenderableOffice("a.doc"), false);
  assert.equal(isRenderableOffice("a.ppt"), false);
  assert.equal(isRenderableOffice("a.odt"), false);
  assert.equal(isRenderableOffice("a.pdf"), false);
});

test("findOfficeFilename 按允许扩展名查找文件名（长扩展名优先）", () => {
  const exts = ["doc", "docx", "pdf"];
  assert.equal(findOfficeFilename("点击下载：季度报告.docx 查看", exts), "季度报告.docx");
  assert.equal(findOfficeFilename("file.PDF", exts), "file.PDF");
  assert.equal(findOfficeFilename("photo.png", exts), null);
  assert.equal(findOfficeFilename("", exts), null);
  assert.equal(findOfficeFilename("a.docx", []), null);
});

test("findOfficeFilename 文件名含空格时不越界", () => {
  assert.equal(findOfficeFilename("my file.docx", ["docx"]), "file.docx");
});

test("formatBytes", () => {
  assert.equal(formatBytes(12), "12 B");
  assert.equal(formatBytes(2048), "2.0 KB");
  assert.equal(formatBytes(3 * 1024 * 1024), "3.0 MB");
  assert.equal(formatBytes(null), "");
});

// ---- manifest 合规性（设置 key 命名等） ----
import { readFileSync } from "node:fs";
const manifest = JSON.parse(readFileSync(new URL("../manifest.json", import.meta.url), "utf8"));

test("manifest 设置项 key 合法：小写开头，仅小写字母/数字/./-/_", () => {
  const KEY = /^[a-z][a-z0-9._-]*$/;
  const fields = (manifest.settings && manifest.settings.fields) || [];
  assert.ok(fields.length > 0, "应至少有一个设置项");
  for (const f of fields) {
    assert.match(f.key, KEY, "非法设置 key: " + f.key);
    assert.ok(["text", "secret", "boolean", "select"].includes(f.type), "非法字段类型: " + f.type);
    if (f.type === "select") {
      assert.ok(Array.isArray(f.options) && f.options.length > 0, f.key + " 的 select 需要 options");
    }
  }
});

test("manifest 基本字段合规", () => {
  assert.equal(manifest.type, "plugin");
  assert.equal(manifest.apiVersion, "2");
  assert.match(manifest.id, /^[a-z0-9]+(?:[._-][a-z0-9]+)+$/);
  assert.ok(manifest.entry);
  assert.match(manifest.version, /^\d+\.\d+\.\d+/);
});

// ---- 从 href 解析资源 ID ----
import { resourceIdFromUrl } from "../src/pure.js";

test("resourceIdFromUrl 解析 /api/v1/resources/{id}/blob", () => {
  assert.equal(resourceIdFromUrl("/api/v1/resources/res_abc123/blob"), "res_abc123");
  assert.equal(resourceIdFromUrl("http://host/api/v1/resources/res-x_1/blob?download=1"), "res-x_1");
  assert.equal(resourceIdFromUrl("/api/v1/resources/res%20x/blob"), null); // 百分号编码不匹配 id 字符集
  assert.equal(resourceIdFromUrl("https://example.com/foo"), null);
  assert.equal(resourceIdFromUrl(""), null);
  assert.equal(resourceIdFromUrl(null), null);
});

test("resourceIdFromUrl 解析桌面端 scheme", () => {
  assert.equal(resourceIdFromUrl("edgeever-resource://res_abc/blob"), "res_abc");
  assert.equal(resourceIdFromUrl("edgeever-staged://res_xyz"), "res_xyz");
});

test("buildResourceUrl 与 resourceIdFromUrl 往返一致", () => {
  assert.equal(resourceIdFromUrl(buildResourceUrl("res_roundtrip")), "res_roundtrip");
});

// ---- PPTX 兼容修复纯函数 ----
import { injectPptxDefaultTextStyle, pruneMissingOverrides } from "../src/pure.js";

test("injectPptxDefaultTextStyle 覆盖缺失/自闭合/空对/有内容/自闭合根", () => {
  const hasNode = (x) => x.includes("lvl1pPr");
  assert.ok(hasNode(injectPptxDefaultTextStyle('<p:presentation xmlns:a="y"><p:sldIdLst/></p:presentation>')));
  assert.ok(hasNode(injectPptxDefaultTextStyle('<p:presentation xmlns:a="y"><p:defaultTextStyle/></p:presentation>')));
  assert.ok(hasNode(injectPptxDefaultTextStyle('<p:presentation xmlns:a="y"><p:defaultTextStyle></p:defaultTextStyle></p:presentation>')));
  assert.ok(hasNode(injectPptxDefaultTextStyle('<p:presentation xmlns:a="y"/>')));
  // 已有内容则不重复注入
  const existing = '<p:presentation><p:defaultTextStyle><a:lvl1pPr/></p:defaultTextStyle></p:presentation>';
  assert.equal(injectPptxDefaultTextStyle(existing), existing);
});

test("pruneMissingOverrides 剔除指向不存在部件的 Override", () => {
  const ct = '<Types>'
    + '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="x"/>'
    + '<Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="x"/>'
    + '<Default Extension="xml" ContentType="y"/></Types>';
  const exists = (p) => p === "ppt/slideMasters/slideMaster1.xml";
  const out = pruneMissingOverrides(ct, exists);
  assert.ok(out.includes("slideMaster1.xml"));
  assert.ok(!out.includes("slideMaster2.xml"));
  assert.ok(out.includes('<Default Extension="xml"'));
});
