/**
 * 纯工具函数（无宿主 / DOM 依赖，供单元测试与主逻辑复用）。
 */

const IMAGE_EXTS = ["png", "jpg", "jpeg", "gif", "webp", "avif", "svg", "bmp", "ico"];
const AUDIO_EXTS = ["mp3", "wav", "ogg", "m4a", "aac", "flac", "opus"];
const VIDEO_EXTS = ["mp4", "webm", "m4v", "mov", "ogv"];
export const TEXT_EXTS = [
  "txt", "text", "md", "markdown", "csv", "tsv", "json", "jsonc", "xml", "yml", "yaml",
  "log", "ini", "conf", "cfg", "toml", "env", "js", "mjs", "cjs", "ts", "tsx", "jsx",
  "css", "scss", "less", "html", "htm", "sh", "bash", "zsh", "py", "rb", "go", "rs",
  "java", "kt", "c", "h", "cpp", "hpp", "cs", "php", "sql", "graphql", "vue", "svelte", "diff", "patch",
];

/** 提取小写扩展名（不含点）；无扩展名返回空字符串 */
export function getExtension(filename) {
  const m = String(filename == null ? "" : filename).match(/\.([A-Za-z0-9]+)\s*$/);
  return m ? m[1].toLowerCase() : "";
}

/** 去掉扩展名的文件名 */
export function stripExtension(filename) {
  const name = String(filename == null ? "" : filename).trim();
  const i = name.lastIndexOf(".");
  return i > 0 ? name.slice(0, i) : name;
}

/** 解析逗号/分号/空白分隔的扩展名列表，统一小写、去点 */
export function parseExtensionList(value) {
  return String(value == null ? "" : value)
    .split(/[,，;；\s]+/)
    .map((s) => s.trim().toLowerCase().replace(/^\.+/, ""))
    .filter(Boolean);
}

/** EdgeEver 资源直链（同源、带会话 Cookie，可内联渲染 PDF/图片/音视频） */
export function buildResourceUrl(resourceId) {
  const id = String(resourceId == null ? "" : resourceId).trim();
  if (!id) return null;
  return "/api/v1/resources/" + encodeURIComponent(id) + "/blob";
}

/**
 * 从资源链接（href）中解析资源 ID。
 * 支持：/api/v1/resources/{id}/blob（可带查询串）、edgeever-resource://{id}(/...)、edgeever-staged://{id}
 * 这是识别附件最可靠的方式——不依赖附件缓存，且不受文件名编码影响。
 */
export function resourceIdFromUrl(href) {
  const value = String(href == null ? "" : href);
  if (!value) return null;
  let m = value.match(/\/api\/v1\/resources\/([A-Za-z0-9_-]+)\/blob(?:[/?#]|$)/);
  if (m) return m[1];
  m = value.match(/^edgeever-(?:staged|resource):\/\/([^/?#]+)/);
  if (m) return decodeURIComponent(m[1]);
  return null;
}

/**
 * 判定预览类型：pdf | image | audio | video | text | office | other
 * 优先用 mimeType，其次扩展名。
 */
export function classifyPreviewKind(filename, mimeType) {
  const ext = getExtension(filename);
  const mt = String(mimeType == null ? "" : mimeType).toLowerCase();

  if (mt === "application/pdf" || ext === "pdf") return "pdf";
  if (mt.startsWith("image/") || IMAGE_EXTS.includes(ext)) return "image";
  if (mt.startsWith("audio/") || AUDIO_EXTS.includes(ext)) return "audio";
  if (mt.startsWith("video/") || VIDEO_EXTS.includes(ext)) return "video";
  if (mt.startsWith("text/") || TEXT_EXTS.includes(ext)) return "text";
  if (
    /officedocument|msword|ms-excel|ms-powerpoint|opendocument/.test(mt) ||
    ["doc", "docx", "xls", "xlsx", "ppt", "pptx", "odt", "ods", "odp", "rtf"].includes(ext)
  ) return "office";
  return "other";
}

/** 可被 Office 渲染器处理的现代格式（旧版二进制 doc/ppt 与 OpenDocument 暂不支持） */
export function isRenderableOffice(filename, mimeType) {
  const ext = getExtension(filename);
  if (classifyPreviewKind(filename, mimeType) !== "office") return false;
  return ["docx", "xlsx", "xls", "pptx"].includes(ext);
}

/** 在文本中查找第一个符合允许扩展名的文件名；找不到返回 null */
export function findOfficeFilename(text, allowedExts) {
  if (!text || !Array.isArray(allowedExts) || allowedExts.length === 0) return null;
  const safeExts = allowedExts
    .filter((e) => /^[A-Za-z0-9]+$/.test(e))
    .sort((a, b) => b.length - a.length);
  if (!safeExts.length) return null;
  const re = new RegExp(
    '([^\\s"\'<>|:*?\\\\/:：（）【】《》「」『』，。！？；、]+\\.(?:' + safeExts.join("|") + "))",
    "i",
  );
  const m = String(text).match(re);
  return m ? m[1] : null;
}

/** 人类可读的文件大小 */
export function formatBytes(size) {
  const n = typeof size === "number" && isFinite(size) ? size : null;
  if (n == null) return "";
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
  if (n < 1024 * 1024 * 1024) return (n / 1024 / 1024).toFixed(1) + " MB";
  return (n / 1024 / 1024 / 1024).toFixed(1) + " GB";
}

/** 确保 presentation.xml 存在非空 p:defaultTextStyle（覆盖自闭合/空对/缺失/自闭合根/空白闭合标签） */
export function injectPptxDefaultTextStyle(xml) {
  const value = String(xml == null ? "" : xml);
  const node = '<p:defaultTextStyle><a:lvl1pPr><a:defRPr/></a:lvl1pPr></p:defaultTextStyle>';
  if (/<p:defaultTextStyle\b[^>]*\/>/.test(value)) return value.replace(/<p:defaultTextStyle\b[^>]*\/>/, node);
  const pair = value.match(/<p:defaultTextStyle\b[^>]*>([\s\S]*?)<\/p:defaultTextStyle>/);
  if (pair) return pair[1].trim() === "" ? value.replace(pair[0], node) : value;
  if (/<\/p:presentation\s*>/.test(value)) return value.replace(/<\/p:presentation\s*>/, node + "</p:presentation>");
  const root = value.match(/<p:presentation\b([^>]*)\/>/);
  if (root) return value.replace(root[0], "<p:presentation" + root[1] + ">" + node + "</p:presentation>");
  return value;
}

/** 剔除 [Content_Types].xml 中指向不存在部件的 Override；exists(partPath) 判断部件是否存在 */
export function pruneMissingOverrides(ctXml, exists) {
  const value = String(ctXml == null ? "" : ctXml);
  const has = typeof exists === "function" ? exists : () => true;
  return value.replace(/<Override\b[^>]*PartName="([^"]+)"[^>]*\/>/g, (match, partName) => {
    const part = String(partName).replace(/^\//, "");
    return !part || has(part) ? match : "";
  });
}
