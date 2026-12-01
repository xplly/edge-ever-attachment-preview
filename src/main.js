/**
 * EdgeEver 插件：附件预览增强
 *
 * 点击附件时，在 EdgeEver 内直接以“页面”形式预览，全部浏览器端完成，无外部服务依赖：
 *   - PDF            → <iframe>（EdgeEver 的 blob 端点为 inline，可内联）
 *   - 图片/音频/视频 → <img>/<audio>/<video>
 *   - 文本/代码/CSV  → 读取文本渲染（CSV/TSV 生成表格）
 *   - Word (.docx)   → docx-preview
 *   - Excel (.xlsx/.xls) → SheetJS 渲染为表格（多工作表切换）
 *   - PowerPoint (.pptx) → pptx-preview
 * 旧版二进制 .doc/.ppt 及 OpenDocument 无法在浏览器端可靠渲染，降级为下载提示。
 *
 * 说明：附件在 EdgeEver 中按资源 ID 存储，本插件统一通过资源直链
 * （/api/v1/resources/{id}/blob）取文件，不依赖 NAS 文件路径。
 */

import {
  getExtension,
  parseExtensionList,
  buildResourceUrl,
  resourceIdFromUrl,
  classifyPreviewKind,
  isRenderableOffice,
  findOfficeFilename,
  formatBytes,
  injectPptxDefaultTextStyle,
  pruneMissingOverrides,
} from "./pure.js";

const LIST_PANEL_ID = "attachment-preview-list";
const VIEWER_PANEL_ID = "attachment-preview-viewer";
const PANEL_SCOPE_ATTR = "data-attachment-preview-scope";
const PLUGIN_VERSION = "2.2.3";

const DEFAULT_SETTINGS = Object.freeze({
  intercept_extensions: "pdf,doc,docx,xls,xlsx,ppt,pptx,txt,md,csv,json,xml,log,yml,yaml",
  office_render_max_mb: "30",
  intercept_mode: "replace",
  match_plain_text: true,
});

/* ------------------------------------------------------------------ *
 * 插件主体                                                            *
 * ------------------------------------------------------------------ */

export default {
  activate(context) {
    let settings = { ...DEFAULT_SETTINGS };
    let intercept_extensions = parseExtensionList(settings.intercept_extensions);
    let knownResources = [];
    let lastNoteId = null;
    const contextRef = context;

    const safeLog = (...args) => {
      try { console.debug("[attachment-preview]", ...args); } catch (_) { /* ignore */ }
    };
    const notify = (message) => {
      try { contextRef.ui.showNotice(String(message)); } catch (err) { safeLog("notice failed", err); }
    };

    /* ---------- 设置 ---------- */

    async function reloadSettings() {
      const next = { ...DEFAULT_SETTINGS };
      for (const key of Object.keys(DEFAULT_SETTINGS)) {
        try {
          const value = await contextRef.settings.get(key);
          if (value !== undefined && value !== null && value !== "") next[key] = value;
        } catch (err) { /* 保留默认值 */ }
      }
      settings = next;
      intercept_extensions = parseExtensionList(settings.intercept_extensions);
    }

    function maxRenderBytes() {
      const mb = parseFloat(settings.office_render_max_mb);
      return (isFinite(mb) && mb > 0 ? mb : 30) * 1024 * 1024;
    }

    /* ---------- 笔记与附件 ---------- */

    function pickNoteId(doc) {
      if (!doc || typeof doc !== "object") return null;
      return doc.noteId || doc.id || (doc.note && (doc.note.noteId || doc.note.id)) || null;
    }

    async function resolveCurrentNoteId() {
      try {
        const editor = contextRef.editor;
        if (editor && typeof editor.getDocument === "function") {
          const doc = await editor.getDocument();
          const id = pickNoteId(doc);
          if (id) { lastNoteId = id; return id; }
        }
      } catch (err) { safeLog("resolve current note failed", err); }
      return lastNoteId;
    }

    function normalizeResources(raw) {
      const list = Array.isArray(raw) ? raw : (raw && Array.isArray(raw.resources) ? raw.resources : []);
      const result = [];
      for (const r of list) {
        if (!r || typeof r !== "object") continue;
        const filename = String(r.filename ?? r.name ?? r.title ?? "").trim();
        if (!filename) continue;
        const id = r.id ?? r.resourceId ?? r.uid ?? null;
        const url = typeof r.url === "string" && r.url ? r.url : (id ? buildResourceUrl(id) : null);
        result.push({
          id,
          filename,
          mimeType: r.mimeType ?? r.type ?? null,
          size: typeof r.size === "number" && isFinite(r.size)
            ? r.size
            : (typeof r.byteSize === "number" ? r.byteSize : null),
          url,
        });
      }
      result.sort((a, b) => b.filename.length - a.filename.length);
      return result;
    }

    async function listResources(noteId) {
      try {
        const raw = await contextRef.resources.list(noteId);
        knownResources = normalizeResources(raw);
        return knownResources;
      } catch (err) {
        safeLog("resources.list failed", err);
        return null;
      }
    }

    let lastWarmAt = 0;
    async function warmResourceCache() {
      try {
        const now = Date.now();
        if (now - lastWarmAt < 15000) return;
        lastWarmAt = now;
        const noteId = await resolveCurrentNoteId();
        if (noteId) await listResources(noteId);
      } catch (err) { safeLog("warm cache failed", err); }
    }

    /* ---------- 打开预览 ---------- */

    async function openAttachment(resource) {
      let filename = resource && resource.filename ? String(resource.filename) : "";
      let id = resource && resource.id ? String(resource.id) : "";
      let mimeType = resource && resource.mimeType ? resource.mimeType : "";
      let size = resource && typeof resource.size === "number" ? resource.size : null;
      let url = (resource && resource.url) || (id ? buildResourceUrl(id) : null);

      // 缺 id / url / mime 时，通过 resources.list() 全量补全：
      //  - 优先按资源 id
      //  - 否则按文件名（含包含匹配），解决阅读态缓存未热时"未能定位该附件资源"
      if (!id || !url || !mimeType) {
        try {
          const all = normalizeResources(await contextRef.resources.list());
          let found = null;
          if (id) found = all.find((r) => r.id === id);
          if (!found && filename) {
            const lower = filename.toLowerCase();
            found = all.find((r) => r.filename.toLowerCase() === lower)
              || all.find((r) => r.filename.toLowerCase().includes(lower) || lower.includes(r.filename.toLowerCase()));
          }
          if (found) {
            id = id || found.id || "";
            filename = filename || found.filename;
            mimeType = mimeType || found.mimeType || "";
            if (size == null) size = found.size;
            if (!url) url = found.url || (id ? buildResourceUrl(id) : null);
          }
        } catch (err) { safeLog("resolve resource metadata failed", err); }
      }

      if (!url) { notify("未能定位该附件资源，无法预览" + (filename ? "：" + filename : "")); return; }
      const state = {
        resourceId: id,
        filename: filename || "附件",
        mimeType,
        url,
        size,
      };
      try {
        await contextRef.ui.panels.open(VIEWER_PANEL_ID, { state });
      } catch (err) {
        notify("打开预览面板失败：" + (err && err.message ? err.message : String(err)));
      }
    }

    /* ---------- 点击拦截 ---------- */

    function collectClickContext(target) {
      const attrStrings = [];
      const textStrings = [];
      let el = (target && typeof target === "object" && typeof target.getAttribute === "function") ? target : null;
      for (let depth = 0; el && depth < 8; depth += 1, el = el.parentElement) {
        try {
          const attrs = el.attributes || [];
          for (let i = 0; i < attrs.length; i += 1) {
            const value = attrs[i] && attrs[i].value;
            if (typeof value === "string" && value) attrStrings.push(value);
          }
          if (el.tagName === "A") {
            const href = el.getAttribute("href");
            if (href) attrStrings.push(href);
          }
          // 只在小元素/锚点上读文本：大容器读 textContent 会拼接整棵子树文本，是点击卡顿的主因
          const small = el.tagName === "A" || typeof el.childElementCount !== "number" || el.childElementCount <= 4;
          if (small) {
            const text = (el.textContent || "").trim();
            if (text && text.length <= 200) textStrings.push(text);
          }
        } catch (err) { /* ignore */ }
      }
      return { attrStrings, textStrings };
    }

    function includesIgnoreCase(strings, needle) {
      if (!needle) return false;
      const lower = String(needle).toLowerCase();
      for (const s of strings) {
        if (typeof s === "string" && s.toLowerCase().includes(lower)) return true;
      }
      return false;
    }

    function findByFilename(filename) {
      if (!filename) return null;
      const lower = String(filename).toLowerCase();
      return knownResources.find((r) => r.filename.toLowerCase() === lower) || null;
    }

    function findById(id) {
      if (!id) return null;
      return knownResources.find((r) => r.id === id) || null;
    }

    function matchAttachment(click) {
      for (const res of knownResources) {
        if (res.id && click.attrStrings.some((s) => typeof s === "string" && s.includes(res.id))) return res;
      }
      for (const res of knownResources) {
        if (includesIgnoreCase(click.attrStrings, res.filename)) return res;
      }
      if (settings.match_plain_text) {
        for (const res of knownResources) {
          if (includesIgnoreCase(click.textStrings, res.filename)) return res;
        }
      }
      for (const s of click.attrStrings) {
        const filename = findOfficeFilename(s, intercept_extensions);
        if (filename) return findByFilename(filename) || { filename, mimeType: null, url: null, id: null, size: null };
      }
      return null;
    }

    function handleClick(event) {
      try {
        if (event.button !== 0 || event.defaultPrevented) return;
        if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;

        const target = event.target;
        if (!target || typeof target.closest !== "function") return;
        // 不接管插件面板/宿主对话框内部的点击（否则会吞掉关闭按钮等交互）
        if (target.closest("[" + PANEL_SCOPE_ATTR + "]")) return;
        if (target.closest('[role="dialog"],[role="alertdialog"]')) return;

        const tag = target.tagName;
        if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;

        const click = collectClickContext(target);

        // ① 最可靠：点击的是指向资源直链的锚点（PDF/Office 附件即如此），直接取资源 ID，不依赖缓存
        const anchor = target.closest("a");
        if (anchor && !anchor.hasAttribute("download")) {
          const rid = resourceIdFromUrl(anchor.getAttribute("href"));
          if (rid) {
            const known = findById(rid);
            const textFilename = findOfficeFilename(click.textStrings.join(" \n "), intercept_extensions);
            const filename = (known && known.filename) || textFilename || "";
            const ext = getExtension(filename);
            // 若能确定扩展名且不在接管范围（如 EdgeEver 原生已预览的 docx/图片/音视频），放行原生行为
            if (ext && !intercept_extensions.includes(ext)) return;
            if (settings.intercept_mode === "replace") {
              event.preventDefault();
              event.stopPropagation();
              if (typeof event.stopImmediatePropagation === "function") event.stopImmediatePropagation();
            }
            void openAttachment({
              id: rid,
              filename,
              mimeType: known ? known.mimeType : "",
              size: known ? known.size : null,
              url: buildResourceUrl(rid),
            });
            return;
          }
        }

        // ② 其它形态（卡片/文本/属性）走缓存与文件名匹配
        const match = matchAttachment(click);
        if (!match) { void warmResourceCache(); return; }

        const ext = getExtension(match.filename);
        if (!ext || !intercept_extensions.includes(ext)) return;

        if (settings.intercept_mode === "replace") {
          event.preventDefault();
          event.stopPropagation();
          if (typeof event.stopImmediatePropagation === "function") event.stopImmediatePropagation();
        }
        void openAttachment(match);
      } catch (err) {
        safeLog("click handler error", err);
      }
    }

    /* ---------- 预览面板渲染 ---------- */

    function el(tag, style, props) {
      const node = document.createElement(tag);
      if (style) node.style.cssText = style;
      if (props) {
        for (const key of Object.keys(props)) {
          const value = props[key];
          if (key === "text") node.textContent = value;
          else if (key in node) node[key] = value;
          else node.setAttribute(key, value);
        }
      }
      return node;
    }

    function copyText(text) {
      const done = () => notify("已复制：" + text);
      const fail = () => notify("复制失败，请手动复制：" + text);
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(text).then(done, fail); return; }
      } catch (_) { /* ignore */ }
      fail();
    }

    function centeredPanel(container, children) {
      const wrap = el("div", "display:flex;flex-direction:column;gap:14px;align-items:center;justify-content:center;height:100%;padding:32px;text-align:center;box-sizing:border-box;");
      for (const c of children) wrap.append(c);
      container.append(wrap);
    }

    function renderNotice(container, state, extraLines) {
      const name = el("div", "font-weight:600;font-size:16px;word-break:break-all;", { text: state.filename });
      const meta = el("div", "opacity:.65;font-size:13px;", { text: formatBytes(state.size) });
      const hint = el("div", "opacity:.75;font-size:13px;max-width:540px;line-height:1.6;", { text: (extraLines || []).join(" ") });
      const download = el("a", "padding:7px 12px;border-radius:8px;font-size:13px;border:1px solid rgba(125,125,125,.4);color:inherit;text-decoration:none;cursor:pointer;", { text: "下载文件", href: state.url, download: state.filename });
      const copy = el("button", "padding:7px 12px;border-radius:8px;font-size:13px;border:1px solid rgba(125,125,125,.4);background:transparent;color:inherit;cursor:pointer;", { type: "button", text: "复制直链" });
      copy.addEventListener("click", () => copyText(state.url));
      const actions = el("div", "display:flex;gap:10px;flex-wrap:wrap;justify-content:center;");
      actions.append(download, copy);
      centeredPanel(container, [
        el("div", "font-size:48px;line-height:1;", { text: "📄" }),
        name, meta, hint, actions,
      ]);
    }

    function renderCsvTable(container, text) {
      const rows = text.replace(/\r\n?/g, "\n").split("\n");
      const maxRows = 2000;
      const sliced = rows.slice(0, maxRows);
      const table = el("table", "border-collapse:collapse;font-size:13px;width:100%;");
      for (let r = 0; r < sliced.length; r += 1) {
        if (sliced[r] === "" && r === sliced.length - 1) continue;
        const tr = document.createElement("tr");
        const cells = sliced[r].includes("\t") && !sliced[r].includes(",") ? sliced[r].split("\t") : sliced[r].split(",");
        for (const cellText of cells) {
          const tag = r === 0 ? "th" : "td";
          const cell = el(tag, "border:1px solid rgba(125,125,125,.3);padding:5px 8px;text-align:left;white-space:pre-wrap;", { text: cellText });
          if (r === 0) cell.style.fontWeight = "600";
          tr.append(cell);
        }
        table.append(tr);
      }
      const scroll = el("div", "overflow:auto;height:100%;");
      scroll.append(table);
      container.append(scroll);
      if (rows.length > maxRows) container.append(el("div", "padding:8px;font-size:12px;opacity:.6;", { text: "仅显示前 " + maxRows + " 行" }));
    }

    /** 取附件内容：优先用插件的 resources.read()（Web/桌面端一致），失败再退回同源 fetch */
    async function getBlob(state) {
      if (state.resourceId) {
        try {
          if (contextRef.resources && typeof contextRef.resources.read === "function") {
            return await contextRef.resources.read(state.resourceId);
          }
        } catch (err) { safeLog("resources.read failed, fallback to fetch", err); }
      }
      const response = await fetch(state.url, { credentials: "same-origin", cache: "no-store" });
      if (!response.ok) throw new Error("HTTP " + response.status);
      return await response.blob();
    }

    async function fetchBytes(state) {
      const blob = await getBlob(state);
      if (blob && typeof blob.arrayBuffer === "function") return blob.arrayBuffer();
      return blob;
    }

    function nextPaint() {
      return new Promise((resolve) => {
        const raf = typeof requestAnimationFrame === "function" ? requestAnimationFrame : (cb) => setTimeout(cb, 0);
        raf(() => raf(() => resolve()));
      });
    }

    function ensureSpinStyle() {
      try {
        if (document.getElementById("ap-spin-style")) return;
        const style = document.createElement("style");
        style.id = "ap-spin-style";
        style.textContent = "@keyframes ap-spin{to{transform:rotate(360deg)}}";
        (document.head || document.documentElement).append(style);
      } catch (_) { /* ignore */ }
    }

    function makeLoadingOverlay() {
      ensureSpinStyle();
      const overlay = el("div", "position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;background:rgba(255,255,255,.94);z-index:5;font-size:14px;color:#111;");
      const spinner = el("div", "width:26px;height:26px;border-radius:50%;border:3px solid rgba(0,0,0,.15);border-top-color:#16a06e;animation:ap-spin .8s linear infinite;");
      const label = el("div", "", { text: "正在加载…" });
      overlay.append(spinner, label);
      return { overlay, setLabel: (t) => { label.textContent = t; } };
    }

    /**
     * 修补部分 PPTX：presentation.xml 缺少 <p:defaultTextStyle> 时，pptx-preview 会
     * 在 Object.keys(undefined) 处崩溃。这里用 JSZip 给缺失的幻灯片注入一个最小默认文本样式。
     */
    async function ensurePptxCompatible(buffer) {
      try {
        const zipmod = await import("jszip");
        const JSZip = zipmod.default || zipmod;
        const zip = await JSZip.loadAsync(buffer);
        let changed = false;

        // 1) 剔除 [Content_Types].xml 中指向“压缩包里不存在”的部件的 Override。
        //    WPS 等导出的畸形包常声明 slideMaster2..N.xml 却没有实际文件，pptx-preview 读到会崩溃且被吞掉（表现为 0 幻灯片/白屏）。
        const ctEntry = zip.file("[Content_Types].xml");
        if (ctEntry) {
          const ct = await ctEntry.async("string");
          const pruned = pruneMissingOverrides(ct, (part) => !!zip.file(part));
          if (pruned !== ct) { zip.file("[Content_Types].xml", pruned); changed = true; safeLog("pptx pruned missing overrides"); }
        }

        // 2) 补齐缺失/空的 p:defaultTextStyle（否则 Object.keys(undefined) 崩溃）
        const entry = zip.file("ppt/presentation.xml");
        if (entry) {
          const xml = await entry.async("string");
          const patched = injectPptxDefaultTextStyle(xml);
          if (patched !== xml) { zip.file("ppt/presentation.xml", patched); changed = true; safeLog("pptx defaultTextStyle patched"); }
        }

        if (!changed) return buffer;
        return await zip.generateAsync({ type: "arraybuffer" });
      } catch (err) {
        safeLog("pptx preprocess failed", err);
        return buffer;
      }
    }

    async function renderOffice(container, state) {
      const ext = getExtension(state.filename);
      const limit = maxRenderBytes();
      if (state.size && state.size > limit) {
        container.replaceChildren();
        renderNotice(container, state, [
          "文件超过内联渲染上限（" + Math.round(limit / 1024 / 1024) + "MB），请下载后查看，或在设置中调高上限。",
        ]);
        return;
      }

      container.replaceChildren();
      const stage = el("div", "position:relative;flex:1;min-height:0;overflow:auto;background:#fff;color:#111;box-sizing:border-box;padding:16px;");
      const content = el("div", "position:relative;min-height:100%;");
      const { overlay, setLabel } = makeLoadingOverlay();
      stage.append(content, overlay);
      container.append(stage);

      try {
        // 先让对话框/加载遮罩绘制出来，再做耗时的取文件与渲染，避免“打开即卡住无反馈”
        await nextPaint();
        setLabel(ext === "pptx" ? "正在解析幻灯片…" : "正在加载文档…");
        let buffer = await fetchBytes(state);
        if (buffer.byteLength > limit) {
          overlay.remove();
          container.replaceChildren();
          renderNotice(container, state, ["文件超过内联渲染上限，请下载后查看。"]);
          return;
        }

        if (ext === "docx") {
          setLabel("正在渲染文档…");
          await nextPaint();
          // 外层零边距 + 禁用横向滚动（缩放会铺满宽度，杜绝 1px 溢出产生横向滚动条）
          try { stage.style.padding = "0"; stage.style.overflowX = "hidden"; stage.style.overflowY = "auto"; stage.style.scrollbarGutter = "stable"; } catch (_) { /* ignore */ }
          const mod = await import("docx-preview");
          const renderAsync = mod.renderAsync || (mod.default && mod.default.renderAsync);
          await renderAsync(buffer, content, content, {
            className: "docx",
            inWrapper: true,
            breakPages: true,
            ignoreWidth: false,
            ignoreHeight: false,
            useBase64URL: true,
          });
          // 纯 CSS 方案（不依赖宽度测量/缩放，跨浏览器稳定）：
          // 让每页宽度=容器宽(100%)、页边距固定小值、去掉灰底与页间大空隙 → 正文自动重排铺满，绝不产生横向滚动。
          try {
            content.classList.add("__ap_docx");
            if (!content.querySelector("style.__ap_docx_rules")) {
              const st = document.createElement("style");
              st.className = "__ap_docx_rules";
              st.textContent = [
                ".__ap_docx .docx-wrapper{padding:0 !important;margin:0 !important;background:transparent !important;display:block !important;}",
                ".__ap_docx section.docx{width:100% !important;min-height:0 !important;box-sizing:border-box !important;padding:20px 22px !important;margin:0 0 14px 0 !important;box-shadow:0 1px 4px rgba(0,0,0,.12) !important;overflow:visible !important;}",
                ".__ap_docx section.docx img,.__ap_docx section.docx table{max-width:100% !important;}",
                ".__ap_docx section.docx table{width:100% !important;}",
              ].join("\n");
              content.appendChild(st);
            }
          } catch (_) { /* ignore */ }
        } else if (ext === "xlsx" || ext === "xls") {
          setLabel("正在解析表格…");
          await nextPaint();
          const mod = await import("xlsx");
          const XLSX = mod.default || mod;
          const workbook = XLSX.read(buffer, { type: "array" });
          const tabs = el("div", "display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px;position:sticky;top:0;background:#fff;padding-bottom:6px;z-index:1;");
          const sheetHost = el("div", "font-size:13px;");
          content.append(tabs, sheetHost);
          const names = workbook.SheetNames || [];
          const show = (name) => {
            try {
              sheetHost.innerHTML = XLSX.utils.sheet_to_html(workbook.Sheets[name], { editable: false });
              const t = sheetHost.querySelector("table");
              if (t) { t.style.borderCollapse = "collapse"; t.style.fontSize = "13px"; }
            } catch (e) {
              sheetHost.textContent = "无法渲染该工作表。";
            }
            for (const btn of tabs.children) btn.style.opacity = btn.dataset.sheet === name ? "1" : ".6";
          };
          for (const name of names) {
            const btn = el("button", "padding:5px 10px;border-radius:8px;border:1px solid rgba(125,125,125,.4);background:transparent;color:inherit;cursor:pointer;font-size:12px;", { type: "button", text: name });
            btn.dataset.sheet = name;
            btn.addEventListener("click", () => show(name));
            tabs.append(btn);
          }
          if (names.length) show(names[0]);
          else sheetHost.textContent = "该工作簿没有工作表。";
        } else if (ext === "pptx") {
          setLabel("正在渲染幻灯片（大文件可能需要数秒）…");
          await nextPaint();
          buffer = await ensurePptxCompatible(buffer);
          try { stage.style.padding = "0"; stage.style.overflowX = "hidden"; stage.style.overflowY = "auto"; stage.style.scrollbarGutter = "stable"; } catch (_) { /* ignore */ }
          const mod = await import("pptx-preview");
          const init = mod.init || (mod.default && mod.default.init);
          // 只渲染一次（打开时的宽度），之后所有尺寸变化（放大/还原/拖窗口）都用 transform 瞬时缩放，不重渲染、不白屏
          const RENDER_W = Math.max(320, Math.min(1600, stage.clientWidth || container.clientWidth || 960));
          const whiten = () => { try { content.querySelectorAll(".pptx-preview-wrapper").forEach((w) => w.style.setProperty("background", "#fff")); } catch (_) { /* ignore */ } };
          const viewer = init(content, { width: RENDER_W });
          whiten();
          await viewer.preview(buffer);
          whiten();
          // 测量“与内容无关”的参照宽：优先宿主面板容器(container)本身，它由宿主/全屏控制，进出全屏一定正确。
          // 不用 stage/content 自身的宽度（它们会被我们写入的固定宽“记住”旧值，导致还原后仍偏大）。
          const measureAvail = () => {
            try {
              const cs = (typeof getComputedStyle === "function") ? getComputedStyle(container) : null;
              const padL = cs ? parseFloat(cs.paddingLeft) || 0 : 0;
              const padR = cs ? parseFloat(cs.paddingRight) || 0 : 0;
              const inner = Math.max(240, (container.clientWidth || 0) - padL - padR);
              if (inner > 0) return inner;
            } catch (_) { /* ignore */ }
            try { return Math.max(240, container.parentElement ? container.parentElement.clientWidth : RENDER_W); } catch (_) { return RENDER_W; }
          };
          const applyScale = () => {
            try {
              const wrapper = content.querySelector(".pptx-preview-wrapper");
              if (!wrapper) return;
              // 先复位我们自己写死的宽，避免测量被污染
              content.style.width = "";
              stage.style.width = "";
              wrapper.style.transform = "none";
              wrapper.style.position = "static";
              const avail = measureAvail();
              const sc = avail / RENDER_W;
              const naturalH = wrapper.scrollHeight || wrapper.offsetHeight || 0;
              content.style.position = "relative";
              content.style.minHeight = "0";
              content.style.width = avail + "px";
              content.style.height = Math.max(1, Math.round(naturalH * sc)) + "px";
              content.style.overflow = "hidden";
              wrapper.style.position = "absolute";
              wrapper.style.top = "0";
              wrapper.style.left = "0";
              wrapper.style.transformOrigin = "top left";
              wrapper.style.transform = "scale(" + sc + ")";
              safeLog("pptx scale", sc.toFixed(3), "avail", avail, "render", RENDER_W);
            } catch (_) { /* ignore */ }
          };
          container.__apRefit = applyScale;
          container.__apRefitForce = applyScale;
          applyScale();
          try { requestAnimationFrame(applyScale); } catch (_) { /* ignore */ }
          setTimeout(applyScale, 150);
          if (typeof ResizeObserver !== "undefined") {
            try {
              const ro = new ResizeObserver(() => refit());
              ro.observe(stage);
              container.__apRo = ro;
            } catch (_) { /* ignore */ }
          }
        } else {
          overlay.remove();
          container.replaceChildren();
          renderNotice(container, state, ["该 Office 格式暂不支持内联渲染（旧版 doc/ppt 或 OpenDocument），请下载后查看。"]);
          return;
        }
        overlay.remove();
      } catch (err) {
        overlay.remove();
        container.replaceChildren();
        renderNotice(container, state, ["渲染失败：" + (err && err.message ? err.message : String(err)) + "。可下载后查看。"]);
      }
    }

    async function renderViewer(container, state) {
      const kind = classifyPreviewKind(state.filename, state.mimeType);
      container.replaceChildren();
      if (!container.style.height) container.style.height = "100%";
      container.style.display = "flex";
      container.style.flexDirection = "column";

      if (kind === "pdf") {
        const stage = el("div", "position:relative;flex:1;min-height:0;");
        const frame = el("iframe", "border:none;width:100%;height:100%;background:#fff;", { src: state.url, title: state.filename });
        const { overlay, setLabel } = makeLoadingOverlay();
        setLabel("正在加载 PDF…");
        try { frame.addEventListener("load", () => overlay.remove()); } catch (_) { /* ignore */ }
        stage.append(frame, overlay);
        container.append(stage);
        return;
      }
      if (kind === "image") {
        const box = el("div", "flex:1;overflow:auto;display:flex;align-items:center;justify-content:center;padding:16px;");
        box.append(el("img", "max-width:100%;max-height:100%;object-fit:contain;", { src: state.url, alt: state.filename }));
        container.append(box);
        return;
      }
      if (kind === "audio") {
        const box = el("div", "flex:1;display:flex;align-items:center;justify-content:center;padding:24px;");
        box.append(el("audio", "width:100%;max-width:640px;", { src: state.url, controls: true }));
        container.append(box);
        return;
      }
      if (kind === "video") {
        const box = el("div", "flex:1;display:flex;align-items:center;justify-content:center;padding:16px;background:#000;");
        box.append(el("video", "max-width:100%;max-height:100%;", { src: state.url, controls: true }));
        container.append(box);
        return;
      }
      if (kind === "text") {
        const loading = el("div", "padding:20px;opacity:.7;", { text: "正在读取文本…" });
        container.append(loading);
        try {
          const blob = await getBlob(state);
          const text = await blob.text();
          container.replaceChildren();
          const ext = getExtension(state.filename);
          if (ext === "csv" || ext === "tsv") renderCsvTable(container, text);
          else container.append(el("pre", "flex:1;overflow:auto;margin:0;padding:14px;font-size:13px;line-height:1.55;white-space:pre-wrap;word-break:break-word;font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;", { text }));
        } catch (err) {
          container.replaceChildren();
          renderNotice(container, state, ["读取文本失败，可下载后查看。"]);
        }
        return;
      }
      if (kind === "office") {
        if (isRenderableOffice(state.filename, state.mimeType)) { await renderOffice(container, state); return; }
        container.replaceChildren();
        renderNotice(container, state, ["该 Office 格式暂不支持内联渲染（旧版 doc/ppt 或 OpenDocument），请下载后查看。"]);
        return;
      }
      container.replaceChildren();
      renderNotice(container, state, ["暂不支持预览该类型文件，可下载后查看。"]);
    }

    function mountViewer(container, panelApi) {
      try { container.setAttribute(PANEL_SCOPE_ATTR, ""); } catch (_) { /* ignore */ }
      const api = panelApi || {};
      const rawState = api.state;
      const state = (rawState && typeof rawState === "object" && !Array.isArray(rawState)) ? rawState : {};
      const filename = String(state.filename || "附件");
      const url = state.url || (state.resourceId ? buildResourceUrl(state.resourceId) : null);
      const viewState = {
        filename,
        mimeType: state.mimeType || "",
        url: url || "",
        resourceId: state.resourceId || "",
        size: typeof state.size === "number" ? state.size : null,
      };
      const normalCss = "display:flex;flex-direction:column;height:calc(85vh - 170px);min-height:260px;box-sizing:border-box;";
      const fullCss = "display:flex;flex-direction:column;width:100%;height:100%;box-sizing:border-box;background:#fff;";
      try { container.style.cssText = normalCss; } catch (_) { /* ignore */ }

      // 单窗口放大/还原：用 Fullscreen API 放大“同一个 DOM”，不重挂、不重新加载
      const isFs = () => typeof document !== "undefined" && document.fullscreenElement === container;

      const refit = () => {
        try {
          if (typeof container.__apRefitForce === "function") container.__apRefitForce();
          else if (typeof container.__apRefit === "function") container.__apRefit();
        } catch (_) { /* ignore */ }
      };
      const triggerRefit = () => {
        try { requestAnimationFrame(refit); } catch (_) { /* ignore */ }
        setTimeout(refit, 120);
        setTimeout(refit, 400);
      };

      let fsBtn = null;
      const hideFsBtn = () => { try { if (fsBtn) { fsBtn.remove(); fsBtn = null; } } catch (_) { fsBtn = null; } };
      const showFsBtn = () => {
        if (fsBtn) return;
        try {
          fsBtn = document.createElement("button");
          fsBtn.type = "button";
          fsBtn.textContent = "还原";
          fsBtn.style.cssText = "position:fixed;top:14px;right:14px;z-index:2147483647;padding:8px 16px;border-radius:99px;border:0;background:rgba(22,160,110,.96);color:#fff;font-size:14px;font-weight:600;cursor:pointer;box-shadow:0 2px 10px rgba(0,0,0,.35);";
          fsBtn.addEventListener("click", () => { try { if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen(); } catch (_) { /* ignore */ } });
          container.appendChild(fsBtn);
        } catch (_) { /* ignore */ }
      };

      const applyChrome = () => {
        if (!api.shell || typeof api.shell.set !== "function") return;
        try {
          api.shell.set({
            header: {
              title: filename,
              description: (formatBytes(viewState.size) ? formatBytes(viewState.size) + " · " : "") + "v" + PLUGIN_VERSION,
              actions: [
                { id: "zoom", label: isFs() ? "还原" : "放大" },
                { id: "download", label: "下载" },
                { id: "copy", label: "复制直链" },
              ],
            },
            onAction(actionId) {
              if (actionId === "zoom") toggleZoom();
              else if (actionId === "download") { try { window.open(viewState.url, "_blank", "noopener"); } catch (_) { /* ignore */ } }
              else if (actionId === "copy") copyText(viewState.url);
            },
          });
        } catch (err) { safeLog("viewer shell.set failed", err); }
      };

      async function toggleZoom() {
        try {
          if (!isFs()) {
            if (typeof container.requestFullscreen === "function") await container.requestFullscreen();
            else notify("当前环境不支持全屏放大");
          } else if (typeof document.exitFullscreen === "function") {
            await document.exitFullscreen();
          }
        } catch (err) { notify("无法切换放大：" + (err && err.message ? err.message : err)); }
      }

      const onFsChange = () => {
        try {
          container.style.cssText = isFs() ? fullCss : normalCss;
          if (isFs()) showFsBtn(); else hideFsBtn();
        } catch (_) { /* ignore */ }
        applyChrome();
        // 同步立即算一次（容器样式已切换），再多次补偿布局回退
        refit();
        triggerRefit();
        setTimeout(refit, 600);
      };

      // Esc：全屏时在捕获阶段拦截，优先还原，不再交给宿主对话框
      const onKeyDown = (e) => {
        try {
          if (e.key === "Escape" && isFs()) { e.preventDefault(); e.stopPropagation(); if (document.exitFullscreen) document.exitFullscreen().catch(() => {}); }
        } catch (_) { /* ignore */ }
      };

      applyChrome();
      if (typeof document !== "undefined" && typeof document.addEventListener === "function") {
        document.addEventListener("fullscreenchange", onFsChange);
        document.addEventListener("keydown", onKeyDown, true);
      }

      if (!viewState.url) {
        container.append(el("div", "padding:20px;opacity:.7;", { text: "无法获取该附件的直链，无法预览。" }));
      } else {
        renderViewer(container, viewState).catch((err) => {
          safeLog("renderViewer failed", err);
          try {
            container.replaceChildren();
            renderNotice(container, viewState, ["预览渲染失败：" + (err && err.message ? err.message : String(err))]);
          } catch (_) { /* ignore */ }
        });
      }

      return () => {
        try {
          if (typeof document !== "undefined" && typeof document.removeEventListener === "function") {
            document.removeEventListener("fullscreenchange", onFsChange);
            document.removeEventListener("keydown", onKeyDown, true);
          }
          if (isFs() && typeof document.exitFullscreen === "function") document.exitFullscreen().catch(() => {});
          hideFsBtn();
          try { if (container.__apRo) { container.__apRo.disconnect(); container.__apRo = null; } container.__apRefit = null; container.__apRefitForce = null; } catch (_) { /* ignore */ }
          container.replaceChildren();
        } catch (_) { /* ignore */ }
      };
    }

    function mountListPanel(container, panelApi) {
      try { container.setAttribute(PANEL_SCOPE_ATTR, ""); } catch (_) { /* ignore */ }
      const api = panelApi || {};
      const state = api.state || {};
      let query = "";
      const content = el("div", "display:flex;flex-direction:column;gap:8px;padding:4px 2px;");
      container.append(content);

      try {
        if (api.shell && typeof api.shell.set === "function") {
          api.shell.set({
            header: { title: "附件预览", description: "点击附件行，在插件内预览", actions: [{ id: "refresh", label: "刷新" }] },
            toolbar: [{ type: "search", key: "q", placeholder: "搜索附件" }],
            onAction(actionId) { if (actionId === "refresh") void render(); },
            onChange(key, value) { if (key === "q") { query = String(value == null ? "" : value).toLowerCase(); void render(); } },
          });
        }
      } catch (err) { safeLog("list shell.set failed", err); }

      function renderRow(res) {
        const kind = classifyPreviewKind(res.filename, res.mimeType);
        const ext = getExtension(res.filename) || "?";
        const row = el("div", "display:flex;align-items:center;gap:10px;padding:10px 12px;border:1px solid rgba(125,125,125,.35);border-radius:10px;cursor:pointer;user-select:none;");
        row.setAttribute("role", "button");
        row.tabIndex = 0;
        row.addEventListener("click", () => void openAttachment(res));
        row.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); void openAttachment(res); } });
        row.append(el("span", "flex:none;min-width:52px;text-align:center;padding:4px 8px;border-radius:8px;font-size:12px;font-weight:600;background:rgba(22,160,110,.12);color:inherit;", { text: ext.toUpperCase() }));
        const main = el("div", "display:flex;flex-direction:column;gap:2px;min-width:0;flex:1;");
        main.append(el("span", "font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;", { text: res.filename }));
        const metaText = [kind === "office" ? "Office" : kind, formatBytes(res.size)].filter(Boolean).join(" · ");
        main.append(el("span", "font-size:12px;opacity:.65;", { text: metaText }));
        row.append(main);
        return row;
      }

      async function render() {
        content.replaceChildren();
        content.append(el("div", "margin:16px 4px;opacity:.75;", { text: "正在读取当前笔记的附件…" }));
        try {
          await reloadSettings();
          const noteId = state.noteId || await resolveCurrentNoteId();
          if (!noteId) { content.replaceChildren(); content.append(el("div", "margin:16px 4px;opacity:.75;", { text: "无法确定当前笔记：请先打开一篇笔记再试。" })); return; }
          const resources = await listResources(noteId);
          content.replaceChildren();
          if (!resources) { content.append(el("div", "margin:16px 4px;opacity:.75;", { text: "读取附件失败，请稍后重试。" })); return; }
          const filtered = query ? resources.filter((r) => r.filename.toLowerCase().includes(query)) : resources;
          if (!filtered.length) { content.append(el("div", "margin:16px 4px;opacity:.75;", { text: query ? "没有匹配的附件。" : "当前笔记没有附件。" })); return; }
          for (const res of filtered) content.append(renderRow(res));
        } catch (err) {
          content.replaceChildren();
          content.append(el("div", "margin:16px 4px;opacity:.75;", { text: "加载失败：" + (err && err.message ? err.message : String(err)) }));
        }
      }

      void render();
      return () => { try { content.remove(); } catch (_) { /* ignore */ } };
    }

    /* ---------- 命令 ---------- */

    function registerCommands(disposers) {
      const register = (def) => {
        try {
          const dispose = contextRef.commands.register(def);
          if (typeof dispose === "function") disposers.push(dispose);
        } catch (err) { safeLog("command register failed", err, def && def.id); }
      };

      register({
        id: "attachment-preview-open-list",
        title: "附件预览：当前笔记附件列表",
        async run() {
          await reloadSettings();
          try { await contextRef.ui.panels.open(LIST_PANEL_ID); }
          catch (err) { notify("打开面板失败：" + (err && err.message ? err.message : String(err))); }
        },
      });

      register({
        id: "attachment-preview-open-selection",
        title: "附件预览：预览选中或光标处的附件文件名",
        async run() {
          await reloadSettings();
          try {
            const selection = await contextRef.editor.getSelection();
            const text = selection && selection.text ? String(selection.text).trim() : "";
            if (!text) { notify("请先选中附件文件名（或包含文件名的文本）。"); return; }
            const filename = findOfficeFilename(text, intercept_extensions) || text.split(/\r?\n/)[0].trim();
            if (!filename || !getExtension(filename)) { notify("选中文本中未找到可预览的文件名。"); return; }
            await openAttachment(findByFilename(filename) || { filename, mimeType: null, url: null, id: null, size: null });
          } catch (err) { notify("读取选区失败：" + (err && err.message ? err.message : String(err))); }
        },
      });
    }

    /* ---------- 生命周期 ---------- */

    const disposers = [];
    void reloadSettings();

    try {
      const offSettings = contextRef.events.on("settings.changed", () => { void reloadSettings(); });
      if (typeof offSettings === "function") disposers.push(offSettings);

      const onNoteEvent = (event) => {
        const note = event && event.note;
        const noteId = note && (note.id || note.noteId);
        if (noteId) { lastNoteId = noteId; lastWarmAt = 0; void listResources(noteId); }
      };
      for (const evt of ["note.created", "note.updated"]) {
        const off = contextRef.events.on(evt, onNoteEvent);
        if (typeof off === "function") disposers.push(off);
      }
    } catch (err) { safeLog("event subscribe failed", err); }

    try {
      const disposeViewer = contextRef.ui.panels.register({
        id: VIEWER_PANEL_ID,
        title: "附件预览",
        purpose: "preview",
        presentation: "dialog",
        mount(container, panelApi) { return mountViewer(container, panelApi); },
        beforeClose() { return true; },
      });
      if (typeof disposeViewer === "function") disposers.push(disposeViewer);

    } catch (err) { safeLog("viewer panel register failed", err); }

    try {
      const disposeList = contextRef.ui.panels.register({
        id: LIST_PANEL_ID,
        title: "附件预览",
        purpose: "workflow",
        presentation: "dialog",
        mount(container, panelApi) { return mountListPanel(container, panelApi); },
        beforeClose() { return true; },
      });
      if (typeof disposeList === "function") disposers.push(disposeList);
    } catch (err) { safeLog("list panel register failed", err); }

    registerCommands(disposers);

    if (typeof document !== "undefined" && typeof document.addEventListener === "function") {
      document.addEventListener("click", handleClick, true);
      disposers.push(() => document.removeEventListener("click", handleClick, true));
    }

    void warmResourceCache();

    return () => {
      for (const dispose of disposers) {
        try { dispose(); } catch (_) { /* ignore */ }
      }
    };
  },
};
