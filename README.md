# EdgeEver 插件：速览 Peek（附件内联预览）

点击笔记里的附件，**直接在 EdgeEver 内以“页面”形式预览**。全部在浏览器端完成渲染，不依赖任何外部服务或飞牛跳转。

## 支持的格式

| 类型 | 扩展名 | 渲染方式 | 说明 |
| :--- | :--- | :--- | :--- |
| PDF | `.pdf` | 浏览器原生 `<iframe>` | 即时、零依赖 |
| Word | `.docx` | docx-preview | 分页渲染 |
| Excel | `.xlsx` `.xls` | SheetJS | 多工作表切换 |
| PowerPoint | `.pptx` | pptx-preview | 幻灯片渲染 |
| 文本/代码 | `.txt .md .json .xml .yml .yaml .log .js .ts …` | 原生文本 | 等宽、自动换行 |
| 表格 | `.csv` `.tsv` | 原生表格 | 生成可滚动表格 |
| 图片/音频/视频 | `.png .jpg .mp3 .mp4 …` | 原生 `<img>/<audio>/<video>` | 与 EdgeEver 原生一致 |
| **不支持** | `.doc` `.ppt`（旧版二进制）、`.odt/.ods/.odp/.rtf` | 下载提示 | 浏览器端无可靠渲染方案，面板内提供“下载/复制直链” |

> Word/Excel/PPT 的渲染库已**打包进 `main.js`**（docx-preview + SheetJS + pptx-preview，总体积约 1.8MB，低于插件 5MB 上限），安装即用，无需联网加载任何 CDN。

## 工作方式

1. 在 `document` 上以捕获阶段监听点击，按优先级同步识别被点击的附件：资源 ID → 文件名（属性）→ 文件名（短文本）→ 属性中的 Office 文件名正则。
2. 命中“由插件接管”的扩展名后，拦截默认行为并打开**预览面板**，按类型渲染：
   - PDF/图片/音视频/文本 → 服务器直链内联渲染；
   - Office → 通过 `resources.read()` 取字节，交给内置渲染库在页面内渲染。
3. 面板内提供「下载」「复制直链」等操作。

**与 EdgeEver 原生预览的关系**：EdgeEver 自身已能预览 `.docx`、图片、音频、视频。插件默认也接管这些格式（统一走插件面板，体验一致）；如果你更希望 `.docx` 用 EdgeEver 原生预览，把 `intercept_extensions` 里的 `docx` 去掉即可（点击将交还原生行为）。

**逃生通道**：按住 `Ctrl/Cmd/Shift/Alt` 点击附件时不拦截，始终保留宿主原生行为。

## 配置项

| 设置项 | 默认值 | 说明 |
| :--- | :--- | :--- |
| 由插件接管的扩展名 `intercept_extensions` | `pdf,doc,docx,xls,xlsx,ppt,pptx,txt,md,csv,json,xml,log,yml,yaml` | 逗号分隔；不在列表中的格式点击不拦截 |
| Office 内联渲染大小上限(MB) `office_render_max_mb` | `30` | 超过则改为下载提示，避免大文件卡顿 |
| 点击拦截方式 `intercept_mode` | `replace` | `replace` 拦截默认行为；`assist` 保留默认行为同时预览 |
| 匹配正文文件名 `match_plain_text` | 开启 | 是否同时接管正文中附件文件名的点击 |

## 安装

### GitHub 分发（推荐）

1. 推送到公开 GitHub 仓库；
2. 打 tag（与 `manifest.json` 的 `version` 一致，如 `2.0.0`），Release 工作流会自动 `npm ci` + 测试 + 构建并上传 `manifest.json` 与 `main.js` 资产；
3. 在 EdgeEver「插件市场」输入仓库地址安装：
   ```text
   https://github.com/<owner>/<repo>
   ```

### 本地调试

```bash
npm ci
npm run build        # 生成单文件 main.js
python3 serve_cors.py --port 8080   # 带 CORS 头的静态服务器
# EdgeEver 输入框填：http://<本机IP>:8080/manifest.json
```

> 注意：不要用 `python3 -m http.server`，它不返回 `Access-Control-Allow-Origin`，EdgeEver 从其他源（如 `http://<host>:8787`）拉取 `manifest.json`/`main.js` 时会被 CORS 拦截。`serve_cors.py` 会统一加上 CORS 头。也可用 `npx http-server -p 8080 --cors`。

## 开发

```bash
npm ci
npm test             # 纯逻辑单元测试（Node 内置测试运行器）
npm run build        # esbuild 打包 src/ -> main.js（内联所有渲染库）
```

- 源码：`src/pure.js`（纯函数）、`src/main.js`（插件主体与渲染）。
- 产物：`main.js`（单文件、ESM、自包含，`export default` 插件对象）。

## 限制说明

- 旧版二进制 `.doc`/`.ppt` 与 OpenDocument 无法在浏览器端可靠渲染，面板内降级为下载；
- Office 渲染在客户端完成，极大或结构复杂的文件可能较慢；可用 `office_render_max_mb` 限制；
- 点击识别基于资源 ID / 文件名的启发式匹配；如遇误拦截可调整 `intercept_extensions` 或关闭 `match_plain_text`；
- 附件统一通过资源直链 `resources.read()` 读取，不依赖 NAS 文件路径。

## 文件结构

```text
manifest.json   插件清单（含设置项 Schema）
main.js         打包产物（单文件，直接安装用）
src/            源码（pure.js + main.js）
build.mjs       esbuild 打包脚本
test/           单元测试
.github/        GitHub Release 打包工作流
```
