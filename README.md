# dsh-docx-limited-editor

Restricted DOCX text editing inside the DeepSeek Harness right Sidebar.
Edit paragraph and table-cell text of a `.docx` without leaving the session;
everything structural stays untouched, and saving is version-guarded and atomic.

English | [中文](#中文)

## What it does

- Opens `.docx` in the Sidebar's document preview through a dedicated
  **DOCX restricted editor** renderer; the renderer dropdown still offers the
  stock read-only Office preview for layout review.
- Opens files outside the Session workspace too: when the preview addresses a
  document by its absolute path, the panel marks it **Outside workspace** and
  edits it in place. The editor never creates, moves or deletes any other file;
  **Save as** writes the copy you choose and leaves the original untouched.
- Lists body paragraphs and table cells (including their Word style name) as
  editable blocks.
- Refuses, with a stated reason, every block whose text cannot be replaced
  safely: tracked changes, fields, images/objects, content controls, hyperlinks,
  inline comment anchors, bookmarks, special symbols or other inline marks,
  line breaks or tabs, empty paragraphs, footnote/endnote references and
  vertically merged continuation cells.
- Rewrites text with a character diff so every run keeps its own formatting.
  A paragraph may mix bold, sizes, colours, superscript citations and several
  fonts (宋体 for Chinese, Times New Roman and Microsoft JhengHei UI for
  English) and still be edited: untouched runs stay exactly as they were, and
  only the edited characters take the formatting at their position.
- Keeps superscript/subscript citation markers (`[1]`, `[2]`) raised after an
  edit; renaming a marker (`[1]` → `[9]`) keeps it superscript.
- Clears a paragraph's or table cell's text when the whole text is deleted:
  the paragraph element, its style and any following paragraphs stay, and the
  block re-opens as an empty (read-only) paragraph.
- Two views share one edit model: **Text** lists the blocks as inputs, **Page**
  renders the real document (page size and margins, fonts and sizes, colours,
  bold/italic/underline, superscript, alignment, indents, spacing, tables,
  images) and clicking a paragraph or table cell turns it into an inline
  editor. Both views share the same unsaved-edit state and the same restricted
  write-back.
- The page view is rendered in the browser by the vendored
  [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) and
  [JSZip](https://stuartk.com/jszip) libraries (Apache-2.0 / MIT, see
  `THIRD-PARTY-NOTICES.md`), served by the plugin's own Host route — no CDN
  and no network access. The libraries load only when the page view is opened.
- Page view limits: automatic pagination is measured from the rendered blocks,
  so it is close to Word's but not identical; a table taller than a page is not
  split; tracked changes and fields render as their current text; headers and
  footers appear only when the document carries them. Editing is still
  text-only: the write-back refuses structural changes exactly as in the
  text view.
- **Save as** writes the current edits to a new `.docx` while leaving the
  original untouched. On Windows it opens the native Explorer save dialog
  (suggested `<name> (副本).docx`, you choose folder and name, overwrite is
  confirmed by the dialog); if the dialog is unavailable the panel falls back
  to an inline path field (relative to the document folder or absolute). The
  open document keeps its unsaved changes so they can still be saved back to
  the original.
- Keeps unsaved edits per document when the panel switches files or tabs;
  returning restores them with a notice. **Ctrl+S** saves from anywhere in the
  panel, and text typed while a save is in flight stays dirty.
- Saves with a content hash version guard: if the file changed on disk, the save
  reports a conflict instead of overwriting.
- Writes atomically (temporary file in the same directory, then `os.replace`)
  and reports a locked file when Word/WPS keeps it open.
- Shows a per-block before/after list of what the last save changed.
- UI text is localized through the Client locale service (Chinese and English
  dictionaries ship in the bundle); the rest of the UI keeps its own locale.

## Screenshots

| Text view | Page view |
|---|---|
| ![Text view](screenshots/text-view.png) | ![Page view](screenshots/page-view.png) |

| Saved diff | Inline editing |
|---|---|
| ![Saved diff](screenshots/text-diff.png) | ![Inline editing](screenshots/page-edit.png) |

## What it does not do

- No layout editing: styles, numbering, images, table structure, headers,
  footers, footnotes, comments and revision marks are never rewritten.
- `.doc` and `.docm` are refused.
- Only body paragraphs and top-level table cells are covered; text boxes,
  nested tables, headers/footers, footnotes and comments are out of scope.

## Requirements

- DSH `>= 0.2.2-rc.5` with the Web GUI.
- A Python interpreter with `python-docx`. Resolution order:
  `DSH_DOCX_EDITOR_PYTHON` → `$DSH_HOME/dsh-runtimes/dsh-primary-runtime/dependencies/python/python.exe`
  → `python` on `PATH`. Missing interpreter or missing `python-docx` is reported
  in the panel.

## Install

From the published package:

```sh
dsh plugin --profile <profile> add dsh-docx-limited-editor
```

From a packed tarball:

```sh
dsh plugin --profile <profile> add ./dsh-docx-limited-editor-<version>.tgz
```

From a local checkout, install the directory through **Plugins → Add plugin**
or `dsh plugin add /absolute/path/to/dsh-docx-limited-editor`.

## Security boundary

- Host actions are admitted by DSH's own Connection service (Host/Origin fence
  plus the browser session cookie); unauthenticated calls get `401`.
- A relative path must stay inside the Session workspace (`..` escapes get
  `403`). An absolute path is edited as given, which is how a document outside
  the workspace opens; only an existing regular `.docx` is accepted, and the
  editor writes exactly that file back.
- Request bodies are capped at 4 MiB, documents at 128 MiB, one save at 5000
  edits.

## Development

```sh
# a Python with pytest + python-docx
python -m pytest tests
```

The suite drives `lib/docx_blocks.py` through its CLI contract: block
classification, every refusal reason, style/run preservation, atomic save,
stale blocks, BOM input, and error codes.

## Packaging

```sh
pnpm pack
```

The `files` list ships only the runtime half (`index.js`, `client.js`,
`lib/`, `locale/`, `docs/`, `icon.svg`, `README.md`, `LICENSE`); tests and the
development virtualenv are excluded.

## 中文

在 DSH 右侧边栏直接修改 `.docx` 的段落与表格文字，不离开当前会话。编辑器只替换文字，段落样式、编号、图片、页眉页脚、脚注、批注与修订标记都不动；需要核对版面时，可在预览右上角的渲染器下拉里切回官方只读 Office 预览。

### 功能

- **两种入口**：预览下拉里选「DOCX 受限编辑」；官方 Office 预览仍保留，用于对照版面。面板顶部可在「文本 / 页面」两种视图之间切换。
- **文字编辑**：段落与表格单元格按块列出，保存前在底部逐块显示修改前后对照。
- **页面视图**：用 docx-preview 渲染真实页面（纸张尺寸、页边距、字体字号、颜色、加粗/斜体/下划线/上下标、对齐缩进、表格与图片），点击段落或表格单元格即可就地编辑，编辑与文本视图共用同一套未保存状态、diff 写回和版本守卫。渲染库随插件附带、只在打开页面视图时从插件自己的 Host 路由加载（无 CDN、无外网请求），许可见 `THIRD-PARTY-NOTICES.md`。页面视图的自动分页按渲染高度测量，接近 Word 但不完全一致；跨页表格不拆分；只读块按原样显示并标注原因。
- **格式保留**：字符级 diff 把新文本映射回原 run，未改动的文字保留原字体、字号、颜色、加粗与上下标；同一段里宋体、Times New Roman、Microsoft JhengHei UI 混排也不会被压平。`[1]` 这类上标引用改成 `[9]` 仍是上标。
- **整段删空**：清空文字后段落元素、样式与后续段落都保留，重新打开显示为空段落（只读）。
- **另存为**：写入新的 `.docx`，原文档保持不变。Windows 上弹出资源管理器保存窗口（可选目录、改文件名、覆盖确认）；对话框不可用时回退到内联路径输入。
- **工作区外文档**：侧边栏按绝对路径打开文档时，面板标记「工作区外」，保存原地写回；相对路径仍限制在会话工作区内。
- **不丢未保存修改**：切换文档或标签会保留未保存内容，返回时恢复并提示数量；`Ctrl+S` 随时保存，保存请求进行中继续输入的文字不会随本次保存被清空。
- **保存安全**：内容哈希版本守卫（磁盘被外部改动返回冲突，不静默覆盖）；同目录临时文件 + 原子替换；文件被 Word/WPS 占用时明确报「文件被占用」，目录不可写时区分报「写入被拒绝」。

### 截图

| 文本视图 | 页面视图 |
|---|---|
| ![文本视图](screenshots/text-view.png) | ![页面视图](screenshots/page-view.png) |

| 保存后的 diff | 页面内联编辑 |
|---|---|
| ![保存 diff](screenshots/text-diff.png) | ![页面内联编辑](screenshots/page-edit.png) |

### 只读保护

以下内容整段只读，并在面板里说明原因：

- 修订、域、图片/对象、内容控件、超链接、脚注/尾注引用；
- 行内标记：批注锚点、段中书签、smartTag、符号、不换行/软连字符、回车符等；
- 换行/制表符、空段落、纵向合并单元格。

整段包住正文的书签（TOC 标题的常见形态）仍可编辑。保存时若文本含换行、制表符或控制字符，会以 HTTP 422 拒绝，避免把裸控制字符写进 `w:t`。

### 运行条件

需要带 `python-docx` 的 Python。默认使用 DSH 自带运行时，也可以用 `DSH_DOCX_EDITOR_PYTHON` 指定解释器；缺少解释器或 `python-docx` 时面板会给出明确提示。

### 安装

```sh
dsh plugin --profile <profile> add dsh-docx-limited-editor
# 或从 tarball：
dsh plugin --profile <profile> add ./dsh-docx-limited-editor-<version>.tgz
```

### 限制

不做排版编辑；`.doc`/`.docm` 拒绝；页眉页脚、脚注正文、批注正文、文本框、嵌套表格不在编辑范围内。

### 测试与打包

```sh
python -m pytest tests
node --test tests/host/*.test.mjs
pnpm pack
```
