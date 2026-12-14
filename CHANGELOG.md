# Changelog

All notable changes to this project are recorded here. Versions follow semver.

## 0.3.1 — 2026-12-14

### Fixed

- DSH `0.3.0-rc.2` compatibility: WebServer now admits routes before the
  handler and Connection no longer exposes `requestRejection`. The API prefix
  registers with `auth: 'required'`, and the legacy Connection fence is used
  only when that method still exists. Verified on `0.3.0-rc.2` with text
  read/edit/save, page view and inline editing, vendor/bytes routes, a 401 for
  unauthenticated requests, and the native Windows **Save as** dialog (it wrote
  the copy and left the original untouched).

## 0.3.0 — 2026-12-05

### Added

- **Page view** (a second mode beside the text list): renders the real document
  with the vendored docx-preview/JSZip libraries — page size and margins,
  fonts, sizes, colours, bold/italic/underline, superscript, alignment,
  indents, spacing, tables and images — and lets a paragraph or table cell be
  clicked and edited inline. Automatic pagination measures the rendered blocks;
  explicit page breaks are kept. Page edits share the same edit state,
  diff-based write-back, version guard and unsaved-edit cache as the text view.
- The page-view libraries are served by the plugin's own Host route (no CDN and
  no outbound requests) and load only when the page view is opened; their
  licences are recorded in `THIRD-PARTY-NOTICES.md`.

### Fixed

- Entering or editing a paragraph in the page view no longer flattens its
  formatting: the rendered spans (font family, size, colour) are kept instead
  of being replaced with plain text, and an edit made in the text view is
  applied to the page without dropping those spans.
- A click in the page view now places the caret where the click landed instead
  of moving it to the end of the paragraph, and a further click inside the same
  paragraph no longer re-enters editing and resets the caret.
- A page sheet now grows when a single block (a long paragraph or a large
  table) is taller than the paper instead of clipping it. Split pages keep
  their headers and footers, and only body paragraphs are mapped to editable
  blocks. The reading position survives the re-render after a save.
- Page splitting now measures the page content box: docx-preview gives the
  body article an auto bottom margin, which the old calculation subtracted,
  leaving only a couple of lines per page and pushing tables onto their own
  page.
- The page view no longer oscillates between two sizes. Its zoom is computed
  from the document's declared paper width and only recomputed when the panel
  width changes, so a ResizeObserver echo cannot flip the scale.

## 0.2.2 — 2026-12-04

### Added

- Unsaved edits are kept per document when the panel switches files or tabs;
  returning restores them with a notice. **Ctrl+S** saves from anywhere in the
  panel.
- Text typed while a save is in flight stays dirty instead of being cleared
  together with the saved batch.

### Fixed

- Paragraphs whose runs carry inline comment anchors, mid-paragraph bookmarks,
  smart tags, symbols, no-break/soft hyphens, carriage returns, field characters
  or unknown inline marks are now read-only with a stated reason instead of
  being silently dropped on save. A bookmark that encloses the whole paragraph
  (the usual TOC heading case) stays editable.
- Edits containing line breaks, tabs or control characters are rejected with
  `control-character` (HTTP 422) instead of being written into `w:t`.
- A Python interpreter that exits before reading stdin can no longer crash the
  Host through an unhandled `stdin` EPIPE; the request reports the interpreter
  failure instead.
- A write that cannot create or write the temporary file reports
  `write-denied` instead of claiming the document is open; only the final
  replace reports `file-locked`.
- An unknown session id is rejected with HTTP 400 instead of silently using the
  default workspace. A second concurrent save or native save dialog is refused
  with `save-busy` / `dialog-busy`.
- A slow read for the previous document can no longer overwrite the panel after
  switching files (request sequence guard).

### Changed

- The document body is registered through `ctx.slots.inject`, so it re-registers
  when the preview plugin remounts; the Host declares `workingDirectory` in its
  inject list.
- Error and removed-text colours use the host's `--dsw-alias-label-error` token
  with the previous colour as fallback.
- Documentation: the DSH requirement, tarball example, refusal list and the
  "never creates or deletes files" wording now match the 0.2.x behaviour, and
  the unused `mixed-formatting` reason is gone.

## 0.2.0 — 2026-12-04

### Added

- **Save as**: a new toolbar action writes the current edits to a new `.docx`
  and leaves the original document untouched. On Windows it opens the native
  Explorer save dialog (folder + name, overwrite confirmation); when that is
  unavailable it falls back to an editable path field.
- Clear a paragraph or table cell by deleting all of its text: the paragraph
  element, its style and every following paragraph stay, and the block
  re-opens as an empty (read-only) paragraph instead of leaving stale runs.
- Edit a `.docx` outside the Session workspace: a document the Sidebar opens by
  its absolute path is accepted and written back in place, and the panel marks
  it **Outside workspace** / 工作区外. Relative paths stay confined to the
  workspace, and a relative `..` escape is still refused.

### Fixed

- Rewriting a paragraph no longer flattens its formatting. Text edits are
  mapped onto the existing runs with a character diff, so unchanged text keeps
  its own run and formatting: a paragraph may mix 宋体, Times New Roman and
  Microsoft JhengHei UI (or bold, sizes, colours and superscript citations) and
  still be edited without turning the whole paragraph into one font.
- Paragraphs with several fonts, bold/normal runs or superscript/subscript
  citation markers are no longer read-only; the previous "mixed formatting"
  refusal is gone because the formatting is now preserved run by run.
  Renaming a marker (`[1]` → `[9]`) keeps it superscript.
- Footnote and endnote references are reported as the new `note-reference`
  reason and stay read-only; tracked formatting changes (`w:rPrChange`) are
  still reported as `tracked-changes`.

## 0.1.1 — 2026-11-29

### Changed

- Point `repository`, `homepage` and `bugs` at
  `github.com/yasaxiwind/dsh-docx-limited-editor`. The plugin marketplace maps
  an npm package to its repository through `repository.url`, and 0.1.0 was
  published before the repository existed. No runtime change.

## 0.1.0 — 2026-11-29

First public release.

### Added

- A `DOCX restricted editor` renderer for the right Sidebar's document preview:
  paragraphs and table cells render as editable blocks, and the renderer
  dropdown still offers the stock read-only Office preview for layout review.
- Restricted write path: only run text is replaced. Tracked changes, fields,
  images/objects, content controls, hyperlinks, mixed formatting, line breaks or
  tabs, empty paragraphs and vertically merged continuation cells are refused
  with a stable reason code, localized in the panel.
- Version-guarded saves (SHA-256 of the file), atomic replacement through a
  same-directory temporary file, and an explicit locked-file error when Word or
  WPS keeps the document open.
- Per-block before/after list of the changes made by the last save.
- Host actions admitted by DSH's own Connection service, workspace-contained
  paths, and request/document size caps.
- Chinese and English UI dictionaries through the Client locale service, plus
  English/Chinese plugin metadata, detail document and icon.
- `pytest` contract suite for `lib/docx_blocks.py` (25 tests) and
  `scripts/verify-package.mjs` for release packaging checks.

### Notes

- Requires a Python interpreter with `python-docx`; the bundled DSH runtime is
  used by default and `DSH_DOCX_EDITOR_PYTHON` overrides it.
- `.doc` and `.docm` are not supported; headers, footers, footnotes, comments,
  text boxes and nested tables stay outside the editable scope.
