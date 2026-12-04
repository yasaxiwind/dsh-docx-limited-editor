# Changelog

All notable changes to this project are recorded here. Versions follow semver.

## Unreleased

### Added

- **Page view** (a second mode beside the text list): renders the real document
  with the vendored docx-preview/JSZip libraries — page size and margins,
  fonts, sizes, colours, bold/italic/underline, superscript, alignment,
  indents, spacing, tables and images — and lets a paragraph or table cell be
  clicked and edited inline. Automatic pagination measures the rendered blocks;
  explicit page breaks are kept. Edits flow through the same diff-based
  write-back and version guard as the text view.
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

- The page view no longer oscillates between two sizes. Its zoom is computed
  from the document's declared paper width (not from the already-scaled
  element) and only recomputed when the panel width changes, so a
  ResizeObserver echo cannot flip the scale back and forth.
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
