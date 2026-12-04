# Changelog

All notable changes to this project are recorded here. Versions follow semver.

## Unreleased

### Added

- Edit a `.docx` outside the Session workspace: a document the Sidebar opens by
  its absolute path is accepted and written back in place, and the panel marks
  it **Outside workspace** / 工作区外. Relative paths stay confined to the
  workspace, and a relative `..` escape is still refused.

### Fixed

- A Chinese paragraph that contains some English is no longer reported as
  "mixed formatting". Word tags each run with its proofing language
  (`w:lang`, `w:noProof`) and often puts the Latin font (`Times New Roman`) on
  one run and the East Asian font (宋体) on another; those differences are now
  ignored for the read-only decision, and the font attributes are merged into
  the rewritten run. Runs that really differ in bold/size/colour are still
  refused, and tracked formatting changes (`w:rPrChange`) are now reported as
  `tracked-changes`.
- A paragraph with superscript/subscript citation markers (for example
  `[1]`, `[2]`) is no longer read-only. The markers are kept as their own runs
  when the paragraph is rewritten, so they stay raised. If an edit changes a
  marker's text, the save is refused with the localized
  `error.superscript-changed` message instead of flattening it, and footnote /
  endnote references are reported as the new `note-reference` reason.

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
