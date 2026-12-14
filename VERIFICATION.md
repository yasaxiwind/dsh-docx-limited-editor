# Verification — 0.3.1

Host: DSH `0.3.0-rc.2` (Web GUI, Windows). Date: 2026-12-14.

## Compatibility with DSH 0.3.0-rc.2

- Upgrade guide `v0.2.2-rc.2/connection-page-peer`: WebServer now admits routes
  before the handler, and Connection no longer exposes `requestRejection`. The
  API prefix registers with `auth: 'required'` and keeps the legacy fence only
  when that method exists.
- Client renderer registration, the `sidebar.right.tab.document` slot, locale
  dictionaries and the document-preview dropdown work under the 0.3.0 client.
- Text view: a 7-block document was read, a paragraph edited and saved; the
  file read back with the new text.
- Page view: one page rendered with 7 editable paragraphs; inline editing and
  Ctrl+S saved the change.
- Vendor and bytes routes served the page renderer; unauthenticated read and
  vendor requests returned 401.
- The native Windows **Save as** dialog opened, wrote
  `saveas-030-test (副本).docx`, and the original document stayed unchanged.

## Automated

| Check | Command | Result |
|---|---|---|
| Python contract suite | `pytest tests -p no:cacheprovider` (dev virtualenv, pytest 9.2.0, python-docx) | 60 passed |
| Host route tests | `node --test tests/host/*.test.mjs` | 13 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 19 packed files, version 0.3.1 |
| Tarball contents | `npm pack --dry-run --json` | matches the allowlist; vendor libs and notices included, no tests, virtualenv, caches or tarballs |
| JSON encoding | BOM scan over packed files and release documents | no BOM |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |

`release:check` = `npm test` + `npm run verify:package`; both must pass before a
release.

## Manual, in the real Web GUI

- Text view read, edited and saved a paragraph; the before/after diff listed
  the change.
- Page view rendered the A4 page, accepted an inline edit (caret at the click,
  fonts preserved) and saved it with Ctrl+S.
- Read-only blocks still report their reason; mixed fonts, colours and
  superscript citations survive an edit.
- A stale file returns `conflict` (409), an unknown block id `stale-block`,
  unauthenticated requests 401 and a workspace escape 403.
- Switching the app language to English and back re-renders the panel without a
  reload.
- The Windows Save as dialog wrote a copy and left the original untouched.

## Publish record (0.3.1)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.3.1` |
| Published | 2026-12-14 22:18 CST (14:18 UTC) |
| `dist-tags` | `latest: 0.3.1` |
| shasum | `979fbab84ee1b10a663633ebbc96f18e258104de` |
| integrity | `sha512-KJYZB2eYlZWVztsu0ydhC0iS4uNSf3VenSByQjzTS5d32Bt8kJa/Ylo5jL0MkY38HMA5UQtClklfrtz6cJDGyg==` |
| Registry tarball | downloaded again: 105,271 bytes, 19 files, SHA-1 matches `dist.shasum` |
| npmmirror | still reports `0.3.0` at the post-publish check (mirror lag) |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.3.1` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.3.1 |
| Release gate | `release:check` green before publishing (60 python + 13 node tests, 19 packed files) |
| GitHub Actions | `CI` and `Release` workflows completed `success` for `fcf6c5e` |

Post-release notes for 0.3.1:

- Release tarball SHA-256
  `281ef3e3b1e3950c6682072dd815224b6fee8c56d73d419ebccb7eafece0f7cf`;
  the registry download matches the local `npm pack` output.
- The npm tarball endpoint returned 404 for about three minutes after the
  metadata appeared; a cache-busting download then returned the 19-file tarball
  with the expected SHA-1.
- npmmirror still reported `0.3.0` at the post-publish check; npm `latest` was
  already `0.3.1`.

## Earlier records

## Verification — 0.3.0

Host: DSH `0.2.2-rc.5` (Web GUI, Windows). Date: 2026-12-05.

## Automated

| Check | Command | Result |
|---|---|---|
| Python contract suite | `pytest tests -p no:cacheprovider` (dev virtualenv, pytest 9.2.0, python-docx) | 60 passed |
| Host route tests | `node --test tests/host/*.test.mjs` | 10 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 19 packed files, version 0.3.0 |
| Tarball contents | `npm pack --dry-run --json` | matches the allowlist; vendor libs and notices included, no tests, virtualenv, caches or tarballs |
| JSON encoding | BOM scan over packed files and release documents | no BOM |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |

`release:check` = `npm test` + `npm run verify:package`; both must pass before a
release.

## Manual, in the real Web GUI

- The text view lists paragraphs and table cells, keeps unsaved edits when
  switching documents and restores them with a notice; `Ctrl+S` saves.
- Locked blocks show their reason (inline marks, hyperlinks, drawings, empty
  paragraphs, merged cells); a normal paragraph edit keeps mixed fonts, colours
  and superscript citations.
- The page view renders the A4 page with title, paragraph and table; clicking a
  paragraph enters inline editing without changing its font or size, places the
  caret at the click, and keeps the spans while typing.
- A table cell can be edited in the page view and saved; the file on disk reads
  back with the new cell text.
- A block taller than a page grows that sheet instead of being clipped; split
  pages keep their headers/footers, and header/footer paragraphs are not mapped
  to body blocks.
- Saving from the page view restores the reading position after the re-render.
- The last save's before/after diff is shown; a stale file returns `conflict`
  (409), an unknown block id `stale-block`, unauthenticated requests 401 and a
  workspace escape 403.
- Switching the app language to English and back re-renders the panel in both
  languages without a reload.
- Screenshots for the README were captured from this build (text view, saved
  diff, page view, inline editing) and are committed under `screenshots/`.

## Publish record (0.3.0)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.3.0` |
| Published | 2026-12-05 20:12 CST (12:12 UTC) |
| `dist-tags` | `latest: 0.3.0` |
| shasum | `d0e41d29eda58ba6a54a2da611a7ef31c9717849` |
| integrity | `sha512-EZbI+07/kMt8bRAjVQGi8NBVybO7XuZ9AkjiA+LvP9fJ2dfSKU7p9AhlZUzCQmCghOPZ2B0SeqDgGfk/HQ5poQ==` |
| Registry tarball | downloaded again: 104,921 bytes, 19 files, SHA-1 matches `dist.shasum` |
| npmmirror | reports `0.3.0` immediately after publishing |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.3.0` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.3.0 |
| Release gate | `release:check` green before publishing (60 python + 10 node tests, 19 packed files) |
| GitHub Actions | `CI` and `Release` workflows completed `success` for `07f62c8` |

Post-release notes for 0.3.0:

- Release tarball SHA-256
  `ffb9272126784cff4159c07d8cb35e5521a0d333cafbee7c88d13367af6243ec`;
  the registry download matches the local `npm pack` output byte for byte.
- The package now ships the vendored `vendor/docx-preview.min.js`,
  `vendor/jszip.min.js`, their licences and `THIRD-PARTY-NOTICES.md`.
- npmmirror reported `0.3.0` at the post-publish check.

## Earlier records

## Publish record (0.2.2)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.2.2` |
| Published | 2026-12-04 23:51 CST (15:51 UTC) |
| `dist-tags` | `latest: 0.2.2` |
| shasum | `16162fe0ca1dbc8b501a6f2f5f42ed4960789d70` |
| integrity | `sha512-iwda6KVrSDiLwDDichlwN4YzG8pcXQRUa5KaHItYV9e0u3MhHjqJWQkv9Jpg/Uj9KIOW9ilUhCSSLOumY1HfNA==` |
| Registry tarball | downloaded again: 30,332 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | reports `0.2.2` after the Release check (it lagged at `0.2.0` for ~10 minutes after publishing) |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.2.2` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.2.2 |
| Release gate | `release:check` green before publishing (58 python + 10 node tests, 14 packed files) |
| GitHub Actions | `CI` and `Release` workflows completed `success` for `8b80313` |

Post-release notes for 0.2.2:

- Release asset `dsh-docx-limited-editor-0.2.2.tgz` (30,332 bytes) was uploaded
  from the registry download; SHA-256
  `9c94fd4691ba7b9cd8c094efc744108b7c18bf28e8da27a4a921c03547c87d81` matches the
  local copy and the registry tarball.
- npmmirror lagged at `0.2.0` for about ten minutes after publishing, then
  reported `0.2.2`; mirror lag does not block installation from the npm
  registry.

## Earlier records

## Publish record (0.2.0)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.2.0` |
| Published | 2026-12-04 19:33 CST (11:33 UTC) |
| `dist-tags` | `latest: 0.2.0` |
| shasum | `cc2640c4f84d1745ded4b17fece3b8776ff0d6cc` |
| integrity | `sha512-zmeqD20V2v0lhNsX7uTH8aIx2jaNb/4y3tHFthPgWTyhPviWmDylpEGSWxGvlNJObNZfHJte+CJ+WrUiZzfOAg==` |
| Registry tarball | downloaded again: 26,274 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | `registry.npmmirror.com/dsh-docx-limited-editor/latest` reports `0.2.0` |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.2.0` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.2.0 |
| Release gate | `release:check` green before publishing (43 python + 6 node tests, 14 packed files) |
| GitHub Actions | `CI` and `Release` workflows completed `success` for `4b7843b` |

Post-release notes for 0.2.0:

- The first Linux CI run (`c437d84`) failed on a Windows-only assertion in
  `tests/host/resolve-target.test.mjs`; the test now splits the path and asserts
  the platform-neutral result. Tag `v0.2.0` moved to `4b7843b`; the registry
  tarball is unchanged because tests are not packed.
- CI actions were bumped to `actions/checkout@v5`, `actions/setup-node@v5` and
  `actions/setup-python@v6` to drop the Node.js 20 deprecation warning.
- A fresh-profile install was not repeated for 0.2.0: the 0.1.0 install path was
  verified and the packed file set kept the same 14 files.

## Publish record (0.1.0)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.1.0` |
| Published | 2026-11-29 15:16 CST (07:16 UTC) |
| `dist-tags` | `latest: 0.1.0` |
| shasum | `2a7b05d88029e81c7800070be4b1df16a2862779` |
| integrity | `sha512-rdK380m9BUboQvRGu+3mUtWDICfk8F1qeB1skt9QwX+fPeDxBthHzDyKhafbNTruSfMq0JoKKgpI2xTHoEQ6QA==` |
| Registry tarball | 19,032 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | reports `0.1.0` |
| Fresh-profile install | `dsh plugin --profile release-test add dsh-docx-limited-editor@0.1.0` installed 0.1.0 from npm: 14 files, dependency entry and bundle row written; the throwaway profile was removed afterwards |

## Publish record (0.1.1)

Metadata-only follow-up to 0.1.0 so the published npm metadata points at the
GitHub repository (`repository`, `homepage`, `bugs`). No runtime change; the
packed file set is the same 14 files.

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.1.1` |
| Published | 2026-11-29 15:41 CST (07:41 UTC) |
| `dist-tags` | `latest: 0.1.1` |
| shasum | `6324ce34430c6197e6b445444e98255615eb9eea` |
| integrity | `sha512-/wm8cKBIvORZWZZ2T/fjzoukjgKocnZab9Agr4PZhuJhKLlnPcqI/7wjTF9zDe8vVgvOQqRsWdz4xy/4P2emyQ==` |
| Registry tarball | 19,209 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | reports `0.1.1` |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.1.1 |
| Release gate | `release:check` green before publishing (25 tests, 14 packed files) |

## Marketplace entry

- Pull request:
  https://github.com/awesome-dsh-plugin/awesome-dsh-plugin/pull/20129 — one
  added file `data/plugins/yasaxiwind__dsh-docx-limited-editor.yml` (+6 lines),
  no generated README or other entry touched. The PR is merged; the catalog
  refreshes its version from the nightly npm probe, so no follow-up PR is
  needed.
- `market/index.json` and the locale `meta.title/description/detail` entries are
  complete; the icon is an inline SVG data URL.

Screenshots were taken with synthetic documents only; the release does not ship
any screenshot or personal data.
