# Verification — 0.2.0

Host: DSH `0.2.2-rc.5` (Web GUI, Windows). Date: 2026-12-04.

## Automated

| Check | Command | Result |
|---|---|---|
| Python contract suite | `pytest tests -p no:cacheprovider` (dev virtualenv, pytest 9.2.0, python-docx) | 43 passed |
| Host route tests | `node --test tests/host/*.test.mjs` | 6 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 14 packed files, version 0.2.0 |
| Tarball contents | `npm pack --dry-run --json` | matches the allowlist; no tests, virtualenv, caches or tarballs |
| JSON encoding | BOM scan over packed files and release documents | no BOM |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |

`release:check` = `npm test` + `npm run verify:package`; both must pass before a
release.

## Manual, in the real Web GUI

- A `.docx` opened by its absolute path outside the Session workspace is
  accepted, marked **Outside workspace** / 工作区外 and saved back in place;
  relative paths stay confined to the workspace and a relative `..` escape is
  still refused.
- A paragraph mixing 宋体, Times New Roman, English text and a superscript `[1]`
  citation is editable; saving keeps every run's font, the superscript and the
  red bold phrase untouched.
- Deleting all the text of a paragraph leaves the paragraph element, its style
  and every following paragraph in place; reopening shows an empty (read-only)
  paragraph.
- **Save as** opens the native Explorer save dialog (folder, name, overwrite
  confirmation) and writes a copy without touching the original; when the dialog
  is unavailable the inline path field is used instead.
- Read-only blocks are still refused with a localized reason, an unknown block
  id returns `stale-block`, a file changed between read and save returns
  `conflict` (HTTP 409), unauthenticated requests return 401 and a workspace
  escape returns 403.
- Switching the app language to English and back re-renders the panel in both
  languages without a reload.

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
| Fresh-profile install | not repeated for 0.2.0: the 0.1.0 install path was verified and this tarball keeps the same 14-file layout; the release gate and registry tarball contents were re-checked |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.2.0` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.2.0 |
| Release gate | `release:check` green before publishing (43 python + 6 node tests, 14 packed files) |
| GitHub Actions | `CI` and `Release` workflows completed `success` for `4b7843b` |

Post-release notes:

- The first Linux CI run (`c437d84`) failed on a Windows-only assertion in
  `tests/host/resolve-target.test.mjs`: it compared a backslash relative path
  against `path.resolve` of the raw string. The test now splits the path and
  asserts the platform-neutral result; CI is green on `4b7843b`.
- Tag `v0.2.0` was moved from `c437d84` to `4b7843b` after that fix. The
  registry tarball (`cc2640c4…`) is unchanged because the tests are not packed,
  and the Release asset still matches it byte for byte.
- CI actions were bumped to `actions/checkout@v5`, `actions/setup-node@v5` and
  `actions/setup-python@v6` to drop the Node.js 20 deprecation warning.

## Earlier records

## Publish record (0.1.0)

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.1.0` |
| Published | 2026-11-29 15:16 CST (07:16 UTC) |
| `dist-tags` | `latest: 0.1.0` |
| shasum | `2a7b05d88029e81c7800070be4b1df16a2862779` |
| integrity | `sha512-rdK380m9BUboQvRGu+3mUtWDICfk8F1qeB1skt9QwX+fPeDxBthHzDyKhafbNTruSfMq0JoKKgpI2xTHoEQ6QA==` |
| Registry tarball | downloaded again: 19,032 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | `registry.npmmirror.com/dsh-docx-limited-editor/latest` reports `0.1.0` |
| Fresh-profile install | `dsh plugin --profile release-test add dsh-docx-limited-editor@0.1.0` installed 0.1.0 from npm: 14 files, dependency entry and bundle row written; the throwaway profile was removed afterwards (no GUI launch on that profile) |
| Install command | `dsh plugin --profile <profile> add dsh-docx-limited-editor@0.1.0` |

Notes:

- npm left an internal staging artifact `0.0.0-stage` (369-byte tarball with only
  `package.json` and `README.md`, not tagged `latest`) created during the publish
  transaction; it is not the released package. Re-check on the next release and
  remove it only through an interactive-2FA session if it persists.
- `package.json` has no `repository`/`homepage`/`bugs` yet because the GitHub
  repository does not exist. The awesome-dsh-plugin npm mapping requires
  `repository.url`, so a follow-up `0.1.1` with those fields is expected before
  or together with the marketplace entry.

## Publish record (0.1.1)

Metadata-only follow-up to 0.1.0 so the published npm metadata points at the
GitHub repository (`repository`, `homepage`, `bugs`), which the
awesome-dsh-plugin npm mapping requires. No runtime change; the packed file set
is the same 14 files.

| Check | Value |
|---|---|
| npm package | `dsh-docx-limited-editor@0.1.1` |
| Published | 2026-11-29 15:41 CST (07:41 UTC) |
| `dist-tags` | `latest: 0.1.1` |
| shasum | `6324ce34430c6197e6b445444e98255615eb9eea` |
| integrity | `sha512-/wm8cKBIvORZWZZ2T/fjzoukjgKocnZab9Agr4PZhuJhKLlnPcqI/7wjTF9zDe8vVgvOQqRsWdz4xy/4P2emyQ==` |
| Registry tarball | 19,209 bytes, 14 files, SHA-1 matches `dist.shasum` |
| npmmirror | reports `0.1.1` |
| Repository | https://github.com/yasaxiwind/dsh-docx-limited-editor |
| Release | https://github.com/yasaxiwind/dsh-docx-limited-editor/releases/tag/v0.1.1 |
| Release gate | `release:check` green before publishing (25 tests, 14 packed files) |
| Repository metadata | `repository.url`, `homepage`, `bugs` present in the published registry metadata |

- GitHub repository `yasaxiwind/dsh-docx-limited-editor` created
  (2026-11-29 15:37 CST), public, default branch `main`, topics `dsh-plugin`
  and `deepseek-harness`.
- Releases `v0.1.0` and `v0.1.1` created with `dsh-docx-limited-editor-<version>.tgz`
  assets; uploaded asset digests matched the local SHA-256 values.
- GitHub Actions: `CI` and `Release` workflows both completed `success` for
  v0.1.0 and v0.1.1 (`https://github.com/yasaxiwind/dsh-docx-limited-editor/actions`).
- The fresh-profile install of 0.1.0 from npm was verified; 0.1.1 changes only
  package metadata, and its packed file set is byte-identical in content to
  0.1.0 apart from `package.json`, `market/index.json`, `CHANGELOG.md` and this
  record.

## Marketplace entry

- Conditions re-checked on 2026-11-30: repository 29.6 h old, topics include
  `dsh-plugin`, npm `latest` is `0.1.1` and its `repository.url` points at the
  repository; no existing entry in the catalog.
- Pull request:
  https://github.com/awesome-dsh-plugin/awesome-dsh-plugin/pull/20129 — one
  added file `data/plugins/yasaxiwind__dsh-docx-limited-editor.yml` (+6 lines),
  no generated README or other entry touched.
- The PR's `check` / `Submission gate` workflow was queued at submission time;
  the catalog build can take tens of minutes, and dshmarket may lag 1–2 days
  after merge. Version refreshes come from the nightly npm probe, so no
  follow-up PR is needed.

## Pending (historical, from 0.1.0)

- GitHub repository (`dsh-plugin` topic), tag `v0.1.0`, Release with the registry
  tarball asset, and the CI/Release workflows — blocked until the repository
  exists and is connected to this checkout.
- awesome-dsh-plugin entry and dshmarket appearance (1–2 days of probe lag is
  expected and not a release failure); the npm mapping additionally needs
  `repository.url` in the published metadata.

Screenshots were taken with synthetic documents only; the release does not ship
any screenshot or personal data.
