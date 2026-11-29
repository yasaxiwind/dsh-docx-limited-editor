# Verification — 0.1.0

Host: DSH `0.2.2-rc.5` (Web GUI, Windows). Date: 2026-11-29.

## Automated

| Check | Command | Result |
|---|---|---|
| Python contract suite | `node scripts/run-tests.mjs` (interpreter with `pytest` + `python-docx`) | 25 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 14 packed files, version 0.1.0 |
| Tarball contents | `pnpm pack` / `npm pack --dry-run --json` | matches the allowlist; no tests, virtualenv, caches or tarballs |
| JSON encoding | BOM scan over packed files and release documents | no BOM |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |

`release:check` = `npm test` + `npm run verify:package`; both must pass before a
release.

## Manual, in the real Web GUI

- Opening a `.docx` from the Sidebar file tree shows the `DOCX restricted editor`
  renderer with `Paragraph`/`Table` labels, Word style names and localized
  refusal reasons.
- Editing a paragraph and a table cell and choosing **Save** writes the document;
  the panel lists the per-block before/after changes and the file on disk reads
  back with the same text.
- Paragraph styles and run formatting survive an edit (`Heading 1`/`Heading 2`
  stay in place, the bold run of a mixed paragraph is untouched because that
  paragraph is read-only).
- Editing a read-only block is refused (`refused`), an unknown block id returns
  `stale-block`, and a file changed on disk between read and save returns
  `conflict` (HTTP 409) instead of overwriting.
- Unauthenticated requests to the Host actions return 401; a path outside the
  session workspace returns 403.
- Switching the app language to English and back re-renders the panel in both
  languages without a reload.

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

## Pending

- GitHub repository (`dsh-plugin` topic), tag `v0.1.0`, Release with the registry
  tarball asset, and the CI/Release workflows — blocked until the repository
  exists and is connected to this checkout.
- awesome-dsh-plugin entry and dshmarket appearance (1–2 days of probe lag is
  expected and not a release failure); the npm mapping additionally needs
  `repository.url` in the published metadata.

Screenshots were taken with synthetic documents only; the release does not ship
any screenshot or personal data.
