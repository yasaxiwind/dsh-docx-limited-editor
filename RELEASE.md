# Release checklist

Follow `DSH-PLUGIN-RELEASE-GUIDE.md`; this file records the project-specific
details. Do not publish from a dirty workspace.

## Prerequisites (once)

- npm account with publish rights to `dsh-docx-limited-editor`, and a granular
  access token with **read+write** and **bypass 2FA** for non-interactive
  publishing (temporary; revoke after the release).
- GitHub repository `github.com/<owner>/dsh-docx-limited-editor` with the
  `dsh-plugin` topic. Add its URL to `package.json` (`repository`, `homepage`,
  `bugs`) and regenerate `market/index.json` before the first publish; the
  marketplace npm mapping requires `repository.url` to point at the repo.
- A Python interpreter with `pytest` and `python-docx` for the test steps.

## Every release

1. Bump `version` in `package.json`, add a `CHANGELOG.md` entry, and update
   `VERIFICATION.md` for the new version.
2. Regenerate the self-hosted index:
   ```sh
   node scripts/build-market.mjs
   ```
3. Run the release gate and inspect the packed file list:
   ```sh
   npm run release:check
   npm pack --dry-run --json
   ```
   The packed set must equal the allowlist in `scripts/verify-package.mjs`:
   `package.json`, `index.js`, `client.js`, `cordis.patch.yml`, `README.md`,
   `LICENSE`, `CHANGELOG.md`, `SECURITY.md`, `icon.svg`, `lib/docx_blocks.py`,
   `locale/en.json`, `locale/zh.json`, `docs/DETAIL.md`, `market/index.json`.
   Nothing else — no tests, virtualenv, caches, screenshots or tarballs.
4. Install the tarball into a **fresh** profile and smoke-test it:
   ```sh
   npm pack
   dsh plugin --profile release-test add ./dsh-docx-limited-editor-<version>.tgz
   ```
5. Commit, publish and tag (only after the owner confirms):
   ```sh
   npm publish --access public
   npm view dsh-docx-limited-editor version dist-tags --json
   git tag -a v<version> -m "dsh-docx-limited-editor <version>"
   git push origin main v<version>
   ```
6. Create the GitHub Release with the **registry** tarball (download it first and
   verify its SHA-1 against `npm view ... dist.shasum`), then record the results
   in `VERIFICATION.md`.
7. Once the repository is at least one day old and carries the `dsh-plugin`
   topic, add a single YAML file at
   `awesome-dsh-plugin/data/plugins/<owner>__dsh-docx-limited-editor.yml` and open
   a one-file PR. Marketplace version lag of 1–2 days is expected.
