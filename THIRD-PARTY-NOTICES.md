# Third-party notices

The page view in this plugin renders `.docx` files in the browser with two
vendored libraries. Both are unmodified copies of their published distribution
files:

| File | Library | Version | License |
|---|---|---|---|
| `vendor/docx-preview.min.js` | [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) | 0.4.1 | Apache License 2.0 — see `vendor/LICENSE-docx-preview.txt` |
| `vendor/jszip.min.js` | [JSZip](https://stuartk.com/jszip) | 3.10.2 | MIT (dual-licensed MIT/GPLv3; MIT chosen) — see `vendor/LICENSE-jszip.txt` |

The libraries are loaded only when the page view is opened; the text view and
all writing paths do not depend on them.
