# Personal academic homepage — Tuo ZHANG

Trilingual (English / 中文 / 日本語) static site, served by GitHub Pages.

| Page | File |
|---|---|
| English | `index.html` |
| 中文 | `zh/index.html` |
| 日本語 | `ja/index.html` |

## How to update

1. Edit **`content/site.yaml`** — all text (bio, news, papers, grants, talks, code, CV) lives there.
   Translated fields are written as `{en: ..., zh: ..., ja: ...}`; plain strings appear in all languages.
2. Rebuild the three pages:

   ```bash
   python build.py        # needs PyYAML (pip install pyyaml)
   ```

3. Preview locally (optional): `python -m http.server 8000` and open <http://localhost:8000>.
4. Commit and push; GitHub Pages republishes in about a minute.

Do not edit the generated `index.html` files by hand — they are overwritten by `build.py`.

## CV (Word + PDF) from the same data

```bash
python build_cv.py                           # every variant, Word and PDF (PDF needs MS Word)
python build_cv.py --variant cn              # one variant
python build_cv.py --variant recent --lang en
python build_cv.py --no-pdf                  # Word only
```

| Variant | Languages | Content |
|---|---|---|
| `full` | zh, en | complete academic CV |
| `cn` | zh | 中国教职版: adds auto-computed 成果概况 and 代表性成果 (`representative` in private.yaml) |
| `recent` | zh, en | last five years only (papers, grants, talks); no working papers / honours |
| `ja` | ja | 研究者履歴書・業績一覧 |

- Public data comes from `content/site.yaml` (same as the website).
- CV-only details (grant amounts, journal metrics, author roles, target journals of papers
  under review, second e-mail, address) come from `../cv-data/private.yaml`, which lives
  **outside this public repository** and is matched to entries by their `id`.
- Output goes to `../cv-data/output/`. The script refuses to write inside this repository.

Typical update: edit `site.yaml` (and `private.yaml` if needed) → `python build.py` →
`python build_cv.py` → commit and push the website.

## Layout

```
content/site.yaml   all content
build.py            generator (HTML templates + interface labels)
assets/style.css    styles (light + dark mode)
assets/photo.jpg    portrait
assets/favicon.svg  tab icon
```

To add a CV download, put the PDF in `assets/` and set `profile.cv_pdf` in `site.yaml`.
To show Google Scholar / ORCID / researchmap links, fill in their `url` fields under `profile.links`.
