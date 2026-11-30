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
