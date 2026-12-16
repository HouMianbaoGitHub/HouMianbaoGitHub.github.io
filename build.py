"""Build the trilingual academic homepage from content/site.yaml.

Usage:  python build.py
Output: index.html (English), zh/index.html, ja/index.html
"""
from __future__ import annotations

import html
import re
from datetime import date
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent
DATA = yaml.safe_load((ROOT / "content" / "site.yaml").read_text(encoding="utf-8"))

LANG_META = {
    "en": {"dir": "", "html_lang": "en", "switch": "EN",
           "font": "Inter:wght@400;500;600&family=Source+Serif+4:opsz,wght@8..60,500;8..60,600"},
    "zh": {"dir": "zh/", "html_lang": "zh-CN", "switch": "中文",
           "font": "Inter:wght@400;500;600&family=Noto+Sans+SC:wght@400;500;700&family=Noto+Serif+SC:wght@600"},
    "ja": {"dir": "ja/", "html_lang": "ja", "switch": "日本語",
           "font": "Inter:wght@400;500;600&family=Noto+Sans+JP:wght@400;500;700&family=Noto+Serif+JP:wght@600"},
}

L = {  # interface labels
    "about":        {"en": "About", "zh": "简介", "ja": "プロフィール"},
    "research":     {"en": "Research", "zh": "研究方向", "ja": "研究テーマ"},
    "publications": {"en": "Publications", "zh": "论文与成果", "ja": "業績"},
    "grants":       {"en": "Grants", "zh": "科研项目", "ja": "研究費"},
    "talks":        {"en": "Talks", "zh": "学术报告", "ja": "学会発表"},
    "code":         {"en": "Code & Models", "zh": "开源模型", "ja": "コード・モデル"},
    "teaching":     {"en": "Teaching", "zh": "教学", "ja": "教育"},
    "cv":           {"en": "CV", "zh": "履历", "ja": "経歴"},
    "news":         {"en": "News", "zh": "近期动态", "ja": "お知らせ"},
    "interests":    {"en": "Research interests", "zh": "研究领域", "ja": "研究分野"},
    "journal":      {"en": "Journal articles", "zh": "期刊论文", "ja": "学術論文"},
    "review":       {"en": "Under review", "zh": "审稿中", "ja": "査読中"},
    "working":      {"en": "Working papers", "zh": "工作论文", "ja": "ワーキングペーパー"},
    "books":        {"en": "Book chapters", "zh": "著作", "ja": "著書"},
    "experience":   {"en": "Employment", "zh": "工作经历", "ja": "職歴"},
    "education":    {"en": "Education", "zh": "教育背景", "ja": "学歴"},
    "visiting":     {"en": "Visiting & overseas programmes", "zh": "海外访学", "ja": "在外研究・海外プログラム"},
    "service":      {"en": "Service & memberships", "zh": "学术服务与学会", "ja": "学会活動"},
    "honors":       {"en": "Honours & scholarships", "zh": "荣誉与奖学金", "ja": "受賞・奨学金"},
    "contact":      {"en": "Contact", "zh": "联系方式", "ja": "連絡先"},
    "download_cv":  {"en": "Download CV (PDF)", "zh": "下载简历（PDF）", "ja": "CV をダウンロード（PDF）"},
    "corr_note":    {"en": "* corresponding author", "zh": "* 通讯作者", "ja": "* 責任著者"},
    "updated":      {"en": "Last updated", "zh": "更新于", "ja": "最終更新"},
    "repo":         {"en": "Repository", "zh": "代码仓库", "ja": "リポジトリ"},
    "live":         {"en": "Live site", "zh": "在线网站", "ja": "公開サイト"},
    "menu":         {"en": "Menu", "zh": "目录", "ja": "メニュー"},
    "lang":         {"en": "Language", "zh": "语言", "ja": "言語"},
}

TAGS = {
    "Open access":          {"en": "Open access", "zh": "开放获取", "ja": "オープンアクセス"},
    "Review":               {"en": "Review", "zh": "综述", "ja": "レビュー論文"},
    "Corresponding author": {"en": "Corresponding author", "zh": "通讯作者", "ja": "責任著者"},
    "Special issue":        {"en": "Special issue: JSPS (A) results", "zh": "科研费成果特集", "ja": "科研費成果特集"},
}

ME = re.compile(r"(Zhang, T\.\*?|张砣|張砣)")


def t(value, lang):
    """Pick the translation for `lang` (falls back to English, then any)."""
    if isinstance(value, dict):
        return value.get(lang) or value.get("en") or next(iter(value.values()), "")
    return value


def md(text: str) -> str:
    """Escape, then apply **bold** and *italic*."""
    s = html.escape(str(text).strip(), quote=False)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r"<em>\1</em>", s)
    return s


def authors(text: str) -> str:
    return ME.sub(r"<strong>\1</strong>", html.escape(text, quote=False))


# ---------------------------------------------------------------- sections
def sec_about(lang, base):
    p = DATA["profile"]
    links = [f'<a href="{html.escape(l["url"])}" rel="me noopener">{html.escape(l["label"])}</a>'
             for l in p["links"] if l.get("url")]
    if p.get("cv_pdf"):
        links.insert(0, f'<a class="btn" href="{base}{p["cv_pdf"]}">{L["download_cv"][lang]}</a>')
    interests = "".join(f"<li>{md(i)}</li>" for i in t(DATA["interests"], lang))
    bio = t(DATA["bio"], lang)
    if lang == "en":
        bio_html = "\n".join(f"<p>{md(' '.join(b.split()))}</p>" for b in bio.strip().split("\n\n"))
    else:
        bio_html = "\n".join(f"<p>{md(''.join(b.split()))}</p>" for b in bio.strip().split("\n\n"))
    def news_item(n):
        link = f' <a href="{html.escape(n["url"])}">→</a>' if n.get("url") else ""
        return f'<li><time>{html.escape(n["date"])}</time><span>{md(t(n["text"], lang))}{link}</span></li>'
    news = "".join(news_item(n) for n in DATA["news"])
    return f"""
<section id="about" class="hero">
  <img class="portrait" src="{base}{p['photo']}" width="240" height="300" alt="{html.escape(t(p['name'], lang))}">
  <div class="hero-text">
    <h1>{html.escape(t(p['name'], lang))} <span class="alt">{html.escape(t(p['name_alt'], lang))}</span></h1>
    <p class="position">{html.escape(t(p['position'], lang))}</p>
    <p class="affil">{html.escape(t(p['affiliation'], lang))}</p>
    <p class="email"><a href="mailto:{p['email']}">{p['email']}</a></p>
    <p class="links">{''.join(links)}</p>
  </div>
</section>
<section class="bio">
  {bio_html}
  <h3>{L['interests'][lang]}</h3>
  <ul class="chips">{interests}</ul>
</section>
<section id="news">
  <h2>{L['news'][lang]}</h2>
  <ul class="news">{news}</ul>
</section>"""


def sec_research(lang, base):
    cards = "".join(f'<article class="card"><h3>{md(t(r["title"], lang))}</h3><p>{md(t(r["text"], lang))}</p></article>'
                    for r in DATA["research_themes"])
    return f'<section id="research"><h2>{L["research"][lang]}</h2><div class="grid">{cards}</div></section>'


def sec_publications(lang, base):
    def art(a):
        doi = (f' <a class="doi" href="https://doi.org/{a["doi"]}">doi:{html.escape(a["doi"])}</a>'
               if a.get("doi") else "")
        tags = "".join(f'<span class="tag">{html.escape(TAGS.get(x, {}).get(lang, x))}</span>'
                       for x in a.get("tags", []))
        return (f'<li><span class="year">{a["year"]}</span><div>{authors(a["authors"])} '
                f'<span class="ptitle">{html.escape(a["title"])}.</span> '
                f'<em>{html.escape(a["venue"])}</em>.{doi} {tags}</div></li>')

    def simple(a):
        return f'<li>{authors(a["authors"])} <span class="ptitle">{html.escape(a["title"])}.</span></li>'

    books = "".join(f"<li>{authors(b['text'])}</li>" for b in DATA.get("books", []))
    return f"""
<section id="publications">
  <h2>{L['publications'][lang]}</h2>
  <h3>{L['journal'][lang]}</h3>
  <ol class="pubs" reversed>{''.join(art(a) for a in DATA['journal_articles'])}</ol>
  <p class="note">{L['corr_note'][lang]}</p>
  <h3>{L['review'][lang]}</h3>
  <ul class="plain">{''.join(simple(a) for a in DATA['under_review'])}</ul>
  <h3>{L['working'][lang]}</h3>
  <ul class="plain">{''.join(simple(a) for a in DATA['working_papers'])}</ul>
  <h3>{L['books'][lang]}</h3>
  <ul class="plain">{books}</ul>
</section>"""


def sec_grants(lang, base):
    rows = []
    for g in DATA["grants"]:
        note = t(g.get("title_note", ""), lang)
        note_html = f'<span class="tnote">{html.escape(note)}</span>' if note else ""
        rows.append(f'<li><span class="period">{g["period"]}</span><div><span class="ptitle">{html.escape(g["title"])}</span>'
                    f'{note_html}<span class="meta">{html.escape(t(g["role"], lang))} · {html.escape(t(g["funder"], lang))}</span></div></li>')
    return f'<section id="grants"><h2>{L["grants"][lang]}</h2><ul class="timeline">{"".join(rows)}</ul></section>'


def sec_talks(lang, base):
    blocks = []
    for i, y in enumerate(DATA["presentations"]):
        items = "".join(f"<li>{md(x)}</li>" for x in y["items"])
        blocks.append(f'<details{" open" if i == 0 else ""}><summary>{y["year"]} <span class="count">{len(y["items"])}</span></summary>'
                      f'<ul class="plain">{items}</ul></details>')
    return f'<section id="talks"><h2>{L["talks"][lang]}</h2>{"".join(blocks)}</section>'


def sec_code(lang, base):
    cards = "".join(
        f'<a class="card{"" if c.get("live") else " repo"}" href="{t(c["url"], lang)}"><span class="tool">{html.escape(c["tool"])}</span>'
        f'<h3>{html.escape(t(c["name"], lang))}</h3><p>{md(t(c["text"], lang))}</p><span class="more">{L["live" if c.get("live") else "repo"][lang]} →</span></a>'
        for c in DATA["code"])
    return f'<section id="code"><h2>{L["code"][lang]}</h2><div class="grid">{cards}</div></section>'


def sec_teaching(lang, base):
    blocks = "".join(f'<div><h3>{html.escape(t(b["place"], lang))}</h3><ul class="plain">'
                     + "".join(f"<li>{md(i)}</li>" for i in t(b["items"], lang)) + "</ul></div>"
                     for b in DATA["teaching"])
    return f'<section id="teaching"><h2>{L["teaching"][lang]}</h2><div class="two">{blocks}</div></section>'


def timeline(entries, lang):
    rows = [f'<li><span class="period">{e["period"]}</span><div>{md(e[lang])}</div></li>'
            for e in entries if e.get(lang)]
    return f'<ul class="timeline">{"".join(rows)}</ul>'


def sec_cv(lang, base):
    lst = lambda key: '<ul class="plain">' + "".join(f"<li>{md(x)}</li>" for x in t(DATA[key], lang)) + "</ul>"
    return f"""
<section id="cv">
  <h2>{L['cv'][lang]}</h2>
  <h3>{L['experience'][lang]}</h3>{timeline(DATA['experience'], lang)}
  <h3>{L['education'][lang]}</h3>{timeline(DATA['education'], lang)}
  <h3>{L['visiting'][lang]}</h3>{timeline(DATA['visiting'], lang)}
  <h3>{L['honors'][lang]}</h3>{lst('honors')}
  <h3>{L['service'][lang]}</h3>{lst('service')}
</section>"""


NAV = ["research", "publications", "grants", "talks", "code", "teaching", "cv"]


def page(lang: str) -> str:
    meta = LANG_META[lang]
    base = "../" if meta["dir"] else ""
    p = DATA["profile"]
    name = t(p["name"], lang)
    title = f'{name} — {t(p["position"], lang)}, {"Tohoku University" if lang == "en" else ("日本东北大学" if lang == "zh" else "東北大学")}'
    desc = " ".join(t(DATA["bio"], lang).split())[:155]
    nav = "".join(f'<a href="#{k}">{L[k][lang]}</a>' for k in NAV)
    current = ' aria-current="true"'
    switch = "".join(
        f'<a href="{base}{LANG_META[o]["dir"] or "./"}" hreflang="{LANG_META[o]["html_lang"]}"'
        f'{current if o == lang else ""}>{LANG_META[o]["switch"]}</a>'
        for o in DATA["languages"])
    alternates = "".join(f'<link rel="alternate" hreflang="{LANG_META[o]["html_lang"]}" href="{base}{LANG_META[o]["dir"] or "./"}">'
                         for o in DATA["languages"])
    body = "".join(f(lang, base) for f in
                   (sec_about, sec_research, sec_publications, sec_grants, sec_talks, sec_code, sec_teaching, sec_cv))
    return f"""<!doctype html>
<html lang="{meta['html_lang']}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<meta name="description" content="{html.escape(desc)}">
<meta property="og:title" content="{html.escape(title)}">
<meta property="og:description" content="{html.escape(desc)}">
<meta property="og:type" content="profile">
{alternates}
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family={meta['font']}&display=swap">
<link rel="stylesheet" href="{base}assets/style.css">
<link rel="icon" href="{base}assets/favicon.svg" type="image/svg+xml">
</head>
<body class="lang-{lang}">
<header class="topbar">
  <div class="wrap">
    <a class="brand" href="#about">{html.escape(name)}</a>
    <nav class="sections" aria-label="{L['menu'][lang]}">{nav}</nav>
    <nav class="langs" aria-label="{L['lang'][lang]}">{switch}</nav>
  </div>
</header>
<main class="wrap">
{body}
</main>
<footer class="wrap">
  <p>© {date.today().year} {html.escape(name)} · {L['updated'][lang]} {date.today().isoformat()}</p>
</footer>
</body>
</html>
"""


def main():
    for lang in DATA["languages"]:
        out = ROOT / LANG_META[lang]["dir"] / "index.html"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(page(lang), encoding="utf-8")
        print("wrote", out.relative_to(ROOT))


if __name__ == "__main__":
    main()
