"""Build CVs (Word + PDF) from the same data as the website.

    python build_cv.py                 # zh + en, Word + PDF
    python build_cv.py --lang zh       # only the Chinese CV
    python build_cv.py --no-pdf        # Word only

Public data : content/site.yaml            (this repository)
Private data: ../cv-data/private.yaml      (outside the repository; optional)
Output      : ../cv-data/output/           (outside the repository)
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
from datetime import date
from pathlib import Path

import yaml
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
DATA = yaml.safe_load((ROOT / "content" / "site.yaml").read_text(encoding="utf-8"))
DEFAULT_PRIVATE = ROOT.parent / "cv-data" / "private.yaml"
DEFAULT_OUT = ROOT.parent / "cv-data" / "output"
SITE_URL = "https://houmianbaogithub.github.io"

ME = re.compile(r"(Zhang, T\.\*?|ZHANG, T\.|张砣|張砣)")
ACCENT = RGBColor(0x1F, 0x6F, 0x78)

FONTS = {
    "zh": {"latin": "Times New Roman", "east": "SimSun", "head_east": "SimHei", "size": 10.5},
    "en": {"latin": "Times New Roman", "east": "SimSun", "head_east": "SimHei", "size": 10.5},
}

LBL = {
    "summary":    {"zh": "研究特色", "en": "Profile"},
    "interests":  {"zh": "研究领域", "en": "Research interests"},
    "experience": {"zh": "工作经历", "en": "Employment"},
    "education":  {"zh": "教育背景", "en": "Education"},
    "visiting":   {"zh": "海外访学经历", "en": "Visiting positions & overseas programmes"},
    "grants":     {"zh": "科研项目", "en": "Research grants"},
    "journal":    {"zh": "期刊论文", "en": "Journal articles"},
    "review":     {"zh": "审稿中论文", "en": "Papers under review"},
    "working":    {"zh": "工作论文", "en": "Working papers"},
    "books":      {"zh": "著作", "en": "Books"},
    "talks":      {"zh": "学术报告与会议论文", "en": "Conference presentations & invited talks"},
    "teaching":   {"zh": "教学", "en": "Teaching"},
    "honors":     {"zh": "荣誉及奖学金", "en": "Honours & scholarships"},
    "service":    {"zh": "学术服务与学会", "en": "Service & memberships"},
    "thesis":     {"zh": "博士论文", "en": "Doctoral dissertation"},
    "code":       {"zh": "开源模型与代码", "en": "Open-source models & code"},
    "web":        {"zh": "个人主页", "en": "Homepage"},
    "updated":    {"zh": "更新日期", "en": "Updated"},
    "submitted":  {"zh": "投稿至", "en": "submitted to"},
    "amount":     {"zh": "资助金额", "en": "Amount"},
}


def t(value, lang):
    if isinstance(value, dict):
        return value.get(lang) or value.get("en") or next(iter(value.values()), "")
    return value


def by_id(items):
    return {i["id"]: i for i in (items or [])} if isinstance(items, list) else (items or {})


# ------------------------------------------------------------------ docx helpers
class CV:
    def __init__(self, lang: str):
        self.lang = lang
        self.f = FONTS[lang]
        self.doc = Document()
        sec = self.doc.sections[0]
        sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
        sec.left_margin = sec.right_margin = Cm(2.0)
        sec.top_margin = sec.bottom_margin = Cm(1.8)
        st = self.doc.styles["Normal"]
        st.font.name = self.f["latin"]
        st.font.size = Pt(self.f["size"])
        st.element.rPr.rFonts.set(qn("w:eastAsia"), self.f["east"])
        pf = st.paragraph_format
        pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(2), 1.15
        self._footer()

    def _footer(self):
        p = self.doc.sections[0].footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"{LBL['updated'][self.lang]}: {date.today().isoformat()}  ·  {SITE_URL}")
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

    def run(self, p, text, bold=False, italic=False, size=None, color=None, head=False):
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color is not None:
            r.font.color.rgb = color
        if head:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), self.f["head_east"])
        return r

    def rich(self, p, text, base_bold=False):
        """Render **bold**, *italic* and bold-face the author's own name."""
        text = str(text)
        for tok in re.split(r"(\*\*.+?\*\*|(?<![\w*])\*[^*\s][^*]*?\*(?![\w*]))", text):
            if not tok:
                continue
            if tok.startswith("**"):
                self.run(p, tok[2:-2], bold=True)
            elif tok.startswith("*"):
                self.run(p, tok[1:-1], italic=True, bold=base_bold)
            else:
                for part in ME.split(tok):
                    if part:
                        self.run(p, part, bold=base_bold or bool(ME.fullmatch(part)))

    def heading(self, text):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        self.run(p, text, bold=True, size=self.f["size"] + 1.5, color=ACCENT, head=True)
        pPr = p._p.get_or_add_pPr()
        bdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        for k, v in {"w:val": "single", "w:sz": "6", "w:space": "1", "w:color": "1F6F78"}.items():
            bottom.set(qn(k), v)
        bdr.append(bottom)
        pPr.append(bdr)

    def para(self, text="", indent=0.0, after=2):
        p = self.doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(indent)
        p.paragraph_format.space_after = Pt(after)
        if text:
            self.rich(p, text)
        return p

    def numbered(self, n, width=0.8):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent = Cm(width), Cm(-width)
        pf.space_after = Pt(3)
        pf.tab_stops.add_tab_stop(Cm(width))
        self.run(p, f"[{n}]\t")
        return p

    def bullet(self, text, width=0.5):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent = Cm(width), Cm(-width)
        pf.space_after = Pt(2)
        pf.tab_stops.add_tab_stop(Cm(width))
        self.run(p, "•\t", color=ACCENT)
        self.rich(p, text)
        return p

    def rows(self, entries, period_w=3.4):
        """Two-column block: period | content (content may be a list of lines)."""
        tbl = self.doc.add_table(rows=0, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        tbl.autofit = False
        for period, lines in entries:
            cells = tbl.add_row().cells
            cells[0].width, cells[1].width = Cm(period_w), Cm(17.0 - period_w)
            p0 = cells[0].paragraphs[0]
            self.run(p0, period, color=RGBColor(0x55, 0x55, 0x55))
            lines = lines if isinstance(lines, list) else [lines]
            for i, line in enumerate(lines):
                p = cells[1].paragraphs[0] if i == 0 else cells[1].add_paragraph()
                p.paragraph_format.space_after = Pt(1)
                if isinstance(line, tuple):  # (text, style)
                    txt, style = line
                    if style == "bold":
                        self.rich(p, txt, base_bold=True)
                    else:
                        self.run(p, txt, size=self.f["size"] - 1, color=RGBColor(0x55, 0x55, 0x55))
                else:
                    self.rich(p, line)
            for c in cells:
                c.paragraphs[-1].paragraph_format.space_after = Pt(4)

    def save(self, path: Path):
        self.doc.save(path)


# ------------------------------------------------------------------ content
def build(lang: str, priv: dict) -> CV:
    cv = CV(lang)
    p_ = DATA["profile"]
    pj = by_id(priv.get("journal_articles"))
    pr = by_id(priv.get("under_review"))
    pg = by_id(priv.get("grants"))

    # header
    h = cv.doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    name = "张 砣" if lang == "zh" else "Tuo ZHANG"
    alt = "Tuo ZHANG" if lang == "zh" else "张砣"
    cv.run(h, name, bold=True, size=20, head=True)
    cv.run(h, f"   {alt}", size=11, color=RGBColor(0x66, 0x66, 0x66))
    for line in (f"{t(p_['position'], lang)}，{t(p_['affiliation'], lang)}" if lang == "zh"
                 else f"{t(p_['position'], lang)}, {t(p_['affiliation'], lang)}",
                 t(priv.get("contact", {}).get("address", ""), lang)):
        if line:
            q = cv.doc.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            q.paragraph_format.space_after = Pt(0)
            cv.run(q, line, size=cv.f["size"] - 0.5)
    emails = "; ".join(x for x in (p_["email"], priv.get("contact", {}).get("email_extra")) if x)
    q = cv.doc.add_paragraph()
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cv.run(q, f"Email: {emails}   ·   {LBL['web'][lang]}: {SITE_URL}", size=cv.f["size"] - 0.5)

    # profile
    summary = t(priv.get("summary", {}), lang)
    if summary:
        cv.heading(LBL["summary"][lang])
        cv.para(" ".join(summary.split()) if lang == "en" else "".join(summary.split()))
    cv.heading(LBL["interests"][lang])
    cv.para(("、" if lang == "zh" else "; ").join(t(DATA["interests"], lang)))

    # employment / education / visiting
    exp = [e for e in DATA["experience"] if e.get(lang)]
    exp_entries = [(e["period"], e[lang]) for e in exp]
    if lang == "en":
        exp_entries += [(e["period"], e["en"]) for e in priv.get("experience_extra_en", [])]
    cv.heading(LBL["experience"][lang]); cv.rows(exp_entries)
    cv.heading(LBL["education"][lang]); cv.rows([(e["period"], e[lang]) for e in DATA["education"]])
    cv.heading(LBL["visiting"][lang]); cv.rows([(e["period"], e[lang]) for e in DATA["visiting"]])

    # grants
    cv.heading(LBL["grants"][lang])
    g_entries = []
    for g in DATA["grants"]:
        extra = pg.get(g["id"], {})
        lines = [(g["title"], "bold")]
        note = t(g.get("title_note", ""), lang)
        if note:
            lines.append(((f"（{note}）" if lang == "zh" else f"({note})"), "meta"))
        meta = f"{t(g['role'], lang)} · {t(g['funder'], lang)}"
        if extra.get("amount"):
            meta += f" · {LBL['amount'][lang]}: {t(extra['amount'], lang)}"
        if lang == "zh" and extra.get("equiv"):
            meta += f"（{extra['equiv']}）"
        lines.append((meta, "meta"))
        g_entries.append((g["period"], lines))
    cv.rows(g_entries, period_w=2.4)

    # publications
    cv.heading(LBL["journal"][lang])
    n = len(DATA["journal_articles"])
    for i, a in enumerate(DATA["journal_articles"]):
        p = cv.numbered(n - i)
        cv.rich(p, f"{a['authors']} ({a['year']}). {a['title']}. ")
        cv.run(p, a["venue"], italic=True)
        cv.run(p, ".")
        if a.get("doi"):
            cv.run(p, f" doi:{a['doi']}", size=cv.f["size"] - 1, color=ACCENT)
        extra = pj.get(a["id"], {})
        notes = [t(extra["role"], lang)] if extra.get("role") else []
        if lang == "zh" and extra.get("metrics"):
            notes.append(extra["metrics"])
        if notes:
            cv.run(p, ("（" + "，".join(notes) + "）") if lang == "zh" else f" ({'; '.join(notes)})",
                   color=RGBColor(0x55, 0x55, 0x55))

    cv.heading(LBL["review"][lang])
    for a in DATA["under_review"]:
        journal = pr.get(a["id"], {}).get("journal")
        tail = f", {LBL['submitted'][lang]} *{journal}*" if journal and lang == "en" else (
            f"，{LBL['submitted'][lang]} *{journal}*" if journal else "")
        cv.bullet(f"{a['authors']} {a['title']}{tail}.")

    cv.heading(LBL["working"][lang])
    for a in DATA["working_papers"]:
        cv.bullet(f"{a['authors']} {a['title']}.")
    if DATA.get("books"):
        cv.heading(LBL["books"][lang])
        for b in DATA["books"]:
            cv.bullet(b["text"])

    if priv.get("thesis"):
        cv.heading(LBL["thesis"][lang])
        cv.para(f"*{priv['thesis']['title']}*. Kyoto University, {priv['thesis']['year']}.")

    # talks
    cv.heading(LBL["talks"][lang])
    for y in DATA["presentations"]:
        q = cv.para()
        q.paragraph_format.space_before = Pt(3)
        q.paragraph_format.keep_with_next = True
        cv.run(q, str(y["year"]), bold=True, color=ACCENT)
        for item in y["items"]:
            cv.bullet(item)

    # code
    cv.heading(LBL["code"][lang])
    for c in DATA["code"]:
        cv.bullet(f"**{c['name']}** ({c['tool']}) — {t(c['text'], lang)} {c['url']}")

    # teaching / honours / service
    cv.heading(LBL["teaching"][lang])
    cv.rows([(t(b["place"], lang), "；".join(t(b["items"], lang)) if lang == "zh" else "; ".join(t(b["items"], lang)))
             for b in DATA["teaching"]])
    cv.heading(LBL["honors"][lang])
    for x in t(DATA["honors"], lang):
        cv.bullet(x)
    cv.heading(LBL["service"][lang])
    for x in t(DATA["service"], lang):
        cv.bullet(x)
    return cv


# ------------------------------------------------------------------ PDF via Word
def to_pdf(docx_paths: list[Path]):
    lines = ["$w = New-Object -ComObject Word.Application", "$w.Visible = $false"]
    for d in docx_paths:
        pdf = d.with_suffix(".pdf")
        lines += [f"$d = $w.Documents.Open('{d}', $false, $true)",
                  f"$d.SaveAs([ref]'{pdf}', [ref]17)", "$d.Close($false)"]
    lines.append("$w.Quit()")
    subprocess.run(["powershell", "-NoProfile", "-Command", "; ".join(lines)], check=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lang", choices=["zh", "en"], action="append")
    ap.add_argument("--private", type=Path, default=DEFAULT_PRIVATE)
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--no-pdf", action="store_true")
    args = ap.parse_args()

    out = args.out.resolve()
    if ROOT in out.parents or out == ROOT:
        sys.exit("Refusing to write CVs inside the public website repository.")
    out.mkdir(parents=True, exist_ok=True)

    priv = {}
    if args.private.exists():
        priv = yaml.safe_load(args.private.read_text(encoding="utf-8")) or {}
    else:
        print(f"note: {args.private} not found — building CV from public data only")

    stamp = date.today().strftime("%Y%m%d")
    made = []
    for lang in args.lang or ["zh", "en"]:
        path = out / f"CV_ZhangTuo_{lang}_{stamp}.docx"
        build(lang, priv).save(path)
        made.append(path)
        print("wrote", path)
    if not args.no_pdf:
        to_pdf(made)
        for m in made:
            print("wrote", m.with_suffix(".pdf"))


if __name__ == "__main__":
    main()
