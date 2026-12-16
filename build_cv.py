"""Build CVs (Word + PDF) from the same data as the website.

    python build_cv.py                         # every variant, Word + PDF
    python build_cv.py --variant cn            # 中国教职版 only
    python build_cv.py --variant recent --lang en
    python build_cv.py --no-pdf                # Word only

Variants
    full    complete academic CV                      (zh, en)
    cn      中国教职版: adds output statistics and 代表性成果 (zh)
    recent  last five years only, 2–3 pages             (zh, en)
    ja      研究者履歴書・業績一覧                        (ja)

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
TODAY = date.today()
RECENT_FROM = TODAY.year - 4          # "last five years" = this year and the four before

VARIANTS = {"full": ["zh", "en"], "cn": ["zh"], "recent": ["zh", "en"], "ja": ["ja"]}
TITLES = {
    ("full", "zh"): "学术简历", ("full", "en"): "Curriculum Vitae",
    ("cn", "zh"): "学术简历", ("recent", "zh"): "学术简历（近五年）",
    ("recent", "en"): "Curriculum Vitae (last five years)", ("ja", "ja"): "研究者履歴書・業績一覧",
}

ME = re.compile(r"(Zhang, T\.\*?|ZHANG, T\.|张砣|張砣)")
ACCENT = RGBColor(0x1F, 0x6F, 0x78)
GREY = RGBColor(0x55, 0x55, 0x55)

FONTS = {
    "zh": {"latin": "Times New Roman", "east": "SimSun", "head_east": "SimHei", "size": 10.5},
    "en": {"latin": "Times New Roman", "east": "SimSun", "head_east": "SimHei", "size": 10.5},
    "ja": {"latin": "Times New Roman", "east": "Yu Mincho", "head_east": "Yu Gothic", "size": 10.5},
}

LBL = {
    "summary":    {"zh": "研究特色", "en": "Profile", "ja": "研究概要"},
    "interests":  {"zh": "研究领域", "en": "Research interests", "ja": "研究分野"},
    "highlights": {"zh": "代表性成果", "en": "Selected publications", "ja": "主要業績"},
    "stats":      {"zh": "成果概况", "en": "Overview", "ja": "業績概要"},
    "experience": {"zh": "工作经历", "en": "Employment", "ja": "職歴"},
    "education":  {"zh": "教育背景", "en": "Education", "ja": "学歴"},
    "visiting":   {"zh": "海外访学经历", "en": "Visiting positions & overseas programmes", "ja": "在外研究・海外派遣"},
    "grants":     {"zh": "科研项目", "en": "Research grants", "ja": "競争的研究資金"},
    "journal":    {"zh": "期刊论文", "en": "Journal articles", "ja": "学術論文（査読付）"},
    "review":     {"zh": "审稿中论文", "en": "Papers under review", "ja": "投稿中論文"},
    "working":    {"zh": "工作论文", "en": "Working papers", "ja": "ワーキングペーパー"},
    "books":      {"zh": "著作", "en": "Books", "ja": "著書"},
    "talks":      {"zh": "学术报告与会议论文", "en": "Conference presentations & invited talks", "ja": "学会発表・招待講演"},
    "teaching":   {"zh": "教学", "en": "Teaching", "ja": "担当授業"},
    "honors":     {"zh": "荣誉及奖学金", "en": "Honours & scholarships", "ja": "受賞・奨学金"},
    "service":    {"zh": "学术服务与学会", "en": "Service & memberships", "ja": "社会・学会活動"},
    "thesis":     {"zh": "博士论文", "en": "Doctoral dissertation", "ja": "博士論文"},
    "code":       {"zh": "开源模型与代码", "en": "Open-source models & code", "ja": "公開モデル・コード"},
    "web":        {"zh": "个人主页", "en": "Homepage", "ja": "ホームページ"},
    "updated":    {"zh": "更新日期", "en": "Updated", "ja": "作成日"},
    "submitted":  {"zh": "投稿至", "en": "submitted to", "ja": "投稿先"},
    "amount":     {"zh": "资助金额", "en": "Amount", "ja": "金額"},
    "thesis_uni": {"zh": "京都大学", "en": "Kyoto University", "ja": "京都大学"},
}

SEP = {"zh": "、", "en": "; ", "ja": "、"}
COMMA = {"zh": "，", "en": ", ", "ja": "、"}


def t(value, lang):
    if isinstance(value, dict):
        return value.get(lang) or value.get("en") or next(iter(value.values()), "")
    return value


def by_id(items):
    return {i["id"]: i for i in (items or [])} if isinstance(items, list) else (items or {})


def end_year(period: str) -> int:
    years = [int(y) for y in re.findall(r"(?:19|20)\d\d", str(period))]
    return max(years) if years else 0


def flat(text: str, lang: str) -> str:
    return " ".join(text.split()) if lang == "en" else "".join(text.split())


# ------------------------------------------------------------------ docx helpers
class CV:
    def __init__(self, lang: str, title: str):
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
        self.doc.core_properties.title = title
        self.doc.core_properties.author = "ZHANG Tuo"
        p = sec.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.run(p, f"{title}  ·  {LBL['updated'][lang]}: {TODAY.isoformat()}  ·  {SITE_URL}",
                 size=8, color=RGBColor(0x77, 0x77, 0x77))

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
        """Render **bold**, *italic*, and bold-face the author's own name."""
        for tok in re.split(r"(\*\*.+?\*\*|(?<![\w*])\*[^*\s][^*]*?\*(?![\w*]))", str(text)):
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
        pf = p.paragraph_format
        pf.space_before, pf.space_after, pf.keep_with_next = Pt(10), Pt(4), True
        self.run(p, text, bold=True, size=self.f["size"] + 1.5, color=ACCENT, head=True)
        bdr, bottom = OxmlElement("w:pBdr"), OxmlElement("w:bottom")
        for k, v in {"w:val": "single", "w:sz": "6", "w:space": "1", "w:color": "1F6F78"}.items():
            bottom.set(qn(k), v)
        bdr.append(bottom)
        p._p.get_or_add_pPr().append(bdr)

    def para(self, text="", after=2):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(after)
        if text:
            self.rich(p, text)
        return p

    def hanging(self, marker, width, color=None):
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.left_indent, pf.first_line_indent = Cm(width), Cm(-width)
        pf.space_after = Pt(3)
        pf.tab_stops.add_tab_stop(Cm(width))
        self.run(p, f"{marker}\t", color=color)
        return p

    def bullet(self, text):
        p = self.hanging("•", 0.5, ACCENT)
        self.rich(p, text)
        return p

    def rows(self, entries, period_w=3.4):
        """Two-column block: period | content. Content: str or list of str / (str, 'bold'|'meta')."""
        tbl = self.doc.add_table(rows=0, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        tbl.autofit = False
        for period, lines in entries:
            cells = tbl.add_row().cells
            cells[0].width, cells[1].width = Cm(period_w), Cm(17.0 - period_w)
            self.run(cells[0].paragraphs[0], period, color=GREY)
            for i, line in enumerate(lines if isinstance(lines, list) else [lines]):
                p = cells[1].paragraphs[0] if i == 0 else cells[1].add_paragraph()
                p.paragraph_format.space_after = Pt(1)
                if isinstance(line, tuple):
                    txt, style = line
                    if style == "bold":
                        self.rich(p, txt, base_bold=True)
                    else:
                        self.run(p, txt, size=self.f["size"] - 1, color=GREY)
                else:
                    self.rich(p, line)
            for c in cells:
                c.paragraphs[-1].paragraph_format.space_after = Pt(4)


# ------------------------------------------------------------------ sections
class Builder:
    def __init__(self, variant: str, lang: str, priv: dict):
        self.v, self.lang, self.priv = variant, lang, priv
        self.cv = CV(lang, TITLES[(variant, lang)])
        self.pj = by_id(priv.get("journal_articles"))
        self.pr = by_id(priv.get("under_review"))
        self.pg = by_id(priv.get("grants"))
        self.recent = variant == "recent"

    # -- filters
    def articles(self):
        a = DATA["journal_articles"]
        return [x for x in a if x["year"] >= RECENT_FROM] if self.recent else a

    def grants(self):
        g = DATA["grants"]
        return [x for x in g if end_year(x["period"]) >= RECENT_FROM] if self.recent else g

    def talks(self):
        out = []
        for y in DATA["presentations"]:
            yr = y["year"] if isinstance(y["year"], int) else end_year(y["year"])
            if not self.recent or yr >= RECENT_FROM:
                out.append(y)
        return out

    # -- pieces
    def header(self):
        cv, lang, p_ = self.cv, self.lang, DATA["profile"]
        h = cv.doc.add_paragraph()
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        name, alt = {"zh": ("张 砣", "Tuo ZHANG"), "en": ("Tuo ZHANG", "张砣"), "ja": ("張 砣", "ZHANG Tuo")}[lang]
        cv.run(h, name, bold=True, size=20, head=True)
        cv.run(h, f"   {alt}", size=11, color=RGBColor(0x66, 0x66, 0x66))
        pos = t(p_["position"], lang)
        aff = t(p_["affiliation"], lang)
        line1 = f"{aff} {pos}" if lang == "ja" else (f"{pos}，{aff}" if lang == "zh" else f"{pos}, {aff}")
        addr = t(self.priv.get("contact", {}).get("address", ""), lang)
        emails = "; ".join(x for x in (p_["email"], self.priv.get("contact", {}).get("email_extra")) if x)
        for line in (line1, addr, f"Email: {emails}   ·   {LBL['web'][lang]}: {SITE_URL}"):
            if line:
                q = cv.doc.add_paragraph()
                q.alignment = WD_ALIGN_PARAGRAPH.CENTER
                q.paragraph_format.space_after = Pt(0)
                cv.run(q, line, size=cv.f["size"] - 0.5)
        cv.doc.paragraphs[-1].paragraph_format.space_after = Pt(4)

    def profile(self):
        s = t(self.priv.get("summary", {}), self.lang)
        if s:
            self.cv.heading(LBL["summary"][self.lang])
            self.cv.para(flat(s, self.lang))
        self.cv.heading(LBL["interests"][self.lang])
        self.cv.para(SEP[self.lang].join(t(DATA["interests"], self.lang)))

    def stats_and_highlights(self):
        """中国教职版: auto-computed overview plus representative works."""
        cv = self.cv
        arts = DATA["journal_articles"]
        lead = [a for a in arts if t(self.pj.get(a["id"], {}).get("role", ""), "zh") in ("第一作者", "通讯作者", "独立作者")]
        top = [a for a in arts if "一区" in self.pj.get(a["id"], {}).get("metrics", "")]
        pi = [g for g in DATA["grants"] if t(g["role"], "zh") == "项目负责人"]
        sub = [g for g in DATA["grants"] if g not in pi]
        talks = sum(len(y["items"]) for y in DATA["presentations"])
        cv.heading(LBL["stats"]["zh"])
        for line in (
            f"期刊论文 {len(arts)} 篇，其中第一/通讯/独立作者 {len(lead)} 篇，中科院一区 {len(top)} 篇；审稿中论文 {len(DATA['under_review'])} 篇。",
            f"主持科研项目 {len(pi)} 项（含日本学术振兴会项目 2 项），担任子课题负责人/研究分担者 {len(sub)} 项（含国家社科基金重大项目子课题）。",
            f"国内外学术报告 {talks} 次；公开能源系统模型、电价预测系统与代码 {len(DATA['code'])} 套（PyPSA / PLEXOS / PyTorch 等）。",
        ):
            cv.bullet(line)
        reps = [i for i in self.priv.get("representative", []) if i in by_id(arts)]
        if reps:
            cv.heading(LBL["highlights"]["zh"])
            idx = by_id(arts)
            for n, rid in enumerate(reps, 1):
                self.article(idx[rid], n)

    def experience(self):
        lang = self.lang
        entries = [(e["period"], e[lang]) for e in DATA["experience"] if e.get(lang)]
        if lang == "en":
            entries += [(e["period"], e["en"]) for e in self.priv.get("experience_extra_en", [])]
        self.cv.heading(LBL["experience"][lang]); self.cv.rows(entries)
        self.cv.heading(LBL["education"][lang]); self.cv.rows([(e["period"], e[lang]) for e in DATA["education"]])
        if not self.recent:
            self.cv.heading(LBL["visiting"][lang]); self.cv.rows([(e["period"], e[lang]) for e in DATA["visiting"]])

    def grants_section(self):
        lang, entries = self.lang, []
        for g in self.grants():
            extra = self.pg.get(g["id"], {})
            lines = [(g["title"], "bold")]
            note = t(g.get("title_note", ""), lang)
            if note:
                lines.append(((f"（{note}）" if lang != "en" else f"({note})"), "meta"))
            meta = f"{t(g['role'], lang)} · {t(g['funder'], lang)}"
            if extra.get("amount"):
                meta += f" · {LBL['amount'][lang]}: {t(extra['amount'], lang)}"
            if lang == "zh" and extra.get("equiv"):
                meta += f"（{extra['equiv']}）"
            lines.append((meta, "meta"))
            entries.append((g["period"], lines))
        self.cv.heading(LBL["grants"][lang])
        self.cv.rows(entries, period_w=2.4)

    def article(self, a, n):
        cv, lang = self.cv, self.lang
        p = cv.hanging(f"[{n}]", 0.8)
        cv.rich(p, f"{a['authors']} ({a['year']}). {a['title']}. ")
        cv.run(p, a["venue"], italic=True)
        cv.run(p, ".")
        if a.get("doi"):
            cv.run(p, f" doi:{a['doi']}", size=cv.f["size"] - 1, color=ACCENT)
        extra = self.pj.get(a["id"], {})
        notes = [t(extra["role"], lang)] if extra.get("role") else []
        if lang == "zh" and extra.get("metrics"):
            notes.append(extra["metrics"])
        if lang == "ja" and extra.get("metrics"):
            notes.append(re.sub(r",?\s*中科院.区|中文核心", "", extra["metrics"]).strip(", "))
        notes = [x for x in notes if x]
        if notes:
            cv.run(p, ("（" + COMMA[lang].join(notes) + "）") if lang != "en" else f" ({'; '.join(notes)})", color=GREY)

    def publications(self):
        cv, lang = self.cv, self.lang
        arts = self.articles()
        cv.heading(LBL["journal"][lang])
        for i, a in enumerate(arts):
            self.article(a, len(arts) - i)
        cv.heading(LBL["review"][lang])
        for a in DATA["under_review"]:
            j = self.pr.get(a["id"], {}).get("journal")
            tail = ""
            if j:
                tail = {"zh": f"，投稿至 *{j}*", "en": f", submitted to *{j}*", "ja": f"（投稿先：*{j}*）"}[lang]
            cv.bullet(f"{a['authors']} {a['title']}{tail}.")
        if self.recent:
            return
        cv.heading(LBL["working"][lang])
        for a in DATA["working_papers"]:
            cv.bullet(f"{a['authors']} {a['title']}.")
        if DATA.get("books"):
            cv.heading(LBL["books"][lang])
            for b in DATA["books"]:
                cv.bullet(b["text"])
        if self.priv.get("thesis"):
            cv.heading(LBL["thesis"][lang])
            th = self.priv["thesis"]
            cv.para(f"*{th['title']}*. {LBL['thesis_uni'][lang]}, {th['year']}.")

    def talks_section(self):
        cv = self.cv
        cv.heading(LBL["talks"][self.lang])
        for y in self.talks():
            q = cv.para()
            q.paragraph_format.space_before = Pt(3)
            q.paragraph_format.keep_with_next = True
            cv.run(q, str(y["year"]), bold=True, color=ACCENT)
            for item in y["items"]:
                cv.bullet(item)

    def tail(self):
        cv, lang = self.cv, self.lang
        cv.heading(LBL["code"][lang])
        for c in DATA["code"]:
            cv.bullet(f"**{t(c['name'], lang)}** ({c['tool']}) — {t(c['text'], lang)} {t(c['url'], lang)}")
        cv.heading(LBL["teaching"][lang])
        cv.rows([(t(b["place"], lang), SEP[lang].join(t(b["items"], lang))) for b in DATA["teaching"]])
        if not self.recent:
            cv.heading(LBL["honors"][lang])
            for x in t(DATA["honors"], lang):
                cv.bullet(x)
        cv.heading(LBL["service"][lang])
        for x in t(DATA["service"], lang):
            cv.bullet(x)

    def build(self) -> CV:
        self.header()
        self.profile()
        if self.v == "cn":
            self.stats_and_highlights()
        self.experience()
        self.grants_section()
        self.publications()
        self.talks_section()
        self.tail()
        return self.cv


# ------------------------------------------------------------------ PDF via Word
def to_pdf(docx_paths: list[Path]):
    lines = ["$w = New-Object -ComObject Word.Application", "$w.Visible = $false"]
    for d in docx_paths:
        lines += [f"$d = $w.Documents.Open('{d}', $false, $true)",
                  f"$d.SaveAs([ref]'{d.with_suffix('.pdf')}', [ref]17)", "$d.Close($false)"]
    lines.append("$w.Quit()")
    subprocess.run(["powershell", "-NoProfile", "-Command", "; ".join(lines)], check=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--variant", choices=list(VARIANTS), action="append")
    ap.add_argument("--lang", choices=["zh", "en", "ja"], action="append")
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
        print(f"note: {args.private} not found — building from public data only")

    stamp = TODAY.strftime("%Y%m%d")
    made = []
    for variant in args.variant or list(VARIANTS):
        for lang in VARIANTS[variant]:
            if args.lang and lang not in args.lang:
                continue
            path = out / f"CV_ZhangTuo_{variant}_{lang}_{stamp}.docx"
            Builder(variant, lang, priv).build().doc.save(path)
            made.append(path)
            print("wrote", path.name)
    if made and not args.no_pdf:
        to_pdf(made)
        print(f"converted {len(made)} file(s) to PDF")


if __name__ == "__main__":
    main()
