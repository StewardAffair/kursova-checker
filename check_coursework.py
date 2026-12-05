#!/usr/bin/env python3
"""
Перевірка оформлення пояснювальної записки курсової роботи (.docx)
за методичними вказівками ВСП «ОФККТ ОНУ» (ОК «Спеціалізація з програмування»)
+ доповнення [Д] за ДСТУ 3008:2015 / ДСТУ 8302:2015.

Використання:
    python3 check_coursework.py robota.docx --report report.md --annotate robota_checked.docx

Вихід:
    report.md            – звіт українською (згруповано за категоріями)
    robota_checked.docx  – копія роботи з коментарями Word біля кожної помилки
"""
import argparse
import re
import sys
from collections import defaultdict, OrderedDict

import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

# ---------------------------------------------------------------- НАЛАШТУВАННЯ
CFG = dict(
    margins_mm=dict(left=30, right=10, top=15, bottom=15),  # §4.3
    margin_tol_mm=1.0,
    body_font="Times New Roman",                              # §4.3
    body_size=14,                                             # §4.3
    body_line=1.5,                                            # §4.3
    first_indent_cm=1.25,                                     # §4.18
    indent_tol_cm=0.06,
    body_justify=True,                                        # вимога ЦК: вирівнювання по ширині (ПОМИЛКА)
    table_size=12, table_line=1.0,                            # §4.3
    code_sizes=(10, 12), code_line=1.0,                       # §4.26
    mono_fonts=("courier new", "consolas", "jetbrains mono", "cascadia code", "cascadia mono",
                "lucida console", "source code pro", "fira code", "fira mono", "roboto mono",
                "menlo", "monaco", "dejavu sans mono", "liberation mono", "ubuntu mono",
                "courier", "noto sans mono", "pt mono", "sf mono"),
    max_code_lines_in_body=40,                                # [Д] довші фрагменти – у додаток
    require_listing_caption=True,                             # [Д] «Лістинг 3.1 – Назва»
    min_sources=10,                                           # [Д]
    max_heading_depth=3,                                      # [Д] 1, 1.1, 1.1.1
    mass_comment_limit=3,   # скільки коментарів ставити для масових помилок форматування
    table_cell_align="center",                                # вимога ЦК: текст у клітинках таблиці по центру
    systemic_min=4,         # «стильове» порушення (шрифт, інтервал, вирівнювання, відступ), що повторюється > 3 разів, —
                            # у загальному коментарі; усе інше — коментарем на місці;
                            # поодинокі — коментарем у тексті. Джерела — одним коментарем на заголовку списку.
)
RECOMMENDED_SECTIONS = ["ЗАГАЛЬНИЙ РОЗДІЛ", "ПРОЄКТУВАННЯ ПРОГРАМНОГО ЗАСОБУ",
                        "РОЗРОБКА ПРОГРАМНОГО ЗАСОБУ", "ТЕСТУВАННЯ ПРОГРАМНОГО ЗАСОБУ",
                        "ІНСТРУКЦІЯ КОРИСТУВАЧА"]
APPENDIX_LETTERS = list("АБВГДЕЖКЛМНПРСТУФХЦШЩЮЯ")  # без Ґ Є З І Ї Й О Ч Ь (ДСТУ 3008)

ERR, WARN = "ПОМИЛКА", "ЗАУВАЖЕННЯ"
CYR = "А-Яа-яҐґЄєІіЇї"
UP = "А-ЯҐЄІЇ"

# ---------------------------------------------------------------- ДОПОМІЖНЕ
W = lambda tag: qn("w:" + tag)


def twips_to_cm(v):
    return None if v is None else round(int(float(v)) / 567.0, 2)


class Styles:
    """Розв'язання ефективних властивостей: пряме → нумерація → стиль → docDefaults."""

    def __init__(self, document):
        self.doc = document
        st = document.styles.element
        self.by_id = {s.get(W("styleId")): s for s in st.findall(W("style"))}
        dd = st.find(W("docDefaults"))
        self.def_ppr = dd.find(W("pPrDefault") + "/" + W("pPr")) if dd is not None else None
        self.def_rpr = dd.find(W("rPrDefault") + "/" + W("rPr")) if dd is not None else None
        self.default_para = None
        for s in self.by_id.values():
            if s.get(W("type")) == "paragraph" and s.get(W("default")) in ("1", "true"):
                self.default_para = s.get(W("styleId"))
        self.theme = self._theme_fonts()
        self.numbering = Numbering(document)

    def _theme_fonts(self):
        fonts = {"minor": None, "major": None}
        try:
            part = self.doc.part.part_related_by(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
            xml = part.blob.decode("utf8", "ignore")
            m = re.search(r"<a:minorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
            M = re.search(r"<a:majorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
            fonts["minor"] = m.group(1) if m else None
            fonts["major"] = M.group(1) if M else None
        except Exception:
            pass
        return fonts

    def style_chain(self, sid):
        out, seen = [], set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            s = self.by_id[sid]
            out.append(s)
            b = s.find(W("basedOn"))
            sid = b.get(W("val")) if b is not None else None
        return out

    def para_style_id(self, p):
        ppr = p.find(W("pPr"))
        if ppr is not None and ppr.find(W("pStyle")) is not None:
            return ppr.find(W("pStyle")).get(W("val"))
        return self.default_para

    def style_name(self, p):
        sid = self.para_style_id(p)
        s = self.by_id.get(sid)
        if s is None:
            return ""
        n = s.find(W("name"))
        return n.get(W("val")) if n is not None else sid

    def _ppr_sources(self, p):
        srcs = []
        ppr = p.find(W("pPr"))
        if ppr is not None:
            srcs.append(ppr)
        num = self.numbering.num_ppr(self.num_pr(p))
        if num is not None:
            srcs.append(num)
        for s in self.style_chain(self.para_style_id(p)):
            sp = s.find(W("pPr"))
            if sp is not None:
                srcs.append(sp)
        if self.def_ppr is not None:
            srcs.append(self.def_ppr)
        return srcs

    def num_pr(self, p):
        ppr = p.find(W("pPr"))
        if ppr is not None and ppr.find(W("numPr")) is not None:
            n = ppr.find(W("numPr"))
            nid = n.find(W("numId")); il = n.find(W("ilvl"))
            nid = nid.get(W("val")) if nid is not None else None
            il = int(il.get(W("val"))) if il is not None else 0
            return (nid, il) if nid and nid != "0" else None
        for s in self.style_chain(self.para_style_id(p)):
            sp = s.find(W("pPr"))
            if sp is not None and sp.find(W("numPr")) is not None:
                n = sp.find(W("numPr"))
                nid = n.find(W("numId")); il = n.find(W("ilvl"))
                nid = nid.get(W("val")) if nid is not None else None
                il = int(il.get(W("val"))) if il is not None else 0
                return (nid, il) if nid and nid != "0" else None
        return None

    def p_attr(self, p, child, attr):
        for src in self._ppr_sources(p):
            el = src.find(W(child))
            if el is not None and el.get(W(attr)) is not None:
                return el.get(W(attr))
        return None

    def p_flag(self, p, child):
        for src in self._ppr_sources(p):
            el = src.find(W(child))
            if el is not None:
                v = el.get(W("val"))
                return v not in ("0", "false", "off")
        return False

    def align(self, p):
        v = self.p_attr(p, "jc", "val") or "left"
        return {"start": "left", "end": "right", "distribute": "both"}.get(v, v)

    def first_indent_cm(self, p):
        for src in self._ppr_sources(p):
            el = src.find(W("ind"))
            if el is None:
                continue
            if el.get(W("hanging")) is not None:
                return -twips_to_cm(el.get(W("hanging")))
            if el.get(W("firstLine")) is not None:
                return twips_to_cm(el.get(W("firstLine")))
        return 0.0

    def left_indent_cm(self, p):
        for src in self._ppr_sources(p):
            el = src.find(W("ind"))
            if el is None:
                continue
            for a in ("left", "start"):
                if el.get(W(a)) is not None:
                    return twips_to_cm(el.get(W(a)))
        return 0.0

    def line_spacing(self, p):
        line = self.p_attr(p, "spacing", "line")
        rule = self.p_attr(p, "spacing", "lineRule") or "auto"
        if line is None:
            return 1.0, "auto"
        if rule == "auto":
            return round(int(float(line)) / 240.0, 2), "auto"
        return round(int(float(line)) / 20.0, 1), rule  # pt

    def space_after_pt(self, p):
        v = self.p_attr(p, "spacing", "after")
        return int(float(v)) / 20.0 if v else 0.0

    def space_before_pt(self, p):
        v = self.p_attr(p, "spacing", "before")
        return int(float(v)) / 20.0 if v else 0.0

    # ----- run props
    def _rpr_sources(self, r, p):
        srcs = []
        rpr = r.find(W("rPr"))
        if rpr is not None:
            srcs.append(rpr)
            rs = rpr.find(W("rStyle"))
            if rs is not None:
                for s in self.style_chain(rs.get(W("val"))):
                    x = s.find(W("rPr"))
                    if x is not None:
                        srcs.append(x)
        for s in self.style_chain(self.para_style_id(p)):
            x = s.find(W("rPr"))
            if x is not None:
                srcs.append(x)
        if self.def_rpr is not None:
            srcs.append(self.def_rpr)
        return srcs

    def r_font(self, r, p, text):
        key = "hAnsi" if re.search(f"[{CYR}]", text) else "ascii"
        for src in self._rpr_sources(r, p):
            f = src.find(W("rFonts"))
            if f is None:
                continue
            if f.get(W(key)):
                return f.get(W(key))
            th = f.get(W(key + "Theme")) or f.get(W("asciiTheme"))
            if th:
                return self.theme["major" if "major" in th else "minor"] or th
            if f.get(W("ascii")):
                return f.get(W("ascii"))
        return self.theme.get("minor") or "Calibri"

    def r_size(self, r, p):
        for src in self._rpr_sources(r, p):
            s = src.find(W("sz"))
            if s is not None and s.get(W("val")):
                return float(s.get(W("val"))) / 2.0
        return 10.0

    def r_flag(self, r, p, tag):
        for src in self._rpr_sources(r, p):
            el = src.find(W(tag))
            if el is not None:
                return el.get(W("val")) not in ("0", "false", "none", "off")
        return False

    def r_color(self, r, p):
        for src in self._rpr_sources(r, p):
            el = src.find(W("color"))
            if el is not None:
                return el.get(W("val"))
        return None

    def r_highlight(self, r):
        rpr = r.find(W("rPr"))
        if rpr is None:
            return None
        h = rpr.find(W("highlight"))
        if h is not None and h.get(W("val")) not in (None, "none"):
            return h.get(W("val"))
        s = rpr.find(W("shd"))
        if s is not None and s.get(W("fill")) not in (None, "auto", "FFFFFF", "ffffff"):
            return s.get(W("fill"))
        return None


class Numbering:
    """Мінімальний симулятор автонумерації Word – щоб бачити «1.1», «–», «•» тощо."""

    def __init__(self, document):
        self.abstract, self.num_to_abs, self.overrides = {}, {}, {}
        self.counters = defaultdict(lambda: [0] * 9)
        try:
            el = document.part.numbering_part.element
        except Exception:
            return
        for a in el.findall(W("abstractNum")):
            self.abstract[a.get(W("abstractNumId"))] = a
        for n in el.findall(W("num")):
            nid = n.get(W("numId"))
            an = n.find(W("abstractNumId"))
            self.num_to_abs[nid] = an.get(W("val")) if an is not None else None
            self.overrides[nid] = n

    def lvl(self, nid, il):
        a = self.abstract.get(self.num_to_abs.get(nid))
        if a is None:
            return None
        for l in a.findall(W("lvl")):
            if int(l.get(W("ilvl"))) == il:
                return l
        return None

    def num_ppr(self, numpr):
        if not numpr:
            return None
        l = self.lvl(*numpr)
        return l.find(W("pPr")) if l is not None else None

    def info(self, numpr):
        """(numFmt, lvlText) для рівня"""
        l = self.lvl(*numpr) if numpr else None
        if l is None:
            return None, None
        f = l.find(W("numFmt")); t = l.find(W("lvlText"))
        return (f.get(W("val")) if f is not None else "decimal",
                t.get(W("val")) if t is not None else "")

    @staticmethod
    def _fmt(n, fmt):
        if fmt in ("upperRoman", "lowerRoman"):
            vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
                    (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
            s, x = "", n
            for v, r in vals:
                while x >= v:
                    s += r; x -= v
            return s if fmt == "upperRoman" else s.lower()
        if fmt in ("russianLower", "russianUpper", "lowerLetter", "upperLetter"):
            alpha = "абвгдежзиклмнопрстуфхцшщэюя" if fmt.startswith("russian") else "abcdefghijklmnopqrstuvwxyz"
            c = alpha[(n - 1) % len(alpha)]
            return c.upper() if "Upper" in fmt else c
        return str(n)

    def label(self, numpr):
        if not numpr:
            return ""
        nid, il = numpr
        absid = self.num_to_abs.get(nid)
        fmt, text = self.info(numpr)
        if fmt is None:
            return ""
        if fmt == "bullet":
            return text
        cnt = self.counters[absid]
        l = self.lvl(nid, il)
        start = 1
        st = l.find(W("start")) if l is not None else None
        if st is not None:
            start = int(st.get(W("val")))
        # перезапуск нумерації (lvlOverride/startOverride) — при першому використанні цього списку
        if not hasattr(self, "_used"):
            self._used = set()
        if (nid, il) not in self._used:
            self._used.add((nid, il))
            num = self.overrides.get(nid)
            for o in (num.findall(W("lvlOverride")) if num is not None else []):
                so = o.find(W("startOverride"))
                if int(o.get(W("ilvl"), 0)) == il and so is not None:
                    start = int(so.get(W("val")))
                    cnt[il] = start - 1
                    for k in range(il + 1, 9):
                        cnt[k] = 0
        cnt[il] = (cnt[il] + 1) if cnt[il] >= start else start
        for k in range(il + 1, 9):
            cnt[k] = 0

        def rep(m):
            k = int(m.group(1)) - 1
            lk = self.lvl(nid, k)
            fk = lk.find(W("numFmt")).get(W("val")) if lk is not None and lk.find(W("numFmt")) is not None else "decimal"
            v = cnt[k] if cnt[k] else 1
            return self._fmt(v, fk)
        return re.sub(r"%(\d)", rep, text or "")


# ---------------------------------------------------------------- МОДЕЛЬ ДОКУМЕНТА
class Block:
    __slots__ = ("kind", "el", "text", "label", "idx", "sec", "zone", "role", "meta", "para")

    def __init__(self, kind, el):
        self.kind, self.el = kind, el
        self.text, self.label, self.role, self.zone = "", "", "", ""
        self.meta = {}
        self.para = None
        self.idx = self.sec = 0

    @property
    def full(self):
        return (self.label + " " + self.text).strip() if self.label and not self.label.isspace() else self.text


def iter_body(body):
    for ch in body.iterchildren():
        if ch.tag == W("p"):
            yield "p", ch
        elif ch.tag == W("tbl"):
            yield "t", ch
        elif ch.tag == W("sdt"):
            c = ch.find(W("sdtContent"))
            if c is not None:
                yield from iter_body(c)


def p_text(p):
    out = []
    for el in p.iter():
        if el.tag == W("t"):
            out.append(el.text or "")
        elif el.tag == W("tab"):
            out.append("\t")
        elif el.tag == W("noBreakHyphen"):
            out.append("-")
        elif el.tag in (W("br"), W("cr")) and el.get(W("type")) not in ("page", "column"):
            out.append(" ")
    return "".join(out)


def has_image(p):
    return any(el.tag in (qn("w:drawing"), qn("w:pict")) or el.tag.endswith("}object") for el in p.iter())


def has_page_break(p):
    for el in p.iter():
        if el.tag == W("br") and el.get(W("type")) == "page":
            return True
    ppr = p.find(W("pPr"))
    if ppr is not None and ppr.find(W("sectPr")) is not None:
        t = ppr.find(W("sectPr")).find(W("type"))
        if t is None or t.get(W("val")) in ("nextPage", "oddPage", "evenPage"):
            return True
    return False


def has_math(p):
    return any(el.tag.endswith("}oMath") or el.tag.endswith("}oMathPara") for el in p.iter())


def norm(s):
    s = s.replace("\u00a0", " ").replace("\t", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


CODE_RE = re.compile(
    r"^\s*(import\s|package\s|class\s|data class|object\s|interface\s|enum\s|fun\s|suspend\s|val\s|var\s|"
    r"override\s|private\s|public\s|protected\s|internal\s|lateinit|@[A-Za-z]|return\b|if\s*\(|else\b|"
    r"for\s*\(|while\s*\(|when\s*[\({]|try\s*\{|catch\s*\(|\}|\{|\)|<\??/?[A-Za-z][\w.:]*|/?>|android:|app:|"
    r"tools:|xmlns|//|/\*|\*/|def\s|const\s|let\s|final\s|void\s|#include|super\.|this\.|"
    r"[A-Za-z_][\w.]*\s*\(.*\)\s*[{;]?\s*$|[A-Za-z_][\w.]*\s*=\s*\S)")


def looks_like_code(text):
    t = text.strip()
    if not t:
        return False
    if re.match(r"^(//|/\*|\*/|<\??/?[A-Za-z]|android:|app:|tools:|xmlns|@[A-Za-z]|import\s|package\s|#)", t):
        return True
    t = re.sub(r'"[^"]*"|\'[^\']*\'', '""', t)       # рядкові літерали
    t = re.sub(r"\s//.*$", "", t)                     # коментар у кінці рядка
    if re.match(r"^[–\-•·]\s?[{CYR}]".replace("{CYR}", CYR), t) and not t.rstrip().endswith(("{", ";", ")")):
        return False                                  # «-пакет data — містить …» — пункт переліку
    if len(re.findall(rf"[{CYR}]{{4,}}", t)) >= 3 and not t.rstrip().endswith(("{", "}", ";")):
        return False                                  # речення з кількома українськими словами
    cyr = len(re.findall(f"[{CYR}]", t))
    lat = len(re.findall(r"[A-Za-z]", t))
    if cyr > lat:
        return False
    if re.match(r"^[A-Za-z][\w ]*:$", t):     # «Example:»
        return False
    return bool(CODE_RE.match(t)) or t.endswith(("{", ";", "}", ")", "->")) and lat > 0


# ---------------------------------------------------------------- ПЕРЕВІРКА
class Checker:
    def __init__(self, path):
        self.doc = docx.Document(path)
        self.S = Styles(self.doc)
        self.issues = []          # dict(sev, cat, rule, msg, block, mass)
        self.blocks = []
        self._build()

    # ---------- побудова
    def _build(self):
        body = self.doc.element.body
        sec = 0
        for kind, el in iter_body(body):
            b = Block(kind, el)
            b.idx = len(self.blocks)
            b.sec = sec
            if kind == "p":
                b.text = norm(p_text(el))
                np_ = self.S.num_pr(el)
                b.label = self.S.numbering.label(np_) if np_ else ""
                b.meta["numpr"] = np_
                b.meta["img"] = has_image(el)
                b.meta["pb"] = has_page_break(el)
                b.meta["math"] = has_math(el)
                b.para = Paragraph(el, self.doc._body)
                ppr = el.find(W("pPr"))
                if ppr is not None and ppr.find(W("sectPr")) is not None:
                    sec += 1
            self.blocks.append(b)
        self.sections = self.doc.sections
        self._classify()

    def _heading_info(self, b):
        """Повертає (тип, рівень, номер, назва) або None."""
        t = b.full if b.label and not self.S.numbering.info(b.meta.get("numpr"))[0] == "bullet" else b.text
        t = t.strip()
        if not t or len(t) > 220:
            return None
        if re.fullmatch(r"(?i)вступ", t):
            return ("major", 0, None, "ВСТУП")
        if re.fullmatch(r"(?i)висновки", t):
            return ("major", 0, None, "ВИСНОВКИ")
        if re.fullmatch(r"(?i)(список використаних джерел|перелік джерел посилання|список літератури|"
                        r"перелік використаних джерел|список джерел|використані джерела|література)", t):
            return ("refs", 0, None, t)
        if re.fullmatch(r"(?i)перелік (скорочень|умовних).*", t):
            return ("major", 0, None, t)
        if re.fullmatch(r"(?i)зміст", t):
            return ("toc", 0, None, t)
        m = re.match(rf"(?i)^додаток\s+([{UP}A-Z])\b\.?\s*(.*)$", t)
        if m:
            return ("app", 0, m.group(1).upper(), m.group(2))
        m = re.match(r"(?i)^розділ\s+([0-9]+|[IVXLC]+)\s*\.?\s*(.*)$", t)
        if m:
            return ("sec", 1, m.group(1), m.group(2))
        m = re.match(rf"^(\d+)\.?\s+([{UP}][{UP}\s'’ʼ\-–,()A-Z]{{3,}})$", t)
        if m and t.upper() == t:
            return ("sec", 1, m.group(1), m.group(2))
        m = re.match(r"^(\d+(?:\.\d+){1,4})(\.?)\s+(\S.*)$", t)
        if m and not t.endswith((";", ",")) and len(t) < 200:
            if b.meta.get("numpr") and self.S.numbering.info(b.meta["numpr"])[0] == "bullet":
                return None
            depth = m.group(1).count(".") + 1
            return ("sub", depth, m.group(1), m.group(3), m.group(2))
        return None

    def _classify(self):
        S = self.S
        zone = "front"
        toc_open = False
        toc_idx = next((b.idx for b in self.blocks if b.kind == "p" and re.fullmatch(r"(?i)зміст", b.text)), None)
        if toc_idx is None:   # без змісту: титул+завдання до першого заголовка з нової сторінки
            toc_idx = next((b.idx for b in self.blocks if b.kind == "p" and re.fullmatch(r"(?i)вступ", b.text)
                            and b.meta.get("numpr") is None), 0)
        for b in self.blocks:
            if b.idx < toc_idx:
                b.zone, b.role = "front", "front"
                continue
            if b.kind == "t":
                b.zone = zone
                b.role = "table"
                continue
            el = b.el
            sname = S.style_name(el).lower()
            h = self._heading_info(b)
            # зміст
            if h and h[0] == "toc" and zone == "front":
                zone = "toc"; toc_open = True
                b.role = "heading"; b.meta["h"] = h; b.zone = zone
                continue
            if toc_open:
                is_toc_style = sname.startswith("toc") or sname.startswith("зміст")
                if b.text and (is_toc_style or re.search(r"\d+\s*$", b.text)) and not (h and h[0] == "major" and b.meta.get("pb")):
                    b.role = "toc_entry"; b.zone = "toc"
                    continue
                if not b.text:
                    b.zone = "toc"; b.role = "empty"
                    continue
                toc_open = False
            if h:
                kind = h[0]
                if kind in ("major",) and h[3] == "ВСТУП":
                    zone = "body"
                elif kind == "refs" and zone in ("body", "front", "toc"):
                    zone = "refs"
                elif kind == "app" and zone in ("body", "refs", "toc"):
                    zone = "app"
                elif kind in ("sec",) and zone in ("front", "toc"):
                    zone = "body"
            b.zone = zone
            if zone == "front":
                b.role = "front"
                continue
            if h and (kind != "sub" or self._looks_like_heading(b)):
                b.role = "heading"; b.meta["h"] = h
                continue
            if b.meta["img"]:
                b.role = "image"
                continue
            if not b.text:
                b.role = "empty"
                continue
            if b.meta["math"]:
                b.role = "formula"
                continue
            NUMTOK = r"\s*(\d+(\.\d+)?|[А-ЯҐЄІЇA-Z]\.\d+)(?![\w])"
            if re.match(r"(?i)^(рисунок|рис\.)" + NUMTOK, b.text):
                b.role = "fig_caption"; continue
            if re.match(r"(?i)^(таблиця|табл\.)" + NUMTOK, b.text) or re.match(r"(?i)^продовження таблиці", b.text):
                b.role = "tbl_caption"; continue
            if re.match(r"(?i)^лістинг" + NUMTOK, b.text):
                b.role = "lst_caption"; continue
            if self._is_mono(b) or looks_like_code(b.text):
                b.role = "code"; continue
            if b.meta.get("numpr") or re.match(r"^\s*([–\-•·▪●]|[a-zа-я]\)|\d+\))\s", b.text):
                b.role = "list"; continue
            if zone == "refs":
                b.role = "ref"; continue
            b.role = "text"
        # назва додатка – рядок після «ДОДАТОК А»
        for b in self.blocks:
            if b.role == "heading" and b.meta["h"][0] == "app" and not b.meta["h"][3]:
                j = b.idx + 1
                while j < len(self.blocks) and self.blocks[j].role == "empty":
                    j += 1
                if j < len(self.blocks) and self.blocks[j].kind == "p" and 0 < len(self.blocks[j].text) < 150 \
                        and self.blocks[j].role in ("text", "lst_caption", "list"):
                    self.blocks[j].role = "app_title"
        # коди: одиночний «код» серед тексту без моно – вважаємо текстом
        for i, b in enumerate(self.blocks):
            if b.role == "code" and not self._is_mono(b):
                prev = self._neighbor_role(i, -1); nxt = self._neighbor_role(i, 1)
                if prev != "code" and nxt != "code" and not re.match(r"^\s*[{}<]", b.text):
                    b.role = "text"

    def _neighbor_role(self, i, step):
        j = i + step
        while 0 <= j < len(self.blocks):
            if self.blocks[j].role != "empty":
                return self.blocks[j].role
            j += step
        return None

    def _looks_like_heading(self, b):
        sname = self.S.style_name(b.el).lower()
        if "heading" in sname or "заголов" in sname or self.S.p_attr(b.el, "outlineLvl", "val") is not None:
            return True
        t = b.text
        if t.endswith((".", ":")) and len(t) > 90:
            return False
        if len(t) > 160:
            return False
        return True

    def _is_mono(self, b):
        runs = [r for r in b.el.iter(W("r")) if "".join(x.text or "" for x in r.iter(W("t"))).strip()]
        if not runs:
            return False
        mono = 0
        for r in runs:
            t = "".join(x.text or "" for x in r.iter(W("t")))
            if self.S.r_font(r, b.el, t).lower() in CFG["mono_fonts"]:
                mono += len(t)
        total = sum(len("".join(x.text or "" for x in r.iter(W("t")))) for r in runs)
        return total and mono / total > 0.6

    # ---------- реєстрація
    def add(self, sev, cat, rule, msg, block=None, mass=False):
        self.issues.append(dict(sev=sev, cat=cat, rule=rule, msg=msg, block=block, mass=mass))

    def where(self, b):
        if b is None:
            return ""
        cur = None
        for x in self.blocks[: b.idx + 1]:
            if x.role == "heading":
                h = x.meta["h"]
                cur = h[2] if h[0] in ("sec", "sub") and h[2] else h[3] if h[0] != "app" else "Додаток " + h[2]
                if h[0] == "sec":
                    cur = f"Розділ {h[2]}"
        snippet = (b.full if b.kind == "p" else "[таблиця]")[:70]
        return f"{('[' + cur + '] ') if cur else ''}«{snippet}{'…' if len(b.full) > 70 else ''}»" if b.kind == "p" else f"[{cur}] таблиця"

    # ---------- допоміжні для форматування
    def run_props(self, b):
        """[(text, font, size, bold, italic, color, hl, underline)]"""
        out = []
        for r in b.el.iter(W("r")):
            if r.getparent().tag == W("hyperlink"):
                hl = True
            else:
                hl = False
            t = "".join(x.text or "" for x in r.iter(W("t")))
            if not t.strip():
                continue
            out.append(dict(t=t, font=self.S.r_font(r, b.el, t), size=self.S.r_size(r, b.el),
                            b=self.S.r_flag(r, b.el, "b"), i=self.S.r_flag(r, b.el, "i"),
                            color=self.S.r_color(r, b.el), hlt=self.S.r_highlight(r),
                            u=self.S.r_flag(r, b.el, "u"), link=hl))
        return out

    def dominant(self, runs, key):
        acc = defaultdict(int)
        for r in runs:
            acc[r[key]] += len(r["t"])
        return max(acc.items(), key=lambda x: x[1])[0] if acc else None

    def all_bold(self, runs):
        return runs and all(r["b"] for r in runs)

    def prev_nonempty(self, i):
        j = i - 1
        while j >= 0 and self.blocks[j].kind == "p" and not self.blocks[j].text and not self.blocks[j].meta.get("img"):
            j -= 1
        return self.blocks[j] if j >= 0 else None

    def next_nonempty(self, i):
        j = i + 1
        while j < len(self.blocks) and self.blocks[j].kind == "p" and not self.blocks[j].text and not self.blocks[j].meta.get("img"):
            j += 1
        return self.blocks[j] if j < len(self.blocks) else None

    def new_page_before(self, i):
        b = self.blocks[i]
        if self.S.p_flag(b.el, "pageBreakBefore"):
            return True
        for el in b.el.iter(W("br")):           # розрив на початку самого абзацу
            if el.get(W("type")) == "page":
                return True
        j = i - 1
        while j >= 0:
            x = self.blocks[j]
            if x.kind == "t":
                return False
            if x.meta.get("pb"):
                return True
            if x.text or x.meta.get("img"):
                return False
            j -= 1
        return True

    def blank_after(self, i):
        b = self.blocks[i]
        if self.S.space_after_pt(b.el) >= 12:
            return True
        if i + 1 < len(self.blocks):
            n = self.blocks[i + 1]
            if n.kind == "p" and not n.text and not n.meta.get("img"):
                return True
            if n.kind == "p" and self.S.space_before_pt(n.el) >= 12:
                return True
        return False

    def blank_before(self, i):
        b = self.blocks[i]
        if b.kind == "p" and self.S.space_before_pt(b.el) >= 12:
            return True
        if i - 1 >= 0:
            p = self.blocks[i - 1]
            if p.kind == "p" and not p.text and not p.meta.get("img"):
                return True
            if p.kind == "p" and p.role == "heading":
                return True
            if p.kind == "p" and self.S.space_after_pt(p.el) >= 12:
                return True
        return False

    # ================================================================ ПРАВИЛА
    def run(self):
        self.check_page_setup()
        self.check_structure()
        self.check_headings()
        self.check_toc()
        self.check_body_text()
        self.check_lists()
        self.check_figures()
        self.check_tables()
        self.check_code()
        self.check_formulas()
        self.check_text_rules()
        self.check_references()
        self.check_appendices()
        self.check_soft_breaks()
        self.check_short_paragraphs()
        self.check_blank_lines()
        self.check_layout_extra()
        # self.check_front()  # вимкнено: календарний план не обов'язково з нової сторінки
        return self

    # ---- порожні рядки: забагато поспіль / замість розриву сторінки
    def _empties_before(self, i):
        n, j = 0, i - 1
        while j >= 0 and self.blocks[j].kind == "p" and not self.blocks[j].text and not self.blocks[j].meta.get("img"):
            n += 1; j -= 1
        return n

    def _empties_after(self, i):
        n, j = 0, i + 1
        while j < len(self.blocks) and self.blocks[j].kind == "p" and not self.blocks[j].text and not self.blocks[j].meta.get("img"):
            n += 1; j += 1
        return n

    def check_layout_extra(self):
        CH = "Заголовки, розділи, нумерація"
        bl = self.blocks
        nb = lambda j: next((k for k in range(j, len(bl)) if not (bl[k].kind == "p" and not bl[k].text and not bl[k].meta.get("img"))), None)
        # 1) зміст: однакові відступи записів
        ent = [b for b in bl if b.role == "toc_entry" and b.text]
        if ent:
            pos = lambda b: round(self.S.left_indent_cm(b.el) + max(self.S.first_indent_cm(b.el), 0), 2)
            top = [b for b in ent if not re.match(r"\s*\d+\.\d", b.text)]
            sub = [b for b in ent if re.match(r"\s*\d+\.\d", b.text)]
            tp = {pos(b) for b in top}
            if len(tp) > 1:
                odd = [b for b in top if pos(b) != min(tp)]
                self.add(WARN, "Зміст", "[Д]", f"Записи змісту з різним відступом: «{odd[0].text[:30]}» зсунуто відносно «{next(b for b in top if pos(b) == min(tp)).text[:30]}». Вирівняйте всі записи змісту по одному краю (краще — автоматичний зміст зі стилями «Зміст 1/2/3»).", odd[0])
            sp = {pos(b) for b in sub}
            if sub and top and (len(sp) > 1 or min(sp) != min(tp)):
                self.add(WARN, "Зміст", "вимога ЦК", f"Підрозділи в змісті («{sub[0].text[:30]}») мають відступ {min(sp)} см — вирівнюйте їх по одному краю з розділами.", sub[0])
        # 2) порожні рядки між абзацами тексту
        gaps = [bl[i] for i in range(1, len(bl) - 1)
                if bl[i].zone == "body" and bl[i].kind == "p" and not bl[i].text and not bl[i].meta.get("img")
                and bl[i - 1].role == "text" and bl[i + 1].role == "text"]
        if gaps:
            self.add(WARN, CH, "[Д]", f"Порожні рядки між абзацами тексту ({len(gaps)} місць) — абзаци відділяються лише абзацним відступом, без порожніх рядків. Приберіть їх (порожній рядок лишається тільки після заголовка, перед/після рисунка й таблиці).", next((bl[k] for k in range(len(bl)) if bl[k] is gaps[0]), gaps[0]) and bl[bl.index(gaps[0]) - 1])
        # 3) порожній рядок перед заголовком підрозділу — однаково по всій роботі
        subs = [(i, b) for i, b in enumerate(bl) if b.role == "heading" and b.zone == "body" and b.meta["h"][0] == "sub"
                and i > 0 and bl[i - 1].role != "heading" and not (self._empties_before(i) and i >= 2 and bl[i - 2].role == "heading")]
        for i, b in subs:
            if self._empties_before(i) == 0 and not self.new_page_before(i) and bl[i - 1].kind == "p" and self.S.space_before_pt(b.el) < 12 and self.S.space_after_pt(bl[i - 1].el) < 12:
                self.add(WARN, CH, "вимога ЦК", f"Перед заголовком «{b.full[:45]}» немає порожнього рядка — відділяйте підрозділ від попереднього тексту одним порожнім рядком.", b)
        # 4) заголовок може відірватися від тексту
        loose = []
        for i, b in enumerate(bl):
            if b.role != "heading" or b.zone not in ("body", "refs", "app"):
                continue
            j = nb(i + 1)
            if j is None:
                continue
            if any(bl[k].el.find(".//" + W("lastRenderedPageBreak")) is not None for k in range(i + 1, j + 1) if bl[k].kind == "p" and k == j and re.match(r"\s*$", "".join(bl[k].el.xpath("./w:r[w:lastRenderedPageBreak]/preceding-sibling::w:r//w:t/text()")))):
                self.add(ERR, CH, "§4.16", f"Заголовок «{b.full[:45]}» залишився внизу сторінки, а текст почався з наступної. Увімкніть «Не відривати від наступного» для заголовка і порожнього рядка після нього.", b)
                continue
            empt = [bl[k] for k in range(i + 1, j) if bl[k].kind == "p"]
            if empt and (not self.S.p_flag(b.el, "keepNext") or any(not self.S.p_flag(e.el, "keepNext") for e in empt)):
                loose.append(b)
        if loose:
            self.add(WARN, CH, "§4.16", f"Заголовки можуть відірватися від тексту (внизу сторінки — заголовок, текст — на наступній): порожній рядок після заголовка не має «Не відривати від наступного» ({len(loose)} заголовків). Виділіть заголовок разом із порожнім рядком → Абзац → Положення на сторінці → «Не відривати від наступного». Перевірте внизу сторінок, напр. перед «{loose[0].full[:40]}».", loose[0])
        # 5) кілька рисунків підряд без тексту
        run_, i = [], 0
        def flush(r):
            if len(r) >= 3:
                self.add(WARN, "Рисунки та підписи", "[Д]", f"{len(r)} рисунки поспіль без тексту між ними — кожен рисунок має супроводжуватися поясненням у тексті (що показано, на що звернути увагу).", r[0])
        for b in bl:
            if b.zone != "body":
                continue
            if b.role == "image" or b.meta.get("img"):
                run_.append(b)
            elif b.role in ("fig_caption",) or (b.kind == "p" and not b.text):
                continue
            else:
                flush(run_); run_ = []
        flush(run_)

    def check_blank_lines(self):
        C = "Заголовки, розділи, нумерація"
        seen_runs = set()
        for i, b in enumerate(self.blocks):
            if b.zone not in ("body", "refs", "app") or b.kind != "p":
                continue
            if b.role == "heading":
                h = b.meta["h"]
                before, after = self._empties_before(i), self._empties_after(i)
                big = h[0] in ("major", "refs", "sec", "app")
                if big and before >= 2:
                    self.add(ERR, C, "§4.12", f"Перед «{b.full[:50]}» {before} порожніх рядків замість розриву сторінки. Новий розділ починайте розривом сторінки (Ctrl+Enter) без порожніх рядків над заголовком.", b)
                elif not big and before >= 2:
                    self.add(WARN, C, "[Д]", f"Перед заголовком «{b.full[:50]}» {before} порожні рядки — достатньо одного.", b)
                if after >= 2:
                    self.add(ERR, C, "§4.15, 4.16", f"Після заголовка «{b.full[:50]}» {after} порожні рядки — має бути один.", b)
                continue
            if not b.text and not b.meta.get("img"):
                j = i
                while j < len(self.blocks) and self.blocks[j].kind == "p" and not self.blocks[j].text and not self.blocks[j].meta.get("img"):
                    j += 1
                n = j - i
                nxt = self.blocks[j] if j < len(self.blocks) else None
                if n >= 3 and i not in seen_runs and (nxt is None or nxt.role != "heading") and (i == 0 or self.blocks[i - 1].kind != "p" or self.blocks[i - 1].text):
                    seen_runs.add(i)
                    anchor = self.prev_nonempty(i)
                    self.add(WARN, "Основний текст (шрифт, інтервал, відступ)", "[Д]", f"{n} порожніх рядків поспіль — для відступу між елементами достатньо одного, для нової сторінки — розрив сторінки (Ctrl+Enter).", anchor if anchor is not None and anchor.kind == "p" else b)

    # ---- титул і завдання: календарний план з нової сторінки (зразок завдання в методичці)
    def check_front(self):
        for i, b in enumerate(self.blocks):
            if b.zone == "front" and b.kind == "p" and re.fullmatch(r"(?i)календарний\s+план", b.text):
                if not self.new_page_before(i):
                    self.add(ERR, "Структура пояснювальної записки", "зразок завдання", "«КАЛЕНДАРНИЙ ПЛАН» має починатися з нової сторінки (як у зразку завдання в методичці).", b)

    # ---- допоміжне: сегменти абзацу між розривами рядка, поточний розділ
    @staticmethod
    def _segments(el):
        segs, cur = [], ""
        for x in el.iter():
            if x.tag == W("t"):
                cur += x.text or ""
            elif x.tag == W("tab"):
                cur += "\t"
            elif x.tag in (W("br"), W("cr")) and x.get(W("type")) not in ("page", "column"):
                segs.append(cur); cur = ""
        segs.append(cur)
        return [x.strip() for x in segs if x.strip()]

    @staticmethod
    def _tokens(el):
        """Послідовність [('T', текст сегмента) | ('IMG', None)] у межах абзацу."""
        out, cur = [], ""
        for x in el.iter():
            if x.tag == W("t"):
                cur += x.text or ""
            elif x.tag in (W("br"), W("cr")) and x.get(W("type")) not in ("page", "column"):
                if cur.strip():
                    out.append(("T", cur.strip()))
                cur = ""
            elif x.tag in (W("drawing"), W("pict")):
                if cur.strip():
                    out.append(("T", cur.strip()))
                cur = ""
                out.append(("IMG", None))
        if cur.strip():
            out.append(("T", cur.strip()))
        return out

    def _section_of(self, b):
        sec = None
        for x in self.blocks[: b.idx + 1]:
            if x.role == "heading":
                h = x.meta["h"]
                if h[0] == "sec":
                    sec = h[2] if h[2].isdigit() else str(dict(I=1, II=2, III=3, IV=4, V=5, VI=6).get(h[2].upper(), h[2]))
                elif h[0] == "app":
                    sec = h[2]
        return sec

    def _check_caption_text(self, x, b):
        """Перевірка підпису, який не є окремим абзацом (у рядку з рисунком або після Shift+Enter)."""
        C = "Рисунки, таблиці, лістинги: назви"
        m = re.match(rf"(?i)^(рисунок|рис\.?|таблиця|табл\.?|листинг|лістинг)\s*([0-9]+|[{UP}])(?:\.(\d+))?\.?\s*([–—\-:.]?)\s*(.*)$", x)
        if not m:
            return
        word, n1, n2, sep, title = m.groups()
        kind = word.lower()[:3]
        full = {"рис": "Рисунок", "таб": "Таблиця", "лис": "Лістинг", "ліс": "Лістинг"}[kind]
        sec = self._section_of(b) or "N"
        if kind == "лис":
            self.add(ERR, C, "§4.1", f"«{word}» — російське слово; українською «Лістинг».", b)
        if n2 is None:
            self.add(ERR, C, "§4.21, 4.25", f"«{x[:50]}» — нумерація має бути в межах розділу: «{full} {sec}.{n1} – {title[:30]}».", b)
        if sep not in ("–", "—"):
            self.add(ERR, C, "§4.21, 4.25", f"«{x[:50]}» — між номером і назвою тире «–» з пробілами.", b)

    # ---- заголовки/підписи, приклеєні розривом рядка (Shift+Enter); переліки, набрані вручну
    def check_soft_breaks(self):
        manual_lists = []
        for b in self.blocks:
            if b.kind != "p" or b.zone not in ("body", "app", "refs"):
                continue
            segs = self._segments(b.el)
            for i, x in enumerate(segs):
                if i > 0 and re.match(rf"^\d+\.\d+(\.\d+)?\.?\s+[{UP}A-Z]", x) and len(x) < 160:
                    self.add(ERR, "Заголовки, розділи, нумерація", "§4.13, 4.16", f"Заголовок «{x[:60]}» не є окремим абзацом — приклеєний до попереднього тексту розривом рядка (Shift+Enter). Зробіть окремим абзацом зі стилем заголовка.", b)
                elif re.match(r"(?i)^(таблиця|рисунок|рис\.|листинг|лістинг)\s*[0-9А-ЯA-Z]", x) and (i > 0 or b.role in ("image", "text", "code")):
                    if i > 0 or b.role == "image":
                        self.add(ERR, "Рисунки, таблиці, лістинги: назви", "§4.21, 4.25", f"Назва «{x[:60]}» не є окремим абзацом (приклеєна розривом рядка або стоїть в одному абзаці з рисунком) — оформіть окремим абзацом.", b)
                    self._check_caption_text(x, b)
                if b.zone in ("body", "app") and not b.meta.get("numpr") and b.role not in ("code", "heading") \
                        and re.match(r"^([–\-•·]\s?|\d+[.)]\s)\S", x) and not re.match(r"^\d+\.\d", x):
                    manual_lists.append(b)
        seen = set()
        for b in manual_lists:
            if b.idx in seen:
                continue
            seen.add(b.idx)
            self.add(WARN, "Переліки", "§4.14", "Перелік набрано вручну (дефіс або цифра на початку рядка). Оформіть автоматичним списком Word: для послідовних завдань, етапів, кроків — нумерованим «1)», для однорідних пунктів — з маркером «–».", b)

    # ---- абзаци з одного рядка
    def check_short_paragraphs(self):
        C = "Основний текст (шрифт, інтервал, відступ)"
        for b in self.blocks:
            if b.role != "text" or b.zone != "body" or b.meta.get("pb"):
                continue
            t = b.text
            if "\n" in p_text(b.el) or len(self._segments(b.el)) > 1:
                continue
            sentences = [x for x in re.split(rf"(?<=[.!?])\s+(?=[{UP}A-Z])", t) if x]
            if re.match(r"^([–\-•·]|\d+[.)])\s?\S", t):
                continue        # пункт переліку, набраного вручну, — окреме зауваження
            if len(t) <= 90 and len(sentences) <= 1 and not t.endswith(":"):
                if re.search(r"(?i)(рис\.|рисун\w*|табл\.|таблиц\w*|лістинг\w*|додат\w*)\s*[0-9А-ЯA-Z]", t):
                    self.add(WARN, C, "[Д] стиль", f"Речення-посилання окремим абзацом («{t[:60]}») — приєднайте його до кінця попереднього абзацу.", b)
                else:
                    self.add(WARN, C, "[Д] стиль", f"Абзац з одного рядка («{t[:60]}») — об'єднайте із сусіднім абзацом або розгорніть думку.", b)

    # ---- сторінка, поля, нумерація сторінок
    def check_page_setup(self):
        C = "Параметри сторінки та нумерація"
        body_secs = sorted({b.sec for b in self.blocks if b.zone in ("body", "refs", "app", "toc")})
        secs = list(self.sections)
        mm = lambda x: None if x is None else round(x / 36000.0, 1)
        for si in body_secs:
            if si >= len(secs):
                continue
            s = secs[si]
            if s.page_width and (abs(mm(s.page_width) - 210) > 2 or abs(mm(s.page_height) - 297) > 2):
                self.add(ERR, C, "§4.2", f"Секція {si + 1}: формат сторінки {mm(s.page_width)}×{mm(s.page_height)} мм, потрібно А4 210×297 мм (книжкова).")
            got = dict(left=mm(s.left_margin), right=mm(s.right_margin), top=mm(s.top_margin), bottom=mm(s.bottom_margin))
            bad = [f"{k}: {got[k]} мм (треба {v})" for k, v in CFG["margins_mm"].items()
                   if got[k] is None or abs(got[k] - v) > CFG["margin_tol_mm"]]
            if bad:
                names = dict(left="ліве", right="праве", top="верхнє", bottom="нижнє")
                bad = [names[x.split(':')[0]] + x[x.index(':'):] for x in bad]
                self.add(ERR, C, "§4.3", f"Секція {si + 1} (основний текст): неправильні поля — " + "; ".join(bad) + ".")
            hx = s.header._element.xml if s.header is not None else ""
            fx = s.footer._element.xml if s.footer is not None else ""
            hdr_page = "PAGE" in hx
            ftr_page = "PAGE" in fx
            if ftr_page and not hdr_page:
                self.add(ERR, C, "§4.7", f"Секція {si + 1}: номер сторінки внизу — має бути у правому верхньому куті.")
            elif not hdr_page and not s.header.is_linked_to_previous:
                self.add(ERR, C, "§4.7", f"Секція {si + 1}: не знайдено номера сторінки у верхньому колонтитулі.")
            elif not hdr_page and si == body_secs[0]:
                self.add(ERR, C, "§4.7", f"Секція {si + 1}: не знайдено номера сторінки у верхньому колонтитулі.")
            if hdr_page:
                jcs = re.findall(r'<w:jc w:val="(\w+)"', hx)
                if jcs and not any(j in ("right", "end") for j in jcs):
                    self.add(ERR, C, "§4.7", f"Секція {si + 1}: номер сторінки не вирівняно праворуч (зараз: {jcs[0]}).")
            pg = s._sectPr.find(W("pgNumType"))
            if pg is not None and pg.get(W("start")) == "1" and si > 0:
                self.add(WARN, C, "§4.7", f"Секція {si + 1}: нумерацію перезапущено з 1. Нумерація має бути наскрізною — титул, завдання і зміст входять до загального рахунку.")
        # номер не ставиться на завданні та змісті (§4.7): якщо зміст у тій самій секції, що й ВСТУП, і там є номер — він видно
        toc_b = next((b for b in self.blocks if b.role == "heading" and b.meta["h"][0] == "toc"), None)
        body_b = next((b for b in self.blocks if b.zone == "body"), None)
        if toc_b is not None and body_b is not None and toc_b.sec == body_b.sec and toc_b.sec < len(secs):
            sec_ = secs[toc_b.sec]
            hx = sec_.header._element.xml or ""
            first_in_sec = next((b for b in self.blocks if b.sec == toc_b.sec and b.kind == "p" and b.text), None)
            hidden = sec_.different_first_page_header_footer and first_in_sec is toc_b   # зміст — перша сторінка секції, номер прихований
            if "PAGE" in hx and not hidden:
                self.add(ERR, C, "§4.7", "Номер сторінки видно на змісті (і, ймовірно, на другій сторінці завдання): титул, завдання і зміст рахуються, але номер на них не ставиться. Вставте «Розрив розділу (з наступної сторінки)» перед ВСТУПОМ, вимкніть «Як у попередньому розділі» і приберіть номер з першого розділу.", toc_b)
        if secs and not secs[0].different_first_page_header_footer and "PAGE" in (secs[0].header._element.xml or ""):
            self.add(ERR, C, "§4.7", "На титульному аркуші відображається номер сторінки (увімкніть «Особливий колонтитул для першої сторінки»).")
        try:
            app = self.doc.part.package.part_related_by(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties")
            m = re.search(rb"<Pages>(\d+)</Pages>", app.blob)
            if m:
                self.pages = int(m.group(1))
        except Exception:
            self.pages = None

    # ---- структура
    def check_structure(self):
        C = "Структура пояснювальної записки"
        heads = [b for b in self.blocks if b.role == "heading"]
        front_text = " ".join(b.text for b in self.blocks if b.zone == "front").upper()
        front_nospace = front_text.replace(" ", "")
        if "ПОЯСНЮВАЛЬНАЗАПИСКА" not in front_nospace:
            self.add(ERR, C, "§4.6, 4.8", "Не знайдено титульного аркуша («Пояснювальна записка до курсової роботи»).")
        if "ЗАВДАННЯ" not in front_nospace:
            self.add(ERR, C, "§4.6, 4.9", "Не знайдено завдання на курсову роботу перед змістом.")
        if "ЗАСВІДЧУЮ" not in front_nospace:
            self.add(WARN, C, "Дод. (титул)", "На титульному аркуші немає рядка «Засвідчую, що у цій курсовій роботі немає запозичень… Здобувач освіти ____» (є у зразку титульного аркуша методички).")
        order_keys = []
        for b in heads:
            h = b.meta["h"]
            k = {"toc": "ЗМІСТ", "sec": "РОЗДІЛ", "refs": "ДЖЕРЕЛА", "app": "ДОДАТОК"}.get(h[0])
            if h[0] == "major":
                k = "СКОРОЧЕННЯ" if h[3].upper().startswith("ПЕРЕЛІК") else h[3].upper()
            if k and (not order_keys or order_keys[-1] != k):
                order_keys.append(k)
        need = ["ЗМІСТ", "ВСТУП", "РОЗДІЛ", "ВИСНОВКИ", "ДЖЕРЕЛА"]
        for n in need:
            if n not in order_keys:
                names = dict(ДЖЕРЕЛА="«Список використаних джерел»", РОЗДІЛ="розділи основної частини")
                self.add(ERR, C, "§4.6", f"Відсутній обов'язковий елемент: {names.get(n, '«' + n.capitalize() + '»')}.")
        ref_order = ["ЗМІСТ", "СКОРОЧЕННЯ", "ВСТУП", "РОЗДІЛ", "ВИСНОВКИ", "ДЖЕРЕЛА", "ДОДАТОК"]
        seq = [k for k in order_keys if k in ref_order]
        pos = [ref_order.index(k) for k in seq]
        if pos != sorted(pos):
            self.add(ERR, C, "§4.6", "Порушено порядок структурних елементів. Зараз: " + " → ".join(seq) +
                     ". Має бути: титул → завдання → зміст → (перелік скорочень) → вступ → розділи → висновки → список джерел → додатки.")
        secs = [b.meta["h"][3].upper().strip(" .") for b in heads if b.meta["h"][0] == "sec"]
        missing = [s for s in RECOMMENDED_SECTIONS if not any(s in x or x in s for x in secs if x)]
        if missing:
            self.add(WARN, C, "§6", "Немає розділів рекомендованої структури: " + ", ".join(missing) + ".")
        if getattr(self, "pages", None):
            self.info_pages = self.pages

    # ---- заголовки
    def check_headings(self):
        C = "Заголовки, розділи, нумерація"
        cur_sec = None
        sec_no_seen = []
        last = {}          # prefix → last child number
        subs_per_sec = defaultdict(set)
        roman_flag = False
        for i, b in enumerate(self.blocks):
            if b.role != "heading":
                continue
            h = b.meta["h"]
            runs = self.run_props(b)
            al = self.S.align(b.el)
            text = b.full
            sname = self.S.style_name(b.el).lower()
            uses_style = "heading" in sname or "заголов" in sname or self.S.p_attr(b.el, "outlineLvl", "val") is not None
            if h[0] in ("major", "refs", "sec", "app", "toc"):
                label = text
                if text != text.upper():
                    self.add(ERR, C, "§4.13", f"Заголовок «{label}» має бути ВЕЛИКИМИ ЛІТЕРАМИ.", b)
                if not self.all_bold(runs):
                    self.add(ERR, C, "§4.13", f"Заголовок «{label}» має бути жирним.", b)
                if al != "center":
                    self.add(ERR, C, "§4.13", f"Заголовок «{label}» має бути вирівняний по центру (зараз: {al}).", b)
                if h[0] == "sec" and re.match(r"\s*РОЗДІЛ\s+\w+\.\s", text):
                    self.add(WARN, C, "[Д] ДСТУ 3008", f"Після номера розділу крапка не ставиться: «{re.sub(r'(РОЗДІЛ\s+\w+)\.', r'\1', text)[:45]}».", b, mass=True)
                if abs(self.S.first_indent_cm(b.el)) > 0.1 or abs(self.S.left_indent_cm(b.el)) > 0.1:
                    self.add(WARN, C, "§4.13", f"Заголовок «{label}» по центру не повинен мати абзацного відступу (зміщує центр).", b, mass=True)
                if text.rstrip().endswith("."):
                    self.add(ERR, C, "§4.13", f"Крапка в кінці заголовка «{label}».", b)
                if h[0] != "toc" and not self.new_page_before(i) and self._empties_before(i) < 2:
                    rule = "§4.12, 4.22–4.24" if h[0] in ("major", "refs", "app") else "[Д] ДСТУ 3008"
                    sev = ERR if h[0] in ("major", "refs", "app") else WARN
                    self.add(sev, C, rule, f"«{label}» має починатися з нової сторінки (розрив сторінки перед заголовком).", b)
                if h[0] in ("major", "refs", "sec") and not self.blank_after(i):
                    self.add(WARN, C, "§4.15", f"Після заголовка «{label}» має бути один порожній рядок.", b)
                if not uses_style and h[0] in ("major", "refs", "sec"):
                    self.add(WARN, C, "[Д] стилі", f"Заголовок «{label}» оформлено звичайним текстом, а не стилем «Заголовок 1» — автоматичний зміст його не побачить.", b, mass=True)
            if h[0] == "sec":
                num = h[2]
                if not num.isdigit():
                    roman_flag = True
                    rom = dict(I=1, II=2, III=3, IV=4, V=5, VI=6, VII=7, VIII=8, IX=9, X=10)
                    num_i = rom.get(num.upper(), 0)
                else:
                    num_i = int(num)
                exp = (sec_no_seen[-1] + 1) if sec_no_seen else 1
                if num_i != exp:
                    self.add(ERR, C, "§4.13", f"Порушено нумерацію розділів: «{text}» — очікувався розділ {exp}.", b)
                sec_no_seen.append(num_i)
                cur_sec = num_i
                last = {}
                if not h[3]:
                    self.add(ERR, C, "§4.13", f"Розділ {num} не має назви.", b)
            elif h[0] == "sub":
                num = h[2]
                parts = [int(x) for x in num.split(".")]
                depth = len(parts)
                if cur_sec is None:
                    self.add(WARN, C, "§4.13", f"Підрозділ «{text[:60]}» стоїть поза розділом.", b)
                elif parts[0] != cur_sec:
                    self.add(ERR, C, "§4.13", f"Номер «{num}» не відповідає розділу {cur_sec}.", b)
                parent = ".".join(map(str, parts[:-1]))
                exp = last.get(parent, 0) + 1
                if parts[-1] != exp:
                    self.add(ERR, C, "§4.13", f"Пропуск або повтор у нумерації: «{num}», очікувалось {parent}.{exp}.", b)
                last[parent] = parts[-1]
                for k in list(last):
                    if k.startswith(num + ".") or (k.count(".") >= depth and k.startswith(num)):
                        del last[k]
                subs_per_sec[parent].add(parts[-1])
                if depth > CFG["max_heading_depth"]:
                    self.add(WARN, C, "[Д] глибина", f"Надто глибока нумерація «{num}» (більше 3 рівнів). Краще оформити як абзац з виділенням або перелік.", b)
                if len(h) > 4 and h[4] == ".":
                    self.add(WARN, C, "[Д] ДСТУ 3008", f"Після номера «{num}.» не ставиться крапка: «{num} {h[3][:40]}».", b)
                title = h[3]
                if title.rstrip().endswith("."):
                    self.add(ERR, C, "§4.13", f"Крапка в кінці заголовка «{text[:60]}».", b)
                if title.upper() == title and re.search(f"[{CYR}]", title):
                    self.add(ERR, C, "§4.13", f"Заголовок підрозділу/пункту пишеться малими літерами (крім першої): «{text[:60]}».", b)
                elif title and title[0].islower():
                    self.add(ERR, C, "§4.13", f"Заголовок має починатися з великої літери: «{text[:60]}».", b)
                if al == "center":
                    self.add(ERR, C, "§4.13", f"Заголовок підрозділу/пункту друкується з абзацного відступу, не по центру: «{text[:60]}».", b)
                fi, li = self.S.first_indent_cm(b.el), self.S.left_indent_cm(b.el)
                ind = fi + li if fi >= 0 else li + fi
                if abs(ind - CFG["first_indent_cm"]) > CFG["indent_tol_cm"] + 0.05:
                    self.add(WARN, C, "§4.13, 4.18", f"Заголовок «{text[:50]}» має починатися з абзацного відступу 1,25 см (зараз {ind:.2f} см).", b, mass=True)
                if depth == 2 and not self.all_bold(runs):
                    self.add(ERR, C, "§4.13", f"Заголовок підрозділу має бути жирним: «{text[:60]}».", b)
                if depth == 3 and not self.blank_after(i):
                    self.add(WARN, C, "[Д]", f"Після заголовка пункту «{text[:50]}» має бути один порожній рядок (як після підрозділу).", b)
                if depth <= 2 and not self.blank_after(i):
                    self.add(WARN, C, "§4.16", f"Після заголовка підрозділу «{text[:50]}» має бути один порожній рядок.", b)
                if not uses_style:
                    self.add(WARN, C, "[Д] стилі", f"«{text[:50]}» оформлено звичайним текстом, а не стилем заголовка (Заголовок {depth}) — не потрапить в автозміст.", b, mass=True)
                if not self.S.p_flag(b.el, "keepNext"):
                    self.add(WARN, C, "§4.15", f"Заголовок «{text[:50]}» без «не відривати від наступного» — може опинитися внизу сторінки.", b, mass=True)
            elif h[0] == "app":
                pass
            # заголовок, стилізований як Heading, але не розпізнаний
        for b in self.blocks:
            if b.kind == "p" and b.role not in ("heading", "toc_entry", "front", "empty") and b.zone in ("body", "app"):
                sname = self.S.style_name(b.el).lower()
                if re.match(r"(heading|заголовок)\s*[1-4]$", sname) and b.text:
                    self.add(WARN, C, "§4.13", f"Абзац зі стилем заголовка, але без номера/неправильного вигляду: «{b.text[:60]}».", b)
        if roman_flag:
            self.add(WARN, C, "[Д] нумерація", "Розділи пронумеровані римськими цифрами (РОЗДІЛ I, II…), а підрозділи, рисунки й таблиці — арабськими (1.1, рис. 2.1). Використовуйте арабські: «РОЗДІЛ 1 ЗАГАЛЬНИЙ РОЗДІЛ».")
        for parent, kids in subs_per_sec.items():
            if len(kids) == 1 and parent.count(".") == 0:
                self.add(WARN, C, "[Д] ДСТУ 3008", f"У розділі {parent} лише один підрозділ ({parent}.1) — або додайте ще, або не виділяйте підрозділ.")

    # ---- зміст
    def check_toc(self):
        C = "Зміст"
        entries = [b for b in self.blocks if b.role == "toc_entry"]
        toc_head = next((b for b in self.blocks if b.role == "heading" and b.meta["h"][0] == "toc"), None)
        if not toc_head:
            return
        has_field = any((el.text or "").strip().upper().startswith("TOC") for el in self.doc.element.body.iter(W("instrText"))) \
            or any(el.get(W("instr"), "").strip().upper().startswith("TOC") for el in self.doc.element.body.iter(W("fldSimple")))
        if not has_field:
            self.add(WARN, C, "[Д]", "Зміст набрано вручну. Рекомендовано автоматичний зміст (Посилання → Зміст) — тоді назви і номери сторінок завжди збігаються з текстом.", toc_head)
        base = lambda s: norm(s).strip(" .…").lower().replace("’", "'").replace("ʼ", "'")
        clean = lambda s: base(re.sub(r"[\s.…·]*\d+\s*$", "", norm(s)))       # пункт змісту: без номера сторінки
        toc = [clean(e.full) for e in entries]
        heads = []
        for b in self.blocks:
            if b.role == "heading" and b.meta["h"][0] != "toc" and b.zone != "front":
                h = b.meta["h"]
                if h[0] == "sub" and len(h[2].split(".")) > 3:
                    continue
                full = b.full
                if h[0] == "app" and not h[3]:
                    nx = self.next_nonempty(b.idx)
                    if nx is not None and nx.kind == "p" and nx.text and len(nx.text) < 150:
                        full = full + " " + nx.text
                heads.append((base(full), b))                                    # заголовок: цифри в кінці — частина назви
                if full != b.full:
                    heads.append((base(b.full), b))
        hs = {h for h, _ in heads}
        ts = set(toc)
        seen_b, missing = set(), []
        for h, b in heads:
            if b.idx in seen_b:
                continue
            alts = [x for x, y in heads if y is b]
            seen_b.add(b.idx)
            if not any(a in ts for a in alts):
                missing.append(b)
        extra = [e for e, c in zip(entries, toc) if c not in hs]
        for b in missing[:25]:
            self.add(ERR, C, "§4.10", f"Заголовок відсутній у змісті або назва відрізняється: «{b.full[:70]}».", b)
        for e in extra[:25]:
            self.add(ERR, C, "§4.10", f"У змісті є пункт, якого немає в тексті (або назва інша): «{e.full[:70]}».", e)
        if len(missing) > 25 or len(extra) > 25:
            self.add(ERR, C, "§4.10", f"Зміст суттєво не відповідає тексту ({len(missing)} заголовків не в змісті, {len(extra)} зайвих пунктів). Оновіть зміст.")
        for e in entries:
            if not re.search(r"\d+\s*$", e.full):
                self.add(ERR, C, "§4.10", f"Пункт змісту без номера сторінки: «{e.full[:60]}».", e)

    # ---- основний текст
    def check_body_text(self):
        C = "Основний текст (шрифт, інтервал, відступ)"
        for b in self.blocks:
            if b.role not in ("text",) or b.zone not in ("body", "app"):
                continue
            runs = self.run_props(b)
            if not runs:
                continue
            font = self.dominant(runs, "font")
            size = self.dominant(runs, "size")
            if font and font.lower() != CFG["body_font"].lower():
                self.add(ERR, C, "§4.3", f"Шрифт {font}, потрібно Times New Roman.", b, mass=True)
            if size and abs(size - CFG["body_size"]) > 0.1:
                self.add(ERR, C, "§4.3", f"Кегль {size:g} пт, потрібно 14 пт.", b, mass=True)
            ls, rule = self.S.line_spacing(b.el)
            if rule != "auto" or abs(ls - CFG["body_line"]) > 0.06:
                self.add(ERR, C, "§4.3", f"Міжрядковий інтервал {ls}{' пт' if rule != 'auto' else ''}, потрібно 1,5.", b, mass=True)
            fi = self.S.first_indent_cm(b.el)
            if abs(fi - CFG["first_indent_cm"]) > CFG["indent_tol_cm"]:
                self.add(ERR, C, "§4.18", f"Абзацний відступ {fi:.2f} см, потрібно 1,25 см.", b, mass=True)
            li = self.S.left_indent_cm(b.el)
            if abs(li) > 0.1:
                self.add(WARN, C, "§4.18", f"Відступ зліва {li:.2f} см у звичайному абзаці (текст зміщено від поля).", b, mass=True)
            al = self.S.align(b.el)
            if CFG["body_justify"] and al != "both":
                self.add(ERR, C, "вимога ЦК", f"Текст вирівняно «{al}» — потрібно по ширині.", b, mass=True)
            if self.all_bold(runs) and len(b.text) > 60:
                self.add(ERR, C, "§4.3", "Основний текст набрано жирним (виділення допускається лише для заголовків).", b, mass=True)
            if all(r["i"] for r in runs) and len(b.text) > 60:
                self.add(ERR, C, "§4.3", "Основний текст набрано курсивом.", b, mass=True)
            sa, sb = self.S.space_after_pt(b.el), self.S.space_before_pt(b.el)
            if sa > 0 or sb > 0:
                self.add(WARN, C, "[Д]", f"Інтервал перед/після абзацу {sb:g}/{sa:g} пт — в основному тексті має бути 0.", b, mass=True)

    # ---- переліки
    def check_lists(self):
        C = "Переліки"
        groups, cur = [], []
        for b in self.blocks:
            if b.role == "list" and b.zone in ("body", "app"):
                cur.append(b)
            elif b.role == "empty" and cur:
                continue
            else:
                if cur:
                    groups.append(cur); cur = []
        if cur:
            groups.append(cur)
        for g in groups:
            first = g[0]
            m1 = re.match(r"^\s*(\d+)[).]\s", (first.label or "") + " ") or (None if first.label else re.match(r"^\s*(\d+)[).]\s", first.text))
            if m1 and int(m1.group(1)) > 1:
                self.add(WARN, C, "§4.14", f"Новий перелік починається з «{m1.group(1)})» — нумерація продовжилась з попереднього переліку. Правий клік на першому пункті → «Почати нумерацію з 1».", first)
            fmt, lt = self.S.numbering.info(first.meta.get("numpr")) if first.meta.get("numpr") else (None, None)
            manual = re.match(r"^\s*([–\-•·▪●]|[a-zа-я]\)|\d+\))\s", first.text)
            marker = (lt or "") if fmt else (manual.group(1) if manual else "")
            if fmt == "bullet" or (manual and manual.group(1) in "–-•·▪●"):
                if marker not in ("\u2013", "-", "\u2014", "\uf02d", "\uf0be"):
                    shown = {"\uf0b7": "\u2022", "\u00b7": "\u2022", "o": "\u25cb", "\uf0a7": "\u25aa", "\uf0d8": "\u27a2", "\uf076": "\u2756", "\uf0fc": "\u2713"}.get(marker, marker)
                    self.add(ERR, C, "§4.14", f"Маркер переліку «{shown}» — переліки позначаються тире «–».", first)
                items = [x.text for x in g if x.role == "list"]
                if items and items[0] and items[0][0].isupper() and not re.match(r"^[A-Z]{2,}", items[0]):
                    self.add(WARN, C, "§4.14", "Пункти переліку з тире починаються з малої літери.", first)
                bad_end = [t for t in items[:-1] if not t.rstrip().endswith((";", ":"))]
                if bad_end:
                    self.add(WARN, C, "§4.14", "Пункти переліку (крім останнього) закінчуються крапкою з комою «;».", first)
                if items and not items[-1].rstrip().endswith("."):
                    self.add(WARN, C, "§4.14", "Останній пункт переліку закінчується крапкою.", g[-1])
            elif fmt == "decimal" and lt and lt.endswith(".") and "%2" not in lt:
                self.add(WARN, C, "§4.14", f"Нумерація переліку «1.» — за методичкою використовують «а)», «1)», «–». Для складних пунктів: «а) …», для вкладених: «1) …».", first)
            if first.meta.get("numpr"):
                lv = self.S.numbering.lvl(*first.meta["numpr"])
                suff = lv.find(W("suff")) if lv is not None else None
                if suff is None or suff.get(W("val")) == "tab":
                    self.add(WARN, C, "[Д] переліки", "Великий відступ між номером (маркером) і текстом: після номера стоїть табуляція. Виправлення: правий клік на номері → «Настроїти відступи списку» → «Символ після номера: пробіл».", first)
            elif re.match(r"^\s*([–\-•·]|\d+[.)])\t", p_text(first.el)):
                self.add(WARN, C, "[Д] переліки", "Великий відступ між номером (маркером) і текстом: після нього табуляція — поставте один пробіл.", first)
            prev = self.prev_nonempty(first.idx)
            if prev is not None and prev.kind == "p" and prev.role == "text" and not prev.text.rstrip().endswith(":"):
                self.add(WARN, C, "§4.14", "Фраза перед переліком має закінчуватися двокрапкою.", prev)

    # ---- рисунки
    def check_figures(self):
        C = "Рисунки та підписи"
        cur_sec, cur_app = None, None
        seen = {}
        last_by = defaultdict(int)
        figs = []
        for i, b in enumerate(self.blocks):
            if b.role == "heading":
                h = b.meta["h"]
                if h[0] == "sec":
                    cur_sec = h[2] if h[2].isdigit() else str(dict(I=1, II=2, III=3, IV=4, V=5, VI=6).get(h[2].upper(), h[2]))
                    cur_app = None
                elif h[0] == "app":
                    cur_app = h[2]
            if b.role == "image" and b.zone in ("body", "app"):
                if b.text and len(b.text) > 20:
                    self.add(WARN, C, "§4.25", "Рисунок вставлено в рядок з текстом — розміщуйте рисунок окремим абзацом.", b)
                if self.S.align(b.el) != "center":
                    self.add(ERR, C, "§4.25", "Рисунок має бути по центру.", b)
                if abs(self.S.first_indent_cm(b.el)) > 0.1:
                    self.add(WARN, C, "§4.25", "Абзац з рисунком має абзацний відступ — рисунок зміщено від центру (поставте відступ 0).", b)
                # де стоїть підпис: під рисунком (норма), над ним, чи його немає
                cap_re = re.compile(r"(?i)^(рисунок|рис\.)\s*[0-9А-ЯA-Z]")
                toks = self._tokens(b.el)
                prev = self.prev_nonempty(i)
                if prev is not None and prev.kind == "p" and not prev.meta.get("img"):
                    psegs = self._segments(prev.el)
                    if psegs and cap_re.match(psegs[-1]):
                        toks = [("T", psegs[-1])] + toks
                nxt = self.next_nonempty(i)
                if nxt is not None and nxt.kind == "p" and not nxt.meta.get("img"):
                    nsegs = self._segments(nxt.el)
                    if nsegs and cap_re.match(nsegs[0]):
                        toks = toks + [("T", nsegs[0])]
                elif nxt is not None and nxt.role == "fig_caption":
                    toks = toks + [("T", nxt.text)]
                above = below = missing = 0
                for k, (kind, val) in enumerate(toks):
                    if kind != "IMG":
                        continue
                    before = next((v for kk, v in reversed(toks[:k]) if kk == "T" or kk == "IMG"), None)
                    after = next((v for kk, v in toks[k + 1:] if kk == "T" or kk == "IMG"), None)
                    if after and cap_re.match(after):
                        below += 1
                    elif before and cap_re.match(before):
                        above += 1
                    elif after is None and nxt is not None and nxt.role == "image":
                        pass     # кілька зображень одного рисунка
                    else:
                        missing += 1
                # підпис усередині абзацу з рисунком — теж враховуємо в нумерації
                for kind_, val in self._tokens(b.el):
                    mm_ = re.match(rf"(?i)^(?:рисунок|рис\.)\s*([0-9]+|[{UP}])\.(\d+)", val or "") if kind_ == "T" else None
                    if mm_:
                        key_ = f"{mm_.group(1)}.{mm_.group(2)}"
                        if key_ not in seen:
                            seen[key_] = b
                            last_by[mm_.group(1)] = max(last_by[mm_.group(1)], int(mm_.group(2)))
                            figs.append((key_, b))
                if above:
                    self.add(ERR, C, "§4.25", "Підпис стоїть над рисунком — за §4.25 підпис розміщується під рисунком, по центру.", b)
                if missing:
                    self.add(ERR, C, "§4.25", "Рисунок без підпису («Рисунок X.Y – Назва» під рисунком).", b)
                if not self.blank_before(i):
                    self.add(WARN, C, "§4.17", "Перед рисунком має бути порожній рядок.", b, mass=True)
            if b.role == "fig_caption" and b.zone in ("body", "app"):
                t = b.text
                m3 = re.match(rf"^(Рисунок|рисунок|Рис\.?|рис\.?)\s*([0-9]+|[{UP}])\.(\d+)\.(\d+)", t)
                if m3:
                    self.add(ERR, C, "§4.25", f"«{t[:40]}» — рисунки нумеруються в межах розділу: «Рисунок {m3.group(2)}.N», без номера підрозділу.", b)
                    t = re.sub(r"^(\S+\s*[0-9А-ЯA-Z]+\.)\d+\.(\d+)", r"\g<1>\2", t)
                m = re.match(rf"^(Рисунок|рисунок|Рис\.?|рис\.?)\s*([0-9]+|[{UP}])\.(\d+)(\.?)\s*([–—\-:.]?)\s*(.*)$", t)
                if not m:
                    self.add(ERR, C, "§4.25", f"Неправильний формат підпису: «{t[:60]}». Має бути «Рисунок 2.1 – Назва».", b)
                    continue
                word, sec, n, dot, sep, title = m.groups()
                extra = re.match(r"^(\d+)\s*[–—\-]\s*(.*)$", title or "")
                if extra:
                    self.add(ERR, C, "§4.25", f"Зайвий номер у підписі «{t[:45]}» — має бути «Рисунок {sec}.{n} – {extra.group(2)[:30]}» (нумерація в межах розділу).", b)
                    title = extra.group(2)
                if word != "Рисунок":
                    self.add(ERR, C, "§4.25", f"У підписі пишеться повне слово «Рисунок», а не «{word}».", b)
                if sep != "–" and sep != "—":
                    self.add(ERR, C, "§4.25", f"Між номером і назвою має бути тире «–» з пробілами: «Рисунок {sec}.{n} – {title[:30]}».", b)
                elif not re.search(rf"\d\s[–—]\s\S", t):
                    self.add(WARN, C, "§4.25", "Тире в підписі має бути відокремлене пробілами з обох боків.", b)
                if not title:
                    self.add(ERR, C, "§4.25", "Підпис рисунка без назви.", b)
                if t.rstrip().endswith("."):
                    self.add(ERR, C, "§4.25", f"Крапка в кінці підпису рисунка: «{t[:60]}».", b)
                expected_sec = cur_app if b.zone == "app" and cur_app else cur_sec
                if expected_sec and sec != str(expected_sec):
                    self.add(ERR, C, "§4.25", f"«Рисунок {sec}.{n}» стоїть у розділі {expected_sec} — номер має бути {expected_sec}.N.", b)
                key = f"{sec}.{n}"
                if key in seen:
                    self.add(ERR, C, "§4.25", f"Повторний номер рисунка {key}.", b)
                elif int(n) != last_by[sec] + 1:
                    self.add(ERR, C, "§4.25", f"Порушено послідовність: рисунок {key} після {sec}.{last_by[sec]}.", b)
                seen[key] = b
                last_by[sec] = max(last_by[sec], int(n))
                figs.append((key, b))
                if self.S.align(b.el) != "center":
                    self.add(ERR, C, "§4.25", "Підпис рисунка — по центру.", b)
                if abs(self.S.first_indent_cm(b.el)) > 0.1:
                    self.add(WARN, C, "§4.25", "Підпис рисунка по центру не повинен мати абзацного відступу.", b)
                runs = self.run_props(b)
                if runs and self.all_bold(runs):
                    self.add(WARN, C, "[Д]", "Підпис рисунка не виділяється жирним.", b)
                if not self.blank_after(i):
                    self.add(WARN, C, "§4.17", "Після підпису рисунка має бути порожній рядок.", b, mass=True)
        self._check_refs_in_text(figs, r"(?:рис\.|рисун\w*)", "рисунок", "рис.", C, "§4.25")

    def _check_refs_in_text(self, items, word_re, name, abbr, C, rule):
        text_blocks = [b for b in self.blocks if b.kind == "p" and b.role in ("text", "list") and b.zone in ("body", "app")]
        mentions = defaultdict(list)
        pat = re.compile(word_re + r"\s*((?:[0-9]+|[" + UP + r"])\.\d+(?:\.\d+)?(?:\s*[–\-,і та]+\s*(?:[0-9]+|[" + UP + r"])?\.?\d+)*)", re.I)
        for b in text_blocks:
            for m in pat.finditer(b.text):
                grp = m.group(1)
                grp = re.sub(r"((?:[0-9]+|[" + UP + r"]))\.\d+\.(\d+)", r"\1.\2", grp)
                nums = re.findall(r"((?:[0-9]+|[" + UP + r"])\.\d+)", grp)
                rng = re.match(r"((?:[0-9]+|[" + UP + r"]))\.(\d+)\s*[–\-]\s*(?:[0-9]+|[" + UP + r"])?\.?(\d+)$", grp)
                if rng:
                    s_, a, z = rng.group(1), int(rng.group(2)), int(rng.group(3))
                    nums = [f"{s_}.{k}" for k in range(a, z + 1)]
                for n in nums:
                    mentions[n].append(b.idx)
        for key, b in items:
            if key not in mentions:
                self.add(ERR, C, rule, f"На {name} {key} немає посилання в тексті (напр., «… показано на {abbr} {key}»).", b)
            elif min(mentions[key]) > b.idx:
                self.add(WARN, C, rule, f"Перше посилання на {name} {key} стоїть після самого об'єкта — розміщуйте об'єкт після першої згадки.", b)

    # ---- таблиці
    def check_tables(self):
        C = "Таблиці"
        cur_sec, cur_app = None, None
        seen, last_by, tabs = {}, defaultdict(int), []
        for i, b in enumerate(self.blocks):
            if b.role == "heading":
                h = b.meta["h"]
                if h[0] == "sec":
                    cur_sec = h[2] if h[2].isdigit() else str(dict(I=1, II=2, III=3, IV=4, V=5, VI=6).get(h[2].upper(), h[2]))
                    cur_app = None
                elif h[0] == "app":
                    cur_app = h[2]
            if b.kind != "t" or b.zone not in ("body", "app"):
                continue
            prev = self.prev_nonempty(i)
            glued_cap = False
            if prev is not None and prev.kind == "p" and prev.role != "tbl_caption":
                psegs = self._segments(prev.el)
                glued_cap = bool(psegs) and bool(re.match(r"(?i)^(таблиця|табл\.|продовження таблиці)", psegs[-1]))
            # порожній рядок між назвою і таблицею: порожній абзац або Shift+Enter у кінці назви
            if prev is not None and prev.kind == "p" and (prev.role == "tbl_caption" or glued_cap):
                gap = any(self.blocks[j].kind == "p" and not self.blocks[j].text for j in range(prev.idx + 1, i))
                last = [x for x in prev.el.iter() if x.tag in (W("t"), W("br"))]
                trailing_br = bool(last) and last[-1].tag == W("br")
                if gap or trailing_br:
                    self.add(WARN, C, "§4.21", "Між назвою таблиці і таблицею порожній рядок (зайвий Enter або Shift+Enter) — назва стоїть безпосередньо над таблицею.", prev)
            if glued_cap:
                pass    # назва є, але приклеєна до тексту — про це окреме зауваження
            elif prev is None or prev.role != "tbl_caption":
                self.add(ERR, C, "§4.21", "Таблиця без назви над нею («Таблиця X.Y – Назва»).", prev if prev is not None and prev.kind == "p" else None)
            else:
                t = prev.text
                if re.match(r"(?i)^продовження таблиці", t):
                    pass
                else:
                    m3 = re.match(rf"^(Таблиця|таблиця|Табл\.?)\s*([0-9]+|[{UP}])\.(\d+)\.(\d+)", t)
                    if m3:
                        self.add(ERR, C, "§4.21", f"«{t[:40]}» — таблиці нумеруються в межах розділу: «Таблиця {m3.group(2)}.N», без номера підрозділу.", prev)
                        t = re.sub(r"^(\S+\s*[0-9А-ЯA-Z]+\.)\d+\.(\d+)", r"\g<1>\2", t)
                    m = re.match(rf"^(Таблиця|таблиця|Табл\.?)\s*([0-9]+|[{UP}])\.(\d+)(\.?)\s*([–—\-:.]?)\s*(.*)$", t)
                    if not m:
                        self.add(ERR, C, "§4.21", f"Неправильний формат назви таблиці: «{t[:60]}». Має бути «Таблиця 2.1 – Назва».", prev)
                    else:
                        word, sec, n, dot, sep, title = m.groups()
                        extra = re.match(r"^(\d+)\s*[–—\-]\s*(.*)$", title or "")
                        if extra:
                            self.add(ERR, C, "§4.21", f"Зайвий номер у назві «{t[:45]}» — має бути «Таблиця {sec}.{n} – {extra.group(2)[:30]}».", prev)
                            title = extra.group(2)
                        if word != "Таблиця":
                            self.add(ERR, C, "§4.21", f"Пишеться повне слово «Таблиця», а не «{word}».", prev)
                        if sep not in ("–", "—"):
                            self.add(ERR, C, "§4.21", f"Назва таблиці пишеться через тире після номера: «Таблиця {sec}.{n} – {title[:30]}».", prev)
                        if t.rstrip().endswith("."):
                            self.add(ERR, C, "§4.21", "Крапка в кінці назви таблиці.", prev)
                        if title and title[0].islower():
                            self.add(ERR, C, "§4.21", "Назва таблиці пишеться з великої літери.", prev)
                        expected_sec = cur_app if b.zone == "app" and cur_app else cur_sec
                        if expected_sec and sec != str(expected_sec):
                            self.add(ERR, C, "§4.21", f"«Таблиця {sec}.{n}» стоїть у розділі {expected_sec}.", prev)
                        key = f"{sec}.{n}"
                        if key in seen:
                            self.add(ERR, C, "§4.21", f"Повторний номер таблиці {key}.", prev)
                        elif int(n) != last_by[sec] + 1:
                            self.add(ERR, C, "§4.21", f"Порушено послідовність: таблиця {key} після {sec}.{last_by[sec]}.", prev)
                        seen[key] = prev
                        last_by[sec] = max(last_by[sec], int(n))
                        tabs.append((key, prev))
                    al = self.S.align(prev.el)
                    ind = self.S.first_indent_cm(prev.el) + self.S.left_indent_cm(prev.el)
                    if al not in ("left", "both") or abs(ind) > 0.1:
                        now = {"left": "по лівому краю", "both": "по ширині", "center": "по центру", "right": "праворуч"}.get(al, al)
                        self.add(ERR, C, "§4.21", f"Назва таблиці — по лівому краю таблиці, без абзацного відступу (зараз: {now}, відступ {ind:.2f} см).", prev)
                    if not self.blank_before(prev.idx):
                        self.add(WARN, C, "§4.17", "Перед назвою таблиці має бути порожній рядок.", prev, mass=True)
            # вміст таблиці
            sizes, lss = defaultdict(int), defaultdict(int)
            bad_al, bad_ind, n_cells = 0, 0, 0
            for p_el in b.el.iter(W("p")):
                t = p_text(p_el)
                if not t.strip():
                    continue
                n_cells += 1
                if CFG.get("table_cell_align") and self.S.align(p_el) != CFG["table_cell_align"]:
                    bad_al += 1
                if abs(self.S.first_indent_cm(p_el)) > 0.1:
                    bad_ind += 1
                for r in p_el.iter(W("r")):
                    tt = "".join(x.text or "" for x in r.iter(W("t")))
                    if tt.strip():
                        sizes[self.S.r_size(r, p_el)] += len(tt)
                ls, rule = self.S.line_spacing(p_el)
                lss[(ls, rule)] += 1
            anchor = prev if prev is not None and prev.kind == "p" else None
            if sizes:
                sz = max(sizes.items(), key=lambda x: x[1])[0]
                if abs(sz - CFG["table_size"]) > 0.1:
                    self.add(ERR, C, "§4.3", f"Текст у таблиці {sz:g} пт, потрібно 12 пт.", anchor)
            if lss:
                (ls, rule) = max(lss.items(), key=lambda x: x[1])[0]
                if rule != "auto" or abs(ls - CFG["table_line"]) > 0.06:
                    self.add(ERR, C, "§4.3", f"Міжрядковий інтервал у таблиці {ls}, потрібно 1,0.", anchor)
            if bad_ind:
                self.add(ERR, C, "§4.18, 4.21", f"У клітинках таблиці абзацний відступ ({bad_ind} з {n_cells}) — у таблиці відступ 0.", anchor)
            if bad_al:
                self.add(ERR, C, "вимога ЦК", f"Текст у клітинках таблиці не по центру ({bad_al} з {n_cells}) — вирівнюйте вміст таблиці по центру.", anchor)
            # таблиця переходить на наступну сторінку (Word зберігає позначку розриву всередині рядка)
            rows = b.el.findall(W("tr"))
            split_at = next((k for k, r in enumerate(rows) if k > 0 and any(True for _ in r.iter(W("lastRenderedPageBreak")))), None)
            if split_at is not None:
                nm = re.match(r"(?i)^(?:таблиця|табл\.)\s*([0-9А-ЯA-Z]+\.\d+(?:\.\d+)?)", prev.text) if prev is not None and prev.kind == "p" else None
                num = nm.group(1) if nm else "X.Y"
                self.add(ERR, C, "§4.21", f"Таблиця переходить на наступну сторінку (з {split_at + 1}-го рядка), а продовження не позначене. Розділіть таблицю в місці переходу і над другою частиною напишіть «Продовження таблиці {num}» (по лівому краю); рядок заголовків повторіть.", anchor)
            nxt = self.blocks[i + 1] if i + 1 < len(self.blocks) else None
            lead_br = False
            if nxt is not None and nxt.kind == "p":
                first = next((x for x in nxt.el.iter() if x.tag in (W("t"), W("br"))), None)
                lead_br = first is not None and first.tag == W("br")
            if nxt is not None and nxt.kind == "p" and nxt.text and self.S.space_before_pt(nxt.el) < 12 and not lead_br:
                self.add(WARN, C, "§4.17", "Після таблиці має бути порожній рядок.", nxt, mass=True)
            # повтор шапки при перенесенні
            if len(rows) > 12 and split_at is None:
                trpr = rows[0].find(W("trPr"))
                if trpr is None or trpr.find(W("tblHeader")) is None:
                    self.add(WARN, C, "§4.21", "Велика таблиця: увімкніть «Повторювати рядок заголовка» і над продовженням пишіть «Продовження таблиці X.Y».", anchor)
        self._check_refs_in_text(tabs, r"(?:табл\.|таблиц\w*)", "таблицю", "табл.", C, "§4.21")

    # ---- код
    def check_code(self):
        C = "Лістинги коду"
        blocks, cur = [], []
        for b in self.blocks:
            if b.role == "code":
                cur.append(b)
            elif b.role == "empty" and cur:
                cur.append(b)
            else:
                if cur:
                    while cur and cur[-1].role == "empty":
                        cur.pop()
                    blocks.append(cur); cur = []
        if cur:
            blocks.append(cur)
        has_app_code = any(g[0].zone == "app" for g in blocks)
        body_code = [g for g in blocks if g[0].zone == "body"]
        if body_code and not has_app_code:
            self.add(ERR, C, "§4.24, 4.26", "Повний лістинг програмного коду не винесено в додатки (у тексті є фрагменти коду, а в додатках коду немає).")
        last_by, seen_any_caption = defaultdict(int), False
        for g in blocks:
            code = [x for x in g if x.role == "code"]
            first = code[0]
            fonts, sizes, issues = defaultdict(int), defaultdict(int), set()
            for x in code:
                for r in self.run_props(x):
                    fonts[r["font"]] += len(r["t"]); sizes[r["size"]] += len(r["t"])
                ls, rule = self.S.line_spacing(x.el)
                if (rule == "auto" and ls > 1.06) or (rule != "auto" and ls > 14):
                    issues.add(f"інтервал {ls}")
                if abs(self.S.first_indent_cm(x.el)) > 0.1:
                    issues.add("абзацний відступ")
                if self.S.align(x.el) in ("center", "right"):
                    issues.add("вирівнювання не по лівому краю")
            font = max(fonts.items(), key=lambda z: z[1])[0] if fonts else ""
            size = max(sizes.items(), key=lambda z: z[1])[0] if sizes else 0
            where = "у додатку" if first.zone == "app" else "в тексті"
            if font.lower() not in CFG["mono_fonts"]:
                self.add(ERR, C, "§4.26", f"Код {where} набрано шрифтом {font} — потрібен моноширинний (Courier New / Consolas).", first)
            if not (CFG["code_sizes"][0] <= size <= CFG["code_sizes"][1]):
                self.add(ERR, C, "§4.26", f"Кегль коду {size:g} пт — потрібно 10–12 пт.", first)
            for s in sorted(issues):
                msg = {"абзацний відступ": "У рядках коду є абзацний відступ 1,25 — для коду відступ 0 (відступи робляться пробілами в самому коді)."}.get(s)
                if s.startswith("інтервал"):
                    msg = f"Міжрядковий інтервал коду {s.split()[-1]} — потрібен одинарний (1,0)."
                if s.startswith("вирівнювання"):
                    msg = "Код вирівнюється по лівому краю."
                self.add(ERR, C, "§4.26", msg, first)
            # втрачені відступи
            lines = [x.text for x in code]
            raw = [p_text(x.el) for x in code]
            if len(lines) >= 6 and any(l.rstrip().endswith(("{", ">", "(")) for l in lines) \
                    and not any(re.match(r"^[ \t\u00a0]+\S", r) for r in raw):
                self.add(ERR, C, "§4.26, 3.3", "У лістингу втрачено відступи (вкладеність коду не видно). Вставляйте код зі збереженням відступів (Вставити → «Зберегти лише текст» у моноширинний стиль).", first)
            # порожні абзаци між рядками коду
            empties = sum(1 for x in g if x.role == "empty")
            if empties > len(code) * 0.4 and len(code) > 4:
                self.add(WARN, C, "§4.26", "Між рядками коду порожні абзаци через рядок — код «розтягнутий». Приберіть зайві порожні рядки.", first)
            if first.zone == "body" and len(code) > CFG["max_code_lines_in_body"]:
                self.add(WARN, C, "§6 (розд. 3), 4.26", f"Фрагмент коду в тексті має {len(code)} рядків — у тексті наводяться лише ключові фрагменти (до ~{CFG['max_code_lines_in_body']} рядків), решта — у додатку.", first)
            last = code[-1]
            nb = self.blocks[last.idx + 1] if last.idx + 1 < len(self.blocks) else None
            if first.zone == "body" and nb is not None and nb.kind == "p" and nb.text and nb.role == "text":
                self.add(WARN, C, "[Д] лістинги", "Після фрагмента коду одразу йде текст — відокремте код порожнім рядком зверху (над назвою лістингу) і знизу, як рисунки й таблиці (§4.17).", first, mass=True)
            prev = self.prev_nonempty(first.idx)
            if CFG["require_listing_caption"]:
                if prev is None or prev.role != "lst_caption":
                    if first.zone == "body":
                        self.add(WARN, C, "[Д] лістинги", "Фрагмент коду без назви. Рекомендовано над кодом: «Лістинг 3.1 – Збереження запису в базу даних» (нумерація в межах розділу, посилання в тексті «лістинг 3.1»).", first, mass=True)
                else:
                    seen_any_caption = True
                    m = re.match(rf"^Лістинг\s+([0-9]+|[{UP}])\.(\d+)\s+[–—]\s+\S", prev.text)
                    if not m:
                        self.add(WARN, C, "[Д] лістинги", f"Формат назви лістингу: «Лістинг 3.1 – Назва» (зараз: «{prev.text[:50]}»).", prev)
            if prev is not None and prev.role == "list" and first.zone == "body":
                self.add(WARN, C, "§4.26", "Код вставлено всередину нумерованого переліку — нумерація «ламається». Оформлюйте код окремим блоком після тексту.", first)

    # ---- формули
    def check_formulas(self):
        C = "Формули"
        for i, b in enumerate(self.blocks):
            if b.role == "formula" and b.zone in ("body", "app"):
                t = b.text
                if self.S.align(b.el) not in ("center",) and not re.search(r"\(\d+(\.\d+)?\)\s*$", t):
                    self.add(WARN, C, "§4.19", "Формула має бути по центру з номером у круглих дужках праворуч, напр. (2.1).", b)
                elif not re.search(r"\(\d+(\.\d+)?\)\s*$", t):
                    self.add(WARN, C, "§4.19", "Формула без номера в круглих дужках праворуч.", b)
            if b.kind == "p" and b.role == "text" and re.match(r"^де\s*:", b.text):
                self.add(ERR, C, "§4.20", "Пояснення під формулою починається словом «де» без двокрапки.", b)

    # ---- правила тексту
    def check_text_rules(self):
        C = "Мова і знаки в тексті"
        emoji = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF\U0001F000-\U0001F2FF\u2B50\u2B06\uFE0F]")
        mixed = re.compile(rf"\b(?=\w*[{CYR}])(?=\w*[A-Za-z])[\w]+\b")
        for b in self.blocks:
            if b.kind != "p" or b.zone not in ("body", "refs", "app") or b.role in ("code", "formula", "toc_entry", "empty", "image"):
                continue
            t = b.text
            for w in mixed.findall(t):
                if re.search(r"\d", w):
                    continue
                self.add(ERR, C, "§4.1", f"Змішані латинські й кириличні літери в слові «{w}» (перевірте розкладку).", b)
            if emoji.search(t):
                self.add(ERR, C, "§4.3, 4.4", "Емодзі/піктограми в тексті недопустимі.", b)
            if b.role in ("text", "list"):
                if re.search(r"(?<![<>=!\-])\s(>|<|=|≠|≤|≥)\s(?![>=])", t):
                    self.add(WARN, C, "§4.5", "Математичні знаки (>, <, =, ≠) у тексті — пишіть словами («більше», «дорівнює»…).", b, mass=True)
                if re.search(r"(?<![\d\s])\s*%|(?<!\d)\s%", t) or re.search(r"№(?!\s*\d)", t):
                    self.add(WARN, C, "§4.5", "Знаки «%» чи «№» без числового значення — пишіть словами.", b)
                if re.search(r"(^|\s)[-–]\d", t):
                    self.add(WARN, C, "§4.5", "Перед від'ємним значенням у тексті пишеться слово «мінус».", b)
                if re.search(rf"[{CYR}\w,)]\s-\s[{CYR}\w(«]", t):
                    self.add(WARN, C, "[Д] типографіка", "Дефіс «-» замість тире «–» між словами.", b, mass=True)
                if '"' in t or "“" in t or "”" in t:
                    self.add(WARN, C, "[Д] типографіка", "Лапки \"…\" або “…” — в українському тексті використовуються «…».", b, mass=True)
            runs = self.run_props(b)
            col = [r for r in runs if r["color"] not in (None, "auto", "000000") and not r["link"]]
            if col:
                self.add(ERR, C, "§4.3", f"Кольоровий текст («{col[0]['t'][:30]}») — весь текст має бути чорним.", b, mass=True)
            if any(r["hlt"] for r in runs):
                self.add(ERR, C, "§4.3", "Виділення кольором/заливкою в тексті.", b, mass=True)
            lnk = [r for r in runs if r["link"] and (r["color"] not in (None, "auto", "000000") or r["u"])]
            if lnk:
                self.add(WARN, C, "§4.3", "Гіперпосилання синім/підкресленим — зробіть чорним без підкреслення (робота друкується).", b, mass=True)

        # посилання на джерела: пунктуація [Д ДСТУ 8302]
        CR = "Список використаних джерел"
        for b in self.blocks:
            if b.kind != "p" or b.zone != "body" or b.role not in ("text", "list"):
                continue
            t = b.text
            if re.search(r"[.!?]\s*\[\d[^\]]*\]", t):
                self.add(WARN, CR, "[Д] ДСТУ 8302", "Посилання на джерело стоїть після крапки («… розробку. [2]») — ставте його перед крапкою: «… розробку [2].»", b)
            if re.search(r"\]\s*\[\d", t):
                self.add(WARN, CR, "[Д] ДСТУ 8302", "Кілька посилань підряд «[2] [3]» — об'єднайте в одні дужки через крапку з комою: «[2; 3]».", b)
            if re.search(r"\[\d+,\s*\d+\]", t):
                self.add(WARN, CR, "[Д] ДСТУ 8302", "«[4, 5]» читається як «джерело 4, сторінка 5». Кілька джерел розділяйте крапкою з комою «[4; 5]», сторінку позначайте «[4, с. 5]».", b)
            if re.search(r"[;,:]\s*\[\d[^\]]*\]\s*[;.]|\.\s*\[\d[^\]]*\]\s*\.", t):
                self.add(WARN, CR, "[Д] ДСТУ 8302", "Подвійний розділовий знак навколо посилання («…; [7];», «…. [6].») — залиште один знак після посилання.", b)
        # тире в назвах рисунків/таблиць/лістингів — однакове «–» (§4.21, 4.25)
        CC = "Рисунки, таблиці, лістинги: назви"
        for b in self.blocks:
            if b.kind == "p" and b.role in ("fig_caption", "tbl_caption", "lst_caption"):
                m = re.match(r"\s*(Рисунок|Таблиця|Лістинг|Продовження таблиці)\s+[\dА-Я.]+\s*([—-])\s", b.text)
                if m:
                    self.add(WARN, CC, "§4.21, 4.25", f"У назві «{b.text[:40]}» між номером і назвою стоїть «{m.group(2)}» — використовуйте коротке тире «–», як у зразку методички і в інших назвах.", b, mass=True)

    # ---- джерела
    def check_references(self):
        C = "Список використаних джерел"
        head = next((b for b in self.blocks if b.role == "heading" and b.meta["h"][0] == "refs"), None)
        if head is None:
            return
        name = head.full.upper()
        if name not in ("СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ", "ПЕРЕЛІК ДЖЕРЕЛ ПОСИЛАННЯ"):
            self.add(ERR, C, "§4.6, 4.23", f"Назва «{head.full}» — має бути «СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ».", head)
        elif name == "ПЕРЕЛІК ДЖЕРЕЛ ПОСИЛАННЯ":
            self.add(WARN, C, "§4.6, 4.23", "Розділ названо «ПЕРЕЛІК ДЖЕРЕЛ ПОСИЛАННЯ»; у вимогах до структури (§4.6, 4.10, 4.23) — «СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ».", head)
        entries = [b for b in self.blocks if b.zone == "refs" and b.kind == "p" and b.role in ("ref", "list", "text") and b.text]
        n = len(entries)
        if n < CFG["min_sources"]:
            self.add(WARN, C, "[Д]", f"У списку {n} джерел — рекомендовано не менше {CFG['min_sources']} (документація, підручники, статті).", head)
        numbered = all(e.meta.get("numpr") or re.match(r"^\d+\.?\s", e.text) for e in entries)
        if entries and not numbered:
            self.add(ERR, C, "§4.23", "Джерела в списку мають бути пронумеровані арабськими цифрами.", head)
        wiki = 0
        for e in entries:
            t = e.text
            if re.search(r"(?i)електронний\s*\w*\s*ресурс|режим\s+доступу|\[online\]|\[electronic resource\]", t):
                self.add(ERR, C, "§4.23 ДСТУ 8302", "Застарілий формат (ГОСТ 7.1): «[Електронний ресурс]. – Режим доступу:». За ДСТУ 8302:2015: «Назва. URL: https://… (дата звернення: 01.12.2025).»", e, mass=True)
            urls = re.findall(r"https?://\S+|www\.\S+", t)
            if urls and not re.search(r"URL\s*:", t):
                self.add(ERR, C, "§4.23 ДСТУ 8302", "Перед адресою потрібно «URL:».", e, mass=True)
            if urls and not re.search(r"(?i)дата звернення|accessed", t):
                self.add(ERR, C, "§4.23 ДСТУ 8302", "Для електронного джерела не вказано «(дата звернення: дд.мм.рррр)».", e, mass=True)
            if re.search(r"\.\s[–—]\s", t):
                self.add(WARN, C, "§4.23 ДСТУ 8302", "Розділювач «. –» між елементами опису — за ДСТУ 8302:2015 використовується крапка «.».", e, mass=True)
            if not t.rstrip().endswith("."):
                self.add(WARN, C, "§4.23 ДСТУ 8302", "Бібліографічний опис закінчується крапкою.", e, mass=True)
            if "wikipedia" in t.lower():
                wiki += 1
            body = re.sub(r"^\d+\.?\s*", "", t)
            authors_lead = re.match(rf"^((?:[{UP}][\w'’ʼ\-]+,? (?:[{UP}]\. ?){{1,2}}[{UP}]?\.?,?\s*)+)", body)
            n_auth = len(re.findall(rf"[{UP}][\w'’ʼ\-]+,? (?:[{UP}]\. ?){{1,2}}", authors_lead.group(1))) if authors_lead else 0
            if n_auth >= 4:
                self.add(ERR, C, "§4.23 ДСТУ 8302", f"{n_auth} авторів: за ДСТУ 8302 опис починається з назви, а автори — після косої риски: «Назва : навч. посіб. / І. Б. Прізвище, … . Місто : Видавництво, рік. 000 с.»", e)
            if not urls:
                if not re.search(r"\.\s+[А-ЯҐЄІЇA-Z][\w\-’']+\s:\s[^,]{2,80},\s*\d{4}", body):
                    self.add(ERR, C, "§4.23 ДСТУ 8302", "Немає вихідних даних видання: «Місто : Видавництво, рік.» (пробіли навколо двокрапки).", e)
                if not re.search(r"\d+\s*с\.|\d+\s*p\.", body) and not re.search(r"(?i)(с|c)\.\s*\d+", body):
                    self.add(ERR, C, "§4.23 ДСТУ 8302", "Немає кількості сторінок (для книги — «250 с.», для статті — «С. 12–18.»).", e)
            elif re.match(r"^[^.:]{2,60}:\s[^.]+\.\s*URL", body):
                self.add(WARN, C, "§4.23 ДСТУ 8302", "Назва вебсторінки й сайту через двокрапку. За ДСТУ 8302: «Назва сторінки. Назва сайту. URL: …».", e, mass=True)
            if not urls and not re.search(r"\d{4}", t):
                self.add(WARN, C, "§4.23 ДСТУ 8302", "Немає року видання/публікації.", e)
        if wiki and wiki >= max(2, n // 3):
            self.add(WARN, C, "[Д]", f"{wiki} з {n} джерел — Вікіпедія. Посилайтеся на першоджерела: офіційну документацію, підручники, стандарти.", head)
        # посилання в тексті
        cited, order = defaultdict(list), []
        for b in self.blocks:
            if b.kind != "p" or b.zone not in ("body", "app") or b.role in ("code", "toc_entry"):
                continue
            for m in re.finditer(r"\[([^\[\]]{1,40})\]", b.text):
                inner = m.group(1)
                if not re.match(r"^\s*\d", inner):
                    continue
                main = re.split(r",\s*(?:с\.|c\.|p\.|pp\.|стор)", inner)[0]
                for part in re.split(r"[;,]", main):
                    part = part.strip()
                    rg = re.match(r"^(\d+)\s*[–\-]\s*(\d+)$", part)
                    if rg:
                        for k in range(int(rg.group(1)), int(rg.group(2)) + 1):
                            cited[k].append(b); order.append(k)
                    elif part.isdigit():
                        cited[int(part)].append(b); order.append(int(part))
        if n and not cited:
            self.add(ERR, C, "§4.23", "У тексті немає жодного посилання на джерела у квадратних дужках, напр. [3] або [3, с. 25].", head)
        else:
            for k in sorted(cited):
                if k < 1 or k > n:
                    self.add(ERR, C, "§4.23", f"Посилання [{k}] — джерела з таким номером у списку немає.", cited[k][0])
            uncited = [i for i in range(1, n + 1) if i not in cited]
            if uncited and cited:
                self.add(ERR, C, "§4.23", "Джерела без посилань у тексті (список має містити лише ті, на які є посилання): " + ", ".join(map(str, uncited)) + ".", head)
            first_seen = list(OrderedDict.fromkeys(order))
            if cited and first_seen != sorted(first_seen):
                self.add(WARN, C, "[Д] ДСТУ 3008", "Джерела рекомендовано нумерувати в порядку першого посилання в тексті.", head)

    # ---- додатки
    def check_appendices(self):
        C = "Додатки"
        apps = [b for b in self.blocks if b.role == "heading" and b.meta["h"][0] == "app"]
        letters = []
        for b in apps:
            L = b.meta["h"][2]
            letters.append(L)
            if L not in APPENDIX_LETTERS:
                self.add(ERR, C, "§4.24 ДСТУ 3008", f"Літера «{L}» не використовується для додатків (не вживають Ґ, Є, З, І, Ї, Й, О, Ч, Ь).", b)
            title = b.meta["h"][3]
            if not title:
                nx = self.next_nonempty(b.idx)
                if nx is None or nx.role in ("code", "image") or nx.kind == "t":
                    self.add(ERR, C, "§4.24", f"Додаток {L} без назви (під «ДОДАТОК {L}» по центру — назва додатка).", b)
        exp = [l for l in APPENDIX_LETTERS[: len(letters)]]
        if letters and letters != exp:
            self.add(ERR, C, "§4.24", "Послідовність літер додатків: " + ", ".join(letters) + " — має бути " + ", ".join(exp) + ".")
        body_txt = " ".join(b.text for b in self.blocks if b.kind == "p" and b.zone == "body")
        for L in letters:
            if not re.search(rf"(?i)додат\w*\s+{L}\b", body_txt):
                self.add(WARN, C, "§4.24", f"У тексті немає посилання на додаток {L} (напр., «повний лістинг наведено в додатку {L}»).",
                         next(b for b in apps if b.meta["h"][2] == L))

    # ================================================================ ВИВІД
    def _groups(self):
        """Ділить зауваження: systemic (повторюються), refs (опис джерел), local (поодинокі)."""
        groups = OrderedDict()
        for x in self.issues:
            groups.setdefault((x["sev"], x["rule"], _tmpl(x["msg"])), []).append(x)
        systemic, refs, local = [], [], []
        for k, xs in groups.items():
            is_ref_entry = all(x["block"] is not None and x["block"].zone == "refs" and x["block"].role != "heading" for x in xs)
            if is_ref_entry:
                refs.extend(xs)
            elif len(xs) >= CFG["systemic_min"] and _style_fixable(xs[0]["msg"]) and all(x["block"] is not None for x in xs):
                systemic.append(xs)
            else:
                local.extend(xs)
        systemic.sort(key=lambda xs: (xs[0]["sev"] != ERR, -len(xs)))
        return systemic, refs, local

    def _short_where(self, b):
        if b.kind == "p" and b.role == "image" and not b.text:
            nx = self.next_nonempty(b.idx)
            cap = nx.text if nx is not None and nx.kind == "p" and nx.text else ""
            return "рисунок над «" + cap[:35] + "…»" if cap else "рисунок"
        t = (b.full if b.kind == "p" else "таблиця")
        segs = self._segments(b.el) if b.kind == "p" else []
        return "«" + (segs[0] if segs else t)[:45] + "…»"

    def _ref_lines(self, refs):
        """Однакові зауваження до різних джерел — одним рядком з переліком номерів."""
        by = OrderedDict()
        for x in refs:
            by.setdefault((x["sev"], x["msg"]), []).append(self._ref_no(x["block"]))
        out = []
        for (sev, msg), nos in by.items():
            nums = sorted({int(n) for n in nos if n.isdigit()})
            parts, k = [], 0
            while k < len(nums):
                j = k
                while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
                    j += 1
                parts.append(f"{nums[k]}–{nums[j]}" if j - k >= 2 else ", ".join(map(str, nums[k:j + 1])))
                k = j + 1
            label = ("джерела " if len(nums) > 1 else "джерело ") + ", ".join(parts) if nums else "джерело ?"
            out.append((sev, msg, label))
        return out

    def _ref_no(self, b):
        m = re.match(r"^(\d+)", b.full)
        return m.group(1) if m else "?"

    def summary(self):
        """Структурований результат для вебсторінки / журналу."""
        systemic, refs, local = self._groups()
        errs = sum(1 for x in self.issues if x["sev"] == ERR)
        by = OrderedDict()
        for sev, msg, label in self._ref_lines(refs):
            by.setdefault(label, []).append({"sev": sev, "msg": msg})
        return {
            "errors": errs,
            "warnings": len(self.issues) - errs,
            "systemic": [{"sev": xs[0]["sev"], "rule": xs[0]["rule"], "msg": _generic(xs[0]["msg"]), "count": len(xs),
                          "where": [self.where(y["block"]) for y in xs[:5]]} for xs in systemic],
            "refs": [{"no": k, "items": v} for k, v in by.items()],
            "local": [{"cat": x["cat"], "sev": x["sev"], "rule": x["rule"], "msg": x["msg"],
                       "where": self.where(x["block"]) if x["block"] is not None else ""}
                      for x in sorted(local, key=lambda z: z["sev"] != ERR)],
        }

    def report(self, src_name):
        out = []
        errs = sum(1 for x in self.issues if x["sev"] == ERR)
        warns = sum(1 for x in self.issues if x["sev"] == WARN)
        out.append(f"# Перевірка оформлення: {src_name}\n")
        out.append(f"**Помилок:** {errs} · **Зауважень:** {warns}\n")
        out.append("ПОМИЛКА — порушення методичних вказівок або вимоги ЦК. ЗАУВАЖЕННЯ — рекомендація [Д] (ДСТУ 3008:2015/8302:2015, усталена практика).\n")
        systemic, refs, local = self._groups()
        if systemic:
            out.append("\n## Систематичні порушення (повторюються по роботі)\n")
            for xs in systemic:
                x = xs[0]
                out.append(f"- **{x['sev']}** ({x['rule']}) {_generic(x['msg'])} — **{len(xs)} випадк.**")
                locs = [self.where(y["block"]) for y in xs]
                for l in locs[:5]:
                    out.append(f"  - {l}")
                if len(locs) > 5:
                    out.append(f"  - … ще {len(locs) - 5}")
        if refs:
            out.append("\n## Опис джерел за ДСТУ 8302:2015 (по номерах)\n")
            for sev, msg, label in self._ref_lines(refs):
                out.append(f"- **{sev}** {msg} — **{label}**")
        bycat = OrderedDict()
        for x in local:
            bycat.setdefault(x["cat"], []).append(x)
        for cat, items in bycat.items():
            out.append(f"\n## {cat}\n")
            for x in sorted(items, key=lambda z: z["sev"] != ERR):
                out.append(f"- **{x['sev']}** ({x['rule']}) {x['msg']}")
                if x["block"] is not None:
                    out.append(f"  - {self.where(x['block'])}")
        if not self.issues:
            out.append("\nАвтоматичних зауважень немає. Залишається ручна перевірка (див. чекліст у скілі).\n")
        return "\n".join(out) + "\n"

    def annotate(self, out_path, author="Перевірка оформлення"):
        systemic, refs, local = self._groups()
        if CFG.get("all_comments"):
            local = local + [x for xs in systemic for x in xs]
            systemic = []
        n = 0

        def comment(block, lines):
            nonlocal n
            if block is None or block.kind != "p":
                return
            runs = block.para.runs or [block.para.add_run("")]
            try:
                self.doc.add_comment(runs, text="\n".join(lines), author=author, initials="ПО")
                n += 1
            except Exception as e:  # noqa
                print("comment fail:", e, file=sys.stderr)

        anchor = next((b for b in self.blocks if b.role == "heading" and b.zone == "body"), None) \
            or next((b for b in self.blocks if b.kind == "p" and b.text), None)
        if systemic and anchor is not None:
            lines = ["СИСТЕМАТИЧНІ ПОРУШЕННЯ — повторюються по роботі, окремо в тексті не позначені. "
                     "Більшість виправляється один раз у стилі («Звичайний», «Заголовок 1/2»).", ""]
            for xs in systemic:
                x = xs[0]
                k = 2
                where = ", ".join(self._short_where(y["block"]) for y in xs[:k]) + (f" та ще {len(xs) - k}" if len(xs) > k else "")
                lines.append(f"• {x['sev']} ({x['rule']}): {_generic(x['msg'])} [{len(xs)}; напр.: {where}]")
            comment(anchor, lines)
        if refs:
            head = next((b for b in self.blocks if b.role == "heading" and b.meta["h"][0] == "refs"), refs[0]["block"])
            lines = ["ОПИС ДЖЕРЕЛ ЗА ДСТУ 8302:2015:"]
            for sev, msg, label in self._ref_lines(refs):
                lines.append(f"• {sev}: {msg} — {label}")
            local = [x for x in local if not (x["block"] is not None and x["block"].idx == head.idx)] + \
                [x for x in local if x["block"] is not None and x["block"].idx == head.idx]
            head_local = [x for x in local if x["block"] is not None and x["block"].idx == head.idx]
            local = [x for x in local if x not in head_local]
            lines += [""] + [f"{x['sev']} ({x['rule']}): {x['msg']}" for x in head_local]
            comment(head, lines)
        per_block = OrderedDict()
        for x in local:
            if x["block"] is not None:
                per_block.setdefault(x["block"].idx, []).append(x)
        for idx, xs in per_block.items():
            comment(self.blocks[idx], [f"{x['sev']} ({x['rule']}): {x['msg']}" for x in sorted(xs, key=lambda z: z["sev"] != ERR)])
        self.doc.save(out_path)
        return n


def _style_fixable(msg):
    """Порушення, які виправляються один раз у стилі, — для них досить кількох прикладів місць."""
    return bool(re.search(r"^(Шрифт |Кегль |Міжрядковий інтервал \d|Текст вирівняно|Абзацний відступ \d|Відступ зліва|Інтервал перед/після)|стилем|не відривати|по центру не повинен", msg))


def _generic(msg):
    """Прибирає конкретну назву з повідомлення для загального списку."""
    m = re.sub(r"^(Заголовок |Назва )?«[^»]*(«[^»]*»[^»]*)*»\s*[—–-]?\s*", lambda z: "Заголовки " if z.group(1) == "Заголовок " else ("Назви " if z.group(1) else ""), msg, count=1)
    for a_, b_ in (("його не побачить", "їх не побачить"), ("може опинитися", "можуть опинитися"),
                   ("не потрапить", "не потраплять"), ("має починатися", "мають починатися"),
                   ("не є окремим абзацом", "не є окремими абзацами"), ("приклеєний", "приклеєні"),
                   ("приклеєна", "приклеєні"), ("Зробіть окремим абзацом", "Зробіть окремими абзацами"),
                   ("оформіть окремим абзацом", "оформіть окремими абзацами"), ("Абзац з одного рядка ", "Абзаци з одного рядка ")):
        m = m.replace(a_, b_)
    special = [
        (r"Зайвий номер у підписі", "Зайвий номер у підписах рисунків («Рисунок 2.1 – 1 – …») — має бути «Рисунок 2.1 – Назва», нумерація в межах розділу."),
        (r"нумерація має бути в межах розділу", "Підписи без номера розділу — має бути «Рисунок 4.1 – Назва», «Таблиця 1.1 – Назва», «Лістинг 3.1 – Назва»."),
        (r"російське слово", "«Листинг» — російське слово; українською «Лістинг»."),
        (r"між номером і назвою тире", "У підписах між номером і назвою — тире «–» з пробілами."),
        (r"стилем заголовка \(Заголовок", "Підзаголовки оформлено звичайним текстом, а не стилями «Заголовок 2/3» — не потраплять в автозміст."),
        (r"по центру не повинен", "Заголовки по центру не повинні мати абзацного відступу (зміщує центр)."),
        (r"порожні рядки — має бути один", "Після заголовків по 2 і більше порожніх рядки — має бути рівно один (§4.15, 4.16)."),
        (r"порожніх рядків замість розриву сторінки", "Розділи починаються не з розриву сторінки, а з кількох порожніх рядків — ставте розрив сторінки (Ctrl+Enter) без порожніх рядків над заголовком."),
        (r"Після заголовка пункту", "Після заголовків пунктів (2.1.1 тощо) немає порожнього рядка — має бути один, як після підрозділу."),
        (r"порожні рядки — достатньо одного", "Перед заголовками підрозділів по 2 і більше порожніх рядки — достатньо одного."),
        (r"Речення-посилання окремим абзацом", "Речення-посилання («… наведено на рис. 2.1») окремим абзацом — приєднайте до попереднього абзацу."),
        (r"Абзац з одного рядка", "Абзаци з одного рядка — об'єднайте із сусідніми або розгорніть думку."),
        (r"не є окремим абзацом \(приклеєна", "Підписи рисунків/таблиць/лістингів не є окремими абзацами (приклеєні через Shift+Enter або стоять в одному абзаці з рисунком) — оформіть окремими абзацами."),
    ]
    for pat, rep in special:
        if re.search(pat, msg):
            return rep
    m = re.sub(r"\(зараз [^)]*\)", "", m)
    m = re.sub(r"\(«[^»]*»\)\s*", "", m)
    return m[0].upper() + m[1:] if m else m


def _tmpl(msg):
    t = msg
    while re.search(r"«[^«»]*»", t):
        t = re.sub(r"«[^«»]*»", "Q", t)
    t = re.sub(r"\(зараз [^)]*\)", "", t)
    return re.sub(r"\d+([.,]\d+)*", "N", t)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--report", default=None, help="шлях до звіту .md")
    ap.add_argument("--annotate", default=None, help="шлях для копії .docx з коментарями")
    ap.add_argument("--debug", action="store_true", help="вивести класифікацію абзаців")
    ap.add_argument("--all-comments", action="store_true", help="позначати коментарем кожен абзац, навіть систематичні порушення")
    a = ap.parse_args()
    if a.all_comments:
        CFG["all_comments"] = True
    ch = Checker(a.docx).run()
    if a.debug:
        for b in ch.blocks:
            print(b.idx, b.zone, b.role, (b.full or "")[:80])
    rep = ch.report(a.docx.split("/")[-1])
    if a.report:
        open(a.report, "w", encoding="utf8").write(rep)
    else:
        print(rep)
    if a.annotate:
        n = ch.annotate(a.annotate)
        print(f"Коментарів додано: {n} → {a.annotate}", file=sys.stderr)
    errs = sum(1 for x in ch.issues if x["sev"] == ERR)
    print(f"ПОМИЛОК: {errs}, ЗАУВАЖЕНЬ: {len(ch.issues) - errs}", file=sys.stderr)


if __name__ == "__main__":
    main()
