import re
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

OMML_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

_OMML_SYMBOLS = {
    r"\pi": "π",
    r"\times": "×",
    r"\div": "÷",
    r"\pm": "±",
    r"\mp": "∓",
    r"\cdot": "·",
    r"\sum": "∑",
    r"\prod": "∏",
    r"\int": "∫",
    r"\theta": "θ",
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\delta": "δ",
    r"\Delta": "Δ",
    r"\sigma": "σ",
    r"\mu": "μ",
    r"\lambda": "λ",
    r"\omega": "ω",
    r"\phi": "φ",
    r"\rho": "ρ",
    r"\tau": "τ",
    r"\angle": "∠",
    r"\triangle": "△",
    r"\perp": "⊥",
    r"\parallel": "∥",
    r"\cong": "≅",
    r"\sim": "∼",
    r"\leq": "≤",
    r"\le": "≤",
    r"\geq": "≥",
    r"\ge": "≥",
    r"\neq": "≠",
    r"\ne": "≠",
    r"\approx": "≈",
    r"\infty": "∞",
    r"\degree": "°",
    r"\circ": "°",
    r"\therefore": "∴",
    r"\because": "∵",
    r"\in": "∈",
    r"\notin": "∉",
    r"\subset": "⊂",
    r"\cup": "∪",
    r"\cap": "∩",
    r"\emptyset": "∅",
    r"\to": "→",
    r"\rightarrow": "→",
    r"\leftarrow": "←",
    r"\Rightarrow": "⇒",
    r"\Leftrightarrow": "⇔",
}


def _xml_esc(txt: str) -> str:
    return (
        txt.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _omml_run(txt: str, normal_text: bool = False) -> str:
    if not txt:
        return ""
    if normal_text:
        return (
            f'<m:r><m:rPr><m:nor/></m:rPr>'
            f'<m:t xml:space="preserve">{_xml_esc(txt)}</m:t></m:r>'
        )
    return f'<m:r><m:t xml:space="preserve">{_xml_esc(txt)}</m:t></m:r>'


class _LatexToOmmlParser:
    """যেকোনো LaTeX গাণিতিক সূত্রকে Microsoft Word-এর নেটিভ OMML XML-এ রূপান্তর করে।"""

    def __init__(self, s: str):
        self.s = s.strip()
        self.pos = 0
        self.n = len(self.s)

    def _skip_ws(self):
        while self.pos < self.n and self.s[self.pos].isspace():
            self.pos += 1

    def _read_braced_str(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        if self.s[self.pos] != "{":
            ch = self.s[self.pos]
            self.pos += 1
            return ch
        depth = 0
        out = []
        while self.pos < self.n:
            ch = self.s[self.pos]
            self.pos += 1
            if ch == "{":
                depth += 1
                if depth > 1:
                    out.append(ch)
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    return "".join(out)
                out.append(ch)
            else:
                out.append(ch)
        return "".join(out)

    def _parse_group(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        if self.s[self.pos] == "{":
            inner = self._read_braced_str()
            return _LatexToOmmlParser(inner).parse()
        return self._parse_atom()

    def _parse_atom(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        ch = self.s[self.pos]

        if ch == "\\":
            self.pos += 1
            if self.pos >= self.n:
                return ""
            if not self.s[self.pos].isalpha():
                sym = self.s[self.pos]
                self.pos += 1
                if sym in (",", ";", ":", "!"):
                    return _omml_run(" ") if sym != "!" else ""
                return _omml_run(sym)

            start = self.pos
            while self.pos < self.n and self.s[self.pos].isalpha():
                self.pos += 1
            cmd = "\\" + self.s[start:self.pos]

            if cmd in (r"\left", r"\right"):
                self._skip_ws()
                if self.pos < self.n:
                    delim = self.s[self.pos]
                    self.pos += 1
                    if delim == ".":
                        return ""
                    if delim == "\\" and self.pos < self.n and self.s[self.pos] in "{}":
                        delim = self.s[self.pos]
                        self.pos += 1
                    return _omml_run(delim)
                return ""

            if cmd in (r"\frac", r"\dfrac", r"\tfrac"):
                num_omml = self._parse_group()
                den_omml = self._parse_group()
                return f"<m:f><m:num>{num_omml}</m:num><m:den>{den_omml}</m:den></m:f>"

            if cmd == r"\sqrt":
                self._skip_ws()
                deg_omml = ""
                if self.pos < self.n and self.s[self.pos] == "[":
                    self.pos += 1
                    deg_buf = []
                    while self.pos < self.n and self.s[self.pos] != "]":
                        deg_buf.append(self.s[self.pos])
                        self.pos += 1
                    if self.pos < self.n and self.s[self.pos] == "]":
                        self.pos += 1
                    deg_omml = _LatexToOmmlParser("".join(deg_buf)).parse()
                rad_omml = self._parse_group()
                if deg_omml:
                    return f"<m:rad><m:deg>{deg_omml}</m:deg><m:e>{rad_omml}</m:e></m:rad>"
                return (
                    '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                    f"<m:deg/><m:e>{rad_omml}</m:e></m:rad>"
                )

            if cmd in (r"\overline", r"\bar"):
                base_omml = self._parse_group()
                return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{base_omml}</m:e></m:bar>'

            if cmd in (r"\vec", r"\hat"):
                accent_ch = "⃗" if cmd == r"\vec" else "̂"
                base_omml = self._parse_group()
                return f'<m:acc><m:accPr><m:chr m:val="{accent_ch}"/></m:accPr><m:e>{base_omml}</m:e></m:acc>'

            if cmd in (r"\text", r"\mathrm", r"\mathbf", r"\mathit", r"\operatorname"):
                txt_inner = self._read_braced_str()
                return _omml_run(txt_inner, normal_text=True)

            if cmd in (r"\sin", r"\cos", r"\tan", r"\cot", r"\sec", r"\csc", r"\log", r"\ln", r"\lim"):
                return _omml_run(cmd[1:], normal_text=True)

            if cmd in _OMML_SYMBOLS:
                return _omml_run(_OMML_SYMBOLS[cmd])

            return _omml_run(cmd[1:])

        if ch == "{":
            return self._parse_group()

        self.pos += 1
        return _omml_run(ch)

    def _parse_factor(self) -> str:
        base = self._parse_atom()
        if not base:
            return ""
        sup = None
        sub = None
        while True:
            self._skip_ws()
            if self.pos < self.n and self.s[self.pos] == "^" and sup is None:
                self.pos += 1
                sup = self._parse_group()
            elif self.pos < self.n and self.s[self.pos] == "_" and sub is None:
                self.pos += 1
                sub = self._parse_group()
            else:
                break

        if sup is not None and sub is not None:
            return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>"
        if sup is not None:
            return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"
        if sub is not None:
            return f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>"
        return base

    def parse(self) -> str:
        parts = []
        while self.pos < self.n:
            self._skip_ws()
            if self.pos >= self.n:
                break
            frag = self._parse_factor()
            if frag:
                parts.append(frag)
        return "".join(parts)


def latex_to_omml_element(latex_expr: str):
    """LaTeX রাশিকে Word-এর আসল নেটিভ Equation (m:oMath) XML এলিমেন্টে রূপান্তর করে।"""
    cleaned = _recover_latex_escapes(latex_expr).strip()
    inner_xml = _LatexToOmmlParser(cleaned).parse()
    omath_xml = f"<m:oMath {OMML_NS}>{inner_xml}</m:oMath>"
    return parse_xml(omath_xml)


def _add_styled_run(
    para,
    text: str,
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple | None = None,
):
    """বাংলা লেখা এবং $...$ বা LaTeX সূত্রকে সরাসরি Microsoft Word-এর আসল
    নেটিভ Equation (m:oMath — প্রকৃত ভগ্নাংশ রেখা, রুট চিহ্ন, ঘাত ও সাবস্ক্রিপ্টসহ)
    আকারে যুক্ত করে।
    """
    cleaned_text = _fix_bangla_glitches(text)
    if not cleaned_text:
        return None

    segments = re.split(r"(\$\$[^\$]+?\$\$|\$[^\$]+?\$)", cleaned_text)
    last_run = None

    for seg in segments:
        if not seg:
            continue
        is_display_math = seg.startswith("$$") and seg.endswith("$$") and len(seg) >= 4
        is_inline_math = seg.startswith("$") and seg.endswith("$") and len(seg) >= 2
        if is_display_math:
            inner = seg[2:-2]
        elif is_inline_math:
            inner = seg[1:-1]
        else:
            inner = seg

        has_raw_latex = is_display_math or is_inline_math or bool(
            re.search(
                r"(\\(?:frac|dfrac|sqrt|pi|times|div|pm|sum|int|theta|alpha|beta|gamma|delta|Delta|angle|triangle|degree|circ|leq|geq|neq|overline|bar)|\S\^[0-9০-৯a-zA-Z\{\(]|\S_[0-9০-৯a-zA-Z\{\(])",
                inner,
            )
        )

        if has_raw_latex:
            try:
                omath_el = latex_to_omml_element(inner)
                para._p.append(omath_el)
                continue
            except Exception:
                pass

        run = para.add_run(inner)
        run.font.name = "Kalpurush"
        run._element.rPr.rFonts.set(qn("w:cs"), "Kalpurush")
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.italic = italic
        if color_rgb:
            run.font.color.rgb = RGBColor(*color_rgb)
        last_run = run

    return last_run