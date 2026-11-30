#!/usr/bin/env python3
"""
latex_omml.py — Zero-dependency LaTeX-subset <-> Word native equation (OMML) converter.

Used by build.py for `$...$` formulas in draft.md:
- latex_to_omml(): LaTeX subset -> <m:oMath> element (real, editable Word equation)
- omml_to_latex(): <m:oMath> -> LaTeX subset (extract-docx keeps equations of rough Word drafts)
- measure_latex(): rendered width (in text characters) and height (in em) for the line estimator
- compact_latex(): a flatter variant (stacked fractions -> a/b) for the space check
- find_bare_latex(): LaTeX pasted as plain text (no $ delimiters), e.g. copied from an AI chat

Supported: \\frac \\dfrac \\tfrac \\sfrac, \\sqrt[n]{}, _ ^, \\sum \\prod \\int \\oint \\bigcup \\bigcap (and the
Unicode ∑ ∏ ∫ ...), \\hat \\bar \\tilde \\vec \\dot \\ddot \\overline, \\left( ... \\right), \\text \\mathrm
\\operatorname \\mathbf, function names (\\log \\max \\lim ...), cases / matrix / pmatrix / bmatrix / vmatrix,
Greek letters, common operators and arrows. Unicode symbols may be typed directly. Unknown commands are
kept as literal text and reported, never dropped.
"""

import re
import xml.etree.ElementTree as ET

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ET.register_namespace("m", M_NS)


def _m(tag):
    return f"{{{M_NS}}}{tag}"


def _w(tag):
    return f"{{{W_NS}}}{tag}"


# ============================================================================
# Symbol tables
# ============================================================================

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ",
    "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ",
    "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ",
    "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}

SYMBOLS = {
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "star": "⋆", "circ": "∘",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈", "sim": "∼",
    "simeq": "≃", "cong": "≅", "equiv": "≡", "propto": "∝", "ll": "≪", "gg": "≫", "perp": "⊥", "mid": "∣",
    "parallel": "∥",
    "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃", "neg": "¬", "lnot": "¬",
    "emptyset": "∅", "varnothing": "∅", "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "subseteq": "⊆",
    "supset": "⊃", "supseteq": "⊇", "cup": "∪", "cap": "∩", "setminus": "∖", "land": "∧", "wedge": "∧",
    "lor": "∨", "vee": "∨", "oplus": "⊕", "otimes": "⊗",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "gets": "←", "leftrightarrow": "↔", "Rightarrow": "⇒",
    "Leftarrow": "⇐", "Leftrightarrow": "⇔", "implies": "⇒", "iff": "⇔", "mapsto": "↦", "uparrow": "↑",
    "downarrow": "↓",
    "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "prime": "′", "degree": "°",
    "angle": "∠", "triangle": "△", "therefore": "∴", "because": "∵", "hbar": "ℏ", "ell": "ℓ",
    "Re": "ℜ", "Im": "ℑ", "aleph": "ℵ",
    "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "lvert": "|", "rvert": "|", "vert": "|", "lVert": "‖", "rVert": "‖", "Vert": "‖", "|": "‖",
    "{": "{", "}": "}", "%": "%", "$": "$", "&": "&", "#": "#", "_": "_",
}

SPACES = {",": " ", ";": " ", ":": " ", "!": "", " ": " ", "quad": " ", "qquad": "  "}

NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮",
        "bigcup": "⋃", "bigcap": "⋂", "bigvee": "⋁", "bigwedge": "⋀"}
NARY_CHARS = set(NARY.values())

ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "bar": "\u0305", "tilde": "\u0303", "widetilde": "\u0303",
           "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308", "check": "\u030c", "breve": "\u0306"}
ACCENT_NAMES = {v: k for k, v in ACCENTS.items() if k in ("hat", "bar", "tilde", "vec", "dot", "ddot", "check", "breve")}

FUNCTIONS = {"sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
             "log", "ln", "lg", "exp", "lim", "liminf", "limsup", "max", "min", "sup", "inf", "arg", "det",
             "dim", "ker", "deg", "gcd", "Pr", "mod", "var", "Var", "Cov", "cov", "E", "argmax", "argmin"}

TEXT_CMDS = {"text", "textrm", "mathrm", "operatorname", "textit", "mathit", "mathbf", "textbf", "boldsymbol",
             "bm", "mathbb", "mathcal", "mathsf", "texttt", "mbox"}

LEFT_RIGHT_DELIMS = {"(": "(", ")": ")", "[": "[", "]": "]", "\\{": "{", "\\}": "}", "|": "|", ".": "",
                     "\\|": "‖", "\\langle": "⟨", "\\rangle": "⟩", "\\lfloor": "⌊", "\\rfloor": "⌋",
                     "\\lceil": "⌈", "\\rceil": "⌉", "\\lvert": "|", "\\rvert": "|", "\\vert": "|", "\\Vert": "‖"}

MATRIX_DELIMS = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
                 "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"), "smallmatrix": ("", "")}

# Commands that make a paragraph obviously LaTeX when they appear in plain text
_STRONG_BARE_CMDS = set(NARY) | set(ACCENTS) | {"frac", "dfrac", "tfrac", "sfrac", "sqrt", "left", "right",
                                                 "begin", "end", "overline", "mathrm", "mathbf", "operatorname"}
_KNOWN_CMDS = (set(GREEK) | set(SYMBOLS) | set(NARY) | set(ACCENTS) | FUNCTIONS | TEXT_CMDS | set(SPACES)
               | _STRONG_BARE_CMDS | {"overline", "underline", "displaystyle", "textstyle", "limits", "nolimits",
                                      "cdotp", "big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr"})

_OPERATOR_CHARS = set("+-−=<>≤≥≈≠±∓×÷⋅∼≡∝→←⇒⇔↔∈∉⊂⊆∪∩,;:")


# ============================================================================
# Tokenizer & parser (LaTeX subset -> small AST)
# ============================================================================

class LatexError(ValueError):
    pass


def _tokenize(src: str) -> list:
    tokens = []
    i, n = 0, len(src)
    while i < n:
        c = src[i]
        if c == "\\":
            if i + 1 < n and src[i + 1].isalpha():
                j = i + 1
                while j < n and src[j].isalpha():
                    j += 1
                tokens.append(("cmd", src[i + 1:j]))
                i = j
            elif i + 1 < n:
                if src[i + 1] == "\\":
                    tokens.append(("rowsep", "\\\\"))
                else:
                    tokens.append(("cmd", src[i + 1]))
                i += 2
            else:
                tokens.append(("char", "\\"))
                i += 1
        elif c == "{":
            tokens.append(("open", c)); i += 1
        elif c == "}":
            tokens.append(("close", c)); i += 1
        elif c == "_":
            tokens.append(("sub", c)); i += 1
        elif c == "^":
            tokens.append(("sup", c)); i += 1
        elif c == "&":
            tokens.append(("colsep", c)); i += 1
        elif c == "'":
            tokens.append(("char", "′")); i += 1
        elif c.isspace():
            tokens.append(("space", " ")); i += 1
        else:
            tokens.append(("char", c)); i += 1
    return tokens


class _Parser:
    def __init__(self, src: str):
        self.tokens = _tokenize(src)
        self.pos = 0
        self.unknown = []

    def peek(self, skip_space=True):
        p = self.pos
        while skip_space and p < len(self.tokens) and self.tokens[p][0] == "space":
            p += 1
        return self.tokens[p] if p < len(self.tokens) else (None, None)

    def next(self, skip_space=True):
        while skip_space and self.pos < len(self.tokens) and self.tokens[self.pos][0] == "space":
            self.pos += 1
        if self.pos >= len(self.tokens):
            return (None, None)
        tok = self.tokens[self.pos]
        self.pos += 1
        return tok

    def read_raw_group(self) -> str:
        """Read a {...} group verbatim (for \\text{} and environment names)."""
        kind, _ = self.next()
        if kind != "open":
            raise LatexError("expected {")
        depth, out = 1, []
        while self.pos < len(self.tokens):
            k, v = self.tokens[self.pos]
            self.pos += 1
            if k == "open":
                depth += 1
            elif k == "close":
                depth -= 1
                if depth == 0:
                    return "".join(out)
            out.append(("\\" + v) if k == "cmd" and v.isalpha() and v not in SYMBOLS else
                       (SYMBOLS.get(v, v) if k == "cmd" else v))
        raise LatexError("unclosed {")

    def parse_sequence(self, stop=("close",), stop_cmds=()) -> list:
        items = []
        while True:
            kind, val = self.peek()
            if kind is None or kind in stop or (kind == "cmd" and val in stop_cmds):
                return items
            item = self.parse_scripted(items)
            if item is not None:
                items.append(item)

    def parse_argument(self):
        """One mandatory argument: a {group} or a single token."""
        kind, val = self.peek()
        if kind == "open":
            self.next()
            seq = self.parse_sequence()
            self.next()  # consume }
            return ("seq", seq)
        atom = self.parse_atom()
        return ("seq", [atom] if atom is not None else [])

    def parse_scripted(self, preceding):
        atom = self.parse_atom()
        if atom is None:
            return None
        sub = sup = None
        while True:
            kind, _ = self.peek()
            if kind == "sub" and sub is None:
                self.next(); sub = self.parse_argument()
            elif kind == "sup" and sup is None:
                self.next(); sup = self.parse_argument()
            elif kind == "char" and self.peek()[1] == "′" and sup is None:
                self.next(); sup = ("seq", [("run", "′", "")])
            else:
                break
        if atom[0] == "nary":
            # Operand of an n-ary operator runs to the next top-level relation / +, - or the group end
            body = []
            while True:
                kind, val = self.peek()
                if kind is None or kind in ("close", "colsep", "rowsep") or (kind == "cmd" and val in ("right", "end")):
                    break
                if kind == "char" and val in "+-−=<>≤≥≈≠,;":
                    break
                if kind == "cmd" and SYMBOLS.get(val, "") in _OPERATOR_CHARS:
                    break
                nxt = self.parse_scripted(body)
                if nxt is not None:
                    body.append(nxt)
            return ("nary", atom[1], sub, sup, ("seq", body))
        if sub is not None or sup is not None:
            return ("script", atom, sub, sup)
        return atom

    def parse_atom(self):
        kind, val = self.next()
        if kind is None:
            return None
        if kind == "open":
            seq = self.parse_sequence()
            self.next()
            return ("seq", seq)
        if kind in ("close",):
            return None
        if kind in ("sub", "sup"):
            # Script with no base ("_i" at the start): attach to an empty run
            self.pos -= 1
            return ("run", "", "")
        if kind == "colsep":
            return ("run", "&", "")
        if kind == "rowsep":
            return ("run", " ", "")
        if kind == "space":
            return None
        if kind == "char":
            if val in NARY_CHARS:
                return ("nary", val)
            # Group consecutive digits / a decimal number into one run
            if val.isdigit():
                num = val
                while self.pos < len(self.tokens) and self.tokens[self.pos][0] == "char" and (
                        self.tokens[self.pos][1].isdigit() or (self.tokens[self.pos][1] == "." and self.pos + 1 < len(self.tokens)
                                                               and self.tokens[self.pos + 1][0] == "char"
                                                               and self.tokens[self.pos + 1][1][:1].isdigit())):
                    num += self.tokens[self.pos][1]
                    self.pos += 1
                return ("run", num, "")
            return ("run", val, "")
        # Commands
        name = val
        if name in ("frac", "dfrac", "tfrac", "cfrac", "sfrac"):
            num = self.parse_argument()
            den = self.parse_argument()
            return ("frac", num, den, "skw" if name == "sfrac" else "bar")
        if name == "binom":
            top = self.parse_argument()
            bot = self.parse_argument()
            return ("delim", "(", ")", [("frac", top, bot, "noBar")])
        if name == "sqrt":
            deg = None
            if self.peek()[0] == "char" and self.peek()[1] == "[":
                self.next()
                deg_items = []
                while not (self.peek()[0] == "char" and self.peek()[1] == "]") and self.peek()[0] is not None:
                    a = self.parse_scripted(deg_items)
                    if a is not None:
                        deg_items.append(a)
                self.next()
                deg = ("seq", deg_items)
            return ("rad", deg, self.parse_argument())
        if name in NARY:
            if self.peek()[0] == "cmd" and self.peek()[1] in ("limits", "nolimits"):
                self.next()
            return ("nary", NARY[name])
        if name in ACCENTS:
            return ("acc", ACCENTS[name], self.parse_argument())
        if name == "overline":
            return ("bar", self.parse_argument())
        if name == "underline":
            return self.parse_argument()
        if name in TEXT_CMDS:
            if name in ("mathbf", "textbf", "boldsymbol", "bm"):
                inner = self.parse_argument()
                return ("style", "b", inner)
            if name in ("mathbb", "mathcal", "mathsf", "textit", "mathit"):
                return self.parse_argument()
            text = self.read_raw_group()
            if name in ("mathrm", "operatorname"):
                return ("run", text, "p")
            return ("run", text, "nor")
        if name in FUNCTIONS:
            return ("run", {"argmax": "arg max", "argmin": "arg min"}.get(name, name), "p")
        if name == "left":
            open_tok = self._read_delim()
            seq = self.parse_sequence(stop=("close",), stop_cmds=("right",))
            close_tok = ""
            if self.peek()[0] == "cmd" and self.peek()[1] == "right":
                self.next()
                close_tok = self._read_delim()
            return ("delim", open_tok, close_tok, seq)
        if name == "right":
            return None
        if name in ("big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr"):
            return ("run", self._read_delim(), "")
        if name == "begin":
            env = self.read_raw_group().strip()
            return self._parse_environment(env)
        if name == "end":
            self.read_raw_group()
            return None
        if name in ("displaystyle", "textstyle", "limits", "nolimits"):
            return None
        if name in GREEK:
            return ("run", GREEK[name], "")
        if name in SYMBOLS:
            return ("run", SYMBOLS[name], "")
        if name in SPACES:
            return ("run", SPACES[name], "nor") if SPACES[name] else None
        self.unknown.append(name)
        return ("run", "\\" + name, "nor")

    def _read_delim(self) -> str:
        kind, val = self.next()
        if kind == "char":
            return LEFT_RIGHT_DELIMS.get(val, val)
        if kind == "cmd":
            return LEFT_RIGHT_DELIMS.get("\\" + val, SYMBOLS.get(val, val))
        return ""

    def _parse_environment(self, env: str):
        rows, cells, current = [], [], []
        while True:
            kind, val = self.peek()
            if kind is None:
                break
            if kind == "cmd" and val == "end":
                self.next()
                self.read_raw_group()
                break
            if kind == "colsep":
                self.next(); cells.append(("seq", current)); current = []
                continue
            if kind == "rowsep":
                self.next(); cells.append(("seq", current)); rows.append(cells); cells, current = [], []
                continue
            item = self.parse_scripted(current)
            if item is not None:
                current.append(item)
        if current or cells:
            cells.append(("seq", current))
            rows.append(cells)
        if env in ("cases", "dcases"):
            # cases rows: "value & condition" -> one equation-array row each
            arr = [("seq", [r[0]] + ([("run", "  ", "nor")] + r[1:] if len(r) > 1 else [])) for r in rows]
            return ("delim", "{", "", [("eqarr", arr)])
        if env in ("aligned", "align", "align*", "split", "gathered", "array"):
            return ("eqarr", [("seq", sum(([c] for c in r), [])) for r in rows])
        left, right = MATRIX_DELIMS.get(env, ("", ""))
        width = max((len(r) for r in rows), default=1)
        rows = [r + [("seq", [])] * (width - len(r)) for r in rows]
        matrix = ("matrix", rows)
        return ("delim", left, right, [matrix]) if (left or right) else matrix


def parse_latex(src: str):
    p = _Parser(src)
    seq = []
    while p.pos < len(p.tokens):
        seq.extend(p.parse_sequence(stop=()))
        if p.pos < len(p.tokens):
            p.next()  # stray "}"
    return ("seq", seq), p.unknown


# ============================================================================
# AST -> OMML
# ============================================================================

def _text_rpr(font_half_pt: str):
    rpr = ET.Element(_w("rPr"))
    ET.SubElement(rpr, _w("rFonts"), {_w("ascii"): "Cambria Math", _w("hAnsi"): "Cambria Math"})
    ET.SubElement(rpr, _w("color"), {_w("val"): "000000"})
    ET.SubElement(rpr, _w("sz"), {_w("val"): font_half_pt})
    ET.SubElement(rpr, _w("szCs"), {_w("val"): font_half_pt})
    return rpr


class _OmmlWriter:
    def __init__(self, font_half_pt: str):
        self.sz = font_half_pt

    def ctrl(self, parent):
        c = ET.SubElement(parent, _m("ctrlPr"))
        c.append(_text_rpr(self.sz))

    def run(self, parent, text, sty="", bold=False):
        r = ET.SubElement(parent, _m("r"))
        if sty == "nor":
            ET.SubElement(ET.SubElement(r, _m("rPr")), _m("nor"))
        elif sty == "p" or bold:
            # sty: p = upright, b = upright bold, bi = bold italic (math letters are italic by default)
            val = ("b" if sty == "p" else "bi") if bold else "p"
            ET.SubElement(ET.SubElement(r, _m("rPr")), _m("sty"), {_m("val"): val})
        r.append(_text_rpr(self.sz))
        t = ET.SubElement(r, _m("t"))
        if text != text.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text

    def arg(self, parent, tag, node, bold=False):
        el = ET.SubElement(parent, _m(tag))
        if node is not None:
            self.emit(el, node, bold)
        return el

    def emit(self, parent, node, bold=False):
        kind = node[0]
        if kind == "seq":
            for child in node[1]:
                self.emit(parent, child, bold)
        elif kind == "run":
            if node[1]:
                self.run(parent, node[1], node[2], bold)
        elif kind == "style":
            self.emit(parent, node[2], True)
        elif kind == "frac":
            f = ET.SubElement(parent, _m("f"))
            fpr = ET.SubElement(f, _m("fPr"))
            if node[3] != "bar":
                ET.SubElement(fpr, _m("type"), {_m("val"): node[3]})
            self.ctrl(fpr)
            self.arg(f, "num", node[1], bold)
            self.arg(f, "den", node[2], bold)
        elif kind == "rad":
            rad = ET.SubElement(parent, _m("rad"))
            rpr = ET.SubElement(rad, _m("radPr"))
            if node[1] is None:
                ET.SubElement(rpr, _m("degHide"), {_m("val"): "1"})
            self.ctrl(rpr)
            self.arg(rad, "deg", node[1], bold)
            self.arg(rad, "e", node[2], bold)
        elif kind == "script":
            base, sub, sup = node[1], node[2], node[3]
            tag = "sSubSup" if (sub is not None and sup is not None) else ("sSub" if sub is not None else "sSup")
            s = ET.SubElement(parent, _m(tag))
            self.ctrl(ET.SubElement(s, _m(tag + "Pr")))
            self.arg(s, "e", base, bold)
            if sub is not None:
                self.arg(s, "sub", sub, bold)
            if sup is not None:
                self.arg(s, "sup", sup, bold)
        elif kind == "nary":
            n = ET.SubElement(parent, _m("nary"))
            npr = ET.SubElement(n, _m("naryPr"))
            ET.SubElement(npr, _m("chr"), {_m("val"): node[1]})
            # Limits beside the operator (inline style): stacked limits would cost an extra line or two
            ET.SubElement(npr, _m("limLoc"), {_m("val"): "subSup"})
            if node[2] is None:
                ET.SubElement(npr, _m("subHide"), {_m("val"): "1"})
            if node[3] is None:
                ET.SubElement(npr, _m("supHide"), {_m("val"): "1"})
            self.ctrl(npr)
            self.arg(n, "sub", node[2], bold)
            self.arg(n, "sup", node[3], bold)
            self.arg(n, "e", node[4], bold)
        elif kind == "acc":
            a = ET.SubElement(parent, _m("acc"))
            apr = ET.SubElement(a, _m("accPr"))
            ET.SubElement(apr, _m("chr"), {_m("val"): node[1]})
            self.ctrl(apr)
            self.arg(a, "e", node[2], bold)
        elif kind == "bar":
            b = ET.SubElement(parent, _m("bar"))
            bpr = ET.SubElement(b, _m("barPr"))
            ET.SubElement(bpr, _m("pos"), {_m("val"): "top"})
            self.ctrl(bpr)
            self.arg(b, "e", node[1], bold)
        elif kind == "delim":
            d = ET.SubElement(parent, _m("d"))
            dpr = ET.SubElement(d, _m("dPr"))
            ET.SubElement(dpr, _m("begChr"), {_m("val"): node[1]})
            ET.SubElement(dpr, _m("endChr"), {_m("val"): node[2]})
            self.ctrl(dpr)
            self.arg(d, "e", ("seq", node[3]), bold)
        elif kind == "eqarr":
            arr = ET.SubElement(parent, _m("eqArr"))
            self.ctrl(ET.SubElement(arr, _m("eqArrPr")))
            for row in node[1]:
                self.arg(arr, "e", row, bold)
        elif kind == "matrix":
            mat = ET.SubElement(parent, _m("m"))
            mpr = ET.SubElement(mat, _m("mPr"))
            mcs = ET.SubElement(mpr, _m("mcs"))
            mc = ET.SubElement(mcs, _m("mc"))
            mcpr = ET.SubElement(mc, _m("mcPr"))
            ET.SubElement(mcpr, _m("count"), {_m("val"): str(len(node[1][0]) if node[1] else 1)})
            ET.SubElement(mcpr, _m("mcJc"), {_m("val"): "center"})
            self.ctrl(mpr)
            for row in node[1]:
                mr = ET.SubElement(mat, _m("mr"))
                for cell in row:
                    self.arg(mr, "e", cell, bold)


def latex_to_omml(src: str, font_half_pt: str = "12"):
    """Return (<m:oMath> element, unknown_commands)."""
    ast, unknown = parse_latex(src)
    omath = ET.Element(_m("oMath"))
    _OmmlWriter(font_half_pt).emit(omath, ast)
    return omath, unknown


# ============================================================================
# Measurement (for the line estimator)
# ============================================================================
# Boxes are (width_chars, ascent_em, descent_em). Word renders equations in a text paragraph in its
# inline style: fraction parts and limits shrink to script size; the constants were checked against
# Word layouts (see tests: math calibration).

_SCRIPT = 0.72


def _measure(node):
    kind = node[0]
    if kind == "seq":
        w, a, d = 0.0, 0.72, 0.22
        for child in node[1]:
            cw, ca, cd = _measure(child)
            w += cw
            a, d = max(a, ca), max(d, cd)
        return w, a, d
    if kind == "run":
        text = node[1]
        if node[2] == "nor" or node[2] == "p":
            return len(text) * 1.0, 0.72, 0.22
        # Math italic letters and spaced operators are slightly wider than body text
        ops = sum(1 for ch in text if ch in _OPERATOR_CHARS)
        return len(text) * 1.1 + ops * 0.6, 0.72, 0.22
    if kind == "style":
        return _measure(node[2])
    if kind == "frac":
        nw, na, nd = _measure(node[1])
        dw, da, dd = _measure(node[2])
        if node[3] == "skw":
            return (nw + dw) * _SCRIPT + 0.8, 0.72 + 0.2, 0.22 + 0.1
        axis = 0.25
        return max(nw, dw) * _SCRIPT + 0.6, axis + 0.1 + (na + nd) * _SCRIPT, -axis + 0.1 + (da + dd) * _SCRIPT
    if kind == "rad":
        bw, ba, bd = _measure(node[2])
        degw = _measure(node[1])[0] * 0.5 if node[1] is not None else 0.0
        return bw + 1.2 + degw, ba + 0.18, bd + 0.05
    if kind == "script":
        bw, ba, bd = _measure(node[1])
        sw = sa = 0.0
        sd = 0.0
        w_extra = 0.0
        if node[3] is not None:
            pw, pa, pd = _measure(node[3])
            sa = 0.36 + pa * _SCRIPT
            w_extra = max(w_extra, pw * _SCRIPT)
        if node[2] is not None:
            qw, qa, qd = _measure(node[2])
            sd = 0.16 + qd * _SCRIPT + (qa * _SCRIPT - 0.5 if qa * _SCRIPT > 0.5 else 0)
            w_extra = max(w_extra, qw * _SCRIPT)
        return bw + w_extra + 0.1, max(ba, sa), max(bd, sd)
    if kind == "nary":
        lim_w = 0.0
        a, d = 0.85, 0.35
        if node[3] is not None:
            pw, pa, pd = _measure(node[3])
            lim_w = max(lim_w, pw * _SCRIPT)
            a = max(a, 0.5 + pa * _SCRIPT)
        if node[2] is not None:
            qw, qa, qd = _measure(node[2])
            lim_w = max(lim_w, qw * _SCRIPT)
            d = max(d, 0.3 + qd * _SCRIPT)
        bw, ba, bd = _measure(node[4])
        return 1.4 + lim_w + bw, max(a, ba), max(d, bd)
    if kind in ("acc", "bar"):
        bw, ba, bd = _measure(node[-1])
        return bw, ba + 0.2, bd
    if kind == "delim":
        cw, ca, cd = _measure(("seq", node[3]))
        return cw + (0.6 if node[1] else 0) + (0.6 if node[2] else 0), ca + 0.05, cd + 0.05
    if kind == "eqarr":
        rows = [_measure(r) for r in node[1]] or [(0, 0.72, 0.22)]
        total = sum(a + d for _, a, d in rows) + 0.15 * (len(rows) - 1)
        return max(w for w, _, _ in rows), total / 2 + 0.25, total / 2 - 0.25
    if kind == "matrix":
        rows = [[_measure(c) for c in r] for r in node[1]] or [[(0, 0.72, 0.22)]]
        ncols = max(len(r) for r in rows)
        col_w = [max(r[i][0] if i < len(r) else 0 for r in rows) for i in range(ncols)]
        total = sum(max(a + d for _, a, d in r) for r in rows) + 0.2 * (len(rows) - 1)
        return sum(col_w) + 1.0 * (ncols - 1), total / 2 + 0.25, total / 2 - 0.25
    return 0.0, 0.72, 0.22


def _linear(node) -> str:
    kind = node[0]
    if kind == "seq":
        return "".join(_linear(c) for c in node[1])
    if kind == "run":
        return node[1]
    if kind == "style":
        return _linear(node[2])
    if kind == "frac":
        return _linear(node[1]) + "/" + _linear(node[2])
    if kind == "rad":
        return "√" + _linear(node[2])
    if kind == "script":
        return _linear(node[1]) + "".join(_linear(x) for x in (node[2], node[3]) if x is not None)
    if kind == "nary":
        return node[1] + "".join(_linear(x) for x in (node[2], node[3]) if x is not None) + " " + _linear(node[4])
    if kind in ("acc", "bar"):
        return _linear(node[-1])
    if kind == "delim":
        return node[1] + _linear(("seq", node[3])) + node[2]
    if kind == "eqarr":
        return max((_linear(r) for r in node[1]), key=len, default="")
    if kind == "matrix":
        return " ".join(max((_linear(r[i]) for r in node[1]), key=len) for i in range(len(node[1][0]))) if node[1] else ""
    return ""


def latex_plain_text(src: str) -> str:
    """Readable one-line text of a formula; its length is a (slightly generous) width for the estimator."""
    try:
        return _linear(parse_latex(src)[0])
    except (LatexError, IndexError, RecursionError):
        return src


def measure_latex(src: str) -> dict:
    """Rendered width in body-text characters and height in em (1.0 = a plain text line's glyph box)."""
    ast, unknown = parse_latex(src)
    w, a, d = _measure(ast)
    return {"width_chars": round(w, 1), "height_em": round(a + d, 2), "ascent_em": round(a, 2),
            "descent_em": round(d, 2), "unknown_commands": unknown}


# ============================================================================
# Compact variant (space control)
# ============================================================================

def _find_group_end(s: str, start: int) -> int:
    """s[start] == '{'; return the index just after the matching '}'."""
    depth = 0
    for i in range(start, len(s)):
        if s[i] == "\\":
            continue
        if s[i] == "{" and (i == 0 or s[i - 1] != "\\"):
            depth += 1
        elif s[i] == "}" and (i == 0 or s[i - 1] != "\\"):
            depth -= 1
            if depth == 0:
                return i + 1
    return -1


def _wrap_if_needed(arg: str) -> str:
    arg = arg.strip()
    plain = re.sub(r"\\[A-Za-z]+", "a", arg)
    plain = re.sub(r"[{}_^]|\s", "", plain)
    # A single symbol / number / scripted symbol needs no parentheses in a linear fraction
    if re.fullmatch(r"[A-Za-z0-9.]+|[^\x00-\x7f]", plain) or re.fullmatch(r"\\[A-Za-z]+(?:\{[^{}]*\})?", arg) \
            or re.fullmatch(r"[A-Za-z]+\([^()]*\)", arg) \
            or re.fullmatch(r"[A-Za-z0-9]+(?:[_^](?:\{[^{}]*\}|[A-Za-z0-9]))+", arg):
        return arg
    return f"({arg})"


def compact_latex(src: str) -> str:
    """Flatten stacked fractions into linear a/b (the main source of extra line height). Fractions whose
    numerator or denominator is itself a sum get parentheses so the meaning never changes."""
    out = src
    for _ in range(20):
        m = re.search(r"\\(?:d|t|c)?frac\s*\{", out)
        if not m:
            break
        num_start = m.end() - 1
        num_end = _find_group_end(out, num_start)
        if num_end < 0:
            break
        rest = out[num_end:]
        lead = len(rest) - len(rest.lstrip())
        den_start = num_end + lead
        if den_start >= len(out) or out[den_start] != "{":
            break
        den_end = _find_group_end(out, den_start)
        if den_end < 0:
            break
        num = out[num_start + 1:num_end - 1]
        den = out[den_start + 1:den_end - 1]
        out = out[:m.start()] + "{" + _wrap_if_needed(num) + "/" + _wrap_if_needed(den) + "}" + out[den_end:]
    return out


# ============================================================================
# OMML -> LaTeX (extract-docx)
# ============================================================================

def _local(el):
    return el.tag.split("}")[-1]


def _child(el, tag):
    return el.find(_m(tag))


def _val(el, tag, default=""):
    c = el.find(_m(tag)) if el is not None else None
    return c.attrib.get(_m("val"), default) if c is not None else default


def _arg_latex(el) -> str:
    if el is None:
        return ""
    return "".join(_node_latex(c) for c in el)


def _brace(s: str) -> str:
    return s if len(s) == 1 else "{" + s + "}"


_REVERSE_SYMBOLS = {"∞": "\\infty"}


def _node_latex(el) -> str:
    tag = _local(el)
    if tag in ("rPr", "ctrlPr") or tag.endswith("Pr"):
        return ""
    if tag == "r":
        text = "".join(t.text or "" for t in el.iter(_m("t")))
        mrpr = _child(el, "rPr")
        if mrpr is not None and _child(mrpr, "nor") is not None:
            return "\\text{" + text + "}"
        if mrpr is not None and _val(mrpr, "sty") == "p" and re.fullmatch(r"[A-Za-z]{2,}", text):
            return ("\\" + text + " ") if text in FUNCTIONS else "\\mathrm{" + text + "}"
        return text.replace("{", "\\{").replace("}", "\\}")
    if tag == "f":
        ftype = _val(_child(el, "fPr"), "type", "bar")
        num, den = _arg_latex(_child(el, "num")), _arg_latex(_child(el, "den"))
        if ftype == "lin":
            return f"{num}/{den}"
        return ("\\sfrac" if ftype == "skw" else "\\frac") + "{" + num + "}{" + den + "}"
    if tag == "rad":
        deg = _arg_latex(_child(el, "deg"))
        return "\\sqrt" + (f"[{deg}]" if deg else "") + "{" + _arg_latex(_child(el, "e")) + "}"
    if tag in ("sSub", "sSup", "sSubSup"):
        out = _brace(_arg_latex(_child(el, "e")) or "{}")
        if _child(el, "sub") is not None:
            out += "_" + _brace(_arg_latex(_child(el, "sub")))
        if _child(el, "sup") is not None:
            out += "^" + _brace(_arg_latex(_child(el, "sup")))
        return out
    if tag == "nary":
        npr = _child(el, "naryPr")
        ch = _val(npr, "chr", "∫")
        name = {v: k for k, v in NARY.items()}.get(ch)
        out = ("\\" + name) if name else ch
        sub, sup = _arg_latex(_child(el, "sub")), _arg_latex(_child(el, "sup"))
        if sub:
            out += "_" + _brace(sub)
        if sup:
            out += "^" + _brace(sup)
        return out + " " + _arg_latex(_child(el, "e"))
    if tag == "acc":
        ch = _val(_child(el, "accPr"), "chr", "\u0302")
        return "\\" + ACCENT_NAMES.get(ch, "hat") + "{" + _arg_latex(_child(el, "e")) + "}"
    if tag == "bar":
        return "\\overline{" + _arg_latex(_child(el, "e")) + "}"
    if tag == "d":
        dpr = _child(el, "dPr")
        beg, end = _val(dpr, "begChr", "("), _val(dpr, "endChr", ")")
        sep = _val(dpr, "sepChr", "|")
        parts = [_arg_latex(e) for e in el.findall(_m("e"))]
        inner = sep.join(parts)
        if beg == "{" and end == "" and len(el.findall(_m("e"))) == 1 and el.find(_m("e")).find(_m("eqArr")) is not None:
            rows = [_arg_latex(e) for e in el.find(_m("e")).find(_m("eqArr")).findall(_m("e"))]
            return "\\begin{cases}" + " \\\\ ".join(rows) + "\\end{cases}"
        esc = {"{": "\\{", "}": "\\}", "": "."}
        return "\\left" + esc.get(beg, beg) + inner + "\\right" + esc.get(end, end)
    if tag == "eqArr":
        return "\\begin{aligned}" + " \\\\ ".join(_arg_latex(e) for e in el.findall(_m("e"))) + "\\end{aligned}"
    if tag == "m":
        rows = [" & ".join(_arg_latex(e) for e in mr.findall(_m("e"))) for mr in el.findall(_m("mr"))]
        return "\\begin{matrix}" + " \\\\ ".join(rows) + "\\end{matrix}"
    if tag == "func":
        return _arg_latex(_child(el, "fName")) + " " + _arg_latex(_child(el, "e"))
    if tag in ("limLow", "limUpp"):
        base = _arg_latex(_child(el, "e"))
        lim = _arg_latex(_child(el, "lim"))
        return _brace(base) + ("_" if tag == "limLow" else "^") + _brace(lim)
    if tag in ("groupChr", "borderBox", "box", "phant"):
        return _arg_latex(_child(el, "e"))
    if tag == "sPre":
        return "{}_" + _brace(_arg_latex(_child(el, "sub"))) + "^" + _brace(_arg_latex(_child(el, "sup"))) + _arg_latex(_child(el, "e"))
    # Containers (e, num, oMath, ...) and unknown structures: keep their text
    return "".join(_node_latex(c) for c in el)


def omml_to_latex(omath_el) -> str:
    return re.sub(r"\s+", " ", "".join(_node_latex(c) for c in omath_el)).strip()


# ============================================================================
# Bare LaTeX detection (formulas pasted as plain text, e.g. from an AI chat)
# ============================================================================

_DELIM_RE = re.compile(r"\$\$(.+?)\$\$|\\\((.+?)\\\)|\\\[(.+?)\\\]", re.S)


def normalize_math_delimiters(text: str) -> tuple:
    """Rewrite $$...$$, \\(...\\) and \\[...\\] into the draft's single $...$ form. Returns (text, count)."""
    count = 0

    def _rep(m):
        nonlocal count
        count += 1
        return "$" + (m.group(1) or m.group(2) or m.group(3)).strip() + "$"
    return _DELIM_RE.sub(_rep, text), count


_MATH_TOKEN = re.compile(
    r"\\[A-Za-z]+\*?(?:\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\})*"   # \cmd{..}{..}
    r"|[A-Za-z0-9.]+(?:[_^](?:\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|[A-Za-z0-9]))+"   # x_i, x^{2}, e^{-x}
    r"|[{}()\[\]|]"
)


def find_bare_latex(text: str) -> list:
    """Return [(start, end, latex)] spans of LaTeX written without $ delimiters. A span must contain a
    structural command (\\frac, \\sum, \\sqrt ...) or at least two known commands / scripts, so prose with a
    stray backslash or a snake_case identifier is not taken for math."""
    spans = []
    # Cheap exits: no backslash command and no braced script -> nothing to find
    if not re.search(r"\\[A-Za-z]+|[A-Za-z0-9][_^]\{", text):
        return spans
    # Split on $...$ and `code` that are already handled
    protected = [(m.start(), m.end()) for m in re.finditer(r"`[^`]+`|(?<![\\$])\$(?=\S)[^$]+?(?<=\S)\$(?!\d)", text)]

    def _in_protected(i):
        return any(a <= i < b for a, b in protected)

    # Grow spans over math-looking tokens separated by operators, numbers, single letters and spaces
    piece = re.compile(
        r"\\[A-Za-z]+\*?|\\[{}|,;!%$&#_ ]|[{}()\[\]_^]|[0-9.]+|[A-Za-z](?![A-Za-z])|[=+\-−*/<>,!|′'≤≥≈≠±×⋅]|\s+"
        r"|[α-ωΑ-Ω∑∏∫√∞∂∇≤≥≈≠±×⋅]"
    )
    i, n = 0, len(text)
    while i < n:
        if _in_protected(i) or not (text[i] == "\\" or re.match(r"[A-Za-z0-9][_^]\{", text[i:i + 3])):
            i += 1
            continue
        # Extend backwards over simple math tokens ("x = \frac" starts at x)
        start = i
        back = re.search(r"((?:[A-Za-z0-9.()]{1,3}\s*[=+\-<>≤≥≈]\s*)+)$", text[:i])
        if back and not _in_protected(back.start(1)):
            cand = back.group(1)
            if not re.search(r"[A-Za-z]{4,}", cand):
                start = back.start(1)
        j = i
        depth = 0
        while j < n:
            m = piece.match(text, j)
            if not m:
                break
            tok = m.group(0)
            if tok.startswith("\\") and tok[1:].isalpha() and tok[1:].rstrip("*") not in _KNOWN_CMDS:
                break
            if tok == "{":
                depth += 1
            elif tok == "}":
                depth -= 1
                if depth < 0:
                    break
            elif depth == 0 and tok in (",", ";") and j + 1 < n and text[j + 1] == " " and re.match(r"\s+[A-Za-z]{3,}", text[j + 1:]):
                break
            j = m.end()
            # A plain English word ends the span unless we are inside {...}
            if depth == 0 and j < n and re.match(r"[A-Za-z]{2,}", text[j:]) and text[j - 1] != "\\":
                break
            if depth > 0 and j < n and re.match(r"[A-Za-z]{2,}", text[j:]):
                word = re.match(r"[A-Za-z]+", text[j:]).group(0)
                j += len(word)
        end = j
        while end > start and text[end - 1] in " ,;.":
            end -= 1
        cand = text[start:end]
        cmds = re.findall(r"\\([A-Za-z]+)", cand)
        scripts = re.findall(r"[_^]", cand)
        strong = any(c in _STRONG_BARE_CMDS for c in cmds)
        if cand.count("{") == cand.count("}") and (strong or len(cmds) + len(scripts) >= 2):
            spans.append((start, end, cand.strip()))
            i = end
        else:
            i = max(i + 1, j)
    return spans


def wrap_bare_latex(text: str) -> tuple:
    """Wrap every bare LaTeX span in $...$. Returns (new_text, [latex spans])."""
    spans = find_bare_latex(text)
    out, last, found = [], 0, []
    for s, e, latex in spans:
        out.append(text[last:s])
        out.append("$" + latex + "$")
        found.append(latex)
        last = e
    out.append(text[last:])
    return "".join(out), found
