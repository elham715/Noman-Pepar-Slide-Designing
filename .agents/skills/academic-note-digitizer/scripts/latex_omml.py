#!/usr/bin/env python3
"""
latex_omml.py — Convert a LaTeX fragment into Office MathML (OMML).

Used by build_docx.py so that Word renders equations as native, editable
math objects rather than raw LaTeX text.

Supported subset (matching the Academic Note Digitizer notes):
  * sub/superscripts  H_2O, x^{2+}, \\overset{+}{\\text{CH}}
  * fractions         \\frac{a}{b}
  * radicals          \\sqrt{x}
  * \\text{} / \\mathrm{}  upright chemical text
  * Greek letters, arrows, operators
  * \\xrightarrow[below]{above}  (rendered as arrow with stacked labels)
  * \\left( ... \\right)
"""

import re

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

SYMBOLS = {
    "longrightarrow": "→", "rightarrow": "→", "to": "→",
    "leftarrow": "←", "gets": "←",
    "rightleftharpoons": "⇌", "leftrightharpoons": "⇌",
    "downarrow": "↓", "uparrow": "↑",
    "cdots": "⋯", "ldots": "…", "dots": "…",
    "times": "×", "cdot": "·", "div": "÷",
    "leq": "≤", "geq": "≥", "neq": "≠", "approx": "≈",
    "equiv": "≡", "pm": "±", "mp": "∓",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆",
    "cup": "∪", "cap": "∩", "emptyset": "∅",
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ",
    "epsilon": "ε", "varepsilon": "ε", "zeta": "ζ", "eta": "η",
    "theta": "θ", "iota": "ι", "kappa": "κ", "lambda": "λ",
    "mu": "μ", "nu": "ν", "xi": "ξ", "pi": "π", "rho": "ρ",
    "sigma": "σ", "tau": "τ", "upsilon": "υ", "phi": "φ",
    "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ",
    "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Phi": "Φ",
    "Psi": "Ψ", "Omega": "Ω",
    "bullet": "•", "prime": "′", "degree": "°",
    "forall": "∀", "exists": "∃", "infty": "∞",
    "partial": "∂", "nabla": "∇", "int": "∫", "sum": "∑",
    "prod": "∏", "sqrt": "√", "angle": "∠",
    "langle": "⟨", "rangle": "⟩", "hbar": "ℏ",
    "therefore": "∴", "circ": "°", "sim": "∼", "simeq": "≃",
    "checkmark": "✓", "propto": "∝", "perp": "⊥",
    "parallel": "∥", "therefore": "∴",
    "Longleftrightarrow": "⟺", "Longleftarrow": "⟸",
    "Longrightarrow": "⟹", "Longrightarrow": "⟹",
    "leftrightarrow": "↔", "Longleftrightarrow ": "⟺",
    "therefore ": "∴", "lnot": "¬", "neg": "¬",
}

# Commands whose braced argument is upright (roman) text.
TEXT_COMMANDS = {"text", "mathrm", "textrm", "operatorname", "mathsf", "mathbf"}

# Upright operator names.
OPERATOR_NAMES = {
    "log", "ln", "lg", "exp", "sin", "cos", "tan", "sec", "csc", "cot",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "det", "dim",
    "ker", "deg", "gcd", "hom", "arg", "max", "min", "sup", "inf", "lim",
    "mod", "bmod", "pmod",
}

# Commands that take two braced arguments.
TWO_ARG = {"frac", "dfrac", "tfrac", "binom"}


def esc(t):
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class Node:
    """A parsed node: ('run', text) | ('script', kind, children)
    | ('frac', num, den) | ('sqrt', children) | ('accent', op, children)
    | ('group', children) | ('arrow', above, below)"""

    def __init__(self, kind, *args):
        self.kind = kind
        self.args = args


def _tokenize(tex):
    return tex


class Parser:
    def __init__(self, s):
        self.s = s
        self.i = 0

    def parse(self, stop_at_brace=False):
        out = []
        buf = ""
        while self.i < len(self.s):
            c = self.s[self.i]
            if c == "}":
                if stop_at_brace:
                    break
                # stray close brace: ignore
                self.i += 1
                continue
            if c == "{":
                if buf:
                    out.append(Node("run", buf))
                    buf = ""
                self.i += 1
                inner = self.parse(stop_at_brace=True)
                if self.i < len(self.s) and self.s[self.i] == "}":
                    self.i += 1
                out.append(Node("group", inner))
                continue
            if c == "\\":
                node, buf = self._command(buf)
                if node is not None:
                    out.append(node)
                continue
            if c in "_^":
                if buf:
                    out.append(Node("run", buf))
                    buf = ""
                kind = "sub" if c == "_" else "sup"
                self.i += 1
                if self.i < len(self.s) and self.s[self.i] == "{":
                    body = self._read_braced()
                elif self.i < len(self.s):
                    ch = self.s[self.i]
                    self.i += 1
                    body = [Node("run", ch)]
                else:
                    body = []
                out.append(Node("script", kind, body))
                continue
            buf += c
            self.i += 1
        if buf:
            out.append(Node("run", buf))
        return out

    def _read_braced(self):
        """Read a {...} group; returns list of nodes.

        Tolerates a missing/empty argument by returning an empty list.
        """
        if self.i >= len(self.s) or self.s[self.i] != "{":
            return []
        self.i += 1
        inner = self.parse(stop_at_brace=True)
        if self.i < len(self.s) and self.s[self.i] == "}":
            self.i += 1
        return inner

    def _read_raw_arg(self):
        """Read a single-token argument (used by \\xrightarrow[...]{...})."""
        if self.i < len(self.s) and self.s[self.i] == "{":
            return self._read_braced()
        if self.i < len(self.s):
            ch = self.s[self.i]
            self.i += 1
            return [Node("run", ch)]
        return []

    def _command(self, buf):
        """Handle a backslash command. Returns (node_or_None, buf)."""
        rest = self.s[self.i:]
        m = re.match(r"\\([A-Za-z]+)", rest)
        if not m:
            # escaped character
            m2 = re.match(r"\\(.)", rest)
            if not m2:
                # trailing backslash
                self.i += 1
                return None, buf + "\\"
            ch = m2.group(1)
            self.i += len(m2.group(0))
            if ch in " ,;:":
                return None, buf
            if ch == "%":
                return None, buf + "%"
            if ch in "{}$_&#^~":
                return None, buf + ch
            return None, buf + ch

        cmd = m.group(1)
        self.i += len(m.group(0))

        # Commands with no argument
        if cmd in ("quad", "qquad"):
            return None, buf + "  "
        if cmd in ("left", "right"):
            # consume optional delimiter
            if self.i < len(self.s) and self.s[self.i] == "\\":
                self.i += 1
                if self.i < len(self.s):
                    self.i += 1
            elif self.i < len(self.s) and not self.s[self.i].isspace():
                self.i += 1
            return None, buf
        if cmd in SYMBOLS:
            return Node("run", SYMBOLS[cmd]), buf
        if cmd == "mathrm" or cmd == "mathbf":
            inner = self._read_braced()
            return Node("group", inner), buf
        if cmd in TEXT_COMMANDS:
            inner = self._read_braced()
            return Node("group", inner), buf
        if cmd in TWO_ARG:
            num = self._read_braced()
            den = self._read_braced()
            if cmd == "binom":
                return Node("frac", num, den), buf
            return Node("frac", num, den), buf
        if cmd == "sqrt":
            if self.i < len(self.s) and self.s[self.i] == "[":
                self.i += 1
                while self.i < len(self.s) and self.s[self.i] != "]":
                    self.i += 1
                self.i += 1
            inner = self._read_braced()
            return Node("sqrt", inner), buf
        if cmd in ("overset", "underset"):
            if self.i < len(self.s) and self.s[self.i] == "[":
                self.i += 1
                while self.i < len(self.s) and self.s[self.i] != "]":
                    self.i += 1
                self.i += 1
            lab = self._read_braced()
            base = self._read_braced()
            op = "⃗" if cmd == "overset" else "_"
            return Node("accent", op, base, lab), buf
        if cmd in ("xrightarrow", "xleftarrow", "xrightarrow*"):
            below = []
            if self.i < len(self.s) and self.s[self.i] == "[":
                self.i += 1
                while self.i < len(self.s) and self.s[self.i] != "]":
                    self.i += 1
                self.i += 1
                below = self._read_braced()
            above = self._read_braced()
            arrow = "→" if cmd.startswith("xrightarrow") else "←"
            return Node("arrow", above, below, arrow), buf
        if cmd == "substack":
            inner = self._read_braced()
            return Node("group", inner), buf
        if cmd == "boldsymbol":
            inner = self._read_braced()
            return Node("group", inner), buf
        if cmd in ("underline", "overline", "bar", "hat", "tilde", "vec", "dot"):
            inner = self._read_braced()
            return Node("group", inner), buf
        if cmd in ("displaystyle", "textstyle", "limits", "nolimits", "notag"):
            return None, buf
        if cmd == "begin" or cmd == "end":
            return None, buf
        # Operator names: \log, \ln, \sin, ... rendered upright.
        if cmd in OPERATOR_NAMES:
            return Node("group", [Node("run", cmd)]), buf
        # Unknown command: drop it, keep going.
        return None, buf


# ---------------------------------------------------------------------------
# OMML serialisation
# ---------------------------------------------------------------------------
def _rpr(italic=True):
    ital = "<w:i/>" if italic else ""
    return (
        '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
        f"{ital}</w:rPr>"
    )


def _mr(text, italic=True):
    if not text:
        return ""
    return f'<m:r>{_rpr(italic)}<m:t xml:space="preserve">{esc(text)}</m:t></m:r>'


def _render(nodes, italic=True):
    parts = []
    for n in nodes:
        k = n.kind
        if k == "run":
            parts.append(_mr(n.args[0], italic))
        elif k == "group":
            parts.append(_render(n.args[0], italic))
        elif k == "script":
            body = n.args[1]
            # Build base = preceding content handled by caller; see _render_script
            parts.append(body)
        elif k == "frac":
            parts.append(
                "<m:f><m:fPr><m:type m:val=\"bar\"/></m:fPr>"
                f"<m:num>{_render(n.args[0], italic)}</m:num>"
                f"<m:den>{_render(n.args[1], italic)}</m:den></m:f>"
            )
        elif k == "sqrt":
            parts.append(
                '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                f"<m:e>{_render(n.args[0], italic)}</m:e></m:rad>"
            )
        elif k == "accent":
            op, base, lab = n.args
            acc = "̂" if op == "̂" else "̲"
            # Word accents use named chars: U+0302 combining circumflex etc.
            char = {"̂": "̂", "_": "̲"}.get(op, "̂")
            parts.append(
                "<m:acc><m:accPr>"
                f'<m:chr m:val="{char}"/>'
                "</m:accPr>"
                f"<m:e>{_render(base, italic)}</m:e></m:acc>"
            )
        elif k == "arrow":
            above, below, ch = n.args
            lbl = ""
            if above:
                lbl += f'<m:r>{_rpr(False)}<m:t xml:space="preserve">{esc(_flatten(above))}</m:t></m:r>'
            if below:
                lbl += f'<m:r>{_rpr(False)}<m:t xml:space="preserve">[{esc(_flatten(below))}]</m:t></m:r>'
            parts.append(
                '<m:limLow><m:limLowPr><m:ctrlPr/></m:limLowPr>'
                f"<m:e>{_mr(ch, False)}</m:e>"
                f"<m:lim>{lbl}</m:lim></m:limLow>"
            )
    return "".join(parts)


def _flatten(nodes):
    out = []
    for n in nodes:
        if n.kind == "run":
            out.append(n.args[0])
        elif n.kind == "group":
            out.append(_flatten(n.args[0]))
        else:
            out.append("")
    return "".join(out)


def _render_with_scripts(nodes, italic=True):
    """Render nodes, attaching '_'/'^' scripts to the preceding base element."""
    parts = []
    i = 0
    n = len(nodes)

    def render_base(node):
        """Render a non-script node to XML."""
        k = node.kind
        if k == "run":
            return _mr(node.args[0], italic)
        if k == "group":
            return _render_with_scripts(node.args[0], italic)
        if k == "frac":
            return (
                '<m:f><m:fPr><m:type m:val="bar"/></m:fPr>'
                f"<m:num>{_render_with_scripts(node.args[0], italic)}</m:num>"
                f"<m:den>{_render_with_scripts(node.args[1], italic)}</m:den></m:f>"
            )
        if k == "sqrt":
            return (
                '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                f"<m:e>{_render_with_scripts(node.args[0], italic)}</m:e></m:rad>"
            )
        if k == "accent":
            op, base, lab = node.args
            char = "̂" if op == "̂" else "̲"
            return (
                "<m:acc><m:accPr>"
                f'<m:chr m:val="{char}"/>'
                "</m:accPr>"
                f"<m:e>{_render_with_scripts(base, italic)}</m:e></m:acc>"
            )
        if k == "arrow":
            above, below, ch = node.args
            lbl = ""
            if above:
                lbl += f'<m:r>{_rpr(False)}<m:t xml:space="preserve">{esc(_flatten(above))}</m:t></m:r>'
            if below:
                lbl += f'<m:r>{_rpr(False)}<m:t xml:space="preserve">[{esc(_flatten(below))}]</m:t></m:r>'
            return (
                "<m:limLow><m:limLowPr><m:ctrlPr/></m:limLowPr>"
                f"<m:e>{_mr(ch, False)}</m:e>"
                f"<m:lim>{lbl}</m:lim></m:limLow>"
            )
        return ""

    while i < n:
        node = nodes[i]
        if node.kind == "script":
            # Orphan script with no preceding base (e.g. `^{1}\text{H}`).
            # Attach it to the element that FOLLOWS, so the isotope number
            # sits as a true superscript of the atom.
            kind, body = node.args[0], node.args[1]
            i += 1
            if i < n and nodes[i].kind in ("run", "group"):
                base_xml = render_base(nodes[i])
                i += 1
                subs, sups = [], []
                (subs if kind == "sub" else sups).append(body)
                while i < n and nodes[i].kind == "script":
                    k2, b2 = nodes[i].args[0], nodes[i].args[1]
                    (subs if k2 == "sub" else sups).append(b2)
                    i += 1
                if subs and sups:
                    parts.append(
                        "<m:sSubSup><m:sSubSupPr/><m:e>"
                        f"{base_xml}</m:e>"
                        f"<m:sub>{_render_with_scripts(subs[0], italic)}</m:sub>"
                        f"<m:sup>{_render_with_scripts(sups[0], italic)}</m:sup>"
                        "</m:sSubSup>"
                    )
                elif subs:
                    parts.append(
                        "<m:sSub><m:sSubPr/><m:e>"
                        f"{base_xml}</m:e>"
                        f"<m:sub>{_render_with_scripts(subs[0], italic)}</m:sub></m:sSub>"
                    )
                else:
                    parts.append(
                        "<m:sSup><m:sSupPr/><m:e>"
                        f"{base_xml}</m:e>"
                        f"<m:sup>{_render_with_scripts(sups[0], italic)}</m:sup></m:sSup>"
                    )
                continue
            # Nothing to attach to — emit with an empty base.
            base = "<m:r><m:t></m:t></m:r>"
            if kind == "sub":
                parts.append(
                    "<m:sSub><m:sSubPr/><m:e>"
                    f"{base}</m:e><m:sub>{_render_with_scripts(body, italic)}</m:sub></m:sSub>"
                )
            else:
                parts.append(
                    "<m:sSup><m:sSupPr/><m:e>"
                    f"{base}</m:e><m:sup>{_render_with_scripts(body, italic)}</m:sup></m:sSup>"
                )
            continue

        base_xml = render_base(node)
        i += 1
        # Collect any scripts that immediately follow.
        subs = []
        sups = []
        while i < n and nodes[i].kind == "script":
            kind, body = nodes[i].args[0], nodes[i].args[1]
            (subs if kind == "sub" else sups).append(body)
            i += 1

        if subs and sups:
            # sub+sup together: m:sSubSup
            parts.append(
                "<m:sSubSup><m:sSubSupPr/><m:e>"
                f"{base_xml}</m:e>"
                f"<m:sub>{_render_with_scripts(subs[0], italic)}</m:sub>"
                f"<m:sup>{_render_with_scripts(sups[0], italic)}</m:sup>"
                "</m:sSubSup>"
            )
        elif subs:
            parts.append(
                "<m:sSub><m:sSubPr/><m:e>"
                f"{base_xml}</m:e>"
                f"<m:sub>{_render_with_scripts(subs[0], italic)}</m:sub></m:sSub>"
            )
        elif sups:
            parts.append(
                "<m:sSup><m:sSupPr/><m:e>"
                f"{base_xml}</m:e>"
                f"<m:sup>{_render_with_scripts(sups[0], italic)}</m:sup></m:sSup>"
            )
        else:
            parts.append(base_xml)
    return "".join(parts)


def latex_to_omml(tex):
    """Convert a LaTeX fragment to an OMML XML string."""
    if tex is None:
        tex = ""
    tex = tex.strip()
    tex = re.sub(r"\\displaystyle", "", tex)

    p = Parser(tex)
    nodes = p.parse()
    body = _render_with_scripts(nodes)
    return (
        f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">'
        + body
        + "</m:oMath>"
    )


if __name__ == "__main__":
    import sys
    for t in sys.argv[1:]:
        print(latex_to_omml(t))
