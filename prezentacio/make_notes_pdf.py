"""Jegyzetes PDF: minden oldalon a dia képe (prezentacio.pdf) + az előadói jegyzet (prezentacio.pptx).

Futtatás (a prezentacio mappában, a prezentacio.pdf exportja után):
    python make_notes_pdf.py
Kimenet: prezentacio_jegyzettel.pdf   (XeLaTeX kell hozzá, pl. MiKTeX)
"""
from __future__ import annotations

import re
import subprocess
from pathlib import Path

from pptx import Presentation

HERE = Path(__file__).resolve().parent
TEX = HERE / "prezentacio_jegyzettel.tex"

_ESC = {"\\": r"\textbackslash{}", "&": r"\&", "%": r"\%", "$": r"\$", "#": r"\#", "_": r"\_",
        "{": r"\{", "}": r"\}", "~": r"\textasciitilde{}", "^": r"\textasciicircum{}"}


_SYM = set("⌊⌋✓✗")  # a Calibriből hiányzó jelek -> Cambria Math / Segoe UI Symbol


def esc(s: str) -> str:
    out = "".join(_ESC.get(ch, r"{\symfont " + ch + "}" if ch in _SYM else ch) for ch in s)
    while "--" in out:  # a TeX-ligatúra (-- -> –) kikapcsolása, pl. a CLI-kapcsolóknál
        out = out.replace("--", "-{}-")
    return out


def is_heading(line: str, first: bool) -> bool:
    if line.startswith(("•", "–", "-")) or len(line) > 90:
        return False
    letters = [c for c in line if c.isalpha()]
    upper = sum(c.isupper() for c in letters) / max(len(letters), 1)
    return first or line.endswith(":") or upper > 0.6


def notes_to_tex(text: str) -> str:
    out = []
    for n, raw in enumerate(text.splitlines()):
        line = raw.rstrip()
        if not line.strip():
            out.append(r"\medskip")
            continue
        stripped = line.lstrip()
        indent = len(line) - len(stripped)
        if is_heading(stripped, n == 0):
            out.append(r"\par\smallskip\noindent\textbf{" + esc(stripped) + r"}\par")
        elif stripped.startswith(("•", "–", "-")):
            left = "1.2em" if indent >= 2 or stripped.startswith("–") else "0em"
            out.append(r"\par\noindent\hangindent=" + ("2.4em" if left != "0em" else "1.2em")
                       + r"\hangafter=1\hspace*{" + left + "}" + esc(stripped) + r"\par")
        else:
            out.append(r"\par\noindent " + esc(stripped) + r"\par")
    return "\n".join(out)


def main() -> None:
    prs = Presentation(str(HERE / "prezentacio.pptx"))
    parts = [r"""\documentclass[10pt,a4paper]{article}
\usepackage[margin=1.6cm,top=1.3cm,bottom=1.5cm]{geometry}
\usepackage{fontspec}
\setmainfont{Calibri}
\newfontfamily\symfont{Cambria Math}
\usepackage{graphicx}
\usepackage{fancyhdr}
\usepackage{xcolor}
\pagestyle{fancy}\fancyhf{}
\renewcommand{\headrulewidth}{0pt}
\fancyfoot[L]{\small\color{gray}MANET -- előadói jegyzet}
\fancyfoot[R]{\small\color{gray}\thepage}
\setlength{\parindent}{0pt}
\linespread{1.08}
\begin{document}
"""]
    for i, slide in enumerate(prs.slides, start=1):
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        parts.append(r"\noindent{\large\bfseries " + f"{i}. dia" + r"}\par\smallskip")
        parts.append(r"\noindent\fbox{\includegraphics[page=" + str(i)
                     + r",width=0.93\linewidth]{prezentacio.pdf}}\par\medskip")
        parts.append(notes_to_tex(notes))
        parts.append(r"\clearpage")
    parts.append(r"\end{document}")
    TEX.write_text("\n".join(parts), encoding="utf-8")
    for _ in range(2):
        subprocess.run(["xelatex", "-interaction=nonstopmode", TEX.name], cwd=HERE, check=False,
                       stdout=subprocess.DEVNULL)
    for ext in (".aux", ".log", ".out"):
        (HERE / ("prezentacio_jegyzettel" + ext)).unlink(missing_ok=True)
    print("kész:", HERE / "prezentacio_jegyzettel.pdf")


if __name__ == "__main__":
    main()
