# MSc Dissertation — Development of a Mini Airship with a Foamboard Exoskeleton

LaTeX source for the dissertation of **Aadil Ali Ismaily (10945252)**, MSc
Aerospace Engineering, University of Manchester (2025–26). Supervisor:
Dr S. Olutunde Oyadiji.

**This submission covers the report up to and including the Literature Review**
(Chapters 1–2), plus all required preliminary pages.

## Structure
```
main.tex                     Preamble + preliminary pages + \input of chapters
chapters/
  nomenclature.tex           Symbols + abbreviations
  abstract.tex               Abstract (<300 words)
  declaration.tex            Declaration of originality
  copyright.tex              University copyright statement (4 clauses)
  acknowledgements.tex
  introduction.tex           Chapter 1 (background, problem, motivation, aims, structure)
  litreview.tex              Chapter 2 (critical review + knowledge gap)
refs.bib                     Harvard/author–date bibliography (10 sources)
```

## Compiling
Any of the following produce `main.pdf`:
```bash
tectonic -X compile main.tex        # self-contained; used to build this repo
latexmk -pdf main.tex               # standard TeX Live
```
Bibliography is handled automatically (natbib + BibTeX, `abbrvnat` author–date style).

## Formatting compliance (Handbook §5.5–5.6)
- 11 pt body, **1.5 line spacing**, ≥2 cm margins, **left-justified**.
- Chapters/sections/sub-sections numbered; figures/tables numbered and captioned.
- **Word count printed at the foot of the Contents page** (§4.b of the Presentation Guidance).
- **Harvard (author–date) referencing**, per Department rule overriding the
  template's default numeric style.

### Font note (action for final submission)
The Department mandates **Arial / Arial Nova**. Arial is not freely
redistributable, so for a fully reproducible build this project uses
**Helvetica / Nimbus Sans** (`helvet`), which is metrically and visually very
close to Arial. For the final Canvas submission, either (a) compile with
LuaLaTeX/XeLaTeX and `fontspec` with Arial installed, or (b) if using the Word
template, set Arial directly. The metric-compatible open font **Arimo** is an
exact drop-in for true Arial if a free alternative is preferred.

## Still to be written (later chapters, not in this submission)
Methods, Results, Discussion, Conclusions, and Appendix A (project outline + risk
assessment, required by Handbook §5.5).
