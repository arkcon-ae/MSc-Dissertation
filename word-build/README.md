# Word build (MACE format)

`10945252.docx` (in the repo root) is the drafted dissertation content
(preliminary pages + Chapter 1 Introduction + Chapter 2 Literature Review)
ported into the **official MACE Word template**, preserving the template's
styles, title page, University logo (header) and live Table of Contents field.

## Regenerating the .docx
From the repository root:
```bash
pip install python-docx
python3 word-build/build_docx.py     # writes 10945252.docx
```
The script:
- edits the title-page fields (title, degree, year, student ID) and adds the
  supervisor and department lines;
- sets the word count on the Contents page;
- replaces the Abstract, Declaration and Acknowledgements text;
- keeps the template's Intellectual Property statement and the live TOC;
- removes the lorem-ipsum placeholder chapters and inserts the real
  Chapters 1–2, four summary tables, five figures, the Harvard reference list,
  and the required Appendix A/B placeholders.

`figures/` holds the standalone TikZ/pgfplots sources (`fig*.tex`) and the
300-dpi PNGs embedded into the document.

## After opening in Word
- **Update the Table of Contents**: click it and press `F9` (or right-click →
  *Update Field* → *Update entire table*) so headings and page numbers populate.
- **Font**: the template already uses Arial, so the Word version is Arial
  throughout (unlike the LaTeX version, which substitutes Helvetica/Nimbus Sans).
- The uploaded filename matches the required `studentID.docx`/`.pdf` convention
  (Handbook §5.5). Export to PDF for the final Canvas submission.
