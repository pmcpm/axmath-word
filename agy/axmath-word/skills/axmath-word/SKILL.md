---
name: axmath-word
description: >-
  Insert, replace, list, renumber, or export native AxMath equations in Word .docx offline.
  Use for editable AxMath 行内公式、行间公式、带编号公式, AxMath formula section breaks,
  numbering separators or number font, margin-responsive equation layout, and AxMath LaTeX
  export and alignment repair.
---

# AxMath in Word

Use [scripts/axmath_docx.py](scripts/axmath_docx.py) (located under this skill's `scripts/` directory) with Python 3.10+ and `lxml`. It edits a DOCX copy directly. Insertion and replacement use existing editable AxMath OLE objects and their matching previews. Prepare entirely new equations in AxMath as donors. Listing, inserting, replacing, renumbering, and normalizing pasted TeX work directly on files.

Run `list` on the input and donor documents. Indexes are 1-based and refer to the original main-document order. An omitted donor means the input document. Resolve a relative donor path from the plan file. Use a unique plain-text marker for insertion. A display or section marker goes alone in a main-body paragraph. Use a separate marker for each inserted section and equation.

~~~powershell
py scripts/axmath_docx.py list input.docx
py scripts/axmath_docx.py list formula-bank.docx
py scripts/axmath_docx.py apply input.docx --plan plan.json --output output.docx
~~~

## Formula and numbering edits

An operation array is accepted on its own. Use the object form for document numbering settings. Either key can be omitted.

~~~json
{
  "operations": [
    {"section_break": "[[AX_SECTION]]"},
    {"marker": "[[AX_EQ]]", "kind": "numbered", "donor": "formula-bank.docx", "equation": 2}
  ],
  "numbering": {
    "format": "section-dot",
    "font": "Times New Roman",
    "layout": "responsive"
  }
}
~~~

- Put the section marker before the first formula of the new section. It inserts the AxMath equation section fields used by Quick Insert Section Break, without creating a Word page-layout section.
- Choose `section-dot` for numbers such as `(3.1)`, `section-dash` for `(3-1)`, or `continuous` for `(1)`, `(2)`, `(3)`. Continuous numbering preserves hidden section markers and makes their equation reset fields non-resetting. If AxMath later inserts a fresh section marker itself, reapply `continuous` to synchronize its reset field. If you omit `format`, an inserted number inherits the closest supported profile, preferring the previous one. The default without existing numbers or a section is `continuous`.
- Set `font` to a Word font family. It formats the visible digits, separators, and parentheses. An inserted number can inherit the preceding number's explicit font. A font-only plan uses the same object form with `numbering.font` alone.
- New numbered displays use a borderless, full-text-width table with symmetric side cells, a centered formula and a right-aligned number. A new unnumbered display uses a centered paragraph. Set `layout` to `responsive` to convert existing standalone AxMath numbered paragraphs as well. Check that the equation and number fit after changes to page margins. Check bookmarked equation references before renumbering or moving fields across cells.
- For inline or unnumbered display insertion, use `kind` `inline` or `display` with the same `marker` and `donor` keys. To replace an AxMath object, use `{"replace": 3, "donor": "formula-bank.docx", "equation": 2}`. Replacement preserves the slot and number. The new equation and its dimensions follow the donor.

Numbering uses Word's live AxMath sequence fields and recognizes their saved forms after Word updates fields and resaves. For unfamiliar equation typography, render in Word. In AxMath LaTeX input, group a scripted integral operand as `\int_{0}^{1}{x^{2}}\,\mathrm{d}x` and check the script's attachment in the render.

## Export TeX

~~~powershell
py scripts/axmath_docx.py export-tex input.docx 2 4 --output equations.tex --report equations.json
py scripts/axmath_docx.py normalize-tex pasted.tex --kind display --output cleaned.tex
~~~

Omit the indexes to export all recognized AxMath objects in the main document. Word is not launched. This command uses the locally installed AxMath OLE server and `pywin32` on Windows. The exporter opens only the embedded objects on a private background Windows desktop, uses the system clipboard briefly, restores it on normal completion, and closes its own AxMath process. Prefer `normalize-tex` when the TeX is already available. That command only reads text and does not require AxMath or use the clipboard.

The JSON report preserves `raw_tex`, normalized `tex`, `repairs`, `warnings`, and available Word numbering metadata. The TeX snippet leaves Word equation numbering to the receiving LaTeX document. When a left-hand expression is followed by AxMath's matrix with explicit left alignment and relation-led rows, the normalizer emits an `amsmath` `align*` display or an `aligned` inline block. It also removes copied tab entities and redundant math wrappers, and groups an unambiguous scripted operand of an integral or sum. It keeps ordinary matrices and flags ambiguous column prefixes, unmatched groups or environments, and bare alignment marks. Review warnings and compile representative output with `amsmath`.
