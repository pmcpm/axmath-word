---
name: axmath-word
description: >-
  Insert, replace, list, renumber, generate, or export native AxMath equations in Word .docx.
  Use when writing Word reports with native AxMath, including 表格内数学符号、行内公式、行间公式、带编号公式,
  and for AxMath section breaks, equation layout, or LaTeX export and repair.
---

# AxMath in Word

Use [scripts/axmath_docx.py](scripts/axmath_docx.py) (located under this skill's `scripts/` directory) with Python 3.10+ and `lxml`. It edits a DOCX copy directly. Insertion and replacement use existing editable AxMath OLE objects and their matching previews. For a new formula, provide TeX in the edit plan and let the tool generate an AxMath object in a temporary workspace. Listing, inserting, replacing, renumbering, and normalizing pasted TeX work directly on files.

Run `list` on the input and donor documents. Indexes are 1-based and refer to the original main-document order. An omitted donor means the input document. Resolve a relative donor path from the plan file. Use a unique plain-text marker for insertion. A display marker goes alone in a main-body paragraph; a section marker may go either alone or inline at the start of a normal body paragraph. Use a unique marker for each inserted section or equation. Multiple disjoint inline markers can share a paragraph.

~~~powershell
py scripts/axmath_docx.py list input.docx
py scripts/axmath_docx.py list formula-bank.docx
py scripts/axmath_docx.py apply input.docx --plan plan.json --output output.docx
~~~

## Write reports with native AxMath

When the report uses native AxMath, use it for every mathematical expression you write or revise in scope, including in Word table cells and symbol definitions. This includes single-letter variables and indices (`M`, `n`), Greek symbols, and scripted terms (`z_{m}`, `c_{n,j}`). Use regular Word text for prose, labels, acronyms, and literal identifiers. Follow the user's explicit formatting exceptions.

- Plan inline symbols while drafting the table. Give each occurrence a unique marker and create a `kind: "inline"` operation with `tex` or an existing donor. Apply multiple symbols in the same cell paragraph in one pass.
- For new objects, set `font_pt` to the surrounding cell text size, for example `10.5` for 五号. For a reused object, choose a donor with a suitable size. Use the inline spacing protection and check narrow cells for wrapping or clipping. Keep the symbol as an AxMath object when adjusting the layout.
- Before delivery, use `list` on the output and compare the planned objects with the actual objects in the affected table paragraphs. Confirm that each marker is gone and each intended occurrence has an embedded `Equation.AxMath` object. A document-wide count alone can miss an omitted table symbol. If generation or reuse is unavailable, report the unresolved locations explicitly and avoid silent substitution with styled Word text or OMML.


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
    "layout": "tabs"
  },
  "inline_spacing": "preserve",
  "hide_section_breaks": true
}
~~~

- Put the section marker before the first formula of the new section (either alone on its own paragraph or inline at the start of a normal body paragraph — avoid placing it inside headings so it does not enter the TOC). It inserts native AxMath equation section fields (`AMEditEquationSection2`) styled with hidden red `AMEquationSection` (`<w:vanish/><w:color w:val="FF0000"/>`), matching AxMath's Quick Insert Section Break without creating a Word page-layout section. By default (`hide_section_breaks: true`), `apply` also repairs and hides any residual `AMEditEquationSection2` section breaks across the document, folding standalone section-break paragraphs into the start of the following normal body paragraph (or collapsing empty spacing when followed by a heading/table) so no visible label or blank line remains.
- Choose `section-dot` for numbers such as `(3.1)`, `section-dash` for `(3-1)`, or `continuous` for `(1)`, `(2)`, `(3)`. Continuous numbering preserves hidden section markers and makes their equation reset fields non-resetting. If AxMath later inserts a fresh section marker itself, reapply `continuous` to synchronize its reset field. If you omit `format`, an inserted number inherits the closest supported profile, preferring the previous one. The default without existing numbers or a section is `continuous`.
- Set `font` to a Word font family. It formats the visible digits, separators, and parentheses. An inserted number can inherit the preceding number's explicit font. A font-only plan uses the same object form with `numbering.font` alone.
- Display and numbered equations use Word positional tabs relative to the active section margins in single-column text. The formula stays centered and the number stays right-aligned when the margins change. Multi-column sections use fixed tab stops calculated from the section geometry. Both use the AMDisplayEquation style, zero indents, left paragraph alignment, and zero lines before and after by default. Set layout to tabs (alias responsive) to migrate existing display equations and unwrap legacy equation tables. To customize spacing, set "display_spacing": {"before_lines": 0.5, "after_lines": 0.5} or use before_pt and after_pt.
- For inline or unnumbered display insertion, use `kind` `inline` or `display` with the same `marker` and `donor` keys. To replace an AxMath object, use `{"replace": 3, "donor": "formula-bank.docx", "equation": 2}`. Replacement preserves the slot and number. The new equation and its dimensions follow the donor.
- Inline AxMath OLE objects often exceed Chinese `docGrid/@w:linePitch` (e.g. `15.7 pt` vs `15.6 pt`) and trigger grid snapping or `1.5x` auto line-height expansion. By default (`inline_spacing: "preserve"`), `apply` disables `w:snapToGrid` on edited inline-equation paragraphs and converts proportional/at-least spacing to matching `w:lineRule="exact"` whenever the tallest inline formula fits safely without clipping (tall inline fractions and standalone table-cell display formulas are left unclipped). Use `"inline_spacing": "all"` to normalize all existing inline-equation paragraphs in a document, or `"off"` to leave spacing untouched. An exact line shorter than a newly inserted tall object is treated as a minimum height so the object can fit.

Numbering uses Word's live AxMath sequence fields and recognizes their saved forms after Word updates fields and resaves. For unfamiliar equation typography, render in Word. In AxMath LaTeX input, group a scripted integral operand as `\int_{0}^{1}{x^{2}}\,\mathrm{d}x` and check the script's attachment in the render.

## Generate a new AxMath formula

When the formula is available as TeX, place `tex` directly in the `apply` operation. For new or revised formulas this is the default automatic route when a Windows environment has Word, registered AxMath, and pywin32. The agent provides the TeX, runs `apply`, and checks the resulting report. An existing equation may still be reused by `donor` and `equation`. Ordinary formula insertion needs no user clicks or per-formula approval.

~~~json
{
  "operations": [
    {"marker": "[[AX_VAR]]", "kind": "inline", "tex": "G_{i}", "font_pt": 12},
    {"marker": "[[AX_INT]]", "kind": "numbered", "tex": "\\int_{0}^{1}{x^{2}}\\,\\mathrm{d}x=\\frac{1}{3}"}
  ],
  "numbering": {"format": "section-dash", "layout": "tabs"}
}
~~~

Use the same `tex` key with `replace` to generate a replacement. `font_pt` defaults to 11. The tool creates a clean temporary document in a private Windows desktop, generates the native OLE objects, reads the saved TeX back, and then edits a new copy of the target DOCX. The result includes `verified_tex` for generated objects. If conversion fails or the comparison finds a difference, the tool stops without writing the output document and reports the operation index. The agent can fix the TeX and retry without changing the source. New object generation needs working Word and AxMath; use existing objects or move the generation to a suitable Windows environment when either is unavailable.

Use an explicit operand group for integrals and sums containing scripts, such as \int_{0}^{1}{x^{2}}. Independent inline markers may share a paragraph and are applied right to left. Keep Word settings and live citations intact. Use targeted Word verification on a disposable copy when working with compatibility templates; avoid updating all fields to validate equation layout.

## Export TeX

~~~powershell
py scripts/axmath_docx.py export-tex input.docx 2 4 --output equations.tex --report equations.json
py scripts/axmath_docx.py normalize-tex pasted.tex --kind display --output cleaned.tex
~~~

Omit the indexes to export all recognized AxMath objects in the main document. The default backend uses AxMath OLE when it is registered on Windows and pywin32 is present. If the private OLE worker cannot run and olefile is installed, it falls back to offline export. Use an explicit offline backend to avoid OLE activation entirely. Use the offline backend when AxMath cannot be installed or when the user asks for zero AxMath activation. Offline export requires lxml and olefile. It reads the embedded Contents stream and reconstructs TeX for recognized records without Word, AxMath, the clipboard or an OCR model.

~~~powershell
py -m pip install lxml olefile
py scripts/axmath_docx.py export-tex input.docx --backend offline --output equations.tex --report equations.json
py scripts/axmath_docx.py extract-previews input.docx 4 --output-dir formula-previews
~~~

An offline result has status reconstructed and records reconstructed_tex. The offline parser covers the observed storage profile and verified structures, including fractions, roots, upper and lower scripts, integrals, sums with or without upper bounds, the supported matrix layout, absolute-value bars, interval brackets, overbars, right arrows, and tested comparison operators. It reports unknown records as unsupported with tex set to null. For those indexes, extract the embedded preview for manual transcription or use the AxMath OLE backend on a machine with AxMath. Label visual transcriptions as approximate.

With the OLE backend, the exporter uses the installed AxMath server and pywin32 on a private background Windows desktop. It does not launch Word. It uses the clipboard briefly, restores it on normal completion, and closes its own AxMath process. Use normalize-tex when TeX is already available.

The JSON report includes normalized `tex`, `repairs`, `warnings`, and available Word numbering metadata. The OLE backend also preserves `raw_tex`. The TeX snippet leaves Word equation numbering to the receiving LaTeX document. When a left-hand expression is followed by AxMath's matrix with explicit left alignment and relation-led rows, the normalizer emits an `amsmath` `align*` display or an `aligned` inline block. It also removes copied tab entities and redundant math wrappers, and groups an unambiguous scripted operand of an integral or sum. It keeps ordinary matrices and flags ambiguous column prefixes, unmatched groups or environments, and bare alignment marks. Review warnings and compile representative output with `amsmath`.
