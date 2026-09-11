# Euclid 布展建议：参考模板执行约定

## Reference

- Retained DOCX: `C:\Software\Tencent\File\xwechat_files\wxid_4shecikg27xy22_8dab\msg\file\2026-08\LSST布展建议.docx`
- SHA-256: `907DFF511AA92B6C3349329650C9717D7678129673244F7600C2D4D15A64FAA4`
- Size: 18,185,459 bytes; 6 rendered pages; 1 section.
- Evidence: `reference.pdf`, `reference-render/page-1.png` … `page-6.png`,
  `reference-style.json`, and `reference-package-inventory.csv` in this directory.

## Page system

- US Letter portrait, 8.50 × 11.00 in.
- Margins: left/right 1.00 in; top/bottom 0.75 in.
- One column; single section; new-page section start.
- Header distance 0 in; footer distance 0.5 in.
- Different first-page header enabled. The ordinary header contains a 6.50 in wide,
  approximately 0.04 in green rule; the first page carries an equivalent green rule in the body.
- No footer text, page field, TOC, footnotes, endnotes, comments, or content controls.

## Typography and recurring components

- Body role: source `normal` style, predominantly SimSun / Arial Unicode MS, dark gray,
  left aligned, with direct formatting used for emphasis. New Chinese body copy uses SimSun 10 pt,
  1.35 line spacing and 5–8 pt paragraph spacing to preserve the source density while improving consistency.
- Title: source `Title`, 36 pt, color `#353744`, single line, 16 pt before.
- Subtitle: source `Subtitle`, 13–14 pt, color `#666666`, single line.
- Heading 1: source `Heading 1`, 14 pt bold, color `#353744`, 24 pt before.
- Heading 2: source `Heading 2`, 14 pt bold, color `#00AB44`, 16 pt before.
- Accent green: `#00AB44`; recurring rule is the main visual identifier.
- Links: blue, underlined, kept as visible URLs because the source document uses visible links.
- Lists: source uses hand-formatted bullets/numbers rather than reusable list styles. New content may use
  compact bullets with a 0.25 in hanging indent, preserving density and hierarchy.
- Tables: none in the source. New document avoids large tables; comparisons are rendered as short labeled blocks.
- Figures: centered inline images, normally 5.7–6.5 in wide; captions are compact 8 pt gray paragraphs.

## Content flow and editable slots

1. First-page identity block: project/date, title, subtitle.
2. `OVERVIEW`: mission purpose, current public data, and the curatorial thesis.
3. `从巡天到科学发现`: survey design, instruments, and data-processing chain.
4. `为什么必须巡天`: one concise scientific explanation.
5. `国际展陈参照`: official museum/agency precedents and extracted design principles.
6. `布展总方案`: a single three-act visitor journey rather than three disconnected web pages.
7. Three exhibit modules: form, visitor action, scientific result, data basis, implementation level,
   and prohibited overclaim for each.
8. Implementation, deliverables, risks, and official references.

All source body slots are rewritten. Source personal information, LSST-specific prose, screenshots,
and URLs are removed. Source styles, page geometry, header rule, theme, numbering definitions,
and other package furniture are preserved where compatible.

## Package preservation

- Baseline part path/size/hash inventory: `reference-package-inventory.csv` (25 parts).
- Preserve-only: `[Content_Types].xml`, package relationships, theme, styles, numbering, settings,
  webSettings, fontTable, document properties, header/footer structure, and header green-rule relationship.
- Editable/replaced: `word/document.xml`, its image relationships, and body image media required by the new content.
- No source comments, fields, footnotes, endnotes, content controls, or tables require preservation.

## Fidelity gates

- Reference file must retain the recorded SHA-256.
- Final page size, margins, orientation, single-section geometry, first-page header behavior, title hierarchy,
  green accent, body density, visible-link treatment, and header rule must remain recognizably source-derived.
- Every final page is rendered through Microsoft Word and inspected at full resolution.
- No clipped text, orphan headings, unexpected blank pages, distorted figures, or broken visible URLs.
- Scientific claims distinguish task goals, current public releases, local sample measurements, simulations,
  and future products. No individual galaxy shape is presented as proof of weak lensing.
