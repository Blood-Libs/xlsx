# NOTICE

This package (`xlsx`) is an independent, clean-room implementation written in **Blood (`v0.0.26`)**
for reading and writing OOXML (`.xlsx`, ECMA-376) spreadsheets in memory (`caps: []`, `0 unsafe`).

Its architecture, OOXML format handling, number-format detection rules, Excel 1900/1904 serial
date algorithms, ST_Xstring `_xHHHH_` escaping/unescaping semantics, and test cases were studied
from and inspired by the following open-source Rust projects:

## 1. `calamine` (OOXML Reader Reference)
- **Repository:** https://github.com/tafia/calamine
- **Version / Tag studied:** `v0.41.0`
- **Commit SHA:** `9022e357094bf006bb6f66ea040ba362c52c95ce`
- **Original License:** MIT License (`LICENSE-MIT.md`)
- **Original Copyright:** Copyright (c) 2016–2026 Johann Tuffe and `calamine` contributors
- **Areas studied:**
  - OOXML package/workbook relationship resolution (`_rels/.rels`, `xl/_rels/workbook.xml.rels`)
  - Shared strings rich-text `<r><t>`, `<rPh>` phonetic run skipping, `xml:space="preserve"`
  - Built-in and custom Excel date/time number format classification (`src/formats.rs`)
  - Excel 1900 (including Lotus 1-2-3 1900-02-29 bug) & 1904 serial date decoding (`src/datatype.rs`)
  - `ST_Xstring` `_xHHHH_` unescaping including UTF-16 surrogate pairs (`src/utils.rs`)
  - Cell types (`s`, `b`, `e`, `str`, `inlineStr`, `d`, `n`), A1 coordinate validation, merged ranges, and shared-formula translation

## 2. `rust_xlsxwriter` (OOXML Writer Reference)
- **Repository:** https://github.com/jmcnamara/rust_xlsxwriter
- **Version studied:** `0.107.0`
- **Commit SHA:** `4c7656e53e250cea07273a72746017145b940134`
- **Original License:** Dual-licensed under MIT License (`LICENSE_MIT`) or Apache License 2.0 (`LICENSE_Apache2.0`)
- **Original Copyright:** Copyright (c) 2022–2026 John McNamara (`jmcnamara@cpan.org`)
- **Areas studied:**
  - Strict OOXML element ordering in `[Content_Types].xml`, `_rels/.rels`, `xl/workbook.xml`, `xl/_rels/workbook.xml.rels`, `xl/styles.xml`, `xl/sharedStrings.xml`, `xl/worksheets/sheetN.xml`, and `xl/worksheets/_rels/sheetN.xml.rels`
  - Required Excel style palette invariants (`fills[0] = none`, `fills[1] = gray125`, `cellStyleXfs`, `cellXfs`, `numFmts` starting at ID `164`)
  - Excel 1900/1904 serial date encoding (`src/datetime.rs`)
  - `ST_Xstring` XML/control-character escaping (`src/xmlwriter.rs`)
  - Freeze panes, auto-filters, merged cells, column widths, row heights, and external/internal hyperlinks

All Blood source code in this repository is newly authored under the MIT License (see [LICENSE](LICENSE)).
