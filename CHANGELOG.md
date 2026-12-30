# Changelog

All notable changes to `xlsx` (Blood) are documented in this file.

## [0.2.0] - 2026-12-30

### Performance

Reader, writer, shared-string, and XML escaping optimization pass preserving 100% public API compatibility, ECMA-376 round-trip fidelity, `caps: []`, and `0 unsafe`:

- **Chunked XML/OOXML escaping & lazy `_xHHHH_` decoding (`xml_escape.blood`, `coords.blood`):**
  - Switched `write_ooxml_text` and `write_ooxml_attr_value` from byte-by-byte pushes to chunked slice copies (`out.push_bytes(bs[start..i])`) for unescaped spans.
  - Rewrote `unescape_ooxml_string` to scan underscores with `std.bytes.find_byte` and lazily allocate `std.bytes.Bytes` only when a real `_xHHHH_` escape is present (eliminating wasted buffer allocations on strings containing plain underscores).
  - Added fast-path check in `normalize_opc_path` when paths are already lowercase with forward slashes, and single-byte A..Z fast path + `@inline` in `push_col_letters`/`push_cell_ref`/`check_cell_bounds`.
- **Worksheet & shared-string reader fast paths (`reader.blood`):**
  - Moved `<c>` and `<row>` checks first inside `in_sheet_data` in `parse_worksheet_xml` (avoiding 8–9 unrelated tag comparisons per cell) and scanned `r`/`s`/`t` attributes in a single `tok.attrs(buf)` pass (`scan_cell_attrs`).
  - Eliminated per-cell `trimmed.to_owned()` heap allocations in `parse_v_value` and `parse_bool_cell` by parsing directly from `view str`.
  - Added single-token fast path in `read_element_text` (zero `Bytes` buffer allocation for plain `<v>`/`<t>` elements) and single-run fast path in `read_ooxml_string_body` (zero `Bytes` allocation for plain `<si><t>...</t></si>` items).
  - Preallocated `shared_strings` from `<sst uniqueCount="...">` and `sparse` cells from `<dimension ref="..."/>` (bounded to protect against hostile headers).
- **Worksheet writer fast paths (`writer.blood`):**
  - Added a monotonic `coord_key > max_coord_key` append fast path in `WorksheetWriter.put_cell`, skipping redundant `cell_index.get_cloned` lookups while keeping overwrite semantics intact.
  - Tracked row-major ordering while preparing cells in `build_worksheet_xml` and skipped `prepared.sort_by` when cells are already sorted.
  - Pre-sized `SharedStringTable` capacity from total worksheet cell count and skipped per-row `row_heights` map lookups when no custom row heights are set.

### Infrastructure & Tests

- Added GitHub Actions CI workflow (`.github/workflows/ci.yml`) running `blood check`, `blood test --engine vm`, `blood test --engine native`, `blood lint`, and purity checks (`caps: []`, `0 unsafe`).
- Added `perf_fastpath_tests.blood` covering chunked XML/attribute escaping, lazy `_xHHHH_` decoding (including UTF-16 surrogates and plain underscores), monotonic vs out-of-order/overwritten writer cells, rich-text + phonetic `<rPh>` shared strings, and zero-allocation `<v>` parsing edge cases.

## [0.1.0] - 2026-12-29

- Initial pure-Blood (`caps: []`, `0 unsafe`) OOXML `.xlsx` reader and writer for Blood `v0.0.26`: `Workbook` & `Worksheet` reader over `zip`/`xml`, shared strings with `_xHHHH_` & rich text, styles/number formats/1900 & 1904 dates, shared formula translation, merged cells, hyperlinks, auto-filter, freeze panes, CSV/JSON export, `WorkbookWriter`/`WorksheetWriter`, security bounds (`ReadOptions`), and 18 test suites.
