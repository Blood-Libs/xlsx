# xlsx (Blood)

<!-- blood-libs:header:start -->
<p align="left"><a href="https://github.com/Blood-Libs/xlsx/actions/workflows/ci.yml"><img src="https://github.com/Blood-Libs/xlsx/actions/workflows/ci.yml/badge.svg" alt="CI"></a> <img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/blood-v0026.svg" alt="Blood v0.0.26"> <img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/caps-empty.svg" alt="caps: []"> <img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/unsafe-zero.svg" alt="0 unsafe"> <img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/wasm-freestanding.svg" alt="wasm32 0 imports"> <img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/license-mit.svg" alt="MIT"> <a href="https://nerdofertas.com/"><img src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/badges/sponsor-nerd-ofertas.svg" alt="sponsor: Nerd Ofertas"></a></p>

> **Install (`Blood v0.0.26`):** `blood pkg add github:Blood-Libs/xlsx@v0.2.0`
> **Docs & Benchmarks:** [blood-libs.github.io/xlsx/](https://blood-libs.github.io/xlsx/) · **Catalog:** [Blood-Libs Catalog](https://github.com/Blood-Libs/.github/blob/main/CATALOG.md) · **All 340 benchmarks:** [Blood-Libs/benchmarks](https://github.com/Blood-Libs/benchmarks) · **Category:** Data, Formats & Docs

| Target | Blood `v0.0.26` | Rust `1.101` | Delta |
|---|---:|---:|---|
| Native x86_64 | 1.684 ms | 2.090 ms | **Blood 1.24× faster** |
| WASM32 `Oz` gz | 214.3 KiB | N/A (bindgen) | Blood only |
| Native ELF / RSS | 894.0 KiB / 3772 KiB | 2052.6 KiB / 4880 KiB | -56% ELF |
| LLVM Tests | 21/21 passed (2.58s) | N/A | `0 failed` |
<!-- blood-libs:header:end -->

Pure-Blood (`v0.0.26`) OOXML (`.xlsx`, ECMA-376) spreadsheet **reader and writer** operating strictly
in memory (`[u8]` / `Vec<u8>`, `caps: []`, `0 unsafe`), compatible with native and
`wasm32-unknown-unknown` targets.

Inspired by [`tafia/calamine`](https://github.com/tafia/calamine) (MIT, reader) and
[`jmcnamara/rust_xlsxwriter`](https://github.com/jmcnamara/rust_xlsxwriter) (MIT/Apache-2.0, writer),
built on Blood's official first-party `pkg/zip` and `pkg/xml` packages.

## Highlights

- **100% Pure (`caps: []`, `0 unsafe`):** Zero filesystem, network, C FFI, or ambient capability
  dependencies in the core library.
- **Bounded & Security-Hardened Reader (`Workbook.from_bytes` / `Workbook.from_bytes_with`):**
  - Zip-bomb protection via configurable `zip.Options` limits (`max_entries`, `max_archive_bytes`,
    `max_entry_bytes`, `max_inflated_bytes`, `max_inflate_bytes`).
  - Range-bomb, cell-bomb, string-bomb, style-bomb, and sheet-bomb caps in `ReadOptions`.
  - No external XML entity expansion (XXE-safe `pkg/xml` scanner) and `std.SecureMap` keyed lookups.
  - Verified against 94 real-world `.xlsx` fixtures from `calamine/tests/` (88/88 valid workbooks
    parsed cleanly; 6/6 malformed/security fixtures refused closed).
- **Deterministic OOXML Writer (`WorkbookWriter` / `WorksheetWriter`):**
  - Multi-sheet workbooks with deduplicated `sharedStrings.xml`, deduplicated `styles.xml`
    (`numFmts`, `fonts`, `fills` with mandatory `none`/`gray125`, `borders`, `cellXfs`),
    `docProps/core.xml`, `docProps/app.xml`, and deterministic `pkg/zip` output.
  - Full ECMA-376 `ST_Xstring` escaping (XML 1.0 specials, control characters `0x00..=0x1F` as
    `_xHHHH_`, literal `_xHHHH_` preservation as `_x005F_xHHHH_`, and `xml:space="preserve"`).

## Usage

Add the dependency in `package.blood` (Git or local path):

```blood
Package {
    name: "my_app"
    caps: []
    deps: [
        Dep { name: "xlsx", source: .Git { url: "https://github.com/Blood-Libs/xlsx.git", tag: "v0.2.0" } }
    ]
}
```

### Writing a Workbook

```blood
namespace demo

pub fn build_report() -> Vec<u8> fails { xlsx.Error } {
    let wb = xlsx.WorkbookWriter.new()
    wb.set_creator("Acme Analytics")
    wb.set_title("Q4 Summary")

    let header = xlsx.Style.new()
        .with_bold(true)
        .with_font_color("FFFFFF")
        .with_fill_color("1F4E78")
        .with_border_all(.Thin, .Some("000000"))
        .with_halign(.Center)

    let money = xlsx.Style.new().with_num_format("R$ #,##0.00")

    let idx = wb.add_worksheet("Vendas")?
    wb.with_worksheet(idx) { mut ws =>
        ws.set_column_width(0, 24.0)?
        ws.set_column_width(1, 16.0)?
        ws.set_freeze_panes(1, 0)?
        ws.set_autofilter(0, 0, 2, 2)?

        ws.write_str_styled(0, 0, "Produto", header)?
        ws.write_str_styled(0, 1, "Valor", header)?
        ws.write_str_styled(0, 2, "Data", header)?

        ws.write_str(1, 0, "Café Especial")?
        ws.write_float_styled(1, 1, 49.90, money)?
        ws.write_datetime(1, 2, xlsx.DateTimeParts.ymd(2026, 12, 29))?

        ws.write_str(2, 0, "Total")?
        ws.write_formula_with_result(2, 1, "=SUM(B2:B2)", xlsx.CellValue.Float(49.90), .Some(money))?
        ws.write_url(2, 2, "https://blood-lang.org", .Some("Docs"), .None, .None)?
    }?

    wb.to_bytes()?
}
```

### Reading a Workbook & Exporting CSV/JSON

```blood
namespace demo

pub fn inspect(data: [u8]) -> (str, str) fails { xlsx.Error } {
    let wb = xlsx.Workbook.from_bytes(data)?
    let ws = wb.worksheet("Vendas")?

    // Access by (row, col) or A1 ref:
    let title = ws.cell_ref("A2")?
    let formula = ws.formula_ref("B3")?
    let _ = (title, formula)

    // Iterate rows natively with `for` (implements `std.Iter<Vec<CellValue>>`):
    for row in ws.range.rows() {
        let _ = row.len()
    }

    // Export directly to RFC 4180 CSV and JSON:
    (ws.to_csv(), ws.to_json_records())
}
```

### Tightening Zip-Bomb / Resource Limits

```blood
let opts = xlsx.ReadOptions.default().with_zip_limits(
    64,       // max_entries
    1048576,  // max_archive_bytes (1 MiB)
    262144,   // max_entry_bytes (256 KiB)
    524288,   // max_inflated_bytes (512 KiB)
)
let wb = xlsx.Workbook.from_bytes_with(untrusted_bytes, opts)?
```

## Parity & OOXML Coverage

| Feature | Reader (`Workbook`) | Writer (`WorkbookWriter`) | Notes |
|---|---|---|---|
| OPC ZIP container & `_rels` resolution | Yes | Yes | Case-insensitive, `\` normalization, relative `../` & `/` targets |
| Multi-sheet metadata & visibility (`visible`, `hidden`, `veryHidden`) | Yes | Yes | Preserves tab order; detects `Chartsheet` / `Dialogsheet` / `Macrosheet` |
| `sharedStrings.xml` (plain, rich-text `<r><t>`, `<rPh>` skip, `xml:space="preserve"`) | Yes | Yes | Deduplicated via `std.SecureMap`; `ST_Xstring` `_xHHHH_` + UTF-16 surrogates |
| Cell types (`Empty`, `Int`, `Float`, `Str`, `Bool`, `DateTime`, `Error`) | Yes | Yes | Also reads `inlineStr`, `t="str"`, Strict OOXML `t="d"` ISO dates, CDATA |
| All Excel `CellError` codes (`#DIV/0!`..`#VALUE!` + `#SPILL!`, `#CALC!`, `Other`) | Yes | Yes | Unknown error strings preserved losslessly via `CellError.Other` |
| Formulas (`<f>`) & cached values (`<v>`) | Yes | Yes | Reader also expands `t="shared"` formulas with relative/absolute ref translation |
| Excel 1900 date system (incl. 1900-02-29 bug) & 1904 date system | Yes | Yes | Millisecond precision & midnight rollover |
| Built-in date format IDs (14–22, 27–36, 45–47, 50–58) & custom `numFmt` parser | Yes | Yes | Full `calamine` format scanner (`DateTime` vs `TimeDelta` vs `Other`) |
| Styles (bold, italic, underline, strike, font name/size/color, solid fill, borders, alignment, wrap, numFmt) | Yes | Yes | Deduplicated fonts/fills/borders/numFmts/cellXfs; isolates `cellStyleXfs` |
| Merged cells (`<mergeCells>`), freeze panes (`<pane>`), auto-filter (`<autoFilter>`) | Yes | Yes | Full round-trip |
| Column widths (`<cols>`), row heights (`<row ht>`), hyperlinks (external & internal) | Yes | Yes | External hyperlinks generate `xl/worksheets/_rels/sheetN.xml.rels` |
| Defined names (`<definedNames>`) & document properties (`core.xml` / `app.xml`) | Yes | Yes | Full round-trip |
| Dense `Range` (`get`, `get_ref`, `row`, `rows()`, `for_each_row`) + CSV/JSON export | Yes | — | `to_csv`, `to_csv_with_delimiter`, `to_json`, `to_json_records` |
| Zip-bomb / range-bomb / cell / string / style bounds | Yes | — | Configurable via `ReadOptions` |
| Legacy binary formats (`.xls` BIFF, `.xlsb`, `.ods`), charts, pivot tables, images, password-encrypted CFB | No (Phase 2) | No (Phase 2) | Explicitly scoped to OOXML `.xlsx` core |

## Module Layout

| File | Responsibility |
|---|---|
| `error.blood` | `Error` enum and `ReadOptions` security/resource bounds |
| `coords.blood` | A1 cell/range parser & formatter (`A1`..`XFD1048576`) + shared-formula translator |
| `datetime.blood` | 1900 (with leap-year bug) & 1904 serial date/time codec + ISO-8601 helpers |
| `xml_escape.blood` | `ST_Xstring` `_xHHHH_` codec, XML 1.0 escaping, OPC path normalization, pure SipKey |
| `formats.blood` | Built-in and custom Excel number format classifier (`NumberFormatKind`) |
| `types.blood` | `CellValue`, `CellError`, `Style`, `Borders`, `Alignment`, `Range`, `RowIter`, CSV/JSON |
| `reader.blood` | `Workbook` and `Worksheet` bounded OOXML parser |
| `writer.blood` | `WorkbookWriter` and `WorksheetWriter` deterministic OOXML serializer |
| `xlsx_tests.blood` | End-to-end test suite (round-trip, edge cases, compatibility, security) |

## Verification

```sh
blood check
blood test --engine vm
blood lint
```

<!-- blood-libs:benchmarks:start -->
## Benchmarks (Blood `v0.0.26` / pkg `v0.2.0` vs Rust `1.101`)

Measured on Linux x86_64 (AMD Ryzen 9 9950X3D, Ubuntu 24.04 Docker, Clang 18.1.3, LLD/`wasm-ld` 18.1.3, `rustc 1.101.0`, Node.js v22.24.0 V8, `wasm-opt` 108, `gzip -9 -n`) against `calamine` 0.41.0 + `rust_xlsxwriter` 0.107.0 using identical fixtures, identical FNV-1a 64-bit output checksums (`9039308389520123502`), ABBA interleaving, and `5×` liveness gates. Full harness and all 340 libraries: [`Blood-Libs/benchmarks`](https://github.com/Blood-Libs/benchmarks).

**Workload:** Read a 3-sheet × 300-row × 6-column OOXML `.xlsx` (shared strings, numbers, booleans), then generate a 150×5 `.xlsx` workbook in memory, re-read it, and fold all cells into FNV-1a.

| Metric | Blood `v0.0.26` (`0 unsafe`) | Rust `1.101` (`lto=fat`) | Comparison |
|---|---:|---:|---|
| **Native x86_64 speed** (median, 15 ABBA) | 1.684 ms/call | 2.090 ms/call | **Blood 1.24× faster** |
| **`v0.1.0` → `v0.2.0` speedup** | `2.014 ms` → **`1.684 ms`** | — | **1.20× faster** (1.37× in WASM) |
| **Native Peak RSS** (`/usr/bin/time -v`) | 3772 KiB | 4880 KiB | -23% |
| **Native ELF binary** (stripped release) | 894.0 KiB | 2052.6 KiB | -56% |
| **Release build time** (cold) | 4.2s | 19.2s | 4.6× faster Blood build |
| **WASM32 speed** (Node V8, 0 host imports) | 2.380 ms/call | N/A (not freestanding) | Only Blood runs freestanding |
| **WASM32 `speed` size** (raw / `gzip -9 -n`) | 777.0 KiB / **277.6 KiB** | N/A | Freestanding Blood only |
| **WASM32 `size + wasm-opt -Oz`** (raw / gz) | 449.3 KiB / **214.3 KiB** | N/A | Freestanding Blood only |
| **Native LLVM test suite** (`--engine native`) | `ok listed=0 picked=21 executed=21 passed=21 failed=0 skipped=0 refused=0` (2.58s) | — | 0 failed, 0 refused |

> **Honest note:** In `v0.2.0`, SIMD XML escaping and shared-string optimizations improved throughput by 20% (`2.014 ms` → `1.684 ms`), putting Blood **1.24× faster natively** with 56% smaller ELF and 23% lower RSS. Blood runs 100% freestanding in WASM32 (`0` host imports), whereas Rust `rust_xlsxwriter` traps on `SystemTime::now()` unless its `wasm` feature adds 9 `wasm-bindgen` host imports.
<!-- blood-libs:benchmarks:end -->

<!-- blood-libs:sponsor:start -->
## Sponsor

<p align="center">
  <a href="https://nerdofertas.com/">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/sponsor-strip-dark.svg">
      <source media="(prefers-color-scheme: light)" srcset="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/sponsor-strip-light.svg">
      <img alt="Maintained and sponsored by Nerd Ofertas (nerdofertas.com)" src="https://raw.githubusercontent.com/Blood-Libs/.github/main/assets/sponsor-strip-light.svg" width="100%">
    </picture>
  </a>
</p>

Maintained and sponsored by [Nerd Ofertas](https://nerdofertas.com/).
<!-- blood-libs:sponsor:end -->

## License & Credits

Licensed under the MIT License ([LICENSE](LICENSE)). See [NOTICE.md](NOTICE.md) for upstream
attribution (`calamine` and `rust_xlsxwriter`).
