# Bloodsheet

An engine for Excel workbooks (`.xlsx`), written in [Blood](https://github.com/anomalyco/blood). It is a port of
[`@betteroffice/xlsx`](https://github.com/openooxml/betteroffice) and is meant to end up with the
same features and the same API.

**This is unfinished.** So far it opens workbooks, calculates their formulas and shows their cells.

| Part | State |
| --- | --- |
| Cells, shared strings, formulas' text, cached results | done, checked against the original |
| Number formats | done, checked against the original (English only) |
| Styles, themes, palettes, merges, names, conditional formats, frozen panes, filters | read, checked against the original |
| Links, tables, column and row sizes | read, not checked yet |
| Charts, pictures, page setup | not started |
| Calculating formulas | done, checked against the original |
| Editing, undo | not started |
| Saving | not started |
| Drawing sheets | not started |
| Text and Markdown export | not started |
| Working together on one sheet | not started |
| WebAssembly build and the JavaScript package | not started |

## Building

```sh
blood check
blood lint
blood test src/engine_tests.blood
blood test src/calc_tests.blood
blood build src/main.blood -o build/bloodsheet --release

build/bloodsheet calculate book.xlsx  # works out all formulas, and prints the cells as JSON
build/bloodsheet cells book.xlsx      # keeps the results in the file, unless some are missing
build/bloodsheet looks book.xlsx      # styles, merges, names and so on, as JSON
```

## Checking against the original

The scripts in `parity/` open the same files with both engines and compare the answers. They need a
folder with the original installed:

```sh
npm install --prefix /tmp/reference @betteroffice/xlsx@0.8.1
export REFERENCE=/tmp/reference

node parity/formats.mjs build/bloodsheet 42 900
node parity/random-books.mjs /tmp/books 1 100 && node parity/cells.mjs build/bloodsheet /tmp/books/*.xlsx
node parity/random-looks.mjs /tmp/looks 1 100 && node parity/looks.mjs build/bloodsheet /tmp/looks/*.xlsx
node parity/missing-results.mjs /tmp/missing && node parity/cells.mjs build/bloodsheet /tmp/missing/*.xlsx

# Formulas by themselves, then in whole workbooks
node parity/formulas.mjs build/bloodsheet all 1 6000
node parity/random-calculations.mjs /tmp/sums 1 100
RECALCULATE=all node parity/cells.mjs build/bloodsheet /tmp/sums/*.xlsx

# How long both take
node parity/speed.mjs build/bloodsheet /tmp/speed 20000
```

### Where it differs on purpose

- Formulas wait for cells that OFFSET and INDIRECT turn out to need. The original uses what those
  held before. `bloodsheet recalculate` does the same as the original.
- The original stops after reading 10 million cells and answers `#NUM!` from there on. This engine
  stops after a billion, and doesn't count what it remembers.
- Places past 4,294,967,295 are out of reach here. The original starts over at 0 there, so that
  `INDEX(A1:C3,4294967297,1)` gives it the first row.
- RAND and the like draw other numbers.

## License

Apache License 2.0, like the original. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
