# Bloodsheet

An engine for Excel workbooks (`.xlsx`), written in [Blood](https://github.com/anomalyco/blood). It is a port of
[`@betteroffice/xlsx`](https://github.com/openooxml/betteroffice) and is meant to end up with the
same features and the same API.

**This is unfinished.** So far it opens workbooks and shows their cells.

| Part | State |
| --- | --- |
| Cells, shared strings, formulas' text, cached results | done, checked against the original |
| Number formats | done, checked against the original (English only) |
| Styles, themes, palettes, merges, names, conditional formats, frozen panes, filters | read, checked against the original |
| Links, tables, column and row sizes | read, not checked yet |
| Charts, pictures, page setup | not started |
| Calculating formulas | not started |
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
blood build src/main.blood -o build/bloodsheet --release

build/bloodsheet cells book.xlsx     # the cells, as JSON
build/bloodsheet looks book.xlsx     # styles, merges, names and so on, as JSON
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
```

## License

Apache License 2.0, like the original. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
