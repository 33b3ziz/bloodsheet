# Bloodsheet

Opens, calculates, draws, edits and saves Excel workbooks (`.xlsx`) in browsers and Node, alone or
together with others. The engine is written in [Blood](https://github.com/anomalyco/blood) and runs
as WebAssembly.

It is a port of the engine of [`@betteroffice/xlsx`](https://www.npmjs.com/package/@betteroffice/xlsx)
0.8.1, inside that package's own TypeScript, so it has the same API. The answers are the same too,
apart from a few on purpose, mostly where the original refuses or gives up early. It is a project of
its own, not made or endorsed by the authors of BetterOffice.

## Installing

```sh
npm install @33b3ziz/bloodsheet
pnpm add @33b3ziz/bloodsheet     # with pnpm
```

It runs in browsers and in Node 20 or later, and brings its own types.

An app that already uses `@betteroffice/xlsx` can keep its imports. This installs Bloodsheet under
the original's name, with the API of its version 0.8.1:

```sh
npm install @betteroffice/xlsx@npm:@33b3ziz/bloodsheet
npm install @betteroffice/xlsx@0.8.1     # to go back
```

## Using it

In Node:

```js
import { readFile, writeFile } from 'node:fs/promises'
import { initWasm, openWorkbook } from '@33b3ziz/bloodsheet'

await initWasm()
const book = openWorkbook(new Uint8Array(await readFile('book.xlsx')))
book.editCell(0, 9, 2, '=SUM(C1:C9)') // first sheet, row 10, column C: all counted from 0
await writeFile('changed.xlsx', book.save())
book.dispose()
```

In a browser, drawing the top of the active sheet into `<canvas id="sheet"></canvas>`:

```js
import { initWasm, openWorkbook, paintDisplayList } from '@33b3ziz/bloodsheet'

await initWasm()
const file = await fetch('/book.xlsx')
const book = openWorkbook(new Uint8Array(await file.arrayBuffer()))

const canvas = document.querySelector('#sheet')
const ratio = window.devicePixelRatio || 1
canvas.width = 800 * ratio
canvas.height = 600 * ratio
canvas.style.width = '800px'
canvas.style.height = '600px'
paintDisplayList(canvas.getContext('2d'), book.displayList({ x: 0, y: 0, width: 800, height: 600 }), ratio)
```

Vite 8 needs no settings for this. The engine is a file of 5.8 MB, or 2.1 MB with gzip, so let your
server compress `.wasm` files. Everything else is as in the
[original's guide](https://github.com/openooxml/betteroffice/tree/main/packages/xlsx#readme).

## License

Apache License 2.0, like the original. See `LICENSE`, `NOTICE` and `LICENSES` in the package.
