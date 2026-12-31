// Loads the engine this one is checked against. Set REFERENCE to a folder that has
// @betteroffice/xlsx installed in it.
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

const folder = process.env.REFERENCE
if (!folder) throw new Error('Set REFERENCE to a folder with @betteroffice/xlsx installed')
const dist = join(folder, 'node_modules/@betteroffice/xlsx/dist')
export const reference = await import(pathToFileURL(join(dist, 'index.js')).href)
await reference.initWasm(readFileSync(join(dist, 'generated/xlsx_wasm_bg.wasm')))

/** The cells of `rows` × `cols` from A1 on. */
export function readBlock(book, sheet, rows, cols) {
  const { sheetIds } = book.sheetInfo()
  const range = { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: rows - 1, col: cols - 1 } }
  const result = book.readCells({ ranges: [{ sheetId: sheetIds[sheet], range }] })
  if (!result.ok) throw new Error(JSON.stringify(result))
  return result.ranges[0].cells
}
