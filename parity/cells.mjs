// Compares the cells both engines read from .xlsx files: values, formulas and shown text.
// With RECALCULATE=all both work out all formulas first.
import { compareFiles, complain, wrongCount } from './engines.mjs'

const MOST_CELLS_A_READ = 90_000
/** How far past our last cell to look for cells only the reference has. */
const MARGIN = { rows: 30, cols: 5 }

const [engine, ...files] = process.argv.slice(2)

const place = (a1) => {
  const [, name, row] = /^([A-Z]+)(\d+)$/.exec(a1)
  return { row: Number(row) - 1, col: [...name].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1 }
}

function* blocks(rows, cols) {
  const step = Math.max(1, Math.floor(MOST_CELLS_A_READ / cols))
  for (let row = 0; row < rows; row += step) {
    yield { kind: 'rowCol', start: { row, col: 0 }, end: { row: Math.min(rows, row + step) - 1, col: cols - 1 } }
  }
}

compareFiles(engine, process.env.RECALCULATE === 'all' ? 'recalculate' : 'cells', files, (file, cells, book) => {
  let compared = 0
  const before = wrongCount()
  const { sheetIds } = book.sheetInfo()
  const sheets = sheetIds.map(() => new Map())
  for (const { sheet, a1, ...cell } of cells) sheets[sheet].set(a1, cell)
  sheetIds.forEach((sheetId, index) => {
    const places = [...sheets[index].keys()].map(place)
    const rows = Math.min(1_048_576, places.reduce((most, at) => Math.max(most, at.row), 0) + MARGIN.rows)
    const cols = Math.min(16_384, places.reduce((most, at) => Math.max(most, at.col), 0) + MARGIN.cols)
    for (const range of blocks(rows, cols)) {
      const read = book.readCells({ ranges: [{ sheetId, range }] })
      if (!read.ok) throw new Error(JSON.stringify(read))
      for (const { a1, ...want } of read.ranges[0].cells.flat()) {
        const got = sheets[index].get(a1) ?? { displayText: '', formula: null, value: { kind: 'empty' } }
        compared++
        if (JSON.stringify(got) !== JSON.stringify(want)) complain(file, `sheet ${index} ${a1}`, { want, got })
      }
    }
  })
  console.log(`${file.split('/').pop()}: ${compared - (wrongCount() - before)} of ${compared} cells the same`)
})
