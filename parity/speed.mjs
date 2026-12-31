// Times both engines on large sheets of one kind of formula each: opening the file and
// calculating it. Takes the best of a few runs.
//   node speed.mjs ENGINE FOLDER [ROWS]
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { reference } from './reference.mjs'
import { escapeXml, workbook } from './sheet-writer.mjs'

const [engine, folder, rowsText = '20000'] = process.argv.slice(2)
const ROWS = Number(rowsText)
const RUNS = 3
const KEYS = 500
/** Only one row in this many has formulas that look through a whole column. */
const SLOW_STEP = 10
const FORMULA_COLUMNS = 'DEF'

const whole = (col) => `$${col}$1:$${col}$${ROWS}`

/** The formulas next to the numbers in A and B and the key in C, by the row they are in. */
const KINDS = {
  numbers: () => [],
  sums: (row) => [`A${row}+B${row}*2`, `IF(A${row}>50,B${row},-B${row})`, `ROUND(A${row}/3,2)&"x"`],
  chain: (row) => [row === 1 ? 'A1' : `D${row - 1}+A${row}`],
  totals: (row) => [`SUM(A$1:A${Math.min(row, 200)})`, `SUM(${whole('A')})`],
  lookups: (row) => [`VLOOKUP("k${row % KEYS}",${whole('C')},1,FALSE)`, `MATCH(A${row},${whole('A')},0)`],
  misses: (row) => row % SLOW_STEP ? [] : [`IFERROR(MATCH("none${row}",${whole('C')},0),0)`],
  criteria: (row) => row % SLOW_STEP ? [] : [`SUMIF(${whole('C')},"k${row % KEYS}",${whole('A')})`, `COUNTIFS(${whole('C')},"k${row % KEYS}",${whole('A')},">50")`],
}

function write(kind) {
  const rows = []
  for (let row = 1; row <= ROWS; row++) {
    const own = `<c r="A${row}"><v>${(row * 7919) % 101}</v></c><c r="B${row}"><v>${row / 8}</v></c><c r="C${row}" t="inlineStr"><is><t>k${(row * 31) % KEYS}</t></is></c>`
    const formulas = KINDS[kind](row).map((formula, i) => `<c r="${FORMULA_COLUMNS[i]}${row}"><f>${escapeXml(formula)}</f></c>`)
    rows.push(`<row r="${row}">${own}${formulas.join('')}</row>`)
  }
  return workbook({ rows: rows.join('') })
}

const best = (work) => Math.min(...Array.from({ length: RUNS }, () => {
  const start = performance.now()
  work()
  return performance.now() - start
}))

mkdirSync(folder, { recursive: true })
for (const kind of Object.keys(KINDS)) {
  const file = join(folder, `${kind}-${ROWS}.xlsx`)
  if (!existsSync(file)) writeFileSync(file, write(kind))
  const bytes = new Uint8Array(readFileSync(file))
  const own = best(() => execFileSync(engine, ['time', file]))
  const other = best(() => reference.openWorkbook(bytes, { recalculate: 'all' }).dispose())
  console.log(`${kind.padEnd(10)} ours ${own.toFixed(0).padStart(6)} ms   reference ${other.toFixed(0).padStart(6)} ms`)
}
