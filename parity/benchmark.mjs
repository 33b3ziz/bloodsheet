// Compares the speed and the memory of two builds of the package, both as WebAssembly and through
// the same JavaScript calls. Every workbook gets processes of its own, one library after the other.
//   node benchmark.mjs OURS THEIRS FILES…      OURS and THEIRS are dist folders of the package
//   RUNS=5 is how many processes there are for each, of which the middle result counts.
//   JSON=1 prints all numbers for other programs, with null for what a library refuses to do.
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { basename, join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const MEASURE = '--measure'
const RUNS = Number(process.env.RUNS ?? 5)
const CLIENT = 7
const WINDOW = { width: 1440, height: 900 }
const MEGABYTE = 2 ** 20
/** More than this the package doesn't export at once. */
const MOST_EXPORTED = 2 ** 24
/** How often a quick call is made in a row, for a time that can be measured. */
const TIMES = 20
/** Everything has the same clock and the same luck. */
const calculation = { nowSerial: 45000.5, randSeed: 7 }

const middle = (values) => [...values].sort((a, b) => a - b)[values.length >> 1]

/** Notes the memory of every module that is loaded from now on. */
function watchMemory() {
  const memories = []
  const instantiate = WebAssembly.instantiate
  WebAssembly.instantiate = async (...args) => {
    const made = await instantiate(...args)
    memories.push((made.instance ?? made).exports.memory)
    return made
  }
  return () => memories.reduce((sum, memory) => sum + memory.buffer.byteLength, 0) / MEGABYTE
}

async function measure(dist, file) {
  const memory = watchMemory()
  const results = {}
  const time = (name, work, times = 1) => {
    const start = performance.now()
    let last
    try {
      for (let i = 0; i < times; i++) last = work(i)
    } catch (error) {
      if (error instanceof WebAssembly.RuntimeError) throw error
      results[name] = null
      return undefined
    }
    results[name] = (performance.now() - start) / times
    return last
  }
  const bytes = new Uint8Array(readFileSync(file))
  const library = await import(pathToFileURL(join(dist, 'index.js')).href)
  const module = readFileSync(join(dist, 'generated/xlsx_wasm_bg.wasm'))
  const start = performance.now()
  await library.initWasm(module)
  results['load the module'] = performance.now() - start

  const book = time('open, calculate all', () => library.openWorkbook(bytes, { calculation }))
  results['MB after opening'] = memory()
  time('open, keep results', () => library.openWorkbook(bytes, { recalculate: 'stale', calculation })).dispose()
  const sheet = book.sheetInfo().activeSheet ?? 0
  const sheetId = book.sheetInfo().sheetIds[sheet]
  time('draw a screen', (i) => book.displayList({ x: 0, y: i * WINDOW.height, ...WINDOW }), TIMES)
  const block = { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 999, col: 9 } }
  time('read 10,000 cells', () => book.readCells({ ranges: [{ sheetId, range: block }] }))
  time('search', () => book.searchText('no such text'))
  time('type a number', (i) => book.editCell(sheet, i, 0, String(i + 1000)), TIMES)
  time('type a formula', (i) => book.editCell(sheet, i, 12, `=A${i + 1}*2`), TIMES)
  time('undo', () => book.undo(), TIMES)
  time('color 1,000 rows', () => book.patchRangeStyle(sheet, 'A1:J1000', { fillColor: '#FFCC00' }))
  time('insert a row', () => book.applyOps([{ type: 'insertRows', sheet, at: 5, count: 1 }]))
  time('save', () => book.save())
  const exported = time('export 2,000 rows', () => book.exportStructured({ scope: [{ sheet, range: 'A1:J2000' }], maxBytes: MOST_EXPORTED }))
  if (exported && !exported.ok) throw new Error(JSON.stringify(exported))
  book.dispose()
  results['MB at most'] = memory()

  const shared = time('open to share', () => library.openWorkbook(bytes, { collaborative: true, clientId: CLIENT }))
  time('type, shared', (i) => shared.editCell(sheet, i, 0, String(i + 1000)), TIMES)
  time('whole shared state', () => shared.encodeStateAsUpdate())
  const other = library.openWorkbook(bytes, { collaborative: true, clientId: CLIENT + 1 })
  const known = other.encodeStateVector()
  const news = time('tell the changes', () => shared.encodeStateAsUpdate(known))
  time('hear the changes', () => other.applyUpdate(news))
  results['MB at most, shared'] = memory()
  return results
}

function compare(ours, theirs, file) {
  const libraries = { ours, theirs }
  const runs = { ours: [], theirs: [] }
  for (let run = 0; run < RUNS; run++) {
    for (const [name, dist] of Object.entries(libraries)) {
      const text = execFileSync(process.execPath, [fileURLToPath(import.meta.url), MEASURE, dist, file], { encoding: 'utf8', maxBuffer: MEGABYTE })
      runs[name].push(JSON.parse(text))
    }
  }
  const summary = (name, step) => {
    const all = runs[name].map((results) => results[step])
    return all.includes(null) ? null : middle(all)
  }
  return Object.keys(runs.ours[0]).map((step) => ({ step, ours: summary('ours', step), theirs: summary('theirs', step) }))
}

const digits = (value) => (value === null ? 'refused' : value.toFixed(value < 10 ? 2 : 0)).padStart(9)
const times = (own, other) => (own === null || other === null ? '' : (other / own).toFixed(1))

const [first, ...rest] = process.argv.slice(2)
if (first === MEASURE) console.log(JSON.stringify(await measure(...rest)))
else {
  const [theirs, ...files] = rest
  for (const file of files) {
    const steps = compare(first, theirs, file)
    if (process.env.JSON) {
      console.log(JSON.stringify({ file: basename(file), steps }))
      continue
    }
    console.log(`\n${basename(file)}${' '.repeat(Math.max(1, 26 - basename(file).length))}ours   theirs   times`)
    for (const { step, ours: own, theirs: other } of steps) console.log(`  ${step.padEnd(20)}${digits(own)}${digits(other)}   ${times(own, other)}`)
  }
}
