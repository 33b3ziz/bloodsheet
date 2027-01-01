// Makes random changes with formulas about the date in both packages, on a clock that both see and
// that moves on in between. Batches don't look at it, so formulas keep what they held before.
//   node clock.mjs OURS THEIRS SEED STEPS FILES…      OURS and THEIRS are dist folders of the package
// A workbook is given up at the first difference, or where the original refuses what we can do.
// Books that don't open are left out. `cells.mjs` is about those.
import { readFileSync } from 'node:fs'
import { basename, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { letters, randomSource } from './random.mjs'

const INPUTS = [
  '=NOW()', '=TODAY()', '=TODAY()-A2', '=NOW()+A1', '=ROUND(NOW(),1)', '=IFERROR(TODAY(),0)', '=ISERROR(NOW())', '=IF(A1>3,TODAY(),1)',
  '=DATEVALUE("1/1")', '=YEAR("1/1")', '=TODAY()+NOFUNC(1)', '=SEQUENCE(2)+TODAY()', '=SUM(A1:F20)', '=A3+1', '=B5&"x"', '5', '7', 'text', '',
]
const WAYS = ['type', 'batch', 'batch', 'batch', 'dated batch', 'look', 'insert', 'undo', 'redo']
const [ROWS, COLS] = [22, 7]
const LOOKED_AT = { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 40, col: 12 } }
const MOST_SHEETS = 4
const [START, HOUR, MOST_HOURS] = [1.79e12, 3.6e6, 40]
const FIXED_DAY = 44_000.25
const MOST_COMPLAINTS = 8
const CONTEXT = 60
/** Names that are made by chance. */
const RANDOM_NAME = /version|proposalId/i

const [ours, theirs, seed, steps, ...files] = process.argv.slice(2)
let clock = START
Date.now = () => clock
const libraries = []
for (const dist of [ours, theirs]) {
  const library = await import(pathToFileURL(join(dist, 'index.js')).href)
  await library.initWasm(readFileSync(join(dist, 'generated/xlsx_wasm_bg.wasm')))
  libraries.push(library)
}
const { whole, pick } = randomSource(Number(seed))

const inOrder = (key, value) => {
  if (RANDOM_NAME.test(key)) return undefined
  return value && typeof value === 'object' && !Array.isArray(value) ? Object.fromEntries(Object.keys(value).sort().map((name) => [name, value[name]])) : value
}
const plain = (value) => JSON.stringify(value, inOrder) ?? ''

function contents(book) {
  return plain(book.sheetInfo().sheetIds.slice(0, MOST_SHEETS).map((sheetId) => book.readCells({ ranges: [{ sheetId, range: LOOKED_AT }] })))
}

/** A change for any book, by chance. */
function change(sheets) {
  const [sheet, row, col, input, way] = [whole(sheets), whole(ROWS), whole(COLS), pick(INPUTS), pick(WAYS)]
  const a1 = `${letters(col)}${row + 1}`
  const batch = (book, step, more) => ({ expectVersion: book.version(), ...more, steps: [{ target: { sheetId: book.sheetInfo().sheetIds[sheet], range: { kind: 'a1', a1: step.op === 'insertRows' ? `${row + 1}:${row + 1}` : a1 } }, ...step }] })
  const typing = { op: 'setCellInputs', inputs: [[input]] }
  const make = {
    type: (book) => book.editCell(sheet, row, col, input),
    batch: (book) => book.applyEdits(batch(book, typing)),
    'dated batch': (book) => book.applyEdits(batch(book, typing, { calculation: { nowSerial: FIXED_DAY } })),
    look: (book) => book.validateEdits(batch(book, typing)),
    insert: (book) => book.applyEdits(batch(book, { op: 'insertRows', position: 'before' })),
    undo: (book) => book.undo(),
    redo: (book) => book.redo(),
  }[way]
  return { name: `${way} ${a1} ${input}`, make }
}

const attempt = (make) => {
  try { return make() } catch (error) { return { refused: String(error.message ?? error) } }
}
const isRefusal = (answer) => Boolean(answer?.refused || answer?.failure)

let [same, wrong, abilities] = [0, 0, 0]
function complain(file, step, name, [own, other]) {
  if (wrong++ >= MOST_COMPLAINTS) return
  const at = [...own].findIndex((letter, i) => letter !== other[i])
  console.log(`${basename(file)} step ${step}: ${name}`)
  for (const text of [own, other]) console.log(`  ${text.slice(Math.max(0, at - CONTEXT), at + CONTEXT)}`)
}

function follow(file) {
  const bytes = new Uint8Array(readFileSync(file))
  const books = libraries.map((library) => attempt(() => library.openWorkbook(bytes)))
  if (books.some(isRefusal)) return
  for (let step = 0; step < Number(steps); step++) {
    clock += HOUR * (1 + whole(MOST_HOURS))
    const { name, make } = change(books[0].sheetInfo().sheetIds.length)
    const answers = books.map((book) => attempt(() => make(book)))
    if (isRefusal(answers[1]) && !isRefusal(answers[0])) return void abilities++
    for (const pair of [answers.map(plain), books.map(contents)]) if (pair[0] !== pair[1]) return complain(file, step, name, pair)
    same++
  }
}

files.forEach(follow)
console.log(`${same} changes the same, ${wrong} different, ${abilities} that only the original refuses`)
process.exitCode = wrong ? 1 : 0
