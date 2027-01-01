// Has an earlier release of the original write documents about workbooks, then gives them to our
// engine and to the original of today. Both have to take or refuse the same ones, and a second
// person has to be able to go on with what comes out.
//   node older.mjs FOLDER RELEASE FILES…     FOLDER holds engine.js and its .wasm file, RELEASE is
//   the dist folder of an earlier @betteroffice/xlsx
import { createHash } from 'node:crypto'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

const [folder, release, ...files] = process.argv.slice(2)
const generated = process.env.GENERATED
if (!generated) throw new Error('Set GENERATED to the folder with xlsx_wasm.js')
const [WRITER, READER, SECOND, LATE] = [777, 5020, 5021, 5022]
const MOST_COMPLAINTS = 12
const CORNER = { row: 70, col: 20 }
/** Our engine makes what the original can't follow with its rewriting of the file. */
const CANNOT_REWRITE = /cannot regenerate/

const bytesOf = (...path) => new Uint8Array(readFileSync(join(...path)))
const load = (...path) => import(pathToFileURL(join(...path)).href)

async function engineIn(where, script, wasm) {
  const engine = await load(where, script)
  await engine.default({ module_or_path: bytesOf(where, wasm) })
  return engine.XlsxDocument
}
const engines = { ours: await engineIn(folder, 'engine.js', process.env.WASM ?? 'bs.wasm'), theirs: await engineIn(generated, 'xlsx_wasm.js', 'xlsx_wasm_bg.wasm') }
const old = await load(release, 'index.js')
await old.initWasm(bytesOf(release, 'generated/xlsx_wasm_bg.wasm'))

/** What an earlier release says about a workbook, or nothing if it can't open it. */
function oldState(file, isEdited) {
  try {
    const book = old.openWorkbook(file, { collaborative: true, clientId: WRITER })
    if (isEdited) for (const [row, col, input] of [[2, 1, 'old edit'], [3, 1, '=1+2'], [60, 2, '5'], [1, 1, '']]) book.editCell(0, row, col, input)
    return book.encodeStateAsUpdate()
  } catch {
    return undefined
  }
}

const settled = (value) => {
  if (Array.isArray(value)) return value.map(settled)
  if (!value || typeof value !== 'object') return value
  // The version is a random name.
  return Object.fromEntries(Object.keys(value).filter((key) => key !== 'version').sort().map((key) => [key, settled(value[key])]))
}
const digest = (text) => createHash('sha256').update(text).digest('hex').slice(0, 12)
const answer = (json) => digest(JSON.stringify(settled(JSON.parse(json))))

function contents(book) {
  const { sheetIds } = JSON.parse(book.sheetInfoJson())
  const range = { kind: 'rowCol', start: { row: 0, col: 0 }, end: CORNER }
  return digest(sheetIds.map((sheetId, index) => answer(book.readCellsJson(JSON.stringify({ ranges: [{ sheetId, range }] }))) + answer(book.sheetInfoForJson(index))).join())
}
const type = (book, row, col, input) => answer(book.editCellJson(JSON.stringify({ sheet: 0, row, col, input })))

/** What becomes of an old state, step by step. */
function story(Engine, file, state) {
  const told = {}
  const step = (name, go) => {
    try { told[name] = go() ?? 'done' } catch (error) { told[name] = `refused: ${error.message ?? error}` }
  }
  const [reader, second, late] = [READER, SECOND, LATE].map((client) => Engine.openCollaborative(file, client))
  step('take', () => answer(reader.applyUpdateJson(state)))
  step('contents', () => contents(reader))
  if (told.take.startsWith('refused')) return told
  step('edit', () => type(reader, 64, 3, 'after'))
  step('second person', () => void second.applyUpdateJson(reader.encodeStateAsUpdate()))
  step('what they see', () => contents(second))
  step('their edit', () => type(second, 65, 3, '=1+1'))
  step('on its way back', () => void reader.applyUpdateJson(second.encodeDiff(reader.encodeStateVector())))
  step('the old state again', () => JSON.parse(reader.applyUpdateJson(state)).applied)
  step('undo', () => JSON.parse(reader.undoJson()).applied)
  step('after undo', () => contents(reader))
  step('an edit before', () => void type(late, 1, 1, 'mine'))
  step('too late', () => void late.applyUpdateJson(state))
  step('still theirs', () => contents(late))
  return told
}

let [compared, refused, skipped, wrong] = [0, 0, 0, 0]
for (const path of files.filter(existsSync)) {
  const file = bytesOf(path)
  for (const isEdited of [false, true]) {
    const state = oldState(file, isEdited)
    if (!state) { skipped++; continue }
    const [own, other] = [story(engines.ours, file, state), story(engines.theirs, file, state)]
    if (CANNOT_REWRITE.test(other.take)) { skipped++; continue }
    compared++
    if (other.take.startsWith('refused')) refused++
    const unlike = Object.keys(other).filter((name) => own[name] !== other[name])
    if (unlike.length && wrong++ < MOST_COMPLAINTS) console.log(path, isEdited ? 'edited' : 'as opened', unlike.map((name) => `${name}: ${own[name]} / ${other[name]}`).slice(0, 3))
  }
}
console.log(`${compared} documents compared, ${refused} of them refused by both, ${wrong} different, ${skipped} skipped`)
process.exitCode = wrong ? 1 : 0
