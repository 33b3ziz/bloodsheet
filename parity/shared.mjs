// Has our engine and the reference work on the same workbook together with a third copy. Both get
// the same number, make the same random changes and hear the same updates, so everything they answer
// has to be the same, and so has every byte of their documents. What they send differs: the
// reference sends everything that was ever deleted along with each change, and we only what this
// change deleted. So each of them has somebody who hears nothing but what it sends, both with the
// reference as their engine. After each event, these two have to know the same, byte for byte.
//   node shared.mjs FOLDER SEED COUNT FILES…     FOLDER holds engine.js and its .wasm file
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { letters, randomSource } from './random.mjs'
import { GRID, INPUTS, a1, changeMaker } from './random-edits.mjs'

const [folder, seedText, countText, ...files] = process.argv.slice(2)
const { random, whole, pick, maybe } = randomSource(Number(seedText))
// The published package has its bindings bundled, so this takes the folder they were generated in.
const generated = process.env.GENERATED
if (!generated) throw new Error('Set GENERATED to the folder with xlsx_wasm.js')

async function engineIn(script, wasm) {
  const engine = await import(pathToFileURL(script).href)
  await engine.default({ module_or_path: readFileSync(wasm) })
  return engine.XlsxDocument
}
const Theirs = await engineIn(join(generated, 'xlsx_wasm.js'), join(generated, 'xlsx_wasm_bg.wasm'))
const Ours = await engineIn(join(folder, 'engine.js'), join(folder, process.env.WASM ?? 'bs.wasm'))

const ONLY = process.env.ONLY?.split(',')
const { at, change } = changeMaker({ random, whole, pick, maybe }, { structureShare: Number(process.env.STRUCTURE ?? 0), only: ONLY })
const [OURS, OTHERS, LISTENERS] = [22, 11, 33]
const MOST_COMPLAINTS = Number(process.env.MOST ?? 12)
/** Our engine makes what the reference can't follow with its rewriting of the file. */
const CANNOT_REWRITE = /cannot (safely|regenerate|be rewritten|follow)|unsupported edit|rewriting is unsupported/

const PLAIN_LOOK = /cell-formats@[0-9a-f]{64}<1>w.{4,12}\{"font":\{"name":null,"size_pt":null/

let [compared, wrong, refused] = [0, 0, 0]
const sent = { theirs: 0, ours: 0 }
const short = (value) => (value instanceof Uint8Array ? Buffer.from(value).toString('latin1').replace(/[^ -~]/g, (letter) => `<${letter.charCodeAt(0)}>`) : sorted(value))

function around(a, b) {
  const [x, y] = [short(a), short(b)]
  let from = 0
  while (from < Math.min(x.length, y.length) && x[from] === y[from]) from++
  return [x, y].map((text) => `      ${text.length} …${text.slice(Math.max(0, from - 60), from + Number(process.env.WIDE ?? 160))}`).join('\n')
}

const attempt = (work) => { try { return { value: work() } } catch (error) { return { refusal: String(error?.message ?? error) } } }
/** JSON with its keys in order. */
const sorted = (value) => JSON.stringify(value, (_, own) => (own && typeof own === 'object' && !Array.isArray(own) ? Object.fromEntries(Object.entries(own).sort(([a], [b]) => (a < b ? -1 : 1))) : own))
const same = (a, b) => (a instanceof Uint8Array ? Buffer.from(a).equals(Buffer.from(b)) : sorted(a) === sorted(b))

function drained(book) {
  const events = []
  for (;;) {
    const event = book.drainUpdateEvent()
    if (!event.length) return events
    events.push(event)
  }
}

/** What a listener learns from an event: everything new, and all that is deleted by then. */
function learned(listener, event) {
  const known = listener.encodeStateVector()
  listener.applyUpdateJson(event.slice(1))
  return listener.encodeDiff(known)
}

function make(book, step) {
  if (step === 'undo') return book.undoJson()
  if (step === 'redo') return book.redoJson()
  if (step.inputs) return book.editCellsJson(JSON.stringify({ sheet: step.sheet, edits: step.inputs }))
  const [{ type, sheet, source, destination }] = step.ops
  if (type === 'fillRange') return book.fillRangeJson(JSON.stringify({ sheet, source: a1(source), destination: a1(destination) }))
  if (type === 'moveRange') return book.moveRangeJson(JSON.stringify({ sheet, source: a1(source), destination: `${letters(destination.col)}${destination.row + 1}` }))
  return book.applyOpsJson(JSON.stringify({ ops: step.ops }))
}

/** Changes that go together. Some have to be alone, and sheets only go last. */
function grouped(ops, sheets) {
  for (const own of ops) if (own.type === 'addSheet' && random() < 0.8) own.index = sheets
  const own = ops.find(({ type }) => type === 'fillRange' || type === 'moveRange' || type === 'addSheet')
  return own ? [own] : ops
}

function nextStep(book) {
  const { sheetNames } = JSON.parse(book.sheetInfoJson())
  const kind = random()
  if (kind < 0.3) return { sheet: whole(sheetNames.length), inputs: Array.from({ length: 1 + whole(4) }, () => ({ ...at(), input: pick(INPUTS) })) }
  if (kind < 0.8) return { ops: grouped(Array.from({ length: 1 + whole(2) }, () => change(sheetNames.length, sheetNames)), sheetNames.length) }
  return kind < 0.92 ? 'undo' : 'redo'
}

function told(book) {
  const info = JSON.parse(book.sheetInfoJson())
  const facts = { info, history: JSON.parse(book.historyStateJson()), names: JSON.parse(book.listDefinedNamesJson('{}')).items, everything: book.encodeStateAsUpdate(), known: book.encodeStateVector() }
  info.sheetIds.forEach((sheetId, index) => {
    const range = { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: GRID.rows, col: GRID.cols } }
    facts[`${index} cells`] = JSON.parse(book.readCellsJson(JSON.stringify({ ranges: [{ sheetId, range }] }))).ranges?.[0].cells
    facts[`${index} looks`] = JSON.parse(book.captureFormatJson(JSON.stringify({ sheet: index, range: `A1:${letters(GRID.cols)}${GRID.rows}` }))).formats.map(({ xfId, ...look }) => look)
    facts[`${index} merges`] = JSON.parse(book.mergedRangesJson(JSON.stringify({ sheet: index, range: 'A1:XFD1048576' })))
    facts[`${index} rules`] = JSON.parse(book.conditionalFormatsJson(index)).map(({ dxfId, ...rule }) => rule)
    facts[`${index} layout`] = JSON.parse(book.readSheetLayoutJson(index, JSON.stringify({ columns: `A:${letters(GRID.cols)}`, rows: `1:${GRID.rows}` })))
    facts[`${index} view`] = JSON.parse(book.sheetInfoForJson(index))
  })
  return facts
}

function run(file) {
  const bytes = new Uint8Array(readFileSync(file))
  const opened = attempt(() => [Theirs.openCollaborative(bytes, OURS), Theirs.openCollaborative(bytes, OTHERS)])
  if (opened.refusal) return
  const [theirs, other] = opened.value
  const name = file.split('/').slice(-2).join('/')
  const log = []
  let failed = false
  let isShuffled = false
  const check = (what, want, got) => {
    compared++
    if (same(want, got)) return true
    failed = true
    if (wrong++ < MOST_COMPLAINTS) console.log(`${name} ${what} after ${log.length}: ${JSON.stringify(log.at(-1) ?? null).slice(0, 300)}\n${around(want, got)}`)
    if (process.env.TRACE) for (const step of log) console.log(`    ${typeof step === 'string' ? step : JSON.stringify(step)}`)
    return false
  }
  const mine = attempt(() => Ours.openCollaborative(bytes, OURS))
  if (!mine.value) return check('opening', 'opens', mine.refusal)
  const ours = mine.value
  const observed = [theirs, ours, other]
  for (const book of observed) book.startUpdateObservation()
  const listeners = [theirs, ours].map(() => Theirs.openCollaborative(bytes, LISTENERS))
  const books = [...observed, ...listeners]
  const toUs = []
  const toOthers = []
  /** Has the two do the same, and tells whether both made it. */
  const both = (what, work, hasLooks = false) => {
    const [want, got] = [theirs, ours].map((book) => attempt(() => work(book)))
    if (want.refusal) refused++
    if (want.refusal && got.value && CANNOT_REWRITE.test(want.refusal)) { failed = true; return }
    const [theirAnswer, ourAnswer] = [want, got].map((own) => (own.value ? JSON.parse(own.value) : own))
    // The reference numbers styles anew whenever there is another one, and tells that every cell
    // whose number is different has changed. A cell with a new look and the number of the old one
    // hasn't, to its mind.
    if (theirAnswer.changed && ourAnswer.changed && (hasLooks || ourAnswer.changed.every((place) => theirAnswer.changed.includes(place)))) ourAnswer.changed = theirAnswer.changed
    check(what, theirAnswer, ourAnswer)
    const events = [theirs, ours].map(drained)
    check(`${what}, events`, events[0].length, events[1].length)
    events[0].forEach((event, i) => {
      const own = events[1][i]
      if (!own) return
      sent.theirs += event.length
      sent.ours += own.length
      check(`${what}, origin`, event[0], own[0])
      const [want, got] = [event, own].map((one, place) => attempt(() => learned(listeners[place], one)))
      if (want.refusal || got.refusal) return check(`${what}, heard`, want.refusal, got.refusal)
      if (same(want.value, got.value)) return
      // Where a step back brings several things back, the reference does so in no particular order.
      // Both go on with the same number for different things then, so they can't be compared any more.
      // The reference tells of one more style for plain cells whenever it has read some, which nothing
      // uses. We don't.
      if (PLAIN_LOOK.test(short(event)) && !PLAIN_LOOK.test(short(own))) isShuffled = true
      else if (/undo|redo/.test(what) && Buffer.from(want.value).sort().equals(Buffer.from(got.value).sort())) isShuffled = true
      else check(`${what}, heard`, want.value, got.value)
    })
    toOthers.push(...events[0].filter((event) => event[0] === 0).map((event) => event.slice(1)))
  }
  try {
    for (let i = 0; i < Number(countText) && !failed && !isShuffled; i++) {
      if (random() < 0.4) {
        const step = nextStep(other)
        attempt(() => make(other, step))
        toUs.push(...drained(other).filter((event) => event[0] === 0).map((event) => event.slice(1)))
      } else {
        const step = nextStep(theirs)
        log.push(step)
        both(typeof step === 'string' ? step : 'change', (book) => make(book, step))
      }
      // Updates arrive late, and not always in order.
      while (!failed && !isShuffled && toUs.length && random() < 0.6) {
        const [update] = toUs.splice(random() < 0.8 ? 0 : whole(toUs.length), 1)
        log.push(`hears ${Buffer.from(update).toString('latin1').replace(/[^ -~]/g, '.').slice(0, 200)}`)
        both('update', (book) => book.applyUpdateJson(update), short(update).includes('cell-formats@'))
      }
      while (toOthers.length && random() < 0.6) { const update = toOthers.shift(); attempt(() => other.applyUpdateJson(update)); drained(other) }
    }
    if (!failed) {
      const [want, got] = [told(theirs), told(ours)]
      if (isShuffled) for (const facts of [want, got]) delete facts.everything, delete facts.known
      for (const key of new Set([...Object.keys(want), ...Object.keys(got)])) check(key, want[key], got[key])
    }
  } catch (error) {
    wrong++
    console.log(`${name} fails after ${log.length} steps: ${String(error?.stack ?? error).slice(0, 400)}`)
  }
  for (const book of books) attempt(() => book.free())
}

for (const file of files) run(file)
console.log(`${compared - wrong} of ${compared} comparisons the same in ${files.length} files, ${refused} refusals`)
console.log(`Events took ${sent.theirs} bytes there and ${sent.ours} here`)
process.exitCode = wrong ? 1 : 0
