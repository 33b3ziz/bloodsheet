// Makes the same random changes with both engines, saves with ours, and has the reference open
// that file. It has to look the same as the file the reference saves after the same changes.
//   node edits.mjs ENGINE SEED COUNT FILES…
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { letters, randomSource } from './random.mjs'
import { GRID, INPUTS, a1, changeMaker } from './random-edits.mjs'
import { reference } from './reference.mjs'
import { unzip } from './sheet-writer.mjs'

const [engine, seedText, countText, ...files] = process.argv.slice(2)
const { random, whole, pick, maybe } = randomSource(Number(seedText))
const MOST_COMPLAINTS = 20
const RECALCULATE = { recalculate: 'all' }

const { at, change } = changeMaker({ random, whole, pick, maybe }, {
  // How many changes of ten move cells or sheets around.
  structureShare: Number(process.env.STRUCTURE ?? 3),
  // With ONLY=fillRange,moveRange and the like, no other changes are made.
  only: process.env.ONLY?.split(','),
})

const hasRemoved = (step) => step?.ops?.some((own) => /^(removeSheet|delete(Rows|Cols))$/.test(own.type))

let wrong = 0
const complain = (...parts) => { if (wrong++ < MOST_COMPLAINTS) console.log(...parts.map((part) => (typeof part === 'string' ? part : JSON.stringify(part)))) }

/** A list of changes that go together, or the one that can only be made alone. */
const alone = (ops) => { const own = ops.find(({ type }) => type === 'fillRange' || type === 'moveRange'); return own ? [own] : ops }

/** Filling and moving have calls of their own, which take addresses. */
function applyAll(book, ops) {
  const [{ type, sheet, source, destination }] = ops
  if (type === 'fillRange') return book.fillRange(sheet, a1(source), a1(destination))
  if (type === 'moveRange') return book.moveRange(sheet, a1(source), a1({ start: destination, end: destination }).split(':')[0])
  return book.applyOps(ops)
}

/** A formula without spaces outside of texts. The reference writes changed formulas anew. */
const compact = (formula) => formula && formula.replace(/("(?:[^"]|"")*"|'(?:[^']|'')*')|\s+|[^\s"']+/g, (part, quoted) => quoted ?? (part.trim() ? part.toUpperCase() : ''))
  .replace(/(\$?[A-Z]+\$?\d+):\1(?!\d)/g, '$1')
const compacted = (cell) => (cell.formula ? { ...cell, formula: compact(cell.formula) } : cell)

/** What the sheets of a saved file say about cells that the reference doesn't tell. */
function rulesIn(bytes) {
  const facts = {}
  const parts = unzip(bytes)
  const tables = Object.entries(parts).filter(([name]) => name.startsWith('xl/tables/')).map(([, text]) => [/displayName="([^"]*)"/.exec(text)[1], /<table [^>]*ref="([^"]*)"/.exec(text)[1], [...text.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(([, name]) => name), /<tableStyleInfo [^>]*name="([^"]*)"/.exec(text)?.[1]])
  if (tables.length) facts['tables made'] = tables.map((own) => JSON.stringify(own)).sort()
  for (const [name, part] of Object.entries(parts)) {
    const text = part.toString()
    if (!/^xl\/worksheets\/[^/]*\.xml$/.test(name)) continue
    facts[`${name} validation`] = [...text.matchAll(/<dataValidation [^>]*sqref="([^"]*)"[^>]*>(?:<formula1>([^<]*)<\/formula1>)?/g)].map(([, place, formula]) => `${place.replace(/\b([A-Z]+\d+):\1\b/g, '$1')} ${compact((formula ?? '').replaceAll('&apos;', "'"))}`)
    const targets = Object.fromEntries([...(parts[name.replace('sheets/', 'sheets/_rels/') + '.rels'] ?? '').matchAll(/<Relationship [^>]*>/g)].map(([tag]) => [/ Id="([^"]*)"/.exec(tag)[1], / Target="([^"]*)"/.exec(tag)[1]]))
    facts[`${name} links`] = [...text.matchAll(/<hyperlink [^>]*>/g)].map(([tag]) => [/ref="([^"]*)"/, / location="([^"]*)"/, / tooltip="([^"]*)"/].map((part) => part.exec(tag)?.[1] ?? null).concat(targets[/:id="([^"]*)"/.exec(tag)?.[1]] ?? null).join(' | ').replaceAll('&apos;', "'"))
    facts[`${name} breaks`] = [...text.matchAll(/<brk [^>]*id="(\d+)"/g)].map(([, id]) => id)
  }
  return facts
}

/** Everything the reference tells about a workbook. */
function told(book) {
  const info = book.sheetInfo()
  const facts = { names: book.listDefinedNames({}).items.map((name) => ({ ...name, refersTo: compact(name.refersTo) })), sheetNames: info.sheetNames, active: info.activeSheet }
  info.sheetIds.forEach((sheetId, index) => {
    const read = book.readCells({ ranges: [{ sheetId, range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: GRID.rows, col: GRID.cols } } }] })
    for (const { a1, ...cell } of read.ranges[0].cells.flat()) facts[`${index} ${a1}`] = compacted(cell)
    const looks = book.captureFormat(index, `A1:${letters(GRID.cols)}${GRID.rows}`)
    looks.formats.forEach((look, i) => { const { xfId, ...own } = look; facts[`${index} look ${letters(i % looks.columns)}${1 + Math.floor(i / looks.columns)}`] = own })
    facts[`${index} merges`] = book.mergedRanges(index, 'A1:XFD1048576').map((own) => JSON.stringify(own)).sort()
    facts[`${index} rules`] = book.conditionalFormats(index).map(({ dxfId, ...rule }) => rule)
    const layout = book.sheetLayout(index, { columns: `A:${letters(GRID.cols)}`, rows: `1:${GRID.rows}` })
    facts[`${index} layout`] = layout
    const view = book.sheetInfoFor(index)
    facts[`${index} panes`] = [view.frozenRows, view.frozenCols, view.autoFilter]
  })
  return facts
}

/** The reference uses values from before for what OFFSET and the like find, until a few rounds on. */
function settled(book) {
  for (let i = 0; i < 4; i++) book.recalculate()
  return book
}

/** The workbook after saving and opening it, or as it is where the reference doesn't save it. */
function savedByReference(book) {
  try {
    return reference.openWorkbook(book.save(), RECALCULATE)
  } catch {
    return book
  }
}

function savedRules(book) {
  try {
    return rulesIn(Buffer.from(book.save()))
  } catch {
    return null
  }
}

function opened(file) {
  try {
    return reference.openWorkbook(new Uint8Array(readFileSync(file)), RECALCULATE)
  } catch {
    return null
  }
}

const folder = mkdtempSync(join(tmpdir(), 'bloodsheet-'))
let compared = 0
/** With TALLY=1, how often each change was made, or why it wasn't. */
const outcomes = {}
function tally(step, outcome) {
  if (!process.env.TALLY) return
  const key = `${step.ops?.map(({ type }) => type).join('+') ?? (typeof step === 'string' ? step : 'typing')}: ${outcome.replace(/\d+/g, 'N').slice(0, 110)}`
  outcomes[key] = (outcomes[key] ?? 0) + 1
}

const made = { structure: 0, other: 0, saved: 0 }
const SHIFT = /^(insert|delete)(Rows|Cols)$|^renameSheet$/
const STRUCTURAL = /^(insert|delete)(Rows|Cols)$|^(rename|remove)Sheet$/
for (const file of files) {
  const book = opened(file)
  if (!book) continue
  const steps = []
  for (let i = 0; i < Number(countText); i++) {
    const sheets = book.sheetInfo().sheetIds.length
    const kind = random()
    const step = kind < 0.35 ? { sheet: whole(sheets), inputs: Array.from({ length: 1 + whole(4) }, () => ({ ...(random() < 0.05 ? { row: 19, col: whole(4) } : at()), input: pick(INPUTS) })) } : kind < 0.9 ? { ops: alone(Array.from({ length: 1 + whole(2) }, () => change(sheets, book.sheetInfo().sheetNames))) } : kind < 0.96 ? 'undo' : 'redo'
    // Taking back that cells were removed doesn't bring array formulas back in the reference.
    if (step === 'undo' && steps.some(hasRemoved)) continue
    try {
      if (step === 'undo') book.undo()
      else if (step === 'redo') book.redo()
      else {
        const { applied } = step.ops ? applyAll(book, step.ops) : book.editCells(step.sheet, step.inputs)
        // Rows put in below everything are no change to the reference, but can be taken back here.
        if (!applied) continue
      }
      steps.push(step)
      tally(step, 'made')
      made[step.ops?.some((own) => STRUCTURAL.test(own.type)) ? 'structure' : 'other']++
    } catch (error) {
      // What the reference refuses is left out.
      tally(step, String(error.message ?? error))
    }
  }
  const [stepFile, output] = [join(folder, 'steps.json'), join(folder, 'out.xlsx')]
  writeFileSync(stepFile, JSON.stringify(steps))
  let saved
  try {
    execFileSync(engine, ['edit', file, stepFile, output], { stdio: ['ignore', 'pipe', 'pipe'] })
    saved = readFileSync(output)
    const again = reference.openWorkbook(new Uint8Array(saved), RECALCULATE)
    // Saving can't keep everything a workbook in memory has, so the reference saves its own too.
    // Names that are relative to a cell get lost when the reference saves.
    const want = { ...told(settled(savedByReference(book))), names: told(book).names, ...savedRules(book) }
    const got = { ...told(settled(again)), ...(savedRules(book) ? rulesIn(saved) : {}) }
    if (savedRules(book)) made.saved++
    // Conditional formats and page breaks stay where they were in the reference.
    if (steps.some((step) => step.ops?.some((own) => SHIFT.test(own.type)))) {
      for (const key of Object.keys(want)) if (/ (rules|breaks)$/.test(key)) delete want[key], delete got[key]
    }
    got.names = got.names.filter(({ name, scope }) => want.names.some((own) => own.name === name && own.scope === scope))
    const before = wrong
    for (const key of new Set([...Object.keys(want), ...Object.keys(got)])) {
      compared++
      if (JSON.stringify(want[key]) !== JSON.stringify(got[key])) complain(file.split('/').pop(), key, { want: want[key], got: got[key] })
    }
    if (process.env.KEEP && wrong > before) writeFileSync(`${process.env.KEEP}-${file.split('/').pop()}.json`, JSON.stringify(steps))
    again.dispose()
  } catch (error) {
    complain(file.split('/').pop(), 'fails:', String(error.stderr ?? '').slice(0, 300) || String(error).slice(0, 300))
  }
  book.dispose()
}
rmSync(folder, { recursive: true })
console.log(`${compared - wrong} of ${compared} facts the same in ${files.length} files, after ${made.structure} changes of structure and ${made.other} others, ${made.saved} saved by both`)
if (process.env.TALLY) console.log(Object.entries(outcomes).sort().map(([key, count]) => `  ${count} ${key}`).join('\n'))
process.exitCode = wrong ? 1 : 0
