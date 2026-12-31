// Makes the same random changes with both engines, saves with ours, and has the reference open
// that file. It has to look the same as the file the reference saves after the same changes.
//   node edits.mjs ENGINE SEED COUNT FILES…
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { letters, randomSource } from './random.mjs'
import { reference } from './reference.mjs'
import { unzip } from './sheet-writer.mjs'

const [engine, seedText, countText, ...files] = process.argv.slice(2)
const { random, whole, pick, maybe } = randomSource(Number(seedText))
const MOST_COMPLAINTS = 20
const GRID = { rows: 45, cols: 16 }
const RECALCULATE = { recalculate: 'all' }

const INPUTS = ['', '5', '-2.5', '1e3', 'text', ' spaced ', "'007", 'TRUE', 'false', '12%', '12.5%', '$1,234.50', '-$5', '(12)', '($3.5)', '1,234', '1,234.5', '12,34', '3/4/2024', '2024-03-04', '4 March 2024', 'Mar 4, 2024', '3/4', '10:30', '10:30:15 PM', '3/4/2024 8:15', '25:00', '13/13/2024', '=A1+1', '=SUM(A1:C9)', '=B2&"x"', '=CONCAT(A1,"é")', '=IF(A1>0,"<a>","&b")', '=1/0', '=(', '=foo(1)', '=XLOOKUP(1,A1:A9,B1:B9)', 'نص عربي', '😀', 'a\nb', '<b>&"', '_x0041_', '\u0001', '1.4.2024', '=SEQUENCE(2)', '=Data!A1', '#N/A', '+7', '.5', '5.', 'infinity', 'nan', '0x10', '١٢']
const COLORS = ['#ff0000', '#00FF7f', '#123456']
const at = () => ({ row: whole(GRID.rows - 5), col: whole(GRID.cols - 4) })
const range = (most = 4) => { const start = at(); return { start, end: { row: start.row + whole(most), col: start.col + whole(most) } } }

const patch = () => {
  const own = {}
  if (random() < 0.3) own.bold = random() < 0.7
  if (random() < 0.2) own.italic = random() < 0.7
  if (random() < 0.2) own.underline = random() < 0.7
  if (random() < 0.1) own.strikethrough = true
  if (random() < 0.2) own.fontFamily = pick(['Arial', 'Noto <Kufi>', 'Calibri'])
  if (random() < 0.2) own.fontSize = pick([8, 11.5, 20])
  if (random() < 0.2) own.textColor = pick(COLORS)
  if (random() < 0.3) own.fillColor = pick(COLORS)
  if (random() < 0.3) own.horizontalAlignment = pick(['left', 'center', 'right'])
  if (random() < 0.2) own.verticalAlignment = pick(['top', 'middle', 'bottom'])
  if (random() < 0.2) own.textWrapping = pick(['overflow', 'wrap', 'clip'])
  if (random() < 0.3) own.border = { ...maybe(0.8, { preset: pick(['all', 'inner', 'horizontal', 'vertical', 'outer', 'left', 'top', 'right', 'bottom', 'none']) }) || {}, ...maybe(0.5, { style: pick(['solid', 'dashed', 'dotted', 'double']) }) || {}, ...maybe(0.5, { color: pick(COLORS) }) || {} }
  if (random() < 0.2) own.clear = [pick(['bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'textColor', 'fillColor', 'borders', 'horizontalAlignment', 'verticalAlignment', 'textWrapping'])]
  return own
}
const format = () => pick([...['automatic', 'plainText', 'number', 'percent', 'scientific', 'currency', 'date', 'time', 'increaseDecimal', 'decreaseDecimal'].map((type) => ({ type })), { type: 'custom', pattern: pick(['0.000', '#,##0.0;[Red]-#,##0.0', 'yyyy-mm-dd', '"<a>"0', 'd/m/yyyy']) }])
const value = () => pick([{ kind: 'number', value: Math.round(random() * 1e4) / 8 }, { kind: 'text', value: pick(['a', ' b ', 'x<y']) }, { kind: 'bool', value: true }, { kind: 'error', value: '#N/A' }, { kind: 'empty' }])

/** How many changes of ten move cells or sheets around. */
const STRUCTURE = Number(process.env.STRUCTURE ?? 3)

function structure(sheets, names) {
  const sheet = whole(sheets)
  const [index, count] = [whole(20), 1 + whole(3)]
  return pick([
    () => ({ type: 'insertRows', sheet, at: index, count }),
    () => ({ type: 'deleteRows', sheet, at: index, count }),
    () => ({ type: 'insertCols', sheet, at: whole(GRID.cols - 4), count }),
    () => ({ type: 'deleteCols', sheet, at: whole(GRID.cols - 4), count }),
    () => ({ type: 'renameSheet', sheet, name: pick(['Renamed', "It's new", 'A1', 'R1C1', 'نص', 'x.y', `N${whole(99)}`].filter((name) => !names.includes(name))) }),
    () => (sheets > 1 && random() < 0.4 ? { type: 'removeSheet', index: sheet } : { type: 'insertRows', sheet, at: index, count }),
  ])()
}

/** A change to a workbook with `sheets` sheets. */
/** With ONLY=fillRange,moveRange and the like, no other changes are made. */
const ONLY = process.env.ONLY?.split(',')

function change(sheets, names) {
  for (;;) {
    const own = anyChange(sheets, names)
    if (!ONLY || ONLY.includes(own.type)) return own
  }
}

function anyChange(sheets, names) {
  if (whole(10) < STRUCTURE) return structure(sheets, names)
  const sheet = whole(sheets)
  return pick([
    () => ({ type: 'setCell', sheet, at: at(), cell: { value: value(), ...maybe(0.3, { formula: pick(['A1*2', 'SUM(B1:B5)', '"x"']) }) || {} } }),
    () => ({ type: 'setColWidth', sheet, col: whole(GRID.cols), width: pick([0, 5, 12.5, 80, null]) }),
    () => ({ type: 'setRowHeight', sheet, row: whole(GRID.rows), height: pick([0, 10, 33.3, null]) }),
    () => ({ type: 'setColVisibility', sheet, col: whole(GRID.cols), hidden: random() < 0.6 }),
    () => ({ type: 'setRowVisibility', sheet, row: whole(GRID.rows), hidden: random() < 0.6 }),
    () => { const rows = whole(3), cols = whole(3); return { type: 'setFreezePane', sheet, pane: rows + cols ? { rows, cols, top_left: { row: rows, col: cols } } : null } },
    () => ({ type: 'setHyperlink', sheet, hyperlink: { range: range(2), ...pick([{ external_target: 'https://example.com/?a=1&b=2' }, { location: "'My Sheet'!A1" }]), ...maybe(0.3, { tooltip: 'a "tip"' }) || {} } }),
    () => ({ type: 'mergeCells', sheet, range: (() => { const own = range(3); own.end.col++; return own })() }),
    () => ({ type: 'unmergeCells', sheet, range: range(2) }),
    () => ({ type: 'patchRangeStyle', sheet, range: range(), patch: patch() }),
    () => ({ type: 'patchRangeStyle', sheet, range: range(), patch: patch() }),
    () => ({ type: 'setRangeNumberFormat', sheet, range: range(3), format: format() }),
    () => ({ type: 'setDefinedName', name: pick(['alpha', 'beta', 'Gamma_1']), refers_to: pick(['Data!$A$1', '5', 'SUM(Data!$A$1:$B$2)', '"<x>"']), scope: maybe(0.3, 0) === 0 ? 0 : null, hidden: null }),
    () => ({ type: 'deleteDefinedName', name: pick(['alpha', 'beta']), scope: null }),
    () => ({ type: 'setAutoFilter', sheet, range: random() < 0.8 ? a1(range(5)) : null }),
    () => ({ type: 'addConditionalFormat', sheet, range: range(5), ...pick([{ kind: 'cellIs', operator: 'greaterThan', formulas: ['=5'] }, { kind: 'cellIs', operator: 'between', formulas: ['1', '$A$1'] }, { kind: 'expression', formulas: ['A1<"b"'] }]), format: { ...maybe(0.5, { fontColor: '#ff0000' }) || {}, ...maybe(0.5, { fill: '#00ff00' }) || {}, ...maybe(0.5, { bold: random() < 0.5 }) || {} } }),
    () => ({ type: 'removeConditionalFormat', sheet, id: `cf${1 + whole(3)}` }),
    () => ({ type: 'addTable', sheet, range: (() => { const own = range(5); own.end.row += 2; return own })(), name: `Table_${whole(99)}`, ...maybe(0.5, { style: 'TableStyleMedium2' }) || {}, header_row: random() < 0.8, totals_row: random() < 0.2 }),
    () => ({ type: 'removeHyperlink', sheet, range: range(1) }),
    () => { const source = range(2); return { type: 'fillRange', sheet, source, destination: { start: source.start, end: { row: source.end.row + whole(5), col: source.end.col + whole(3) } } } },
    () => ({ type: 'moveRange', sheet, source: range(3), destination: at() }),
    () => ({ type: 'addSheet', index: whole(sheets + 1), name: `New ${whole(1e6)}` }),
    () => ({ type: 'moveSheet', from: whole(sheets), to: whole(sheets) }),
  ])()
}

const hasRemoved = (step) => step?.ops?.some((own) => /^(removeSheet|delete(Rows|Cols))$/.test(own.type))

let wrong = 0
const complain = (...parts) => { if (wrong++ < MOST_COMPLAINTS) console.log(...parts.map((part) => (typeof part === 'string' ? part : JSON.stringify(part)))) }

const a1 = ({ start, end }) => `${letters(start.col)}${start.row + 1}:${letters(end.col)}${end.row + 1}`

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
