// Random calls of the API.
import { INPUTS, a1 as rangeName, changeMaker } from './random-edits.mjs'
import { letters } from './random.mjs'

const MOST_ROWS = 1_048_576
const MOST_COLUMNS = 16_384
const DIRECTIONS = ['up', 'down', 'left', 'right']
const ROWS = 40
const COLUMNS = 14

const a1 = ({ row, col }) => `${letters(col)}${row + 1}`

class CallMaker {
  constructor(random, book) {
    this.random = random
    this.book = book
    this.sheets = book.sheetCount()
    this.names = JSON.parse(book.sheetInfoJson()).sheetNames
    this.changes = changeMaker(random, { only: process.env.CHANGES?.split(',') })
    this.words = ['a', 'e', '1', '0', '.', 'er', 'TRUE', '#', ' ']
  }

  happens(chance) {
    return this.random.random() < chance
  }

  sheet() {
    return this.happens(0.02) ? this.sheets + 1 : this.random.whole(this.sheets)
  }

  place() {
    if (this.happens(0.02)) return { row: MOST_ROWS - this.random.whole(3) + 1, col: this.random.whole(4) }
    if (this.happens(0.02)) return { row: this.random.whole(4), col: MOST_COLUMNS - this.random.whole(3) + 1 }
    return { row: this.random.whole(ROWS), col: this.random.whole(COLUMNS) }
  }

  range() {
    const a = this.place()
    if (this.happens(0.25)) return a1(a)
    const b = { row: a.row + this.random.whole(12), col: a.col + this.random.whole(8) }
    if (this.happens(0.05)) return `${a1(b)}:${a1(a)}`
    const text = `${a1(a)}:${a1(b)}`
    return this.happens(0.1) ? text.toLowerCase() : text
  }

  viewport() {
    const size = (most) => Math.round(this.random.whole(most * 4)) / 4
    return { x: size(1500), y: size(3000), width: size(1600), height: size(1200) }
  }

  track(most, name) {
    const start = this.random.whole(most)
    return `${name(start)}:${name(start + this.random.whole(9))}`
  }

  target() {
    const sheetId = this.happens(0.02) ? 'sheet:x' : `sheet:${this.sheet()}`
    if (this.happens(0.5)) return { sheetId, range: { kind: 'a1', a1: this.happens(0.05) ? 'A:B' : this.range() } }
    const start = this.place()
    return { sheetId, range: { kind: 'rowCol', start, end: { row: start.row + this.random.whole(9), col: start.col + this.random.whole(6) } } }
  }

  located() {
    return { sheet: this.sheet(), ...this.place() }
  }

  ranged() {
    return { sheet: this.sheet(), range: this.range() }
  }

  selection() {
    const direction = this.happens(0.3) ? {} : { direction: this.random.pick(DIRECTIONS) }
    return { ...this.located(), ...direction }
  }

  search() {
    const args = { query: this.random.pick(this.words) }
    if (this.happens(0.3)) args.caseSensitive = this.happens(0.5)
    if (this.happens(0.3)) args.limit = this.random.whole(20)
    return args
  }

  found() {
    const args = { text: this.random.pick(this.words) }
    if (this.happens(0.4)) args.range = this.target()
    if (this.happens(0.3)) args.sheetIds = [`sheet:${this.sheet()}`]
    if (this.happens(0.3)) args.lookIn = this.random.pick(['values', 'formulas'])
    if (this.happens(0.2)) args.entireCell = this.happens(0.7)
    if (this.happens(0.4)) args.matchCase = this.happens(0.5)
    if (this.happens(0.4)) args.limit = this.random.whole(40)
    return args
  }

  /** Changes made with calls of their own are left out: they can't be among others. */
  change() {
    for (;;) {
      const own = this.changes.change(this.sheets, this.names)
      if (own.type !== 'fillRange' && own.type !== 'moveRange') return own
    }
  }

  typed() {
    const own = { ...this.place(), input: this.random.pick(INPUTS) }
    return this.happens(0.3) ? { ...own, copyFrom: this.place() } : own
  }

  protection() {
    return this.happens(0.3) ? { protectedSheets: this.random.pick(['refuse', 'allow', 'maybe']) } : {}
  }

  some(most, make) {
    return Array.from({ length: 1 + this.random.whole(most) }, make)
  }

  /** The looks of some cells as they are in the file, or a variation. */
  copiedLooks() {
    const start = { row: this.random.whole(ROWS), col: this.random.whole(COLUMNS) }
    const end = { row: start.row + this.random.whole(3), col: start.col + this.random.whole(3) }
    const copied = JSON.parse(this.book.captureFormatJson(JSON.stringify({ sheet: this.random.whole(this.sheets), range: rangeName({ start, end }) })))
    if (this.happens(0.3)) delete copied.sourceStyles
    if (this.happens(0.3)) delete copied.sourceFormats
    if (this.happens(0.05)) copied.rows++
    for (const format of copied.formats) if (this.happens(0.3)) this.vary(format)
    for (const source of copied.sourceFormats ?? []) {
      if (this.happens(0.1)) delete source.source_xf
      if (this.happens(0.1)) source.derived_from = this.random.whole(4)
    }
    return copied
  }

  vary(format) {
    const makers = [
      () => delete format[this.random.pick(['protection', 'xfId', 'quotePrefix', 'pivotButton'])],
      () => delete format.alignment[this.random.pick(['text_rotation', 'indent', 'relative_indent', 'justify_last_line', 'reading_order'])],
      () => (format.font.bold = !format.font.bold),
      () => (format.fill = this.random.pick(['None', { Solid: { Rgb: '#ff8800' } }, { Pattern: { pattern: 'darkGrid', fg: { Indexed: 3 }, bg: null } }])),
      () => (format.numberFormat = this.random.pick([{ kind: 'builtin', id: 0 }, { kind: 'builtin', id: 9 }, { kind: 'custom', pattern: '0.0"x"' }])),
      () => (format.border.top = this.random.pick([null, { style: 'Thick', color: { Theme: { idx: 4, tint: -0.25 } } }])),
      () => (format.protection = { locked: this.happens(0.5), hidden: this.happens(0.5) }),
    ]
    this.random.pick(makers)()
  }

  edit() {
    const json = JSON.stringify
    const makers = {
      editCellJson: () => [json({ ...this.located(), input: this.random.pick(INPUTS), ...this.protection() })],
      editCellsJson: () => [json({ sheet: this.sheet(), edits: this.some(4, () => this.typed()), ...this.protection() })],
      applyOpsJson: () => [json({ ops: this.some(2, () => this.change()) })],
      fillRangeJson: () => {
        const { start, end } = this.changes.range(2)
        return [json({ sheet: this.sheet(), source: rangeName({ start, end }), destination: rangeName({ start, end: { row: end.row + this.random.whole(5), col: end.col + this.random.whole(3) } }) })]
      },
      moveRangeJson: () => [json({ sheet: this.sheet(), source: this.range(), destination: a1(this.changes.at()) })],
      patchRangeStyleJson: () => [json({ sheet: this.sheet(), range: this.range(), patch: this.changes.patch(), ...this.protection() })],
      setRangeNumberFormatJson: () => [json({ sheet: this.sheet(), range: this.range(), format: this.changes.format(), ...this.protection() })],
      applyFormatJson: () => [json({ sheet: this.sheet(), range: this.range(), format: this.copiedLooks(), ...this.protection() })],
      undoJson: () => [],
      redoJson: () => [],
      setActiveSheet: () => [this.random.whole(this.sheets)],
      recalculateJson: () => [],
      translateFormulasJson: () => [json(this.some(3, () => ({ formula: this.random.pick(INPUTS).replace(/^=/, ''), from: this.place(), to: this.place() })))],
    }
    const name = this.random.pick(Object.keys(makers))
    return [name, ...makers[name]()]
  }

  call() {
    const json = JSON.stringify
    const makers = {
      sheetInfoJson: () => [],
      sheetInfoForJson: () => [this.sheet()],
      sheetCount: () => [],
      readSheetLayoutJson: () => [this.sheet(), json({ columns: this.track(COLUMNS, letters), rows: this.track(ROWS, (row) => `${row + 1}`) })],
      visibleMergedRangesJson: () => [this.sheet(), json(this.viewport())],
      selectionDataJson: () => [json(this.selection())],
      cellRectJson: () => [json(this.located())],
      cellPositionJson: () => [json(this.located())],
      cellJson: () => [json(this.located())],
      rangeCellsJson: () => [json(this.ranged())],
      searchTextJson: () => [json(this.search())],
      selectionFormattingJson: () => [json(this.ranged())],
      captureFormatJson: () => [json(this.ranged())],
      mergedRangesJson: () => [json(this.ranged())],
      historyStateJson: () => [],
      listDefinedNamesJson: () => ['{}'],
      conditionalFormatsJson: () => [this.sheet()],
      calculationStatusJson: () => [],
      readCellsJson: () => [json({ ranges: [this.target(), ...(this.happens(0.3) ? [this.target()] : [])], ...(this.happens(0.4) ? { include: ['input'] } : {}) })],
      findTextJson: () => [json(this.found())],
    }
    const name = this.random.pick(Object.keys(makers))
    return [name, ...makers[name]()]
  }
}

/** Calls of which `editShare` of all change the workbook. */
export function randomCalls(random, book, count, editShare) {
  const maker = new CallMaker(random, book)
  return Array.from({ length: count }, () => (random.random() < editShare ? maker.edit() : maker.call()))
}
