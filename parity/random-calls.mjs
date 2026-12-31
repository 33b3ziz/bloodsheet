// Random calls of the API.
import { INPUTS, a1 as rangeName, changeMaker } from './random-edits.mjs'
import { BatchMaker } from './random-batches.mjs'
import { letters } from './random.mjs'

const MOST_ROWS = 1_048_576
const MOST_COLUMNS = 16_384
const DIRECTIONS = ['up', 'down', 'left', 'right']
const ROWS = 40
const COLUMNS = 14

const a1 = ({ row, col }) => `${letters(col)}${row + 1}`

const TITLES = [null, '', 'Sales', 'A & <b>', 'zwei\nZeilen', ' _x0041_ ']
const ODD_REFERENCES = ['A1:A5', '=Nowhere!$A$1:$A$4', '', '#REF!', 'SUM(A1:A3)', '[0]!nope', "'", '1:3', '$B:$B']
const EDGES = ['left', 'top', 'right', 'bottom']

const EXPORT_FLAGS = ['includeHiddenSheets', 'includeHiddenRows', 'includeHiddenColumns', 'includeDefinedNames', 'includeHiddenNames']

export class CallMaker {
  constructor(random, book) {
    this.random = random
    this.book = book
    this.sheets = book.sheetCount()
    this.names = JSON.parse(book.sheetInfoJson()).sheetNames
    this.changes = changeMaker(random, { only: process.env.CHANGES?.split(',') })
    this.charts = Array.from({ length: this.sheets }, (_, sheet) => JSON.parse(book.chartsJson(sheet)))
    this.batches = new BatchMaker(this)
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

  /** A range that is mostly small enough for a picture. */
  pictured() {
    return this.changes.range(this.happens(0.03) ? 4000 : 25)
  }

  picture() {
    const options = this.happens(0.7) ? { range: rangeName(this.pictured()) } : {}
    if (this.happens(0.5)) options.scale = this.random.pick([0.5, 1, 1.25, 2, 3, 0.1])
    if (this.happens(0.3)) options.maxWidth = this.random.whole(900)
    if (this.happens(0.3)) options.maxHeight = this.random.whole(900)
    return options
  }

  /** What of a workbook is exported. */
  exportOptions() {
    const options = {}
    for (const flag of EXPORT_FLAGS) if (this.happens(0.3)) options[flag] = this.happens(0.7)
    if (this.happens(0.3)) options.maxCells = this.random.pick([0, 1, 5, 30, 200, 2_000_000])
    if (this.happens(0.3)) options.maxBytes = this.random.pick([1_000, 1_024, 3_000, 5_000, 9_000, 20_000, 60_000, 20_000_000])
    if (this.happens(0.4)) options.scope = this.some(3, () => ({ sheet: this.sheet(), ...(this.happens(0.7) ? { range: this.happens(0.03) ? 'A:B' : this.range() } : {}) }))
    return options
  }

  markdownOptions() {
    const options = {}
    if (this.happens(0.3)) options.maxRows = this.random.pick([0, 1, 3, 12, 40, 200_000])
    if (this.happens(0.3)) options.maxColumns = this.random.pick([0, 1, 2, 5, 9, 20_000])
    if (this.happens(0.3)) options.maxCells = this.random.pick([0, 1, 7, 40, 150, 2_000_000])
    if (this.happens(0.4)) options.maxBytes = this.random.pick([1_000, 4_096, 5_000, 8_000, 15_000, 40_000, 20_000_000])
    if (this.happens(0.2)) options.blockMarkers = this.happens(0.2)
    return options
  }

  /** What a printer and the usual font are like. */
  printer() {
    const dpi = this.random.pick([72, 96, 150, 300, 600])
    const fontSizePt = this.random.pick([10, 11, 11, 12])
    return {
      dpi,
      fontSizePt,
      maxDigitWidth: Math.round((fontSizePt * dpi * 0.507) / 72),
      defaultRowHeightPt: this.random.pick([12.75, 13.2, 14.4, 15, 15, 20]),
      defaultColumnWidth: this.random.pick([null, null, 8.43, 12]),
      fontFamily: this.random.pick(['Calibri', 'Arial', 'Aptos']),
      fontAscent: (fontSizePt * dpi * 0.75) / 72,
      fontDescent: (fontSizePt * dpi * 0.25) / 72,
    }
  }

  /** A chart, mostly one that is there. */
  chart() {
    const known = this.charts.flatMap((charts, sheet) => charts.map((chart) => ({ sheet, chart: chart.index, id: chart.id, series: chart.series.length })))
    return known.length === 0 || this.happens(0.03) ? { sheet: this.sheet(), chart: this.random.whole(3), id: 'xl/drawings/drawing1.xml#7', series: 1 } : this.random.pick(known)
  }

  reference() {
    if (this.happens(0.12)) return this.random.pick(ODD_REFERENCES)
    const name = this.random.pick(this.names)
    const row = this.random.whole(ROWS)
    const col = this.random.whole(COLUMNS)
    const end = this.happens(0.05) ? { row: row + 3, col: col + 2 } : this.happens(0.7) ? { row: row + this.random.whole(9), col } : { row, col: col + this.random.whole(9) }
    const fixed = (at) => `$${letters(at.col)}$${at.row + 1}`
    const sheet = /^[A-Za-z_]+$/.test(name) && this.happens(0.7) ? name : `'${name.replaceAll("'", "''")}'`
    return `${this.happens(0.2) ? '=' : ''}${sheet}!${fixed({ row, col })}:${fixed(end)}`
  }

  chartEdit() {
    const { sheet, chart, series } = this.chart()
    if (this.happens(0.3)) return { sheet, chart, action: 'set_chart_title', title: this.random.pick(TITLES) }
    const edit = { sheet, chart, action: 'set_series', series: this.happens(0.03) ? series : this.random.whole(Math.max(series, 1)) }
    if (this.happens(0.4)) edit.name = this.happens(0.5) ? { text: this.random.pick(TITLES) ?? 'x' } : { ref: this.reference() }
    if (this.happens(0.4)) edit.categories = this.reference()
    if (this.happens(0.6)) edit.values = this.reference()
    return edit
  }

  pixels() {
    return this.happens(0.3) ? 0 : Math.round((this.random.random() - 0.4) * (this.happens(0.1) ? 40_000 : 1_600)) / 4
  }

  /** Changes to charts, in books that have any. */
  chartMakers() {
    if (this.charts.every((charts) => charts.length === 0)) return {}
    const json = JSON.stringify
    const dragged = (moves) => {
      const { sheet, id } = this.chart()
      return [json({ sheet, chart: id, ...moves, ...this.protection() })]
    }
    return {
      editChartsJson: () => [json(this.some(2, () => this.chartEdit()))],
      moveChartJson: () => dragged({ dx: this.pixels(), dy: this.pixels() }),
      resizeChartJson: () => dragged(Object.fromEntries(EDGES.filter(() => this.happens(0.5)).map((edge) => [edge, this.pixels()]))),
    }
  }

  /** Text for some cells, close together so that it is about things that are there. */
  suggestions() {
    return this.some(3, () => ({ ...this.located(), input: this.random.pick(INPUTS), ...(this.happens(0.2) ? { numberFormat: this.changes.format() } : {}) }))
  }

  proposal() {
    return `p${1 + this.random.whole(4)}`
  }

  edit() {
    const json = JSON.stringify
    const makers = {
      ...this.chartMakers(),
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
      applyEditsJson: () => [this.batches.batch(this.happens(0.02))],
      proposeJson: () => [json({ agentId: 'helper', ...(this.happens(0.5) ? { note: this.random.pick(TITLES) } : {}), edits: this.suggestions() })],
      acceptProposalJson: () => [json({ id: this.proposal(), ...(this.happens(0.4) ? { force: this.happens(0.7) } : {}) })],
      rejectProposalJson: () => [json({ id: this.proposal() })],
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
      listProposalsJson: () => [],
      listDefinedNamesJson: () => ['{}'],
      conditionalFormatsJson: () => [this.sheet()],
      calculationStatusJson: () => [],
      readCellsJson: () => [json({ ranges: [this.target(), ...(this.happens(0.3) ? [this.target()] : [])], ...(this.happens(0.4) ? { include: ['input'] } : {}) })],
      validateEditsJson: () => [this.batches.batch(true)],
      findTextJson: () => [json(this.found())],
      exportStructuredJson: () => [json(this.exportOptions())],
      exportMarkdownJson: () => [json(this.exportOptions()), json(this.markdownOptions())],
      chartsJson: () => [this.sheet()],
      chartAtPointJson: () => [json({ viewport: this.viewport(), x: this.random.whole(900), y: this.random.whole(700) })],
      displayListForJson: () => [this.sheet(), json(this.viewport())],
      pngDisplayListJson: () => [json(this.viewport())],
      rangePngDisplayListJson: () => [json(this.picture())],
      printDisplayListJson: () => [json({ sheet: this.sheet(), range: rangeName(this.pictured()), metrics: this.printer(), gridlines: this.happens(0.5) })],
    }
    const name = this.random.pick(Object.keys(makers))
    return [name, ...makers[name]()]
  }
}

/** Calls of which `editShare` of all change the workbook. */
export function randomCalls(random, book, count, editShare) {
  const maker = new CallMaker(random, book)
  const calls = Array.from({ length: count }, () => (random.random() < editShare ? maker.edit() : maker.call()))
  return editShare > 0 ? [...calls, ['saveBytes']] : calls
}
