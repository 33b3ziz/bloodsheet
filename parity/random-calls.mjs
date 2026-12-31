// Random calls of the API that read a workbook.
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
    this.sheets = book.sheetCount()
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

export function readingCalls(random, book, count) {
  const maker = new CallMaker(random, book)
  return Array.from({ length: count }, () => maker.call())
}
