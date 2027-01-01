// Random batches of steps for `validateEditsJson` and `applyEditsJson`.
import { INPUTS } from './random-edits.mjs'
import { letters } from './random.mjs'

/** Stands for the version a workbook has when a call is made. */
export const VERSION_NOW = '@version'

const FORMULAS = ['=A1+1', '=SUM(A1:C9)', 'B2*2', '=1/0', '=IF(A1>0,"<a>","&b")', '=Data!A1', '=SEQUENCE(2)', '=(', '=foo(1)', '=SUM(', 'text', '', '=$A$1&B1', '=INDIRECT("A1")', '=NOW()', '=TODAY()+A1']
const VALUES = [{ kind: 'number', value: 5 }, { kind: 'number', value: 12.375 }, { kind: 'number', value: -0.5 }, { kind: 'text', value: 'a' }, { kind: 'text', value: '' }, { kind: 'text', value: '=A1' }, { kind: 'bool', value: true }, { kind: 'error', value: '#N/A' }, { kind: 'error', value: '#X' }, { kind: 'empty' }]
const NAMES = ['alpha', 'beta', 'Gamma_1', 'A1', '1x', '', 'New one', '_xlnm.Print_Area']
const SHEET_NAMES = ['Fresh', "It's new", 'A1', 'نص', 'x.y', 'a/b', '', "'x", 'History', 'x'.repeat(32), 'New one']
const RULES = [
  { type: 'cellIs', operator: 'greaterThan', formulas: ['=5'] },
  { type: 'cellIs', operator: 'between', formulas: ['1', '$A$1'] },
  { type: 'cellIs', operator: 'between', formulas: ['1'] },
  { type: 'cellIs', operator: 'nope', formulas: ['1'] },
  { type: 'cellIs', formulas: ['1'] },
  { type: 'expression', formulas: ['A1<"b"'] },
  { type: 'expression', formulas: [] },
  { type: 'expression', operator: 'equal', formulas: ['A1='] },
  { type: 'colorScale', formulas: [] },
]
const FORMATS = ['number', 'percent', 'automatic', 'plainText', 'date', 'nope', { type: 'currency' }, { type: 'increaseDecimal' }, { type: 'custom', pattern: '0.000' }, { type: 'custom', pattern: '' }]
const SMALL = 5

export class BatchMaker {
  constructor(maker) {
    this.maker = maker
    this.random = maker.random
    this.changes = maker.changes
  }

  happens(chance) { return this.maker.happens(chance) }
  pick(list) { return this.random.pick(list) }
  id() { return this.happens(0.01) ? 'sheet:x' : `sheet:${this.maker.sheet()}` }

  /** A target and how many rows and columns it has. */
  block(most = SMALL, sheetId = this.id()) {
    const start = this.maker.place()
    const [rows, cols] = this.happens(0.4) ? [1, 1] : [1 + this.random.whole(most), 1 + this.random.whole(most)]
    const end = { row: start.row + rows - 1, col: start.col + cols - 1 }
    const range = this.happens(0.6)
      ? { kind: 'a1', a1: `${letters(start.col)}${start.row + 1}${rows * cols === 1 && this.happens(0.7) ? '' : `:${letters(end.col)}${end.row + 1}`}` }
      : { kind: 'rowCol', start, end }
    return { target: { sheetId, range }, rows, cols, start }
  }

  grid({ rows, cols }, make) {
    const grid = Array.from({ length: rows }, () => Array.from({ length: cols }, make))
    if (this.happens(0.03)) grid.pop()
    if (this.happens(0.03)) grid[0]?.push(make())
    return grid
  }

  copied() {
    if (!this.happens(0.2)) return {}
    const { row, col } = this.maker.place()
    return { copyFrom: { sheetId: this.id(), row, col, a1: this.happens(0.95) ? `${letters(col)}${row + 1}` : 'B3' } }
  }

  /** What the cells of a block are like in the file, or nearly so. */
  guards({ target }) {
    let answer
    try {
      answer = JSON.parse(this.maker.book.readCellsJson(JSON.stringify({ ranges: [target] })))
    } catch { return {} }
    if (!answer.ok) return {}
    const cells = answer.ranges[0].cells.map((row) => row.map(({ value, formula, displayText }) => {
      const guard = {}
      if (this.happens(0.5)) guard.value = this.happens(0.04) ? this.pick(VALUES) : value
      if (this.happens(0.5)) guard.formula = this.happens(0.04) ? 'A1' : formula
      if (this.happens(0.5)) guard.displayText = this.happens(0.04) ? 'x' : displayText
      return guard
    }))
    if (this.happens(0.03)) cells.pop()
    return { expect: { cells } }
  }

  contents() {
    const own = this.block()
    return this.pick([
      () => [own, { op: 'setCellInputs', inputs: this.grid(own, () => this.pick(INPUTS)), ...this.copied() }],
      () => [own, { op: 'setCellInputs', inputs: this.grid(own, () => this.pick(INPUTS)) }],
      () => [own, { op: 'setCellValues', values: this.grid(own, () => this.pick(VALUES)) }],
      () => [own, { op: 'setFormulas', formulas: this.grid(own, () => this.pick(FORMULAS)), ...this.copied() }],
      () => [own, { op: 'replaceText', query: this.pick([...this.maker.words, '']), replacement: this.pick(['b', '', '7', '=1', 'A1', '$1']), ...this.finding() }],
      () => this.filled(),
    ])()
  }

  finding() {
    const own = {}
    if (this.happens(0.3)) own.entireCell = this.happens(0.5)
    if (this.happens(0.3)) own.matchCase = this.happens(0.5)
    if (this.happens(0.5)) own.lookIn = this.pick(['values', 'formulas'])
    if (this.happens(0.3)) own.within = this.pick(['sheet', 'workbook'])
    return own
  }

  filled() {
    const source = this.block(2)
    const { row, col } = source.start
    const [down, right] = this.happens(0.1) ? [2, 2] : this.happens(0.5) ? [this.random.whole(5), 0] : [0, this.random.whole(4)]
    const start = { row, col }
    const target = { sheetId: source.target.sheetId, range: { kind: 'rowCol', start, end: { row: row + source.rows - 1 + down, col: col + source.cols - 1 + right } } }
    return [{ ...source, target }, { op: 'fillRange', source: source.target }]
  }

  looks() {
    const own = this.block()
    return this.pick([
      () => [own, { op: 'setNumberFormat', format: this.pick(FORMATS) }],
      () => [own, { op: 'patchStyle', patch: this.happens(0.05) ? { textColor: 'red' } : this.changes.patch() }],
      () => [own, { op: 'patchStyle', patch: this.changes.patch() }],
      () => [own, { op: 'applyFormat', source: this.block(3).target }],
    ])()
  }

  layout() {
    const own = this.block()
    return this.pick([
      () => [own, { op: 'setColumnWidth', width: this.pick([null, 5, 12.5, 80, 0, 300, -1]) }],
      () => [own, { op: 'setRowHeight', height: this.pick([null, 10, 33.3, 0, 500]) }],
      () => [own, { op: 'setColumnsHidden', hidden: this.happens(0.6) }],
      () => [own, { op: 'setRowsHidden', hidden: this.happens(0.6) }],
      () => [own, { op: 'setFreezePanes', rows: this.pick([0, 1, 2, 1.5]), columns: this.pick([0, 1, 3]) }],
      () => [own, { op: 'mergeCells', ...(this.happens(0.4) ? { across: this.happens(0.6) } : {}) }],
      () => [own, { op: 'unmergeCells' }],
      () => [own, { op: 'setAutoFilter', enabled: this.happens(0.8) }],
      () => [own, { op: 'addTable', name: `Table_${this.random.whole(99)}`, ...(this.happens(0.3) ? { headerRow: this.happens(0.5) } : {}), ...(this.happens(0.3) ? { totalsRow: this.happens(0.5) } : {}), ...(this.happens(0.3) ? { style: this.pick([null, 'TableStyleLight1', 'Nope']) } : {}) }],
      () => [own, { op: 'addConditionalFormat', rule: { ...this.pick(RULES), format: { ...(this.happens(0.5) ? { fontColor: this.pick(['#ff0000', 'red']) } : {}), ...(this.happens(0.5) ? { bold: true } : {}) } } }],
      () => [undefined, { op: 'removeConditionalFormat', sheetId: this.id(), ruleId: this.rule() }],
    ])()
  }

  rule() {
    const rules = JSON.parse(this.maker.book.conditionalFormatsJson(this.random.whole(this.maker.sheets)))
    const known = JSON.stringify(rules).match(/"id":"[^"]*"/g)?.map((own) => JSON.parse(`{${own}}`).id) ?? []
    return this.pick([...known, 'cf1', 'nope'])
  }

  /** Steps that have to be alone. */
  lone() {
    const own = this.block(3)
    return this.pick([
      () => [own, { op: 'insertRows', position: this.pick(['above', 'below', 'after']) }],
      () => [own, { op: 'insertColumns', position: this.pick(['left', 'right']) }],
      () => [own, { op: 'deleteRows' }],
      () => [own, { op: 'deleteColumns' }],
      () => [undefined, { op: 'addSheet', ...(this.happens(0.7) ? { name: this.pick([...SHEET_NAMES, ...this.maker.names]) } : {}), ...(this.happens(0.5) ? { index: this.random.whole(this.maker.sheets + 2) } : {}) }],
      () => [undefined, { op: 'removeSheet', sheetId: this.id() }],
      () => [undefined, { op: 'moveSheet', sheetId: this.id(), index: this.random.whole(this.maker.sheets + 1) }],
      () => [undefined, { op: 'renameSheet', sheetId: this.id(), name: this.pick([...SHEET_NAMES, ...this.maker.names]) }],
      () => [undefined, { op: 'setDefinedName', name: this.pick(NAMES), refersTo: this.pick(['Data!$A$1', '5', '=SUM(Data!$A$1:$B$2)', '(', '']), ...(this.happens(0.3) ? { scope: this.id() } : {}), ...(this.happens(0.2) ? { hidden: this.happens(0.5) } : {}) }],
      () => [undefined, { op: 'deleteDefinedName', name: this.pick(NAMES), ...(this.happens(0.3) ? { scope: this.id() } : {}) }],
      () => [this.block(3, own.target.sheetId), { op: 'moveRange', source: own.target }],
    ])()
  }

  step(isLone) {
    const [block, step] = isLone ? this.lone() : this.happens(0.5) ? this.contents() : this.happens(0.5) ? this.looks() : this.layout()
    const own = block ? { ...step, target: block.target } : step
    if (block && this.happens(0.25)) Object.assign(own, this.guards(block))
    if (this.happens(0.005)) own.extra = 1
    return own
  }

  /** `canProtect` says whether the call takes `protectedSheets`. */
  batch(canProtect) {
    const isLone = this.happens(0.25)
    const steps = isLone && this.happens(0.95) ? [this.step(true)] : Array.from({ length: this.random.whole(4) + (this.happens(0.95) ? 1 : 0) }, () => this.step(isLone && this.happens(0.5)))
    const batch = { expectVersion: this.happens(0.98) ? VERSION_NOW : 'old', steps }
    if (this.happens(0.4)) batch.source = this.pick(['host', 'agent'])
    if (this.happens(0.2)) batch.history = this.pick(['separate', 'none'])
    if (this.happens(0.1)) batch.calculation = this.happens(0.5) ? {} : { nowSerial: 45_000.25 }
    if (canProtect && this.happens(0.3)) batch.protectedSheets = this.pick(['refuse', 'allow'])
    return JSON.stringify(batch)
  }
}
