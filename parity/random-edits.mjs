// Random changes to workbooks.
import { letters } from './random.mjs'

export const GRID = { rows: 45, cols: 16 }
export const INPUTS = ['', '5', '-2.5', '1e3', 'text', ' spaced ', "'007", 'TRUE', 'false', '12%', '12.5%', '$1,234.50', '-$5', '(12)', '($3.5)', '1,234', '1,234.5', '12,34', '3/4/2024', '2024-03-04', '4 March 2024', 'Mar 4, 2024', '3/4', '10:30', '10:30:15 PM', '3/4/2024 8:15', '25:00', '13/13/2024', '=A1+1', '=SUM(A1:C9)', '=B2&"x"', '=CONCAT(A1,"é")', '=IF(A1>0,"<a>","&b")', '=1/0', '=(', '=foo(1)', '=XLOOKUP(1,A1:A9,B1:B9)', 'نص عربي', '😀', 'a\nb', '<b>&"', '_x0041_', '\u0001', '1.4.2024', '=SEQUENCE(2)', '=Data!A1', '#N/A', '+7', '.5', '5.', 'infinity', 'nan', '0x10', '١٢']
const COLORS = ['#ff0000', '#00FF7f', '#123456']

export const a1 = ({ start, end }) => `${letters(start.col)}${start.row + 1}:${letters(end.col)}${end.row + 1}`

/** Makes changes out of random choices. `structureShare` of ten move cells or sheets around, and
 *  only the kinds in `only` are made if there are any. */
export function changeMaker({ random, whole, pick, maybe }, { structureShare = 3, only } = {}) {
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

  function change(sheets, names) {
    for (;;) {
      const own = anyChange(sheets, names)
      if (!only || only.includes(own.type)) return own
    }
  }

  function anyChange(sheets, names) {
    if (whole(10) < structureShare) return structure(sheets, names)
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

  return { at, range, patch, format, change }
}
