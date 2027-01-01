// Writes random .xlsx files whose cells are covered with conditional formats of every kind.
//
//   node random-rules.mjs FOLDER SEED COUNT
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { letters, randomSource } from './random.mjs'
import { escapeXml, workbook } from './sheet-writer.mjs'

const [folder, seed = '1', count = '20'] = process.argv.slice(2)
const { whole, pick, maybe, some } = randomSource(Number(seed))

const ROWS = 30
const COLUMNS = 10
const CHANGES = 12
const TEXTS = ['apple', 'Apple', 'pear', '', 'a b', '10', 'TRUE', 'x*y']
const COMPARISONS = ['lessThan', 'lessThanOrEqual', 'equal', 'notEqual', 'greaterThanOrEqual', 'greaterThan', 'between', 'notBetween']
const COLORS = ['FFFF0000', 'FF00FF00', 'FF0000FF', 'FFFFEB84', 'FF63BE7B', 'FFF8696B', '80123456']

const color = (tag) => `<${tag} ${pick([`rgb="${pick(COLORS)}"`, `theme="${whole(10)}" tint="${pick(['0', '0.4', '-0.25'])}"`, `indexed="${whole(64)}"`])}/>`
const fontChange = () => `<font>${maybe(0.5, `<b${maybe(0.3, ' val="0"')}/>`)}${maybe(0.4, `<i${maybe(0.3, ' val="0"')}/>`)}${maybe(0.7, color('color'))}</font>`
const fillChange = () => `<fill><patternFill${maybe(0.4, ` patternType="${pick(['solid', 'gray125', 'none'])}"`)}>${maybe(0.25, color('fgColor'))}${maybe(0.9, color('bgColor'))}</patternFill></fill>`
const change = () => `<dxf>${maybe(0.6, fontChange())}${maybe(0.75, fillChange())}</dxf>`

const place = () => ({ row: whole(ROWS), col: whole(COLUMNS) })
const name = ({ row, col }, isRowFixed = false, isColumnFixed = false) => `${isColumnFixed ? '$' : ''}${letters(col)}${isRowFixed ? '$' : ''}${row + 1}`
const spanned = (make) => {
  const start = place()
  return make(start, { row: start.row + whole(12), col: start.col + whole(5) })
}
const cellName = () => name(place(), whole(2) === 0, whole(2) === 0)
const rangeName = () =>
  spanned((start, end) =>
    pick([
      `${name(start, true, true)}:${name(end, true, true)}`,
      `${name(start)}:${name(end)}`,
      `${name(start, true, false)}:${name(end, false, true)}`,
      `$${letters(start.col)}:$${letters(end.col)}`,
      `${letters(start.col)}:${letters(end.col)}`,
      `$${start.row + 1}:$${end.row + 1}`,
    ]),
  )
const scalar = () => pick([cellName(), cellName(), `${whole(20)}`, `${whole(40) / 4}`, `"${pick(TEXTS)}"`, 'TRUE', '-1'])

const formula = () =>
  pick([
    `${cellName()}${pick(['>', '<', '=', '<>', '>=', '<='])}${scalar()}`,
    `${cellName()}>AVERAGE(${rangeName()})`,
    `COUNTIF(${rangeName()},${cellName()})>${whole(3)}`,
    `SUM(${rangeName()})>${whole(200)}`,
    `MOD(ROW(),${2 + whole(3)})=${whole(2)}`,
    `AND(${cellName()}>${whole(9)},ISNUMBER(${cellName()}))`,
    `NOT(ISERROR(SEARCH("${pick(['a', 'p', '1'])}",${cellName()})))`,
    `ISBLANK(${cellName()})`,
    `LEN(TRIM(${cellName()}))=0`,
    `LARGE(${rangeName()},${1 + whole(4)})<=${cellName()}`,
    `${cellName()}=MAX(${rangeName()})`,
    `MATCH(${cellName()},${rangeName()},0)>0`,
    `limit<${cellName()}`,
    'RAND()>0.5',
    `NOPE(${cellName()})`,
    `${cellName()}+${scalar()}`,
    'SUM(',
  ])

const flag = (key, chance) => maybe(chance, ` ${key}="${pick(['0', '1', 'true', 'false'])}"`)
const STOPS = [() => ['min'], () => ['max'], () => ['num', whole(20)], () => ['percent', whole(100)], () => ['percentile', whole(100)], () => ['percentile', 50], () => ['formula', pick(['5', '$A$1'])]]
const stop = () => {
  const [kind, value] = pick(STOPS)()
  return `<cfvo type="${kind}"${value === undefined ? '' : ` val="${value}"`}/>`
}
const scale = (points) => `<colorScale>${some(points, stop).join('')}${some(points, () => color('color')).join('')}</colorScale>`

/** The attributes, formulas and content of each kind of rule. */
const RULES = {
  cellIs: () => [`operator="${pick(COMPARISONS)}"`, some(2, () => (whole(3) ? scalar() : formula()))],
  expression: () => ['', [formula()]],
  containsText: () => ['operator="containsText" text="a"', [formula()]],
  containsErrors: () => ['', [`ISERROR(${cellName()})`]],
  notContainsBlanks: () => ['', [`LEN(TRIM(${cellName()}))>0`]],
  top10: () => [`${maybe(0.95, `rank="${whole(12)}"`)}${flag('percent', 0.4)}${flag('bottom', 0.4)}`, []],
  aboveAverage: () => [`${flag('aboveAverage', 0.5)}${flag('equalAverage', 0.4)}${maybe(0.4, ` stdDev="${whole(3)}"`)}`, []],
  duplicateValues: () => ['', []],
  uniqueValues: () => ['', []],
  colorScale: () => ['', [], scale(pick([2, 3]))],
  dataBar: () => ['', [], '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>'],
  timePeriod: () => ['timePeriod="today"', [`FLOOR(${cellName()},1)=TODAY()`]],
}

function rule(priority) {
  const type = pick(Object.keys(RULES))
  const [attributes, formulas, content = ''] = RULES[type]()
  const inside = formulas.map((own) => `<formula>${escapeXml(own)}</formula>`).join('') + content
  return `<cfRule type="${type}"${maybe(0.95, ` dxfId="${whole(CHANGES)}"`)} priority="${priority}"${maybe(0.15, ' stopIfTrue="1"')} ${attributes}>${inside}</cfRule>`
}

const area = () => spanned((start, end) => (whole(8) ? `${name(start)}:${name(end)}` : name(start)))
const group = () => `<conditionalFormatting sqref="${some(1 + whole(3), area).join(' ')}">${some(1 + whole(2), () => rule(1 + whole(12))).join('')}</conditionalFormatting>`

const cell = (at) =>
  pick([
    `<c r="${at}"><v>${whole(20)}</v></c>`,
    `<c r="${at}"><v>${whole(20)}</v></c>`,
    `<c r="${at}"><v>${(whole(400) - 200) / 8}</v></c>`,
    `<c r="${at}" t="inlineStr"><is><t>${pick(TEXTS)}</t></is></c>`,
    `<c r="${at}" t="inlineStr"><is><r><t>a</t></r><r><rPr><b/></rPr><t>b</t></r></is></c>`,
    `<c r="${at}" t="b"><v>${whole(2)}</v></c>`,
    `<c r="${at}" t="e"><v>#DIV/0!</v></c>`,
    `<c r="${at}"><f>${pick(['SUM(A1:B2)', 'ROW()*2', '1/0'])}</f><v>${whole(9)}</v></c>`,
    '',
  ])

const PLAIN = '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>'
const PANES = '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/></sheetView></sheetViews>'

function book() {
  const merge = spanned((start, end) => `<mergeCells count="1"><mergeCell ref="${name(start)}:${name(end)}"/></mergeCells>`)
  return workbook({
    rows: some(ROWS, (row) => `<row r="${row + 1}">${some(COLUMNS, (col) => cell(name({ row, col }))).join('')}</row>`).join(''),
    styles: `${PLAIN}<dxfs count="${CHANGES}">${some(CHANGES, change).join('')}</dxfs>`,
    head: maybe(0.3, PANES),
    tail: `${maybe(0.4, merge)}${some(3 + whole(5), group).join('')}`,
    names: '<definedName name="limit">Data!$A$1</definedName>',
  })
}

mkdirSync(folder, { recursive: true })
for (let i = 0; i < Number(count); i++) writeFileSync(join(folder, `rules-${seed}-${i}.xlsx`), book())
