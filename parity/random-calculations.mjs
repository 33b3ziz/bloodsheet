// Writes random .xlsx files whose formulas refer to each other in every way there is: across
// sheets, through names and tables, in circles, and to what array formulas fill.
//   node random-calculations.mjs FOLDER SEED COUNT
// With TABLES=0 there are no tables, `A1#`, references through several sheets and the like, but
// rules about cells. BARE=1 leaves out those rules and all names too: the reference refuses
// to insert rows, or to move cells, where there is any of those.
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { escapeXml, workbook } from './sheet-writer.mjs'
import { letters, randomSource } from './random.mjs'

const [folder, seedText = '1', countText = '20'] = process.argv.slice(2)
const { random, whole, pick, some } = randomSource(Number(seedText))

const IS_BARE = process.env.BARE === '1'
const HAS_TABLES = process.env.TABLES !== '0' && !IS_BARE
const SIZE = { rows: 16, cols: 9 }
const SHEETS = ['Data', 'My Sheet', "It's"]
const CODES = ['0.00', '0', '0.0%', 'yyyy-mm-dd', '#,##0.000', '0.00E+0', 'General;-General;"zero"', '# ?/?']
const TABLE = { name: 'Sales', top: 20, columns: ['Region', 'Units', 'Net Price', "Odd'[x]#"], rows: 6 }

const quotedSheet = (name) => (/^\w+$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`)
const at = (row, col) => `${random() < 0.15 ? '$' : ''}${letters(col)}${random() < 0.15 ? '$' : ''}${row + 1}`
const sheetPart = () => (random() < 0.25 ? `${quotedSheet(random() < 0.03 ? 'Gone' : pick(SHEETS))}!` : '')
const cell = () => `${sheetPart()}${at(whole(SIZE.rows), whole(SIZE.cols))}`
const range = () => {
  const [row, col] = [whole(SIZE.rows), whole(SIZE.cols)]
  if (random() < 0.05) return `${sheetPart()}${letters(col)}:${letters(col)}`
  if (random() < 0.03) return `${sheetPart()}${row + 1}:${row + 1}`
  return `${sheetPart()}${at(row, col)}:${at(Math.min(SIZE.rows - 1, row + whole(5)), Math.min(SIZE.cols - 1, col + whole(3)))}`
}

const NAMES = [
  ['rate', '0.05'], ['Rate2', 'rate*2'], ['list', "Data!$A$1:$A$8"], ['whole', 'SUM(list)'], ['beside', 'Data!A1'], ['above', "'My Sheet'!B$2"], ['lost', '#REF!'], ['circle', 'round+1'], ['round', 'circle+1'],
  ['twice', '_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)'], ['fact', '_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*fact(_xlpm.n-1)))'], ['words', '"some text"'], ['grid', '{1,2;3,4}'], ['moving', 'OFFSET(Data!$A$1,1,1,3,2)'], ['strange', 'Nowhere!A1'],
  ['pair', 'Data!$A$1:$B$2,Data!$D$1:$D$3'], ['summed', HAS_TABLES ? 'SUM(Sales[Units])' : 'SUM(Data!$B$2:$B$9)'], ['here', 'ROW()'], ['named.dot', 'Data!$C$3'], ['_low', '1=1'], ['itself', 'SUM(Data!$A$1:$C$3)'],
]
const LOCAL_NAMES = [['list', 1, "'My Sheet'!$B$1:$B$6"], ['rate', 2, '0.5'], ['own', 1, '7'], ['whole', 2, "SUM('It''s'!$A$1:$C$3)"]]
const nameUse = () => IS_BARE ? cell() : pick([() => pick(NAMES)[0], () => pick(NAMES)[0].toUpperCase(), () => `${quotedSheet(pick(SHEETS))}!${pick(['list', 'rate', 'own', 'whole'])}`, () => 'own', () => (callsNames ? `${pick(['twice', 'fact', 'NOPE'])}(${value()})` : 'own'), () => 'missing_name'])()
const column = () => pick(['Units', 'Net Price', 'Region', "Odd'''[x'''']'#", 'units', 'Nope']).replace("Odd'''[x'''']'#", "Odd'''[x']'#")
const tableUse = () => !HAS_TABLES ? range() : pick([() => `Sales[${column()}]`, () => 'Sales', () => `SALES[[#Totals],[${column()}]]`, () => 'Sales[#Headers]', () => 'Sales[#All]', () => `Sales[[${column()}]:[${column()}]]`, () => `Sales[[#Headers],[#Data],[${column()}]]`, () => `Sales[[#This Row],[${column()}]]`, () => 'Sales[#Totals]', () => 'Gone[x]'])()

/** A formula that calls a name or an unknown function keeps its value, and so does all that depends on it. The reference does formulas with moving references over then, so no book has both. */
let callsNames = false

function value(depth = 0) {
  if (depth > 1) return pick([cell, () => String(whole(20) - 4), () => String(whole(1000) / 100)])()
  return pick([
    cell, cell, cell, () => String(whole(20) - 4), nameUse,
    () => `${value(depth + 1)}${pick(['+', '-', '*', '/', '&', '=', '>', '^'])}${value(depth + 1)}`,
    () => `${pick(['SUM', 'MAX', 'COUNT', 'AVERAGE', 'COUNTA', 'MIN', 'PRODUCT'])}(${pick([range, range, tableUse, nameUse])()})`,
    () => `SUM(${range()},${value(depth + 1)})`,
    () => `IF(${value(depth + 1)}>${whole(9)},${value(depth + 1)},${value(depth + 1)})`,
    () => `IFERROR(${value(depth + 1)},${value(depth + 1)})`,
    () => `INDEX(${pick([range, tableUse, nameUse])()},${1 + whole(4)},${1 + whole(2)})`,
    () => `VLOOKUP(${value(depth + 1)},${range()},${1 + whole(3)},${pick(['TRUE', 'FALSE'])})`,
    () => `SUMIF(${range()},">${whole(9)}"${pick(['', () => `,${range()}`].map((x) => (typeof x === 'string' ? x : x())))})`,
    () => IS_BARE ? cell() : `OFFSET(${cell()},${whole(3)},${whole(3)})`,
    () => (IS_BARE ? cell() : callsNames ? 'rate' : `SUM(OFFSET(${cell()},${whole(3) - 1},${cell()},2,2))`),
    () => (IS_BARE ? cell() : callsNames ? 'rate' : `INDIRECT("${pick([cell, range, nameUse, tableUse])().replaceAll('"', '""')}")`),
    () => `SUBTOTAL(${pick([1, 2, 3, 4, 9, 101, 102, 103, 104, 109])},${range()})`,
    () => `AGGREGATE(${pick([1, 2, 4, 9, 14])},${whole(8)},${range()},1)`,
    () => (HAS_TABLES ? `${range()} ${range()}` : `SUM(${range()})`),
    () => `(${range()})`,
    () => `CHOOSE(${1 + whole(3)},${cell()},${range()},${cell()})`,
    () => `ROW(${cell()})+COLUMN()`,
    () => `DATE(${pick([1904, 1900, 2024, 1])},${whole(14)},${whole(40)})`,
    () => `YEAR(${cell()})`,
    () => `TEXT(${cell()},"${pick(['0.00', 'yyyy-mm-dd', '0%'])}")`,
    () => `DATEVALUE("${pick(['2024-02-29', '1/2/1903', '1904-01-01'])}")`,
    () => !HAS_TABLES ? cell() : `SUM(${quotedSheet('Data')}:${quotedSheet("It's")}!${at(whole(5), whole(5))})`.replace("Data:'It''s'", "'Data:It''s'"),
    () => (HAS_TABLES ? `${range()}#`.replace(/:[^#]*/, '') : cell()),
    () => `CELL("${pick(['address', 'row', 'contents', 'type', 'format'])}",${cell()})`,
    () => `ISFORMULA(${cell()})`, () => `FORMULATEXT(${cell()})`, () => `SHEET(${range()})`,
  ])()
}

const array = () => pick([
  () => `_xlfn.SEQUENCE(${1 + whole(4)},${1 + whole(3)})`, () => `${range()}*2`, () => range(), () => `_xlfn._xlws.SORT(${range()})`, () => `_xlfn.UNIQUE(${range()})`, () => `TRANSPOSE(${range()})`, () => `_xlfn.SEQUENCE(${cell()})`,
  () => `_xlfn._xlws.FILTER(${letters(0)}1:${letters(0)}8,${letters(1)}1:${letters(1)}8>2)`, () => `IF(${range()}>3,${cell()},0)`, () => `${range()}+${range()}`, () => (HAS_TABLES ? 'Sales[Units]*rate' : `${range()}*rate`), () => `SUM(${range()}*${range()})`, () => 'grid', () => `_xlfn.VSTACK(${range()},${range()})`,
])()

function cellXml(row, col, taken) {
  const place = `r="${letters(col)}${row + 1}" s="${random() < 0.6 ? 0 : 1 + whole(CODES.length)}"`
  if (taken.has(`${row}:${col}`)) return random() < 0.5 ? '' : `<c ${place}><v>${whole(9)}</v></c>`
  const kind = random()
  if (kind < 0.32) return `<c ${place}><v>${pick([whole(12), whole(1000) / 8 - 40, 45000 + whole(300), 0.1 * whole(30)])}</v></c>`
  if (kind < 0.38) return `<c ${place} t="inlineStr"><is><t>${escapeXml(pick(['x', '12', 'apple', '3%', '', 'Data!A1']))}</t></is></c>`
  if (kind < 0.42) return pick([`<c ${place} t="b"><v>1</v></c>`, `<c ${place} t="e"><v>#N/A</v></c>`, `<c ${place}/>`])
  if (kind < 0.55) return ''
  if (kind < 0.62 && !IS_BARE) {
    const [rows, cols] = pick([[1, 1], [1, 1], [1, 1], [3, 1], [2, 2]])
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) taken.add(`${row + r}:${col + c}`)
    return `<c ${place}><f t="array" ref="${letters(col)}${row + 1}:${letters(col + cols - 1)}${row + rows}">${escapeXml(array())}</f></c>`
  }
  return `<c ${place}><f>${escapeXml(value())}</f>${random() < 0.2 ? '<v>5</v>' : ''}</c>`
}

function tableRows(hasTotals) {
  const text = (value) => `t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`
  const lines = [TABLE.columns.map((name, c) => `<c r="${letters(c)}${TABLE.top}" ${text(name)}`)]
  for (let r = 1; r <= TABLE.rows; r++) {
    const row = TABLE.top + r
    lines.push([`<c r="A${row}" ${text(pick(['North', 'South', 'East']))}`, `<c r="B${row}"><v>${whole(50)}</v></c>`, `<c r="C${row}"><v>${whole(500) / 10}</v></c>`, `<c r="D${row}"><f>${pick(['Sales[[#This Row],[Units]]*Sales[[#This Row],[Net Price]]', 'B' + row + '+1', 'ROW()', 'SUM(Sales[#This Row])'])}</f></c>`])
  }
  const last = TABLE.top + TABLE.rows + 1
  if (hasTotals) lines.push([`<c r="A${last}" ${text('Total')}`, `<c r="B${last}"><f>SUBTOTAL(109,Sales[Units])</f></c>`, `<c r="C${last}"><f>SUBTOTAL(101,Sales[Net Price])</f></c>`, `<c r="E${last}"><f>Sales[[#This Row],[Units]]</f></c>`])
  return lines.map((cells, i) => `<row r="${TABLE.top + i}"${i > 0 && random() < 0.2 ? ' hidden="1"' : ''}>${cells.join('')}</row>`).join('')
}

function table(hasTotals) {
  const ref = (last) => `A${TABLE.top}:D${last}`
  const end = TABLE.top + TABLE.rows
  return `<table name="${TABLE.name}" displayName="${TABLE.name}" ref="${ref(hasTotals ? end + 1 : end)}"${hasTotals ? ' totalsRowCount="1"' : ''}><autoFilter ref="${ref(end)}"/><tableColumns count="4">${TABLE.columns.map((name, i) => `<tableColumn id="${i + 1}" name="${escapeXml(name)}"/>`).join('')}</tableColumns></table>`
}

/** Conditional formats, data validation and page breaks. */
function rules() {
  const place = () => range().replace(/^.*!/, '').replaceAll('$', '')
  const formula = () => escapeXml(pick([`${at(whole(9), whole(5))}>Data!$C$3`, `SUM('My Sheet'!$A$1:$A$5)>3`, `COUNTIF($B$2:$B$9,B2)>1`]))
  const formats = some(1 + whole(3), (i) => `<conditionalFormatting sqref="${place()} ${place()}"><cfRule type="expression" priority="${i + 1}"><formula>${formula()}</formula></cfRule></conditionalFormatting>`).join('')
  const checks = some(1 + whole(3), () => `<dataValidation type="list" allowBlank="1" sqref="${place()}"><formula1>${pick(['$B$2:$B$9', 'Data!$A$2:$A$8', '&quot;a,b&quot;'])}</formula1></dataValidation>`)
  return `${formats}<dataValidations count="${checks.length}">${checks.join('')}</dataValidations><rowBreaks count="1" manualBreakCount="1"><brk id="${1 + whole(9)}" max="16383" man="1"/></rowBreaks>`
}

function book() {
  callsNames = random() < 0.3
  const hasTotals = random() < 0.5
  const isFiltered = random() < 0.3
  const sheets = SHEETS.map((name, index) => {
    const taken = new Set()
    const rows = some(SIZE.rows, (row) => `<row r="${row + 1}"${random() < 0.12 ? ' hidden="1"' : ''}>${some(SIZE.cols, (col) => cellXml(row, col, taken)).join('')}</row>`).join('')
    const filter = isFiltered && index === 1 ? `<autoFilter ref="A1:I16"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter>` : ''
    return { name, rows: index === 0 && HAS_TABLES ? rows + tableRows(hasTotals) : rows, tail: filter + (HAS_TABLES || IS_BARE ? '' : rules()), tables: index === 0 && HAS_TABLES ? [table(hasTotals)] : [], state: random() < 0.1 && index ? 'hidden' : undefined }
  })
  const tag = ([name, text]) => `<definedName name="${name}">${escapeXml(text)}</definedName>`
  const names = NAMES.map(tag).join('') + LOCAL_NAMES.map(([name, sheet, text]) => tag([name, text]).replace('<definedName ', `<definedName localSheetId="${sheet}" `)).join('')
  const settings = pick(['', '', '', '', '<calcPr iterate="1"/>', '<calcPr fullPrecision="0"/>', '<calcPr calcId="1"/>'])
  return workbook({ sheets, codes: CODES, names: IS_BARE ? '' : names, date1904: random() < 0.25, settings: ['', settings] })
}

mkdirSync(folder, { recursive: true })
for (let i = 0; i < Number(countText); i++) writeFileSync(join(folder, `calculation-${seedText}-${i}.xlsx`), book())
