// Has both engines work out random formulas and compares what they come to.
//   node formulas.mjs ENGINE FAMILIES [SEED] [COUNT]
// FAMILIES are names from functions.mjs or of single functions, with commas between them, or `all`.
import { execFileSync } from 'node:child_process'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { FAMILIES } from './functions.mjs'
import { letters, randomSource } from './random.mjs'
import { reference } from './reference.mjs'
import { escapeXml, workbook } from './sheet-writer.mjs'

const [engine, wanted = 'all', seedText = '1', countText = '3000'] = process.argv.slice(2)
const { random, whole, pick, some } = randomSource(Number(seedText))
const EXAMPLES = process.env.ASK ? 99 : 2
const DATA_ROWS = 20
const FIRST_ROW = 60
/** Array formulas stand this far apart, so that what they fill doesn't meet. */
const ROOM = { rows: 24, cols: 24, across: 20 }
const ARRAY_CHANCE = 0.25
const NEARLY = Number(process.env.NEARLY ?? 0)

const SHEET = {
  A: (r) => r * 3 - 7, B: () => Math.round(random() * 2000 - 1000) / 8, C: () => pick([1, 2.5, 'x', true, null, '7', '', -3]), D: () => pick(['apple', 'Banana', 'cherry', 'apple pie', 'a*b', 'ünï', 'Date']),
  E: () => 36000 + whole(12000), F: () => pick(['12', '1e2', ' 5 ', '3%', 'five', '2024-05-06', '1/2/2023', '$4']), G: () => pick([1, 2, { e: '#N/A' }, { e: '#DIV/0!' }, 5, null]), H: () => Math.round(random() * 100) / 100,
  I: () => 1 + whole(9), J: () => pick(['red', 'green', 'blue']), K: () => null, L: () => pick([true, false]), M: () => 0.1 + Math.round(random() * 500) / 10,
}
const DATABASE = [['Name', 'Age', 'City', 'Pay'], ...some(9, () => [pick(['Ann', 'Bob', 'Cid', 'Dee']), pick([20, 25, 30, 35, null]), pick(['Riyadh', 'Oslo', 'Rome']), 100 + whole(900)])]
const CRITERIA = [['Age', 'City', 'Name'], ['>22', 'R*', null], [null, 'Oslo', '=Ann']]

/** Conditions that are formulas for the first record, in a column each from S on. */
const COMPUTED_CRITERIA = ['P2>25', 'P2>AVERAGE($P$2:$P$10)', 'P2>P3', 'AND(LEFT(Q2)="R",R2>300)', 'R2>B$3', 'ROW()>15', 'O2&"x"="Annx"', '1/0', 'INDEX(O2:R2,1,2)>20', 'R2=MAX(R:R)', 'TRUE', 'NOPE(P2)']

const cells = new Map()
const put = (col, row, value) => value !== null && cells.set(`${row}:${col}`, value)
Object.values(SHEET).forEach((make, col) => { for (let row = 1; row <= DATA_ROWS; row++) put(col, row, make(row)) })
DATABASE.forEach((line, r) => line.forEach((value, c) => put(14 + c, r + 1, value)))
CRITERIA.forEach((line, r) => line.forEach((value, c) => put(14 + c, r + 13, value)))
COMPUTED_CRITERIA.forEach((text, i) => {
  if (i % 3 === 1) put(18 + i, 13, 'Own')
  put(18 + i, 14, { text })
})

const row = () => 1 + whole(DATA_ROWS)
const at = (columns) => pick([...columns]) + row()
const range = (columns, wide = 0.15) => {
  const top = row()
  const bottom = Math.min(DATA_ROWS, top + whole(12))
  const col = pick([...columns])
  const last = random() < wide ? String.fromCharCode(Math.min(77, col.charCodeAt(0) + 1 + whole(3))) : col
  return random() < 0.04 ? `${col}:${last}` : `${col}${top}:${last}${bottom}`
}
const lined = (columns) => { const col = pick([...columns]); return pick([`${col}1:${col}10`, `${col}3:${col}8`, `${col}1:${col}20`]) }
const quoted = (text) => `"${String(text).replaceAll('"', '""')}"`
const number = () => pick([() => String(whole(20) - 5), () => String(Math.round(random() * 4000 - 2000) / 100), () => at('ABI'), () => at('M'), () => `${at('B')}/${1 + whole(9)}`, () => String(random() * 10 ** (whole(12) - 4))])()
const words = ['', 'a', 'apple', 'Hello World', 'one,two;three', 'aXbXc', '  two  spaces ', 'ünïcödé', 'نص عربي', '😀b', '12.5', '1,234.5', 'MMXXIV', '2024-03-01', '3 March 2024', '10:30 PM', '1/2/2023', '$1,000', '45%', 'TRUE', 'A1', 'B2:C4', 'mcmxc', "it's", 'a"b']
const block = () => pick([() => range('ABIM', 0.9), () => `${pick(['A', 'B', 'C', 'G'])}2:${pick(['D', 'H'])}5`, () => '{1,2;3,4}', () => '{5,1,2;"b",3,TRUE;4,"a",6}', () => 'A1:C3', () => 'H1:I2', () => range('CD', 0.5)])()

const MAKE = {
  n: number, i: () => pick([() => String(whole(8)), () => String(whole(8)), () => String(whole(40) - 12), () => at('I'), () => String(1 + whole(4))])(), p: () => pick([() => String(Math.round(random() * 1000) / 1000), () => at('H'), () => pick(['0.05', '0.5', '0', '1'])])(),
  '+': () => pick([() => String(Math.round(random() * 3000) / 100), () => at('M'), () => at('I'), () => String(1 + whole(200))])(), t: () => pick([() => quoted(pick(words)), () => quoted(pick(words)), () => at('D'), () => at('F'), () => at('C'), number])(),
  l: () => pick(['TRUE', 'FALSE', '1', '0', at('L'), `${at('A')}>${whole(30)}`, at('C')]), v: () => pick([number, () => quoted(pick(words)), () => at('ABCDEFGHIJKL'), () => 'TRUE', () => `1/${whole(2)}`, () => at('G'), () => 'K1'])(),
  d: () => pick([() => at('E'), () => at('E'), () => String(30000 + whole(20000)), () => `DATE(${1990 + whole(40)},${1 + whole(12)},${1 + whole(28)})`, () => '"2024-02-29"', () => String(whole(70))])(), r: () => pick([() => lined('ABIM'), () => lined('ABIM'), () => range('ABIMC'), () => '{1,2,3,4}', number])(),
  q: () => pick([() => lined('IM'), () => range('IM')])(), R: () => pick([() => lined('ABCDFGHIJKLM'), () => range('ABCDEFGHIJKLM'), () => at('ABCDEFGHIJKLM')])(), w: () => lined('DJ'), a: block, y: () => quoted(pick(['D', 'M', 'Y', 'MD', 'YM', 'YD', 'd', 'x'])),
  c: () => pick(['">5"', '"<=10"', '"<>x"', '"a*"', '"apple"', '"=red"', '5', '"*e*"', '""', '"<>"', 'TRUE', '"?"', at('ABCDIJ'), '">b"', '"#N/A"', '"~*"', '"=" ']), k: () => pick(['TRUE', 'FALSE', '0', '1']), u: () => quoted(pick(['m', 'km', 'mi', 'in', 'ft', 'yd', 'g', 'kg', 'lbm', 'C', 'F', 'K', 'hr', 'mn', 'sec', 'day', 'l', 'gal', 'cup', 'x', 'cm', 'Pica', 'ms'])),
  T: () => quoted(pick(['0.00', '#,##0', '0%', 'yyyy-mm-dd', 'h:mm AM/PM', '0.0E+0', '# ?/?', '@', '"x"0', '$#,##0.00', '[>5]"big";"small"', '', 'General', 'dddd', 'mmm d'])), h: () => pick([() => quoted(pick(['101', '1111111111', '777', 'FF', 'fffffffffe', '1F', '7777777777', '12', '0', 'xyz', '1010'])), () => pick(['101', '11', '77', '10'])])(),
  z: () => pick([() => quoted(pick(['3+4i', '1-i', 'i', '-2.5j', '0', '5', '1e2+3i', '2+3j', 'x', '-i', '0.5-0.25i'])), () => String(whole(9))])(), j: () => quoted(pick(['i', 'j', 'k'])), I: () => quoted(pick(['release', 'system', 'osversion', 'numfile', 'recalc', 'directory', 'x'])), e: () => quoted(pick(['address', 'col', 'row', 'contents', 'type', 'format', 'width', 'color', 'parentheses', 'prefix', 'protect', 'filename', 'x'])),
  m: () => pick(['1', '2', '4', '2', '3']), x: () => quoted(pick(['EUR', 'DEM', 'FRF', 'ITL', 'ATS', 'ESP', 'x'])), E: () => lined('E'), D: () => pick(['O1:R10', 'O1:R10', 'O1:R10', 'O1:Q10', 'O2:R9', 'A1:D20', 'O1:R40', 'O1:R200']), F: () => pick(['"Age"', '"Pay"', '4', '2', '"Name"', '"x"', '']), C: () => pick([() => pick(['O13:P14', 'O13:P15', 'O13:Q15', 'P13:P14', 'O13:O14', 'Q13:T14', 'O13:O30', 'O:P']), () => { const col = letters(18 + whole(COMPUTED_CRITERIA.length)); return `${col}13:${col}${pick([14, 14, 15])}` }])(),
  f: () => pick(['LAMBDA(x,x*2)', 'LAMBDA(x,SUM(x)+1)', 'SUM', 'LAMBDA(x,MAX(x))', 'LAMBDA(x,IF(x>3,x,"no"))', 'LAMBDA(x,y,x)', 'AVERAGE']), g: () => pick(['LAMBDA(a,b,a+b)', 'LAMBDA(a,b,a*b+1)', 'LAMBDA(a,b,a&b)', 'LAMBDA(a,b,IF(b>2,a,b))']), N: () => 'q', b: () => pick(['q+1', 'q*q', 'SUM(q,2)', 'q&"x"']), G: () => pick(['SUM', 'AVERAGE', 'COUNT', 'MAX', 'LAMBDA(x,SUM(x)*2)', 'HSTACK(SUM,COUNT)', 'PERCENTOF']),
}
const KINDS = Object.keys(MAKE).filter((kind) => !'fgNbGDFC'.includes(kind))

/** Functions that stand for an argument of another one now and then. */
const NESTED = Number(process.env.NESTED ?? 0)
/** How often an argument is of a kind the function doesn't expect. */
const ODD = Number(process.env.ODD ?? 0.05)
/** How often a number is one at the edge of what engines count with. Those around 2^32 are left
 * out: the reference takes them for small ones, or breaks. */
const EXTREME = Number(process.env.EXTREME ?? 0)
const EXTREMES = ['1E+20', '-1E+20', '9.3E+18', '-9.3E+18', '1.9E+19', '2147483648', '-2147483649', '9007199254740993', '1E+300', '-1E+300', '1E-300', '-1E-300', '1E+15', '65536', '1048577', '16385', '32768', '-0.5', '0.999999999999', '1.7E+308']
const NUMBER_KINDS = 'nip+dqrhvtlc'
const DEEPEST = 3
const LONGEST_RUN_MS = 60_000
const every = Object.assign({}, ...Object.values(FAMILIES))
const inner = Object.keys(every).filter((name) => !/^(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|INFO|CELL|GROUPBY|PIVOTBY|MAKEARRAY|LET)$/.test(name) && !name.startsWith('D') )

function argumentsFor(signature, depth = 0) {
  const list = []
  for (const [, kind, mark] of signature.matchAll(/([^?*])([?*]?)/g)) {
    if (mark === '?' && random() < 0.4) break
    const odd = !'fgNbG'.includes(kind) && random() < ODD
    const times = mark === '*' ? 1 + whole(3) : 1
    for (let i = 0; i < times; i++) {
      if (depth < DEEPEST && !'fgNbGDFC'.includes(kind) && random() < NESTED) {
        const name = pick(inner)
        list.push(`${name}(${argumentsFor(every[name], depth + 1).join(',')})`)
      } else if (NUMBER_KINDS.includes(kind) && random() < EXTREME) list.push(pick(EXTREMES))
      else list.push(odd ? (random() < 0.3 ? '' : MAKE[pick(KINDS)]()) : MAKE[kind]())
    }
  }
  if (random() < 0.01) list.push('1')
  return list
}

const GROUPED_TABLES = [
  { rows: '1:10', fields: ['O:O', 'Q:Q', 'O:Q', 'P:Q', 'P:P'], values: ['R:R', 'P:P', 'P:R', 'Q:R'] },
  { rows: '2:10', fields: ['O:O', 'Q:Q', 'O:Q', 'P:Q'], values: ['R:R', 'P:P', 'P:R'] },
  { rows: '1:20', fields: ['J:J', 'L:L', 'J:L', 'C:D', 'G:G', 'I:J', 'I:L', 'D:D', 'K:L', 'C:C'], values: ['A:A', 'B:B', 'H:I', 'M:M', 'G:G', 'C:C', 'A:C'] },
]
const AGGREGATES = ['SUM', 'SUM', 'AVERAGE', 'COUNT', 'MAX', 'COUNTA', 'PERCENTOF', 'PERCENTOF', 'ARRAYTOTEXT', 'LAMBDA(x,SUM(x)*2)', 'LAMBDA(x,y,SUM(x)/SUM(y))', 'LAMBDA(x,y,ROWS(x)&"/"&ROWS(y))', 'HSTACK(SUM,COUNT)', 'HSTACK(MAX,PERCENTOF)', 'VSTACK(SUM,COUNT,MAX)', 'LAMBDA(x,x)', 'LAMBDA(x,y,z,1)', '5']
/** GROUPBY and PIVOTBY only do something for blocks that fit together. */
function groupedArguments(name) {
  const { rows, fields, values } = pick(GROUPED_TABLES)
  const [top, bottom] = rows.split(':')
  const place = (columns) => { const [first, last] = columns.split(':'); return `${first}${top}:${last}${bottom}` }
  const orNone = (make) => (random() < 0.35 ? '' : make())
  const depth = () => orNone(() => String(pick([0, 1, 2, 3, -1, -2, -3])))
  const order = () => orNone(() => pick(['1', '-1', '2', '-2', '3', '-3', '{2,-1}', '{-3,1}', '{-1;2}', '4', '-4', '0']))
  const headers = () => orNone(() => String(whole(4)))
  const filter = () => orNone(() => pick([`${place('A:A')}>0`, `${place('H:H')}<0.7`, `${place('L:L')}`, `${place('I:I')}`, `${place('R:R')}>400`, 'A1:A3>0']))
  const field = () => place(pick(fields))
  const list = name === 'GROUPBY'
    ? [field(), place(pick(values)), pick(AGGREGATES), headers(), depth(), order(), filter(), orNone(() => pick(['0', '1']))]
    : [random() < 0.1 ? '' : field(), random() < 0.1 ? '' : field(), place(pick(values)), pick(AGGREGATES), headers(), depth(), order(), depth(), order(), filter(), orNone(() => String(whole(5)))]
  const least = name === 'GROUPBY' ? 3 : 4
  return random() < 0.5 ? list : list.slice(0, least + whole(list.length - least + 1))
}

const all = Object.assign({}, ...Object.values(FAMILIES))
const chosen = wanted === 'all' ? all : Object.assign({}, ...wanted.split(',').map((name) => FAMILIES[name] ?? { [name]: all[name] }))
const names = Object.keys(chosen)
/** Formulas to compare instead of random ones, one per line; `{` in front makes an array formula. */
const asked = process.env.ASK?.split('\n').map((line) => ({ name: 'asked', text: line.replace(/^\{=?|^=/, '').replace(line.startsWith('{') ? /\}$/ : '', ''), isArray: line.startsWith('{') }))
const formulas = asked ?? some(Number(countText), (i) => {
  const name = names[i % names.length]
  const list = chosen[name] === 'grouped' ? groupedArguments(name) : argumentsFor(chosen[name])
  const text = `${name}(${list.join(',')})`
  const isArray = random() < (chosen[name] === 'grouped' ? 0.9 : ARRAY_CHANCE)
  return { name, text: random() < 0.06 ? `${text}${pick(['+1', '&"!"', '*2', '=3', '%'])}` : text, isArray }
})

let plainCount = 0
let arrayCount = 0
for (const formula of formulas) {
  if (formula.isArray) {
    formula.row = FIRST_ROW + Math.floor(arrayCount / ROOM.across) * ROOM.rows
    formula.col = 30 + (arrayCount++ % ROOM.across) * ROOM.cols
  } else {
    formula.row = FIRST_ROW + plainCount++
    formula.col = 28
  }
  cells.set(`${formula.row}:${formula.col}`, formula)
}

function cellXml(col, line, value) {
  const a1 = `r="${letters(col)}${line}"`
  if (value.text !== undefined) return `<c ${a1}><f${value.isArray ? ` t="array" ref="${letters(col)}${line}"` : ''}>${escapeXml(value.text)}</f></c>`
  if (value.e) return `<c ${a1} t="e"><v>${value.e}</v></c>`
  if (typeof value === 'boolean') return `<c ${a1} t="b"><v>${Number(value)}</v></c>`
  if (typeof value === 'string') return `<c ${a1} t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`
  return `<c ${a1}><v>${value}</v></c>`
}
const layoutSize = cells.size - formulas.length
/** A workbook with the data and those formulas. */
function bookOf(own) {
  const byRow = new Map()
  const data = [...cells].slice(0, layoutSize)
  for (const [key, value] of [...data, ...own.map((formula) => [`${formula.row}:${formula.col}`, formula])]) {
    const [line, col] = key.split(':').map(Number)
    if (!byRow.has(line)) byRow.set(line, [])
    byRow.get(line).push([col, value])
  }
  const rows = [...byRow].sort((a, b) => a[0] - b[0]).map(([line, list]) => `<row r="${line}">${list.sort((a, b) => a[0] - b[0]).map(([col, value]) => cellXml(col, line, value)).join('')}</row>`).join('')
  return workbook({ rows })
}

function calculated(bytes) {
  const folder = mkdtempSync(join(tmpdir(), 'bloodsheet-'))
  const file = join(folder, 'formulas.xlsx')
  try {
    writeFileSync(file, bytes)
    return { cells: JSON.parse(execFileSync(engine, ['calculate', file], { maxBuffer: 1 << 30, timeout: LONGEST_RUN_MS, stdio: ['ignore', 'pipe', 'pipe'] })) }
  } catch (error) {
    return { failure: String(error.stderr ?? '').split('\n')[0] || `${error.code ?? error.message}` }
  } finally {
    rmSync(folder, { recursive: true })
  }
}

/** The formulas our engine breaks on, each with how. */
function breaking(own) {
  const { failure } = calculated(bookOf(own))
  if (!failure) return []
  if (own.length === 1) return [[own[0], failure]]
  const middle = own.length >> 1
  return [...breaking(own.slice(0, middle)), ...breaking(own.slice(middle))]
}

const bytes = bookOf(formulas)
if (process.env.KEEP) writeFileSync(process.env.KEEP, bytes)
const { cells: own, failure } = calculated(bytes)
if (failure) {
  for (const [formula, how] of breaking(formulas)) console.log(`breaks: ${formula.isArray ? '{=}' : '='}${formula.text}  ${how}`)
  process.exit(2)
}
const ours = new Map(own.filter((cell) => cell.value.kind !== 'empty').map((cell) => [cell.a1, cell.value]))
const book = reference.openWorkbook(new Uint8Array(bytes), { recalculate: 'all' })
const { sheetIds } = book.sheetInfo()
const theirs = new Map()
function read(top, bottom, left, right) {
  const result = book.readCells({ ranges: [{ sheetId: sheetIds[0], range: { kind: 'rowCol', start: { row: top - 1, col: left }, end: { row: bottom - 1, col: right } } }] })
  if (!result.ok) throw new Error(JSON.stringify(result))
  for (const cell of result.ranges[0].cells.flat()) if (cell.value.kind !== 'empty') theirs.set(cell.a1, cell.value)
}
read(FIRST_ROW, FIRST_ROW + Math.max(plainCount, 1), 28, 28)
for (const { isArray, row: top, col } of formulas) if (isArray) read(top, top + ROOM.rows - 1, col, col + ROOM.cols - 1)

const shown = (value) => (value === undefined ? 'empty' : `${value.value}`)
/** Nobody can say what these come to, only what kind of value it is. */
const RANDOM = ['RAND', 'RANDBETWEEN', 'RANDARRAY']
const isSame = (a, b, isRandom) => {
  if (a === undefined || b === undefined) return a === b
  if (a.kind !== b.kind) return false
  if (a.value === b.value || (isRandom && a.kind === 'number')) return true
  return a.kind === 'number' && NEARLY > 0 && Math.abs(a.value - b.value) <= NEARLY * Math.max(Math.abs(a.value), Math.abs(b.value))
}
const wrong = new Map()
let same = 0
for (const formula of formulas) {
  const size = formula.isArray ? ROOM : { rows: 1, cols: 1 }
  let difference
  for (let r = 0; r < size.rows && !difference; r++) for (let c = 0; c < size.cols && !difference; c++) {
    const a1 = letters(formula.col + c) + (formula.row + r)
    if (!isSame(ours.get(a1), theirs.get(a1), RANDOM.includes(formula.name))) difference = `${formula.isArray ? `{=} [${r},${c}] ` : ''}want ${shown(theirs.get(a1))}, got ${shown(ours.get(a1))}`
  }
  if (!difference) same++
  else wrong.set(formula.name, [...(wrong.get(formula.name) ?? []), `=${formula.text}  ${difference}`])
}
for (const [name, list] of [...wrong].sort((a, b) => b[1].length - a[1].length)) {
  console.log(`${name}: ${list.length} differ`)
  for (const line of list.slice(0, EXAMPLES)) console.log(`   ${line.slice(0, 220)}`)
}
console.log(`${same} of ${formulas.length} formulas the same`)
process.exitCode = wrong.size ? 1 : 0
