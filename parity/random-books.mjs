// Writes random .xlsx files that try the odd corners of the format. The reference calculates a
// file anew when a formula in it has no result, so odd files have blank cells but no formulas,
// and even ones have formulas that all come with a result.
//   node random-books.mjs FOLDER SEED COUNT
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { escapeXml, workbook } from './sheet-writer.mjs'
import { letters, randomSource } from './random.mjs'

const [folder, seedText = '1', countText = '20'] = process.argv.slice(2)
const { random, whole, pick, maybe } = randomSource(Number(seedText))

const TEXTS = ['', ' ', 'a', 'نص عربي', 'a & <b> "c"', "it's", '_x000D_', '_x005F_x000D_', 'a_x0041_b', '_x00e9_', '_xD800_', '  spaced  ', 'line\nbreak', 'tab\tx', '😀', '=A1', '1.5', 'TRUE', '#REF!', '_x0000_', '_xZZZZ_']
const NUMBERS = ['0', '1', '-1', '1.5', '1e3', '1E-7', '-0', '0.1', '45292.75', '1e300', ' 7 ', '123456789.123', '.5', '5.', '+3', '00012', '0.30000000000000004', '1e21', '59.5', '60']
const CODES = ['0.00', '#,##0', 'yyyy-mm-dd', 'h:mm:ss', '@', '0%', '# ?/?', '0.0E+0', '"x"0', '[Red]0;[Blue]-0', 'General', '_x0041_0', 'm/d/yy h:mm']
const REFERENCES = ['A1', '$A1', 'A$1', '$A$1', 'B2:C3', '$B2:C$3', 'A:A', '$A:B', '1:1', '$1:2', 'Data!A1', "'My Sheet'!B2", "'It''s'!$C3", 'XFD1', 'A1048576', 'Sheet1:Sheet3!A1', 'Table1[Col]', 'Table1[[#This Row],[A1]]', '[1]Data!A1', 'name', 'LOG10', 'A1:INDEX(B:B,2)', 'a1', 'B2 : C3', '#REF!', 'R1C1', 'TRUE', 'Data!$A:$B', 'A1:B2:C3', 'x.A1', 'AAAA1', 'A0']
const FUNCTIONS = ['SUM', 'IF', '_xlfn.CONCAT', '_xlfn.XLOOKUP', '_xlfn._xlws.FILTER', '_xlfn._xlws.SORT', 'LOG10', 'CONCAT', '_XLFN.concat', '_xlfn.UNKNOWN', 'MAX', 'ATAN2', '_xlfn.BASE']
const WHOLE_FORMULAS = [
  '_xlfn.LET(_xlpm.x,1,_xlpm.x+1)', '_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)', '_xlfn.BYROW(A1:B2,_xleta.SUM)', '_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))',
  '=_xlfn.LET(_xlpm.x,1,x)', '_xlfn.LET(x,1,x)', '_xlfn.REDUCE(0,A1:A3,_xleta.SUM)', '_xleta.SUM', "'_xlfn.a'!A1", '"_xlfn.x"', '_xlfn.LET(_xlpm.A1,1,_xlpm.A1)', '_xlfn.LET(_xlpm.a,1,_xlpm.b,_xlpm.a,_xlpm.a+_xlpm.b)',
  '_xlfn.BYROW(A1:B2,_xleta.PRODUCT)', '=1+1', '==1', '_xlfn.', '_xlfn.SINGLE(A1)', '_xlfn.ANCHORARRAY(A1)', '_xlfn.LET(_xlpm.sum,2,SUM(_xlpm.sum))', '_xlfn.BYROW(A1:B2,_xleta.total)',
]

const formula = (depth = 0) => {
  if (depth === 0 && random() < 0.15) return pick(WHOLE_FORMULAS)
  const kind = whole(depth > 2 ? 3 : 7)
  if (kind < 2) return pick(REFERENCES)
  if (kind === 2) return pick(['1', '2.5', '"A1 text"', '"a""b"', '1E+5', '{1,2;3,4}', '-3'])
  if (kind === 3) return `${pick(FUNCTIONS)}(${Array.from({ length: 1 + whole(3) }, () => formula(depth + 1)).join(pick([',', ', ']))})`
  if (kind === 4) return `(${formula(depth + 1)})`
  return `${formula(depth + 1)}${pick(['+', '-', '*', '/', '^', '&', '=', '<>', ' ', '>=', ' + '])}${formula(depth + 1)}`
}

const inner = (text) => `<t xml:space="preserve">${escapeXml(text)}</t>`
const item = () => pick([
  () => inner(pick(TEXTS)),
  () => `<r><rPr><b/></rPr>${inner(pick(TEXTS))}</r><r>${inner(pick(TEXTS))}</r>`,
  () => `${inner(pick(TEXTS))}<rPh sb="0" eb="1"><t>hint</t></rPh><phoneticPr fontId="1"/>`,
  () => '<t/>',
  () => '',
  () => `<t><![CDATA[a<b&]]>&#233;&#x41;</t>`,
])()

const visible = (list) => pick(list.filter((text) => text.trim()))
const visibleItem = () => {
  for (;;) {
    const own = item()
    if (/<t[^>]*>[^<]*[^<\s]/.test(own)) return own
  }
}

function cell(at, styles, groups, hasFormulas) {
  const style = maybe(0.5, ` s="${random() < 0.001 ? 99 : whole(styles + 1)}"`)
  const open = (type) => `<c${maybe(0.93, ` r="${at.a1}"`)}${style}${type ? ` t="${type}"` : ''}>`
  const kind = whole(hasFormulas ? 14 : 10)
  if (kind < 4) return `${open('')}<v>${pick(NUMBERS)}</v></c>`
  if (kind === 4) return `${open('s')}<v>${pick(hasFormulas ? [whole(12), 99] : [whole(14), 99, ''])}</v></c>`
  if (kind === 5) return `${open('inlineStr')}<is>${hasFormulas ? visibleItem() : item()}</is></c>`
  if (kind === 6) return `${open('b')}<v>${pick(['0', '1', 'true'])}</v></c>`
  if (kind === 7) return `${open('e')}<v>${pick(['#N/A', '#DIV/0!', '#VALUE!', '#GETTING_DATA', '#SPILL!'])}</v></c>`
  if (kind === 8) return `${open('d')}<v>${pick(['2024-02-29', '2024-02-29T12:30:00', '12:00:00.5', '1900-02-29', 'not a date', '1899-12-31', '2024-13-01', '2024-01-01T00:00:00Z', '5'])}</v></c>`
  if (kind === 9) return `${open('')}</c>`
  if (kind === 10) return `${open('str')}<f>${escapeXml(formula())}</f><v>${escapeXml(visible(TEXTS))}</v></c>`
  // Of one cell only: an array with a blank cell in it is calculated anew too.
  if (kind === 11) return `<c r="${at.a1}"${style}><f t="array" ref="${at.a1}">${escapeXml(formula())}</f><v>1</v></c>`
  if (kind === 12) return `${open('')}<mc:AlternateContent xmlns:mc="m"><mc:Choice Requires="x"><v>1</v></mc:Choice><mc:Fallback><v>2</v></mc:Fallback></mc:AlternateContent></c>`
  const own = groups.find((group) => at.row >= group.top && at.row <= group.bottom && at.col >= group.left && at.col <= group.right)
  if (!own) return `${open('')}<f>${escapeXml(formula())}</f><v>${pick(NUMBERS)}</v></c>`
  if (own.used) return `<c r="${at.a1}"${style}><f t="shared" si="${own.id}"/><v>3</v></c>`
  own.used = true
  return `<c r="${at.a1}"${style}><f t="shared" si="${own.id}" ref="${letters(own.left)}${own.top + 1}:${letters(own.right)}${own.bottom + 1}">${escapeXml(formula())}</f><v>3</v></c>`
}

function book(hasFormulas) {
  const codes = Array.from({ length: 5 }, () => pick(CODES))
  const groups = Array.from({ length: 5 }, (_, id) => {
    const top = whole(20), left = whole(8)
    return { id, top, left, bottom: top + whole(12), right: left + whole(5) }
  })
  const rows = []
  for (let row = 0; row < 30; row += 1 + whole(2)) {
    const cells = []
    for (let col = 0; col < 12; col += 1 + whole(2)) cells.push(cell({ row, col, a1: `${letters(col)}${row + 1}` }, codes.length, groups, hasFormulas))
    if (random() < 0.1) cells.reverse()
    rows.push(`<row r="${row + 1}"${maybe(0.2, ` s="${whole(5)}" customFormat="1"`)}${maybe(0.1, ' hidden="1"')}>${cells.join('')}</row>`)
  }
  if (random() < 0.1) rows.reverse()
  return workbook({ rows: rows.join(''), codes, items: Array.from({ length: 12 }, item), cols: maybe(0.5, `<cols><col min="2" max="${2 + whole(6)}" width="12" style="${whole(5)}"/></cols>`), date1904: random() < 0.2 })
}

mkdirSync(folder, { recursive: true })
for (let i = 0; i < Number(countText); i++) writeFileSync(join(folder, `book-${seedText}-${i}.xlsx`), book(i % 2 === 0))
