// Compares how both engines show numbers through format codes.
import { execFileSync } from 'node:child_process'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { readBlock, reference } from './reference.mjs'
import { escapeXml, workbook } from './sheet-writer.mjs'

const [engine, seedText = '1', countText = '300'] = process.argv.slice(2)
let seed = Number(seedText)
const random = () => ((seed = (seed * 48271) % 2147483647) / 2147483647)
const pick = (list) => list[Math.floor(random() * list.length)]

const KNOWN = [
  'General', '0', '0.00', '#,##0', '#,##0.00', '"$"#,##0_);("$"#,##0)', '"$"#,##0.00_);[Red]("$"#,##0.00)', '0%', '0.00%',
  '0.00E+00', '# ?/?', '# ??/??', 'm/d/yy', 'd-mmm-yy', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss', 'm/d/yy h:mm', '[h]:mm:ss', 'mm:ss.0',
  '##0.0E+0', '@', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', '# ?/16', '0.0,,"M"', '#,##0,', '000-00-0000', '(000) 000-0000',
  '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', '[$€-407] #,##0.00', 'dddd, mmmm dd, yyyy', 'yyyy-mm-dd"T"hh:mm:ss.000', '?.??', '#.##', '#', '??0.0?',
  '+0;-0;0', '0.0;;', ';;;', '"وقود" 0', '0" كجم"', '[s].00', '[mm]:ss', 'a/p h', 'mmmmm', 'General" kg"', '0.###', '#,##0.0#', '\\x0', '0 0', '0.0 0', '?/?', '0/0', '# 0/0',
]
const PIECES = ['0', '0', '#', '#', '?', '.', ',', '%', '/', 'E+', 'E-', ' ', '"a"', '_)', '* ', 'm', 'mm', 'd', 'h', 's', 'yy', 'AM/PM', '[h]', '[Red]', ';', ';', '-', '(', ')', '\\z', '@', 'General', '[>5]', 'é']
const NUMBERS = [0, 1, -1, 0.5, -0.5, 1.5, 2.5, 0.1, 1.005, 9.995, 99.995, 999.9999, 1234.5678, -1234.5678, 1234567.891, -0.0001, 0.00001234, 1e-7, 1e10, 1e11, 123456789012, 1e15, 1e21, -1e21, 60, 59, 61, 45292.5, 45292.999999, 0.999999, 2958465, 0.333333333333, 0.142857142857, 3.14159265358979, 1 / 3, 2 / 3, 1e-10, 12345678901234567890, 0.29, 1.15, 2.675, 1.45, 8.5e-5, 4.35, 0.285]
const randomCode = () => Array.from({ length: 1 + Math.floor(random() * 7) }, () => pick(PIECES)).join('')
const randomNumber = () => Number(((random() - 0.4) * 10 ** Math.floor(random() * 16 - 5)).toPrecision(1 + Math.floor(random() * 17)))

const codes = [...KNOWN, ...Array.from({ length: Number(countText) }, randomCode)]
const numbers = [...NUMBERS, ...Array.from({ length: 40 }, randomNumber)]
const rows = numbers.map((n, r) => `<row r="${r + 1}">${codes.map((_, c) => `<c s="${c + 1}"><v>${n}</v></c>`).join('')}</row>`)
const text = 'نص text'
rows.push(`<row r="${numbers.length + 1}">${codes.map((_, c) => `<c s="${c + 1}" t="inlineStr"><is><t>${escapeXml(text)}</t></is></c>`).join('')}</row>`)

const book = reference.openWorkbook(new Uint8Array(workbook({ rows: rows.join(''), codes })))
const expected = readBlock(book, 0, rows.length, codes.length)
const inputs = [...numbers.map(String), `'${text}`]
const file = join(mkdtempSync(join(tmpdir(), 'bloodsheet-')), 'formats.txt')
writeFileSync(file, inputs.flatMap((input) => codes.map((code) => `${input}\t${code}\n`)).join(''))
const actual = execFileSync(engine, ['formats', file], { maxBuffer: 1 << 28 }).toString().split('\n')

let wrong = 0
inputs.forEach((input, r) =>
  codes.forEach((code, c) => {
    const want = expected[r][c].displayText
    const got = actual[r * codes.length + c]
    if (want === got) return
    if (wrong++ < 25) console.log(JSON.stringify({ input, code, want, got }))
  }),
)
console.log(`${inputs.length * codes.length - wrong} of ${inputs.length * codes.length} the same`)
process.exitCode = wrong ? 1 : 0
