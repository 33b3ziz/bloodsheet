// Types and shows numbers and dates the way of many countries, in the original and in this engine.
//
//   node parity/locales.mjs ENGINE SEED COUNT FILE
import { askReference, attempt, difference, openReference, ownAnswers, plain } from './answers.mjs'
import { complain, wrongCount } from './engines.mjs'
import { randomSource } from './random.mjs'

const [engine, seed, count, file] = process.argv.slice(2)
const { random, whole, pick, maybe } = randomSource(Number(seed) + 7)

const LOCALES = ['de-DE', 'fr-FR', 'ru-RU', 'pl-PL', 'cs-CZ', 'ja-JP', 'sv-SE', 'de-CH', 'hi-IN', 'ar-AE', 'nb-NO', 'lt-LT', 'hu-HU', 'en-GB', 'es-ES', 'fi-FI', 'nl-NL', 'pt-BR', 'ko-KR', 'zh-CN', 'hr-HR', 'uk-UA', 'en-ZA', 'en-US', 'it-IT', 'tr-TR']
const SAMPLE = Date.UTC(2001, 1, 3, 4, 5, 6)
const DAY_MS = 86_400_000
const DAYS_TO_1970 = 25_569

const maker = (locale, options) => new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn' })

/** The format code of a date style. */
function codeOf(locale, dateStyle) {
  const written = { day: 'd', month: 'm' }
  return maker(locale, { dateStyle }).formatToParts(SAMPLE).map(({ type, value }) => {
    if (type === 'year') return 'yyyy'
    if (type === 'weekday') return 'dddd'
    if (written[type]) return written[type].repeat(/^\d+$/.test(value) ? value.length : 4)
    const text = value.replace(/[\u061c\u200e\u200f]/g, '').replace(/\s/g, ' ')
    return /^[/.,\s-]*$/.test(text) ? text : `"${text}"`
  }).join('')
}

const namesOf = (locale, field, width) => Array.from({ length: field === 'month' ? 12 : 7 }, (_, i) => maker(locale, { [field]: width }).format(field === 'month' ? Date.UTC(2023, i, 1) : Date.UTC(2023, 0, i + 1)))
const monthsByDay = (locale) => Array.from({ length: 12 }, (_, i) => maker(locale, { dateStyle: 'long' }).formatToParts(Date.UTC(2023, i, 1)).find((part) => part.type === 'month').value)

function conventionsOf(locale) {
  const parts = new Intl.NumberFormat(locale, { numberingSystem: 'latn', useGrouping: true }).formatToParts(1234567.89)
  const mark = (type) => parts.find((part) => part.type === type).value
  const dates = {
    language: new Intl.Locale(locale).language,
    shortDate: codeOf(locale, 'short'),
    longDate: codeOf(locale, 'full'),
    time: pick(['hh:mm:ss', 'h:mm:ss', 'h:mm:ss AM/PM']),
    months: namesOf(locale, 'month', 'long'),
    monthsShort: namesOf(locale, 'month', 'short'),
    weekdays: namesOf(locale, 'weekday', 'long'),
    weekdaysShort: namesOf(locale, 'weekday', 'short'),
    ...(random() < 0.6 && { monthsGenitive: monthsByDay(locale) }),
  }
  return { decimal: mark('decimal'), group: mark('group'), ...(random() < 0.85 && { dates }) }
}

const CODES = ['General', '#,##0.00', '#,##0', '0.0%', '#,##0.00;[Red](#,##0.00)', '0.00E+00', '# ??/??', '#,##0.0,,"M"', '0.0?', '_-* #,##0.00_-', 'd/m/yyyy', 'm/d/yy h:mm', 'dd.mm.yyyy', 'dddd, d mmmm yyyy', '[$-F800]dddd, mmmm dd, yyyy', '_-[$-f800]dddd* ', '[$-x-sysdate]d', '[$-F400]h:mm:ss AM/PM', '[$-407]d. mmmm yyyy', '[$-FC19]d mmmm yyyy', '[$-419]d mmm', '[$-de-DE]mmmm', '[$-409]mmmm', 'mmmmm ddd', 'yyyy/mm/dd', '[h]:mm:ss.00', 'hh:mm', 'General "x"', '@', '@ "x"', '[$€-2] #,##0.00', '0 000']
const numberText = (marks) => {
  const digits = String(whole(10 ** (1 + whole(8))))
  const own = random() < 0.6 ? digits.replace(/\B(?=(\d{3})+$)/g, pick([marks.group, marks.group, "'", ' ', '\u00a0', ',', '.'])) : digits
  const body = own + maybe(0.5, pick([marks.decimal, '.', ',']) + maybe(0.95, String(whole(1000))))
  return pick(['', '', '', '-', '+', '$', '-$', '(']) + body + pick(['', '', '', '%', ' %', ')', 'e3'])
}
const dateText = (locale, marks) => {
  const at = Math.floor(random() * 60_000) * DAY_MS - DAYS_TO_1970 * DAY_MS
  const style = pick([{ dateStyle: 'short' }, { dateStyle: 'medium' }, { dateStyle: 'long' }, { day: 'numeric', month: 'short' }, { day: 'numeric', month: 'numeric' }, { day: 'numeric', month: 'long', year: 'numeric' }, { year: '2-digit', month: '2-digit', day: '2-digit' }])
  let text = maker(locale, style).format(at).replace(/[\u061c\u200e\u200f]/g, '').replace(/\s/g, ' ')
  if (random() < 0.3) text = text.replace(/[./-]/g, pick(['.', '-', '/', ' ', '..']))
  if (random() < 0.15) text = text.replace(/ /g, pick(['', '-', ', ', '. ']))
  if (random() < 0.1) text = text.toUpperCase()
  return text + maybe(0.25, pick([' 14:05', ' 2:05 PM', ' 25:00', ' 1:02:03', ' 7:']))
}
const place = () => ({ sheet: 0, row: whole(8), col: whole(6) })
const locales = LOCALES.map((locale) => [locale, conventionsOf(locale)])

function randomCall() {
  const [locale, formatConventions] = pick(locales)
  const own = maybe(0.95, formatConventions) || {}
  const conventions = own === '' || own.decimal === undefined ? {} : { formatConventions: own }
  const kind = random()
  if (kind < 0.2) {
    const { row, col } = place()
    return ['setRangeNumberFormatJson', { sheet: 0, range: { start: { row, col }, end: { row, col } }, format: { type: 'custom', code: pick(CODES) } }]
  }
  if (kind < 0.7) return ['editCellJson', { ...place(), input: random() < 0.45 ? numberText(formatConventions) : random() < 0.9 ? dateText(locale, formatConventions) : String((random() - 0.1) * 60_000), ...conventions }]
  if (kind < 0.85) return ['rangeCellsJson', { sheet: 0, range: 'A1:F8', ...conventions }]
  return ['displayListJson', { x: 0, y: 0, width: 700, height: 300, ...conventions }]
}

const calls = Array.from({ length: Number(count) }, randomCall).map(([name, args]) => [name, JSON.stringify(args)])
const book = openReference(file)
const own = attempt(() => ownAnswers(engine, file, calls))
if (own.refused) throw new Error(own.refused)
let same = 0
let refusals = 0
for (const [at, call] of calls.entries()) {
  const theirs = askReference(book, call)
  const ours = own.answer[at]
  const where = theirs.refused === undefined ? (ours?.error ?? difference(plain(ours), plain(theirs.answer))) : ours?.error === undefined && `only the reference refuses: ${theirs.refused}`
  if (theirs.refused !== undefined) refusals++
  if (where) complain(where, call)
  else same++
}
console.log(`${same} of ${calls.length} answers the same, ${refusals} of them refusals`)
process.exitCode = wrongCount() ? 1 : 0
