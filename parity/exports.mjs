// Compares exports made straight from files, and Markdown made from such exports.
//
//   node parity/exports.mjs ENGINE SEED COUNT FILE…
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { difference, openReference, plain } from './answers.mjs'
import { complain, wrongCount } from './engines.mjs'
import { CallMaker } from './random-calls.mjs'
import { randomSource } from './random.mjs'
import { reference } from './raw.mjs'

const [engine, seed, count, ...files] = process.argv.slice(2)
const LARGEST_ANSWER = 1 << 30
const KINDS = ['file', 'markdown', 'content']

/** Everything in a value that can be changed, as pairs of what holds it and its key. */
function places(value) {
  if (value === null || typeof value !== 'object') return []
  return Object.keys(value).flatMap((key) => [[value, key], ...places(value[key])])
}

/** An export with something wrong or different in it. */
function changed(random, content) {
  const copy = structuredClone(content)
  const [holder, key] = random.pick(places(copy))
  const old = holder[key]
  const others = [
    () => delete holder[key],
    () => (holder[key] = null),
    () => (holder[`${key}x`] = 1),
    () => (holder[key] = typeof old === 'string' ? `${old}1` : typeof old === 'number' ? old + 1 : typeof old === 'boolean' ? !old : 'x'),
    () => (holder[key] = typeof old === 'string' ? random.pick(['A1', 'B2:C3', '2:3', '', 'http://a/(b)', '<b>&|\n*x*']) : old),
  ]
  random.pick(others)()
  return copy
}

const outcome = async (work) => {
  try {
    return { answer: await work() }
  } catch (error) {
    return { refused: String(error?.message ?? error) }
  }
}

function ownAnswers(file, calls) {
  const folder = mkdtempSync(join(tmpdir(), 'exports-'))
  const script = join(folder, 'calls.json')
  writeFileSync(script, JSON.stringify(calls))
  const lines = execFileSync(engine, ['api', file, script], { maxBuffer: LARGEST_ANSWER, encoding: 'utf8' })
  rmSync(folder, { recursive: true })
  return lines.trimEnd().split('\n').map((line) => JSON.parse(line))
}

const reasons = new Map()
let same = 0
let refused = 0
let all = 0
for (const [index, file] of files.entries()) {
  const book = openReference(file)
  if (!book) continue
  const random = randomSource(Number(seed) * 1000 + index + 1)
  const maker = new CallMaker(random, book)
  const bytes = new Uint8Array(readFileSync(file))
  const base64 = Buffer.from(bytes).toString('base64')
  const json = JSON.stringify
  const calls = []
  const expected = []
  for (let i = 0; i < Number(count); i++) {
    const options = maker.exportOptions()
    const shown = maker.markdownOptions()
    const kind = random.pick(KINDS)
    if (kind === 'file') {
      calls.push(['exportXlsxStructuredJson', base64, json(options)])
      expected.push(await outcome(() => reference.exportXlsxStructured(bytes, options)))
    } else if (kind === 'markdown') {
      calls.push(['exportXlsxMarkdownJson', base64, json(options), json(shown)])
      expected.push(await outcome(() => reference.exportXlsxMarkdown(bytes, options, shown)))
    } else {
      const content = await outcome(() => reference.exportXlsxStructured(bytes, { ...options, maxCells: options.maxCells === 0 ? 9 : Math.min(options.maxCells ?? 400, 400) }))
      if (!content.answer) continue
      const own = random.random() < 0.6 ? changed(random, content.answer) : content.answer
      calls.push(['renderXlsxMarkdownJson', json(own), json(shown)])
      expected.push(await outcome(() => reference.renderXlsxMarkdown(own, shown)))
    }
  }
  book.free()
  const answers = ownAnswers(file, calls)
  for (const [at, call] of calls.entries()) {
    all++
    const theirs = expected[at]
    const ours = answers[at]
    const told = [call[0], ...call.slice(call[0].startsWith('render') ? 2 : 2)]
    if (theirs.refused !== undefined || ours.error !== undefined) {
      if (theirs.refused === undefined || ours.error === undefined) {
        complain(file, told, 'only one refuses:', ours.error ?? theirs.refused)
        continue
      }
      same++
      refused++
      if (ours.error.replace('The request is wrong', 'malformed request') !== theirs.refused) reasons.set(`${ours.error} / ${theirs.refused}`.slice(0, 220), file)
      continue
    }
    const where = difference(plain(ours), plain(theirs.answer))
    if (where) complain(file, told, where)
    else same++
  }
}
for (const [reason] of [...reasons].slice(0, 15)) console.log('other words:', reason)
console.log(`${same} of ${all} answers the same, ${refused} of them refusals`)
process.exitCode = wrongCount() ? 1 : 0
