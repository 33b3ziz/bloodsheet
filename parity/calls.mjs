// Makes the same calls to the original and to this engine, and counts the answers that differ.
//
//   node parity/calls.mjs ENGINE SEED COUNT FILE…      (ONLY=name,name limits it to some calls)
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { complain, wrongCount } from './engines.mjs'
import { RawDocument } from './raw.mjs'
import { randomSource } from './random.mjs'
import { readingCalls } from './random-calls.mjs'

const LARGEST_ANSWER = 1 << 30
const [engine, seed, count, ...files] = process.argv.slice(2)
const only = process.env.ONLY?.split(',')

const attempt = (work) => {
  try {
    return { answer: work() }
  } catch (error) {
    return { refused: String(error?.message ?? error) }
  }
}

function open(file) {
  try {
    return RawDocument.open(new Uint8Array(readFileSync(file)))
  } catch {
    return undefined
  }
}

function ownAnswers(file, calls, folder) {
  const script = join(folder, 'calls.json')
  writeFileSync(script, JSON.stringify(calls))
  const lines = execFileSync(engine, ['api', file, script], { maxBuffer: LARGEST_ANSWER, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] })
  return lines.trimEnd().split('\n').map((line) => JSON.parse(line))
}

/** The same value however its keys are ordered, without what differs between any two documents. */
function plain(value) {
  if (Array.isArray(value)) return value.map(plain)
  if (value === null || typeof value !== 'object') return value
  const keys = Object.keys(value).filter((key) => key !== 'version').sort()
  return Object.fromEntries(keys.map((key) => [key, plain(value[key])]))
}

/** Where two values first differ. */
function difference(a, b, path = '') {
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') return Object.is(a, b) || a === b ? undefined : `${path || 'all'}: ${JSON.stringify(a)?.slice(0, 160)} / ${JSON.stringify(b)?.slice(0, 160)}`
  for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const own = difference(a[key], b[key], `${path}.${key}`)
    if (own) return own
  }
  return undefined
}

const folder = mkdtempSync(join(tmpdir(), 'calls-'))
const reasons = new Map()
let same = 0
let all = 0
for (const [index, file] of files.entries()) {
  const book = open(file)
  if (!book) continue
  const random = randomSource(Number(seed) * 1000 + index + 1)
  const calls = readingCalls(random, book, Number(count)).filter(([name]) => !only || only.includes(name))
  const own = attempt(() => ownAnswers(file, calls, folder))
  if (own.refused) {
    complain(file, own.refused.slice(0, 300))
    continue
  }
  calls.forEach((call, at) => {
    const [name, ...args] = call
    const theirs = attempt(() => JSON.parse(book[name](...args) ?? 'null'))
    const ours = own.answer[at]
    all++
    if (theirs.refused !== undefined) {
      if (ours?.error === undefined) complain(file, call, 'only the reference refuses:', theirs.refused)
      else {
        same++
        if (ours.error !== theirs.refused) reasons.set(`${name}: ${ours.error} / ${theirs.refused}`.slice(0, 260), file)
      }
      return
    }
    if (ours?.error !== undefined) return complain(file, call, 'only ours refuses:', ours.error)
    const where = difference(plain(ours), plain(theirs.answer))
    if (where) complain(file, call, where)
    else same++
  })
  book.free()
}
rmSync(folder, { recursive: true })
for (const [reason, file] of [...reasons].slice(0, 12)) console.log('other words:', reason, file)
console.log(`${same} of ${all} answers the same`)
process.exitCode = wrongCount() ? 1 : 0
