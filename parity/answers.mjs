// Makes calls of the API to both engines and compares what they answer.
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { VERSION_NOW } from './random-batches.mjs'
import { RawDocument } from './raw.mjs'

const LARGEST_ANSWER = 1 << 30
/** What both calculate with. */
const CONTEXT = JSON.stringify({ nowSerial: 46_023.4375, randSeed: 7 })

export function attempt(work) {
  try {
    return { answer: work() }
  } catch (error) {
    return { refused: String(error?.message ?? error) }
  }
}

export function openReference(file) {
  try {
    return RawDocument.openWithCalculationJson(new Uint8Array(readFileSync(file)), CONTEXT)
  } catch {
    return undefined
  }
}

/** What this engine answers to each of `calls`. */
export function ownAnswers(engine, file, calls) {
  const folder = mkdtempSync(join(tmpdir(), 'calls-'))
  const script = join(folder, 'calls.json')
  writeFileSync(script, JSON.stringify(calls))
  const lines = execFileSync(engine, ['api', file, script, CONTEXT], { maxBuffer: LARGEST_ANSWER, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] })
  rmSync(folder, { recursive: true })
  return lines.trimEnd().split('\n').map((line) => JSON.parse(line))
}

const read = (answer) => (answer instanceof Uint8Array ? Buffer.from(answer).toString('base64') : JSON.parse(answer ?? 'null'))

/** What the reference answers. */
export const askReference = (book, [name, ...args]) => attempt(() => read(book[name](...args.map((own) => (typeof own === 'string' ? own.replace(VERSION_NOW, book.documentVersion()) : own)))))

/** What tells one document's state from another's. */
const VERSIONS = new Set(['version', 'baseVersion'])

/** The same value however its keys are ordered, without what differs between any two documents. */
export function plain(value) {
  if (Array.isArray(value)) return value.map(plain)
  if (value === null || typeof value !== 'object') return value
  const keys = Object.keys(value).filter((key) => !VERSIONS.has(key)).sort()
  return Object.fromEntries(keys.map((key) => [key, plain(value[key])]))
}

const SHOWN = 160

/** The part of a text around where it differs from another. */
function around(text, other) {
  if (typeof text !== 'string' || typeof other !== 'string') return JSON.stringify(text)?.slice(0, SHOWN)
  let at = 0
  while (at < text.length && text[at] === other[at]) at++
  return JSON.stringify(text.slice(Math.max(at - SHOWN / 2, 0), at + SHOWN / 2))
}

/** Where two values first differ. */
export function difference(a, b, path = '') {
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') return Object.is(a, b) || a === b ? undefined : `${path || 'all'}: ${around(a, b)} / ${around(b, a)}`
  for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const own = difference(a[key], b[key], `${path}.${key}`)
    if (own) return own
  }
  return undefined
}
