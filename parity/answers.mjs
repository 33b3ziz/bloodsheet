// Makes calls of the API to both engines and compares what they answer.
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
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

/** What the reference answers. */
export const askReference = (book, [name, ...args]) => attempt(() => JSON.parse(book[name](...args) ?? 'null'))

/** The same value however its keys are ordered, without what differs between any two documents. */
export function plain(value) {
  if (Array.isArray(value)) return value.map(plain)
  if (value === null || typeof value !== 'object') return value
  const keys = Object.keys(value).filter((key) => key !== 'version').sort()
  return Object.fromEntries(keys.map((key) => [key, plain(value[key])]))
}

/** Where two values first differ. */
export function difference(a, b, path = '') {
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') return Object.is(a, b) || a === b ? undefined : `${path || 'all'}: ${JSON.stringify(a)?.slice(0, 160)} / ${JSON.stringify(b)?.slice(0, 160)}`
  for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const own = difference(a[key], b[key], `${path}.${key}`)
    if (own) return own
  }
  return undefined
}
