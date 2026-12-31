// Opens a file with both engines, and counts the differences.
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { reference } from './reference.mjs'

const MOST_COMPLAINTS = 25
const LARGEST_ANSWER = 1 << 30

let wrong = 0
export const wrongCount = () => wrong
export function complain(...parts) {
  if (wrong++ < MOST_COMPLAINTS) console.log(...parts.map((part) => (typeof part === 'string' ? part : JSON.stringify(part))))
}

function ours(engine, command, file) {
  try {
    return { answer: JSON.parse(execFileSync(engine, [command, file], { maxBuffer: LARGEST_ANSWER, stdio: ['ignore', 'pipe', 'pipe'] })) }
  } catch (error) {
    return { refused: String(error.stderr ?? error).trim() || String(error) }
  }
}

function theirs(file) {
  try {
    return { book: reference.openWorkbook(new Uint8Array(readFileSync(file)), { recalculate: process.env.RECALCULATE ?? 'stale' }) }
  } catch (error) {
    return { refused: String(error.message ?? error) }
  }
}

/** Calls `compare(file, answer, book)` for each file both engines open. */
export function compareFiles(engine, command, files, compare) {
  for (const file of files) {
    const own = ours(engine, command, file)
    const other = theirs(file)
    if (own.refused && other.refused) console.log(`${file}: both refuse it (${own.refused} / ${other.refused})`)
    else if (own.refused || other.refused) complain(file, `ours: ${own.refused ?? 'opens'}`, `reference: ${other.refused ?? 'opens'}`)
    else {
      compare(file, own.answer, other.book)
      other.book.dispose()
    }
  }
  process.exitCode = wrong ? 1 : 0
}
