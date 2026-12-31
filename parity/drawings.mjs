// Draws random windows of the sheets with both engines and compares what they draw, command by
// command. Differences of the same kind are counted together.
//
//   node parity/drawings.mjs ENGINE SEED COUNT FILE…
//
// CALL=displayListProfiledJson draws with another call, and EXAMPLES=3 shows more of each kind.
import { askReference, attempt, difference, openReference, ownAnswers, plain } from './answers.mjs'
import { complain, wrongCount } from './engines.mjs'
import { randomSource } from './random.mjs'

const [engine, seed, count, ...files] = process.argv.slice(2)
const call = process.env.CALL ?? 'displayListForJson'
const examples = Number(process.env.EXAMPLES ?? 1)
const text = JSON.stringify

const kinds = new Map()
let same = 0
let all = 0

function randomWindow(random) {
  const start = (most) => (random.whole(3) ? random.whole(most) : 0)
  const window = { x: start(1200), y: start(1800), width: 50 + random.whole(1400), height: 50 + random.whole(900) }
  if (!random.whole(4)) for (const side in window) window[side] += random.whole(4) / 4
  return window
}

function note(kind, example) {
  kinds.set(kind, [...(kinds.get(kind) ?? []), example])
}

/** What rounding may change in the last digits of a place. */
const ROUNDING = 1e-9

/** Whether both draw the same, but for the rounding of places. */
function isNear(a, b) {
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= ROUNDING * Math.max(1, Math.abs(a))
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return a === b
  const keys = Object.keys(a)
  return keys.length === Object.keys(b).length && keys.every((key) => isNear(a[key], b[key]))
}

/** The first command that differs, as its kind and an example. */
function differentCommand(theirs, ours) {
  for (let i = 0; i < Math.max(theirs.length, ours.length); i++) {
    const [their, our] = [plain(theirs[i]), plain(ours[i])]
    if (text(their) === text(our) || isNear(their, our)) continue
    const kind = their && our && their.op === our.op ? `${their.op} ${difference(our, their)?.split(':')[0]}` : `${our?.op} instead of ${their?.op}`
    return [kind, `#${i}\n     theirs ${text(their)}\n     ours   ${text(our)}`]
  }
}

function differentFact({ commands: _theirs, ...theirs }, { commands: _ours, ...ours }) {
  const found = difference(plain(ours), plain(theirs))
  return found && [`fact ${found.split(':')[0].replace(/\d+/g, 'N')}`, found]
}

function compare(theirs, ours) {
  if (theirs.refused !== undefined) return ours?.error === undefined && ['only the reference refuses', theirs.refused]
  if (ours?.error !== undefined) return ['only ours refuses', ours.error]
  const [their, our] = [theirs.answer, ours].map((answer) => answer.displayList ?? answer)
  return differentCommand(their.commands, our.commands) ?? differentFact(their, our)
}

for (const [index, file] of files.entries()) {
  const book = openReference(file)
  if (!book) continue
  const random = randomSource(Number(seed) * 1000 + index + 1)
  const calls = Array.from({ length: Number(count) }, () => [call, random.whole(book.sheetCount()), text(randomWindow(random))])
  const own = attempt(() => ownAnswers(engine, file, calls))
  if (own.refused) complain(file, own.refused.slice(0, 300))
  else {
    for (const [at, asked] of calls.entries()) {
      all++
      const found = compare(askReference(book, asked), own.answer[at])
      if (found) note(found[0], `${file} ${asked.slice(1).join(' ')} ${found[1]}`)
      else same++
    }
  }
  book.free()
}
for (const [kind, found] of [...kinds].sort((a, b) => b[1].length - a[1].length)) {
  console.log(`${found.length} × ${kind}`)
  for (const example of found.slice(0, examples)) console.log(`   ${example}`)
}
console.log(`${same} of ${all} drawings the same`)
process.exitCode = kinds.size > 0 || wrongCount() ? 1 : 0
