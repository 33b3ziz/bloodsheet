// Makes the same calls to the original and to this engine, and counts the answers that differ.
//
//   node parity/calls.mjs ENGINE SEED COUNT FILE…
//
// ONLY=name,name limits it to some calls, EDITS=0.4 makes that share of the calls changes, and
// CHANGES=setCell,mergeCells limits what changes `applyOpsJson` makes.
import { complain, wrongCount } from './engines.mjs'
import { askReference, attempt, difference, openReference, ownAnswers, plain } from './answers.mjs'
import { randomSource } from './random.mjs'
import { randomCalls } from './random-calls.mjs'
import { unzip } from './sheet-writer.mjs'

const [engine, seed, count, ...files] = process.argv.slice(2)
const only = process.env.ONLY?.split(',')
const editShare = Number(process.env.EDITS ?? 0)
/** Calls after which two workbooks aren't the same any more if one of them refuses. */
const EDITING = /^(accept|propose|reject|edit|apply|fill|move|resize|patch|set|undo|redo)/

/** What of a saved file is compared. */
const SAVED = /^xl\/(charts|drawings)\/[^/]+$/

const savedParts = (bytes) => Object.fromEntries(Object.entries(unzip(Buffer.from(bytes, 'base64'))).filter(([name]) => SAVED.test(name)))
/** The original takes quotes away that a sheet's name doesn't need when it rewrites a formula. */
const withoutNeedlessQuotes = (value) => JSON.parse(JSON.stringify(value ?? null).replaceAll(/'([A-Za-z_]+)'!/g, '$1!').replaceAll(/(\$[A-Z]+\$\d+):\1(?!\d)/g, '$1'))
const comparable = (name, answer) => withoutNeedlessQuotes(name === 'saveBytes' ? savedParts(answer) : plain(withoutParserWords(answer)))

/** The original refuses some batches of steps that this engine can make. */
const isBeyond = (theirs) => /cannot (safely|be safely|regenerate|follow)|cannot find where|cannot be rewritten/.test(theirs?.failure?.message)
/** Only the original says where in a formula it stops being one. */
const withoutParserWords = (answer) => (answer?.failure ? { ...answer, failure: { ...answer.failure, message: answer.failure.message.replace(/: formula error at .*/, '') } } : answer)

const reasons = new Map()
/** What only this engine can do. */
const beyond = new Map()
let same = 0
let all = 0
for (const [index, file] of files.entries()) {
  const book = openReference(file)
  if (!book) continue
  const source = Number(seed) * 1000 + index + 1
  const random = randomSource(source)
  const calls = randomCalls(random, book, Number(count), editShare).filter(([name]) => !only || only.includes(name))
  if (calls.length === 0) continue
  const own = attempt(() => ownAnswers(engine, file, calls))
  if (own.refused) {
    complain(file, own.refused.slice(0, 300))
    continue
  }
  for (const [at, call] of calls.entries()) {
    const [name] = call
    const theirs = askReference(book, call)
    const ours = own.answer[at]
    all++
    if (theirs.refused !== undefined) {
      if (ours?.error === undefined) beyond.set(`${name}: ${theirs.refused}`.slice(0, 200), file)
      else {
        same++
        if (ours.error !== theirs.refused) reasons.set(`${name}: ${ours.error} / ${theirs.refused}`.slice(0, 260), file)
      }
      if (ours?.error === undefined && EDITING.test(name)) break
      continue
    }
    if (ours?.error !== undefined) {
      complain(file, `from ${source}`, 'only ours refuses:', ours.error, call)
      if (EDITING.test(name)) break
      continue
    }
    if (isBeyond(theirs.answer)) {
      beyond.set(`${name}: ${theirs.answer.failure.message}`.slice(0, 200), file)
      if (EDITING.test(name) && ours.ok) break
      same++
      continue
    }
    const where = difference(comparable(name, ours), comparable(name, theirs.answer))
    if (!where) {
      same++
      continue
    }
    complain(file, `from ${source}`, where, call)
    // What comes after may only differ because this did.
    if (editShare) break
  }
  book.free()
}
for (const [reason, file] of [...beyond].slice(0, 12)) console.log('only the reference refuses:', reason, file)
for (const [reason, file] of [...reasons].filter(([reason]) => !reason.includes("unknown variant `")).slice(0, 12)) console.log('other words:', reason, file)
console.log(`${same} of ${all} answers the same`)
process.exitCode = wrongCount() ? 1 : 0
