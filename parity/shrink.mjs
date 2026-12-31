// Takes cells out of a file from random-calculations.mjs for as long as the engines still
// disagree, and shows what is left.
//   node shrink.mjs ENGINE FILE [SHRUNK FILE]
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { readBlock, reference } from './reference.mjs'
import { unzip, zip } from './sheet-writer.mjs'

const [engine, file, target] = process.argv.slice(2)
const SIZE = { rows: 45, cols: 30 }
const parts = unzip(readFileSync(file))
const folder = mkdtempSync(join(tmpdir(), 'bloodsheet-'))
const attempt = join(folder, 'attempt.xlsx')
const sheetParts = Object.keys(parts).filter((name) => name.startsWith('xl/worksheets/sheet'))
const CELL = /<c [^>]*?(?:\/>|>.*?<\/c>)/g

/** Everything that can be taken out. Names stay: a formula that calls a missing one is another matter. */
const pieces = sheetParts.flatMap((part) => [...parts[part].matchAll(CELL)].map(([text]) => ({ part, text })))

function build(kept) {
  const next = { ...parts }
  for (const part of sheetParts) {
    const own = new Set(kept.filter((piece) => piece.part === part).map((piece) => piece.text))
    next[part] = parts[part].replace(CELL, (text) => (own.has(text) ? text : ''))
  }
  return zip(next)
}

function differences(kept) {
  const bytes = build(kept)
  writeFileSync(attempt, bytes)
  let own
  let book
  try {
    own = JSON.parse(execFileSync(engine, ['recalculate', attempt], { maxBuffer: 1 << 28, stdio: ['ignore', 'pipe', 'ignore'] }))
    book = reference.openWorkbook(new Uint8Array(bytes), { recalculate: 'all' })
  } catch {
    return []
  }
  const found = []
  book.sheetInfo().sheetIds.forEach((_, sheet) => {
    const ours = new Map(own.filter((cell) => cell.sheet === sheet).map((cell) => [cell.a1, cell]))
    for (const want of readBlock(book, sheet, SIZE.rows, SIZE.cols).flat()) {
      const got = ours.get(want.a1)
      if (JSON.stringify(got?.value ?? { kind: 'empty' }) !== JSON.stringify(want.value)) found.push(`sheet ${sheet} ${want.a1} =${want.formula ?? ''}  want ${want.value.value ?? 'empty'}, got ${got?.value.value ?? 'empty'}`)
    }
  })
  book.dispose()
  return found
}

let kept = pieces
if (!differences(kept).length) console.log('no difference')
else {
  for (let size = Math.ceil(kept.length / 2); size >= 1; size = size === 1 ? 0 : Math.ceil(size / 2)) {
    for (let start = 0; start < kept.length; ) {
      const next = [...kept.slice(0, start), ...kept.slice(start + size)]
      if (differences(next).length) kept = next
      else start += size
    }
  }
  for (const { part, text } of kept) console.log(part.replace(/.*\/(?=.)|\.xml/g, ''), text.replace(/ s="\d+"/, ''))
  for (const line of differences(kept)) console.log(line)
  if (target) writeFileSync(target, build(kept))
}
rmSync(folder, { recursive: true })
