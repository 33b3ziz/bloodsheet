// Compares what both engines read besides the cells' contents: styles, merges, frozen panes,
// filters, names and conditional formats.
//   node looks.mjs ENGINE FILES…
import { compareFiles, complain, wrongCount } from './engines.mjs'

const [engine, ...files] = process.argv.slice(2)
const WHOLE_SHEET = 'A1:XFD1048576'

/** Objects with their keys in order, so that their text can be compared. */
const sorted = (value) => {
  if (Array.isArray(value)) return value.map(sorted)
  if (value === null || typeof value !== 'object') return value
  return Object.fromEntries(Object.keys(value).sort().map((key) => [key, sorted(value[key])]))
}

compareFiles(engine, 'looks', files, (file, own, book) => {
  let compared = 0
  const before = wrongCount()
  const same = (what, got, want) => {
    compared++
    if (JSON.stringify(sorted(got)) !== JSON.stringify(sorted(want))) complain(file, what, { want, got })
  }
  const info = book.sheetInfo()
  same('names', own.names, book.listDefinedNames({}).items)
  own.sheets.forEach((sheet, index) => {
    same(`sheet ${index} name`, sheet.name, info.sheetNames[index])
    same(`sheet ${index} merges`, sheet.merges, book.mergedRanges(index, WHOLE_SHEET))
    same(`sheet ${index} conditional formats`, sheet.conditionalFormats, book.conditionalFormats(index))
    for (const [a1, style] of sheet.cells) same(`sheet ${index} ${a1}, style ${style}`, own.styles[style], book.captureFormat(index, a1).formats[0])
  })
  const active = own.sheets[info.activeSheet]
  same('frozen rows', active.frozenRows, info.frozenRows)
  same('frozen columns', active.frozenCols, info.frozenCols)
  same('filter', active.autoFilter, info.autoFilter ?? null)
  console.log(`${file.split('/').pop()}: ${compared - (wrongCount() - before)} of ${compared} the same`)
})
