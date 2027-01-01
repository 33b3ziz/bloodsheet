// Asks which fonts workbooks need first, with the original's module and with this one's: as they
// are, with some of their XML changed, and with some of their bytes changed.
//
//   node parity/preflight.mjs THEIRS.js THEIRS.wasm OURS.wasm SEED CHANGES FILE...
//
// THEIRS.js is the `xlsx_preflight.js` of the original's sources. Each file is changed CHANGES times
// in both ways.
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { randomSource } from './random.mjs'
import { unzip, zip } from './sheet-writer.mjs'

const MOST_COMPLAINTS = 10
const MOST_CHANGES_AT_ONCE = 3

const [theirModule, theirWasm, ourWasm, seed, changes, ...files] = process.argv.slice(2)
const { whole, pick } = randomSource(Number(seed) + 11)
/** A whole number from `least` to `most`. */
const between = (least, most) => least + whole(most - least + 1)

async function loaded(module, wasm) {
  const engine = await import(pathToFileURL(module).href)
  await engine.default({ module_or_path: readFileSync(wasm) })
  return engine
}
const engines = [await loaded(theirModule, theirWasm), await loaded(join(import.meta.dirname, '../preflight/preflight.js'), ourWasm)]

const took = [0, 0]
/** `stricter` counts damaged XML that only this module refuses. */
const counts = { same: 0, different: 0, stricter: 0, refused: 0, complete: 0 }

function compare(what, bytes, isDamaged = false) {
  const [theirs, ours] = engines.map((engine, i) => {
    const start = performance.now()
    try {
      return engine.font_preflight(bytes)
    } catch (error) {
      return `refused: ${error}`
    } finally {
      took[i] += performance.now() - start
    }
  })
  if (theirs.startsWith('refused')) counts.refused++
  if (theirs.endsWith('"complete":true}')) counts.complete++
  if (theirs === ours) return void counts.same++
  if (isDamaged && ours.endsWith('OOXML XML')) return void counts.stricter++
  if (counts.different++ < MOST_COMPLAINTS) console.log(what, '\n  theirs', theirs, '\n  ours  ', ours)
}

const INTERESTING = ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/styles.xml', 'xl/sharedStrings.xml']
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const VALUES = ['0', '1', '2', '19', '+3', '-1', '4097', '1.5', '1e2', '', ' ', 'true', 'on', 'A1', 'C7', 'B2:D4', 'b3', '$C$3', 'inlineStr', 'str', 's', 'e', 'b', 'n', 'x', 'hidden', '_x0041_', '_X00e9_&amp;', '&lt;', '&#x5b57;', '&#0;', '&no;', 'é'.repeat(130), 'y'.repeat(300), 'z'.repeat(2100)]
const TEXTS = ['', ' ', '1', ' 7 ', '1e400', 'x', 'Tahoma', 'ไทย', '日本', 'かな漢字', '한글 漢', 'שלום', 'سلام', '_x0E01_', 'کی', '&amp;', '&#3585;', '<![CDATA[ก]]>', 'Հայ ქარ አማ', '𠀀', '<!-- ก -->', '<?ก?>']
const ATTRIBUTES = ['s', 't', 'r', 'hidden="1"', 'ht="0"', 'width="0"', 'val="0"', 'customFormat="1"', 'state="hidden"', 'activeTab="1"', 'TargetMode="External"', 'topLeftCell="B2"', 'applyFont="0"', 'applyNumberFormat="0"', 'style="1"', 'q:id="rId1" xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', 'xmlns=""', 'xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"', 'xmlns:a="x"']
const PIECES = [
  '<b/>', '<i val="0"/>', '<b val="1"/>', '<rFont val="Arial"/>', '<name val="Verdana"/>', '<scheme val="minor"/>', '<c r="B3"><v>4</v></c>', '<c t="inlineStr"><is><t>ก</t><r><rPr><b/></rPr><t>字</t></r></is></c>', '<c r="A1" s="1"/>', '<c r="A1"><v/></c>', '<c r="A2" t="s"><v>0</v></c>',
  '<f>A1</f>', '<v>2</v>', '<is><t>x</t></is>', '<t>שלום</t>', '<r><rPr><i/><rFont val="Impact"/></rPr><t>かな</t></r>', '<unknown><v>3</v></unknown>', '<drawing/>', '<hyperlinks/>', '<pane/>', '<mergeCell ref="A1:B2"/>', '<mergeCells><mergeCell ref="B2:C9"/></mergeCells>', '<col min="1" max="2" hidden="1"/>', '<row r="3" hidden="1"/>',
  '<numFmt numFmtId="164" formatCode=";;;"/>', '<xf numFmtId="164" fontId="1"/>', '<si><t>x</t></si>', '<!DOCTYPE x>', '<!-- -->',
]

const tagsIn = (xml) => [...xml.matchAll(/<\/?[^<>!?]+>/g)]
const spliced = (xml, start, end, text) => xml.slice(0, start) + text + xml.slice(end)
const elementAt = (xml, tag) => {
  if (tag[0].endsWith('/>') || tag[0].startsWith('</')) return tag.index + tag[0].length
  const name = tag[0].match(/^<([^\s>/]+)/)[1]
  const end = xml.indexOf(`</${name}>`, tag.index)
  return end < 0 ? xml.length : end + name.length + 3
}

const CHANGES = {
  value(xml) {
    const values = [...xml.matchAll(/="([^"]*)"/g)]
    if (values.length === 0) return xml
    const chosen = pick(values)
    return spliced(xml, chosen.index + 2, chosen.index + 2 + chosen[1].length, pick(VALUES))
  },
  text(xml) {
    const texts = [...xml.matchAll(/<(?:\w+:)?[tvf](?: [^>]*[^/])?>([^<]*)</g)]
    if (texts.length === 0) return xml
    const chosen = pick(texts)
    const start = chosen.index + chosen[0].length - 1 - chosen[1].length
    return spliced(xml, start, start + chosen[1].length, pick(TEXTS))
  },
  attribute(xml) {
    const tag = pick(tagsIn(xml))
    const at = tag.index + tag[0].length - (tag[0].endsWith('/>') ? 2 : 1)
    const own = pick(ATTRIBUTES)
    return spliced(xml, at, at, ` ${own.includes('=') ? own : `${own}="${pick(VALUES)}"`}`)
  },
  lessAttribute(xml) {
    const all = [...xml.matchAll(/ [\w:]+="[^"]*"/g)]
    if (all.length === 0) return xml
    const chosen = pick(all)
    return spliced(xml, chosen.index, chosen.index + chosen[0].length, '')
  },
  piece(xml) {
    const tag = pick(tagsIn(xml))
    const at = tag.index + tag[0].length
    return spliced(xml, at, at, pick(PIECES))
  },
  without(xml) {
    const tag = pick(tagsIn(xml).slice(2))
    return tag ? spliced(xml, tag.index, elementAt(xml, tag), '') : xml
  },
  twice(xml) {
    const tag = pick(tagsIn(xml).slice(1))
    if (!tag) return xml
    const end = elementAt(xml, tag)
    return spliced(xml, end, end, xml.slice(tag.index, end))
  },
  offered(xml) {
    const tag = pick(tagsIn(xml).slice(1))
    if (!tag || tag[0].startsWith('</')) return xml
    const end = elementAt(xml, tag)
    const own = xml.slice(tag.index, end)
    const inner = pick([`<mc:Choice Requires="x14">${own}</mc:Choice><mc:Fallback>${pick(PIECES)}</mc:Fallback>`, `<mc:Fallback>${own}</mc:Fallback>`, own, '', `<mc:Choice>${pick(PIECES)}</mc:Choice>${own}<mc:Choice>${own}</mc:Choice>`])
    return spliced(xml, tag.index, end, `<mc:AlternateContent xmlns:mc="${MC}">${inner}</mc:AlternateContent>`)
  },
  renamed: (xml) => xml.replace(/<(\/?)(\w)/g, '<$1p:$2').replace(/xmlns=/, 'xmlns:p='),
  broken(xml) {
    const at = between(0, xml.length - 1)
    return spliced(xml, at, at + between(0, 2), pick(['', '<', '>', '&', '"', '\u0001', ']]>', '\r\n', '\t']))
  },
}

function changedXml(bytes) {
  const parts = unzip(bytes)
  const done = []
  for (let left = between(1, MOST_CHANGES_AT_ONCE); left > 0; left--) {
    const name = pick(INTERESTING.filter((own) => parts[own]))
    const kind = pick(Object.keys(CHANGES))
    parts[name] = CHANGES[kind](String(parts[name]))
    done.push(`${kind} in ${name}`)
  }
  return [done.join(', '), zip(parts)]
}

function changedBytes(bytes) {
  const copy = new Uint8Array(bytes)
  const at = pick([between(0, copy.length - 1), copy.length - between(1, 22), copy.length - between(1, Math.min(copy.length, 600))])
  if (between(0, 5) === 0) return [`cut at ${at}`, copy.slice(0, at)]
  copy[at] = between(0, 255)
  return [`byte ${at}`, copy]
}

for (const file of files) {
  const bytes = readFileSync(file)
  compare(file, bytes)
  for (let i = 0; i < Number(changes); i++) {
    for (const change of [changedXml, changedBytes]) {
      const [what, changed] = change(bytes)
      compare(`${file}: ${what}`, new Uint8Array(changed), change === changedBytes || what.includes('broken'))
    }
  }
}
console.log(`${counts.same} the same, ${counts.different} different, ${counts.stricter} damaged ones only refused here; ${counts.refused} refused by the original, ${counts.complete} complete; original ${took[0].toFixed(0)} ms, this one ${took[1].toFixed(0)} ms`)
process.exitCode = counts.different ? 1 : 0
