// Unpacks real fonts and damaged ones with the original's module and with this one's.
//
//   node parity/fonts.mjs THEIRS.js THEIRS.wasm OURS.wasm SEED COUNT FOLDER...
//
// THEIRS.js is the `xlsx_wasm.js` of the original's sources. A FOLDER holds a font pack: a
// manifest.json and the fonts it lists. COUNT fonts are damaged.
import { createHash } from 'node:crypto'
import { readFileSync, readdirSync } from 'node:fs'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { constants, zstdCompressSync } from 'node:zlib'
import { randomSource } from './random.mjs'

const [theirModule, theirWasm, ourWasm, seed, count, ...folders] = process.argv.slice(2)
const { whole, pick, random } = randomSource(Number(seed) + 7)

async function loaded(module, wasm) {
  const engine = await import(pathToFileURL(module).href)
  await engine.default({ module_or_path: readFileSync(wasm) })
  return engine
}
const engines = [await loaded(theirModule, theirWasm), await loaded(join(import.meta.dirname, '../web/engine.js'), ourWasm)]
const took = [0, 0]

const digest = (bytes) => bytes && createHash('sha256').update(bytes).digest('hex')

function answers(args) {
  return engines.map((engine, i) => {
    const start = performance.now()
    try {
      const { font, payload } = engine.decodeFontFace(...args)
      return { size: font.length, font: digest(font), payload: digest(payload), bytes: payload ?? font }
    } catch (error) {
      return { refusal: String(error) }
    } finally {
      took[i] += performance.now() - start
    }
  })
}

let wrong = 0
let refused = 0
function compare(what, args) {
  const [theirs, ours] = answers(args)
  const told = [theirs, ours].map(({ bytes, ...rest }) => JSON.stringify(rest))
  if (told[0] !== told[1] && wrong++ < 10) console.log(what, '\n  theirs', told[0], '\n  ours  ', told[1])
  if (theirs.refusal) refused++
  return theirs
}

const packs = folders.map((folder) => {
  const manifest = readdirSync(folder).find((name) => name.endsWith('.json'))
  const { faces } = JSON.parse(readFileSync(join(folder, manifest), 'utf8'))
  return { folder, faces }
})
const packed = (bytes, options = {}) => zstdCompressSync(bytes, { params: { [constants.ZSTD_c_checksumFlag]: 1, [constants.ZSTD_c_compressionLevel]: 1 }, pledgedSrcSize: bytes.length, ...options })

/** Fonts as they are before they are compressed. */
const plain = []
for (const { folder, faces } of packs) {
  const read = (file) => new Uint8Array(readFileSync(join(folder, file)))
  const contents = new Map()
  for (const { file, codec, dict, sha256 } of faces.toSorted((a, b) => !!a.dict - !!b.dict)) {
    const { font, bytes } = compare(file, [read(file), codec, dict && contents.get(dict)])
    if (font !== sha256) console.log(file, 'is not the font of the manifest')
    contents.set(file, bytes)
    if (codec === 'woff2t+zstd') plain.push(bytes)
  }
}
console.log(`${folders.length} packs: ${wrong} wrong; ${took.map(Math.round).join(' and ')} ms`)

const small = plain.filter(({ length }) => length < 200_000)
/** Changes a few bytes, mostly near the start, where the directory and the numbers of parts are. */
function damaged(bytes) {
  const copy = bytes.slice()
  for (let left = 1 + whole(3); left > 0; left--) {
    const reach = pick([64, 200, 2000, copy.length])
    copy[whole(Math.min(reach, copy.length))] = pick([0, 1, 127, 128, 255, whole(256)])
  }
  return random() < 0.1 ? copy.slice(0, whole(copy.length)) : copy
}
for (let i = 0; i < Number(count); i++) {
  const font = damaged(pick(small))
  const whether = random()
  const face = new Uint8Array(whether < 0.05 ? packed(font, { pledgedSrcSize: undefined }) : packed(font))
  compare(`damaged ${i}`, [whether > 0.9 ? damaged(face) : face, whether > 0.95 ? 'zstd' : 'woff2t+zstd', whether > 0.93 ? pick(small) : undefined, random() < 0.1 ? whole(300_000) : undefined])
}
console.log(`${count} damaged fonts, ${refused} refused by the original: ${wrong} wrong`)
