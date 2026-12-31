/**
 * Tells which fonts a workbook needs first. Takes the place of `xlsx_preflight.js` of
 * @betteroffice/xlsx.
 */

const ALIGNMENT = 16

const decoder = new TextDecoder()

let engine
/** What the call that runs now has handed over. */
let answer = {}

const textAt = (start, length) => decoder.decode(new Uint8Array(engine.memory.buffer, start >>> 0, length >>> 0))

const imports = {
  env: {
    bloodsheet_give(start, length) {
      answer = { fonts: textAt(start, length) }
    },
    bloodsheet_refuse(start, length) {
      answer = { refusal: textAt(start, length) }
    },
  },
}

/** The fonts of the first cells of a workbook, as JSON. */
export function font_preflight(bytes) {
  const size = Math.max(bytes.length, 1)
  const start = engine.blood_alloc(size, ALIGNMENT) >>> 0
  if (start === 0) throw new WebAssembly.RuntimeError('out of memory')
  new Uint8Array(engine.memory.buffer, start, bytes.length).set(bytes)
  engine.bloodsheet_needed_fonts(start, bytes.length)
  engine.blood_free(start, size)
  if (answer.refusal !== undefined) throw answer.refusal
  return answer.fonts
}

async function instantiated(source) {
  if (!(source instanceof Response)) return WebAssembly.instantiate(source, imports)
  if (!source.ok) throw new Error(`failed to fetch Wasm: ${source.status} ${source.statusText} fetching '${source.url}'`)
  return WebAssembly.instantiate(await source.arrayBuffer(), imports)
}

/** Loads the module from an address, a response, its bytes or a compiled module. */
export default async function load(given) {
  if (engine) return engine
  const source = await (given?.module_or_path ?? given)
  if (source === undefined) throw new Error('the font preflight needs its module or the address of it')
  const isAddress = typeof source === 'string' || source instanceof URL || (typeof Request === 'function' && source instanceof Request)
  const made = await instantiated(isAddress ? await fetch(source) : source)
  engine = (made.instance ?? made).exports
  return engine
}
