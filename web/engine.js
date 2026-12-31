/**
 * The engine as JavaScript sees it: the same classes and functions as the module it can take the
 * place of, `xlsx_wasm.js` of @betteroffice/xlsx.
 */

/** What `bloodsheet_give` hands over. */
const TEXT = 0
const REFUSAL = 2

const EVERYTHING = 0
const KEEP_RESULTS = 1

const DAYS_TO_1970 = 25569
const MS_PER_MINUTE = 60_000
const MS_PER_DAY = 86_400_000
/** The number of a workbook that is not open. */
const CLOSED = 0n
const CLOSED_ALREADY = 'the workbook is closed'
const LENGTH_BYTES = 4
const ALIGNMENT = 16
const WASM_NAME = 'xlsx_wasm_bg.wasm'
/** What the engine leaves behind when there is no memory for a buffer. */
const OUT_OF_MEMORY = 7
/** An engine that has run out of memory doesn't tell how much it asked for. */
const UNKNOWN_SIZE = 1
const CHANCES = 2 ** 32

const encoder = new TextEncoder()
const decoder = new TextDecoder()

let engine
let answer
let lastFailedSize = 0
let documentsOpened = 0
const session = Math.random().toString(36).slice(2, 10)

const imports = {
  env: {
    bloodsheet_give(kind, start, length) {
      const bytes = new Uint8Array(engine.memory.buffer, start >>> 0, length >>> 0)
      answer = { kind, value: kind === TEXT || kind === REFUSAL ? decoder.decode(bytes) : bytes.slice() }
    },
    bloodsheet_milliseconds: () => performance.now(),
  },
}

/** Now on this computer's clock, in days counted from 1900. */
function nowSerial() {
  const now = new Date(Date.now())
  return (now.getTime() - now.getTimezoneOffset() * MS_PER_MINUTE) / MS_PER_DAY + DAYS_TO_1970
}

/** What the engine makes random numbers from. */
const chance = () => Math.floor(Math.random() * CHANCES)

/** Runs a part of the engine, and notes when that fails for want of memory. */
function guarded(run) {
  try {
    return run()
  } catch (error) {
    if (error instanceof WebAssembly.RuntimeError && lastTrap() === OUT_OF_MEMORY) lastFailedSize = UNKNOWN_SIZE
    throw error
  }
}

const lastTrap = () => new DataView(engine.memory.buffer).getUint32(engine.__blood_last_trap_ptr(), true)

function packed(texts) {
  const parts = texts.map((text) => encoder.encode(String(text)))
  const bytes = new Uint8Array(parts.reduce((sum, part) => sum + LENGTH_BYTES + part.length, 0))
  const view = new DataView(bytes.buffer)
  let at = 0
  for (const part of parts) {
    view.setUint32(at, part.length, true)
    bytes.set(part, at + LENGTH_BYTES)
    at += LENGTH_BYTES + part.length
  }
  return bytes
}

/** Calls `use` with places in the engine's memory that hold `buffers`. */
function lend(buffers, use) {
  const places = []
  try {
    for (const bytes of buffers) {
      const start = engine.blood_alloc(Math.max(bytes.length, 1), ALIGNMENT) >>> 0
      if (start === 0) {
        lastFailedSize = bytes.length
        throw new RangeError('out of memory')
      }
      places.push(start, bytes.length)
      new Uint8Array(engine.memory.buffer, start, bytes.length).set(bytes)
    }
    answer = undefined
    return guarded(() => use(...places))
  } finally {
    // An engine that has trapped takes nothing back.
    for (let i = 0; i < places.length; i += 2) release(places[i], places[i + 1])
  }
}

function release(start, length) {
  try {
    engine.blood_free(start, Math.max(length, 1))
  } catch {}
}

/** Takes what was handed over, or throws the reason of a refusal as `Failure` or as a plain text. */
function taken(Failure) {
  const { kind, value } = answer
  answer = undefined
  if (kind !== REFUSAL) return value
  throw Failure ? new Failure(value) : value
}

const unavailable = (what) => {
  throw `${what} not in this build`
}

const freed = new FinalizationRegistry((handle) => engine?.bloodsheet_close(handle))
const KEY = Symbol('document')

export class XlsxDocument {
  #handle

  constructor(key, handle) {
    if (key !== KEY) throw new Error('cannot invoke `new` directly')
    this.#handle = handle
    freed.register(this, handle, this)
  }

  static #open(bytes, how, context, Failure) {
    const about = packed([`${session}${++documentsOpened}`, context ?? 'null'])
    const handle = lend([bytes, about], (file, fileLength, own, ownLength) => engine.bloodsheet_open(file, fileLength, how, own, ownLength, nowSerial(), chance()))
    if (handle === CLOSED) taken(Failure)
    return new XlsxDocument(KEY, handle)
  }

  static open(bytes) {
    return XlsxDocument.#open(bytes, EVERYTHING)
  }

  static openWithCalculationJson(bytes, context) {
    return XlsxDocument.#open(bytes, EVERYTHING, context, TypeError)
  }

  static openRecalculatingStale(bytes, context) {
    return XlsxDocument.#open(bytes, KEEP_RESULTS, context, context == null ? undefined : TypeError)
  }

  static openCollaborative() {
    return unavailable('collaboration')
  }

  static openRecoveryCheckpoint() {
    return unavailable('recovery checkpoints')
  }

  static openWithPeerHydrationJson() {
    return unavailable('peer snapshots')
  }

  static version() {
    return '0.1.0'
  }

  /** @internal Makes the call `name`, with everything but bytes written as text. */
  ask(name, args, Failure) {
    if (this.#handle === CLOSED) throw new Error(CLOSED_ALREADY)
    lend([packed([name, ...args])], (call, length) => engine.bloodsheet_call(this.#handle, call, length, nowSerial(), chance()))
    return taken(Failure)
  }

  setActiveSheet(index) {
    this.ask('setActiveSheet', [index])
  }

  setCalculationContextJson(context) {
    this.ask('setCalculationContextJson', [context], TypeError)
  }

  sheetCount() {
    return Number(this.ask('sheetCount', []))
  }

  documentVersion() {
    return JSON.parse(this.ask('documentVersion', []))
  }

  get clientId() {
    return 0
  }

  free() {
    const handle = this.#handle
    if (handle === CLOSED) throw new Error(CLOSED_ALREADY)
    this.#handle = CLOSED
    freed.unregister(this)
    engine.bloodsheet_close(handle)
  }

  adoptPeerVersion(version) {
    this.ask('adoptPeerVersion', [version], Error)
  }
}

/** The calls that hand their arguments on and their answer back as they are. */
const PLAIN_CALLS = [
  'acceptProposalJson', 'applyEditsJson', 'applyFormatJson', 'applyOpsJson', 'applyOpsProfiledJson',
  'calculationStatusJson', 'captureFormatJson', 'cellJson', 'cellPositionJson', 'cellRectJson',
  'chartAtPointJson', 'chartsJson', 'conditionalFormatsJson', 'displayListForJson', 'displayListJson',
  'displayListProfiledJson', 'editCellJson', 'editCellProfiledJson', 'editCellsJson', 'editChartsJson',
  'exportMarkdownJson', 'exportStructuredJson', 'fillRangeJson', 'findTextJson', 'historyStateJson',
  'listDefinedNamesJson', 'listProposalsJson', 'mediaBytes', 'mergedRangesJson', 'moveChartJson',
  'moveRangeJson', 'patchRangeStyleJson', 'pngDisplayListJson', 'printDisplayListJson', 'proposeJson',
  'rangeCellsJson', 'rangePngDisplayListJson', 'readCellsJson', 'readSheetLayoutJson', 'recalculateJson',
  'redoJson', 'rejectProposalJson', 'resizeChartJson', 'saveBytes', 'saveWarningsJson', 'searchTextJson',
  'selectionDataJson', 'selectionFormattingJson', 'setRangeNumberFormatJson', 'sheetInfoForJson',
  'sheetInfoJson', 'translateFormulasJson', 'undoJson', 'validateEditsJson', 'visibleMergedRangesJson',
]
for (const name of PLAIN_CALLS) {
  Object.defineProperty(XlsxDocument.prototype, name, {
    configurable: true,
    writable: true,
    value(...args) {
      return this.ask(name, args)
    },
  })
}

export class XlsxSnapshotBuilder {
  constructor() {
    unavailable('peer snapshots')
  }
}

/** Has `using` close what it holds. */
function releaseAtScopeEnd(Owner) {
  Owner.prototype[Symbol.dispose] = Owner.prototype.free
}
releaseAtScopeEnd(XlsxDocument)

function convert(bytes, texts) {
  lend([bytes, packed(texts)], (file, fileLength, call, length) => engine.bloodsheet_convert(file, fileLength, call, length))
  return taken()
}

export const exportXlsxStructuredJson = (bytes, options) => convert(bytes, ['exportXlsxStructuredJson', options])
export const exportXlsxMarkdownJson = (bytes, options, markdown) => convert(bytes, ['exportXlsxMarkdownJson', options, markdown])
export const renderXlsxMarkdownJson = (content, options) => convert(new Uint8Array(0), ['renderXlsxMarkdownJson', content, options])
export const displayListCellLimit = () => engine.bloodsheet_most_shown_cells()

/** The size of the last buffer there was no memory for, or 0. */
export const allocationFailure = () => lastFailedSize

export function decodeFontFace() {
  unavailable('font packs')
}

export function install_panic_hook() {}

function start(instance) {
  engine = instance.exports
  engine.__wasm_call_ctors?.()
  return engine
}

const inputOf = (given, name) => (given !== null && Object.getPrototypeOf(given ?? {}) === Object.prototype && name in given ? given[name] : given)

export function initSync(given) {
  if (engine) return engine
  const input = inputOf(given, 'module')
  const module = input instanceof WebAssembly.Module ? input : new WebAssembly.Module(input)
  return start(new WebAssembly.Instance(module, imports))
}

async function instantiated(input) {
  if (typeof Response === 'undefined' || !(input instanceof Response)) {
    const made = await WebAssembly.instantiate(input, imports)
    return made instanceof WebAssembly.Instance ? made : made.instance
  }
  const isWasm = input.headers.get('Content-Type') === 'application/wasm'
  if (isWasm && WebAssembly.instantiateStreaming) return (await WebAssembly.instantiateStreaming(input, imports)).instance
  return (await WebAssembly.instantiate(await input.arrayBuffer(), imports)).instance
}

export default async function init(given) {
  if (engine) return engine
  let input = await inputOf(given, 'module_or_path')
  input ??= new URL(WASM_NAME, import.meta.url)
  if (typeof input === 'string' || input instanceof URL || (typeof Request === 'function' && input instanceof Request)) input = fetch(input)
  const instance = await instantiated(await input)
  return engine ?? start(instance)
}
