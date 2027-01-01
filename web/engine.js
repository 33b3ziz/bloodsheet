/**
 * The engine as JavaScript sees it: the same classes and functions as the module it can take the
 * place of, `xlsx_wasm.js` of @betteroffice/xlsx.
 */

/** What `bloodsheet_give` hands over. */
const TEXT = 0
const REFUSAL = 2

const EVERYTHING = 0
const KEEP_RESULTS = 1
const LIKE_ANOTHER = 2

const DAYS_TO_1970 = 25569
const MS_PER_MINUTE = 60_000
const MS_PER_DAY = 86_400_000
/** Snapshots are cut finer than asked for, so that several pieces go into one message. */
const PIECES_PER_BUDGET = 4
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
const FONT_CODECS = ['zstd', 'woff2t+zstd']
const DEFAULT_FONT_LIMIT = 64 * 2 ** 20
const LARGEST_FONT_LIMIT = 2 ** 31 - 1

const encoder = new TextEncoder()
const decoder = new TextDecoder()

let engine
/** What the call that runs now has handed over. */
let answers = []
let lastFailedSize = 0
let documentsOpened = 0
const session = Math.random().toString(36).slice(2, 10)

const imports = {
  env: {
    bloodsheet_give(kind, start, length) {
      const bytes = new Uint8Array(engine.memory.buffer, start >>> 0, length >>> 0)
      answers.push({ kind, value: kind === TEXT || kind === REFUSAL ? decoder.decode(bytes) : bytes.slice() })
    },
    bloodsheet_milliseconds: () => performance.now(),
    bloodsheet_still_working: () => globalThis.__betterofficeEngineProgress?.(),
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
        lastFailedSize = Math.max(bytes.length, UNKNOWN_SIZE)
        // The package tells failures of the engine from refusals by this kind of error.
        throw new WebAssembly.RuntimeError('out of memory')
      }
      places.push(start, bytes.length)
      new Uint8Array(engine.memory.buffer, start, bytes.length).set(bytes)
    }
    answers = []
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

/** Takes all that was handed over, or throws the reason of a refusal as `Failure` or as a plain text. */
function allTaken(Failure) {
  const given = answers
  answers = []
  const refusal = given.find(({ kind }) => kind === REFUSAL)
  if (refusal) throw Failure ? new Failure(refusal.value) : refusal.value
  return given.map(({ value }) => value)
}

const taken = (Failure) => allTaken(Failure)[0]

const freed = new FinalizationRegistry((handle) => engine?.bloodsheet_close(handle))
const KEY = Symbol('document')
const NOTHING = new Uint8Array(0)

/** Which of the changes to a workbook a checkpoint covers. */
function recoverySequence(given) {
  if (!Number.isSafeInteger(given) || given < 0) throw new TypeError('Invalid recovery sequence')
  return BigInt(given)
}

function checkBudget(records, bytes) {
  if (!(records > 0 && bytes > 0)) throw new Error('snapshot budget must be positive')
}

const reopened = (bytes, sequence) => {
  const handle = lend([bytes], (start, length) => engine.bloodsheet_restore(start, length, sequence))
  if (handle === CLOSED) taken(Error)
  return new XlsxDocument(KEY, handle)
}

export class XlsxDocument {
  #handle
  /** A copy that is being handed over: its bytes, how far it has got and the version it is of. */
  #snapshot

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

  /** Opens a workbook that others change too. `clientId` tells this copy from all others. */
  static openCollaborative(bytes, clientId) {
    if (!Number.isSafeInteger(clientId) || clientId < 1) throw 'client ID must be a nonzero integer no greater than Number.MAX_SAFE_INTEGER'
    const id = encoder.encode(`${session}${++documentsOpened}`)
    const handle = lend([bytes, id], (...places) => engine.bloodsheet_open_shared(...places, clientId, nowSerial(), chance()))
    if (handle === CLOSED) taken()
    return new XlsxDocument(KEY, handle)
  }

  static openRecoveryCheckpoint(bytes, throughSequence) {
    return reopened(bytes, recoverySequence(throughSequence))
  }

  static openWithPeerHydrationJson(bytes, hydration) {
    return XlsxDocument.#open(bytes, LIKE_ANOTHER, hydration)
  }

  static version() {
    return '0.1.0'
  }

  /** @internal Makes the call `name`, with everything but the bytes in `attached` written as text. */
  ask(name, args, Failure, attached = NOTHING) {
    if (this.#handle === CLOSED) throw new Error(CLOSED_ALREADY)
    lend([packed([name, ...args]), attached], (...places) => engine.bloodsheet_call(this.#handle, ...places, nowSerial(), chance()))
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
    return Number(this.ask('clientId', []))
  }

  /** How much this copy knows, for another one to work out what it is missing. */
  encodeStateVector() {
    return this.ask('encodeStateVector', [])
  }

  encodeStateAsUpdate() {
    return this.ask('encodeStateAsUpdate', [])
  }

  encodeDiff(stateVector) {
    return this.ask('encodeDiff', [], undefined, stateVector)
  }

  applyUpdateJson(update) {
    return this.ask('applyUpdateJson', [], undefined, update)
  }

  /** With `deletions` as 'recent', updates have only what was deleted lately, and not all that ever was. */
  startUpdateObservation(deletions = 'all') {
    this.ask('startUpdateObservation', [deletions])
  }

  clearUpdateObservation() {
    this.ask('clearUpdateObservation', [])
  }

  /** The oldest update nobody took yet, after a byte that tells whether it came from elsewhere. */
  drainUpdateEvent() {
    return this.ask('drainUpdateEvent', [])
  }

  free() {
    const handle = this.#handle
    if (handle === CLOSED) throw new Error(CLOSED_ALREADY)
    this.#handle = CLOSED
    freed.unregister(this)
    engine.bloodsheet_close(handle)
  }

  recoveryCheckpoint(throughSequence, keepsHistory) {
    return this.ask('recoveryCheckpoint', [recoverySequence(throughSequence), keepsHistory === true], Error)
  }

  beginPeerSnapshot(records, bytes) {
    this.#snapshot = undefined
    checkBudget(records, bytes)
    const whole = this.recoveryCheckpoint(0)
    this.#snapshot = { whole, at: 0, piece: Math.ceil(bytes / PIECES_PER_BUDGET), version: this.documentVersion() }
  }

  nextPeerSnapshotChunk() {
    const snapshot = this.#snapshot
    if (!snapshot) throw new Error('workbook peer snapshot is not active')
    if (snapshot.version !== this.documentVersion()) {
      this.#snapshot = undefined
      throw new Error('workbook changed during peer snapshot')
    }
    if (snapshot.at >= snapshot.whole.length) return undefined
    const piece = snapshot.whole.slice(snapshot.at, snapshot.at + snapshot.piece)
    snapshot.at += piece.length
    return piece
  }

  endPeerSnapshot() {
    this.#snapshot = undefined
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
  'moveRangeJson', 'patchRangeStyleJson', 'peerHydrationJson', 'pngDisplayListJson', 'printDisplayListJson', 'proposeJson',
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

/** Puts together what `nextPeerSnapshotChunk` hands over, a little at a time. */
export class XlsxSnapshotBuilder {
  #pieces = []
  #whole = new Uint8Array(0)
  #joined = 0
  #filled = 0
  #isFreed = false

  #checkOpen() {
    if (this.#isFreed) throw new Error('the snapshot builder is freed')
  }

  push(piece) {
    this.#checkOpen()
    this.#pieces.push(piece)
  }

  /** Joins about as many bytes as it is allowed to, and tells whether that was all. */
  advance(records, bytes) {
    this.#checkOpen()
    checkBudget(records, bytes)
    this.#makeRoom()
    const end = this.#filled + bytes
    while (this.#joined < this.#pieces.length && this.#filled < end) {
      const piece = this.#pieces[this.#joined++]
      this.#whole.set(piece, this.#filled)
      this.#filled += piece.length
    }
    return this.#joined === this.#pieces.length
  }

  #makeRoom() {
    const size = this.#pieces.reduce((sum, piece) => sum + piece.length, 0)
    if (size === this.#whole.length) return
    const whole = new Uint8Array(size)
    whole.set(this.#whole.subarray(0, this.#filled))
    this.#whole = whole
  }

  finish() {
    this.#checkOpen()
    if (this.#joined < this.#pieces.length) throw new Error('snapshot is not ready')
    const whole = this.#whole
    this.free()
    return reopened(whole, 0n)
  }

  free() {
    this.#checkOpen()
    this.#isFreed = true
    this.#pieces = []
    this.#whole = new Uint8Array(0)
  }
}

/** Has `using` close what it holds. */
function releaseAtScopeEnd(Owner) {
  Owner.prototype[Symbol.dispose] = Owner.prototype.free
}
releaseAtScopeEnd(XlsxDocument)
releaseAtScopeEnd(XlsxSnapshotBuilder)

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

/**
 * Unpacks a font from a font pack. `dictionary` is the font it was compressed against. The answer's
 * `payload` is what other fonts of the pack may be compressed against.
 */
export function decodeFontFace(bytes, codec, dictionary, maxOutput = DEFAULT_FONT_LIMIT) {
  if (!FONT_CODECS.includes(codec)) throw new Error(`unsupported font face codec: ${codec}`)
  if (!Number.isInteger(maxOutput) || maxOutput < 0 || maxOutput > LARGEST_FONT_LIMIT) {
    throw new Error(`font face maxOutput must be an integer from 0 to ${LARGEST_FONT_LIMIT}`)
  }
  const known = dictionary ?? new Uint8Array(0)
  lend([bytes, known, encoder.encode(codec)], (...places) => engine.bloodsheet_unpack_font(...places, dictionary == null ? 0 : 1, maxOutput))
  const [font, payload] = allTaken(Error)
  return payload ? { font, payload } : { font }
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
