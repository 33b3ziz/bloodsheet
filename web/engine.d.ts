/** What engine.js offers. All requests and answers named "Json" are JSON. */

export interface DecodedFontFace {
  font: Uint8Array
  /** What other fonts of the same pack may be compressed against. */
  payload?: Uint8Array
}

/** An open workbook. Its memory is given back by `free`, at the latest once nothing refers to it any more. */
export class XlsxDocument {
  private constructor()
  static open(bytes: Uint8Array): XlsxDocument
  static openWithCalculationJson(bytes: Uint8Array, context: string): XlsxDocument
  /** Keeps the results in the file, unless some are missing or it asks for a calculation. */
  static openRecalculatingStale(bytes: Uint8Array, context?: string | null): XlsxDocument
  /** `clientId` tells this copy from all others that people work on. */
  static openCollaborative(bytes: Uint8Array, clientId: number): XlsxDocument
  static openWithPeerHydrationJson(bytes: Uint8Array, hydration: string): XlsxDocument
  static openRecoveryCheckpoint(bytes: Uint8Array, throughSequence: number): XlsxDocument
  static version(): string

  free(): void
  [Symbol.dispose](): void
  readonly clientId: number
  documentVersion(): string
  sheetCount(): number
  setActiveSheet(index: number): void
  setCalculationContextJson(context: string): void
  saveBytes(): Uint8Array
  /** The file of the picture that a drawing refers to. */
  mediaBytes(assetId: string): Uint8Array

  encodeStateVector(): Uint8Array
  encodeStateAsUpdate(): Uint8Array
  encodeDiff(stateVector: Uint8Array): Uint8Array
  applyUpdateJson(update: Uint8Array): string
  startUpdateObservation(deletions?: 'all' | 'recent'): void
  clearUpdateObservation(): void
  /** The oldest update nobody took yet, after a byte that is 1 if it came from elsewhere. Empty if there is none. */
  drainUpdateEvent(): Uint8Array

  recoveryCheckpoint(throughSequence: number, keepsHistory?: boolean | null): Uint8Array
  beginPeerSnapshot(records: number, bytes: number): void
  nextPeerSnapshotChunk(): Uint8Array | undefined
  endPeerSnapshot(): void
  adoptPeerVersion(version: string): void

  displayListForJson(sheet: number, viewport: string): string
  exportMarkdownJson(options: string, markdown: string): string
  readSheetLayoutJson(sheet: number, request: string): string
  visibleMergedRangesJson(sheet: number, viewport: string): string

  calculationStatusJson(): string
  historyStateJson(): string
  listProposalsJson(): string
  peerHydrationJson(): string
  recalculateJson(): string
  redoJson(): string
  saveWarningsJson(): string
  sheetInfoJson(): string
  undoJson(): string

  chartsJson(sheet: number): string
  conditionalFormatsJson(sheet: number): string
  sheetInfoForJson(sheet: number): string

  acceptProposalJson(request: string): string
  applyEditsJson(request: string): string
  applyFormatJson(request: string): string
  applyOpsJson(request: string): string
  applyOpsProfiledJson(request: string): string
  captureFormatJson(request: string): string
  cellJson(request: string): string
  cellPositionJson(request: string): string
  cellRectJson(request: string): string
  chartAtPointJson(request: string): string
  displayListJson(request: string): string
  displayListProfiledJson(request: string): string
  editCellJson(request: string): string
  editCellProfiledJson(request: string): string
  editCellsJson(request: string): string
  editChartsJson(request: string): string
  exportStructuredJson(request: string): string
  fillRangeJson(request: string): string
  findTextJson(request: string): string
  listDefinedNamesJson(request: string): string
  mergedRangesJson(request: string): string
  moveChartJson(request: string): string
  moveRangeJson(request: string): string
  patchRangeStyleJson(request: string): string
  pngDisplayListJson(request: string): string
  printDisplayListJson(request: string): string
  proposeJson(request: string): string
  rangeCellsJson(request: string): string
  rangePngDisplayListJson(request: string): string
  readCellsJson(request: string): string
  rejectProposalJson(request: string): string
  resizeChartJson(request: string): string
  searchTextJson(request: string): string
  selectionDataJson(request: string): string
  selectionFormattingJson(request: string): string
  setRangeNumberFormatJson(request: string): string
  translateFormulasJson(request: string): string
  validateEditsJson(request: string): string
}

/** Puts together the pieces that `nextPeerSnapshotChunk` hands over. */
export class XlsxSnapshotBuilder {
  constructor()
  push(piece: Uint8Array): void
  /** Joins about as many bytes as it is allowed to, and tells whether that was all. */
  advance(records: number, bytes: number): boolean
  finish(): XlsxDocument
  free(): void
  [Symbol.dispose](): void
}

/** The size of the last buffer there was no memory for, or 0. */
export function allocationFailure(): number
export function decodeFontFace(bytes: Uint8Array, codec: string, dictionary?: Uint8Array | null, maxOutput?: number | null): DecodedFontFace
export function displayListCellLimit(): number
export function exportXlsxStructuredJson(bytes: Uint8Array, options: string): string
export function exportXlsxMarkdownJson(bytes: Uint8Array, options: string, markdown: string): string
export function renderXlsxMarkdownJson(content: string, options: string): string
export function install_panic_hook(): void

export type SyncInitInput = BufferSource | WebAssembly.Module
export type InitInput = RequestInfo | URL | Response | SyncInitInput
export interface InitOutput extends WebAssembly.Exports {
  readonly memory: WebAssembly.Memory
}
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput
export default function init(module?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>
