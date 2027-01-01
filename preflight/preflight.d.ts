/** What preflight.js offers. */

/** The fonts of the first cells of a workbook, as JSON. */
export function font_preflight(bytes: Uint8Array): string

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module
export default function load(module?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<WebAssembly.Exports>
