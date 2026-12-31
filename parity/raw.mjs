// The JSON calls underneath the reference's API, where nothing of its JavaScript is in between.
// They aren't exported, so this makes a copy of the reference that does export them.
import { cpSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

const folder = process.env.REFERENCE
if (!folder) throw new Error('Set REFERENCE to a folder with @betteroffice/xlsx installed')
const copy = mkdtempSync(join(tmpdir(), 'reference-'))
cpSync(join(folder, 'node_modules/@betteroffice/xlsx/dist'), copy, { recursive: true })

const chunk = readdirSync(copy).find((name) => name.endsWith('.js') && readFileSync(join(copy, name), 'utf8').includes('xlsxdocument_displayListForJson'))
const code = readFileSync(join(copy, chunk), 'utf8')
const before = code.slice(0, code.indexOf('xlsxdocument_displayListForJson'))
const [, name] = [...before.matchAll(/([\w$]+)\s*=\s*class [\w$]+\s*\{static __wrap/g)].at(-1)
writeFileSync(join(copy, chunk), `${code}\nexport { ${name} as RawDocument }\n`)

export const reference = await import(pathToFileURL(join(copy, 'index.js')).href)
await reference.initWasm(readFileSync(join(copy, 'generated/xlsx_wasm_bg.wasm')))
/** The original's workbook, with calls such as `cellJson('{"sheet":0,"row":0,"col":0}')`. */
export const { RawDocument } = await import(pathToFileURL(join(copy, chunk)).href)
