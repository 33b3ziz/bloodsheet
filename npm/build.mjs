// Makes the JavaScript package in build/package: the original's own TypeScript around our engine, as
// it is but for one more option. It is meant to take the place of @betteroffice/xlsx and is not published.
//   node npm/build.mjs      after building build/bloodsheet.wasm and build/preflight.wasm
import { execFileSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

const ORIGINAL = 'https://github.com/openooxml/betteroffice.git'
/** The state of the original that the engine is checked against, version 0.8.1. */
const COMMIT = '6de5941dd46d9123a71d5538e5c25bc5685d346d'
/** The fonts package of that release. The package needs it at run time too. */
const FONTS = { '@betteroffice/fonts': '0.6.2' }
const TOOLS = {
  '@types/bun': '1.5.0', '@types/node': '26.6.12', esbuild: '0.28.2', postcss: '8.5.35', tsup: '8.5.1', typescript: '6.0.3',
}
/** The parts of the original that the package is made from, as patterns for git. */
const PARTS = ['/shared/', '/scripts/*.ts', '/packages/xlsx/', '/packages/fonts*/', '!*.zst', '!*.ttf', '!*.test.ts', '!test-fixtures']
const FROM_THE_ORIGINAL = ['name', 'version', 'type', 'sideEffects', 'main', 'module', 'types', 'imports', 'exports', 'license']

const root = fileURLToPath(new URL('..', import.meta.url))
const engine = join(root, 'build/bloodsheet.wasm')
const preflight = join(root, 'build/preflight.wasm')
const workshop = join(root, 'build/original')
const source = join(workshop, 'packages/xlsx')
const generated = join(source, 'src/wasm/generated')
/** Adds the option `updateDeletions`, which is off unless someone asks for it. */
const OPTION = join(root, 'npm/update-deletions.patch')
const target = join(root, 'build/package')

const run = (folder, program, ...args) => execFileSync(program, args, { cwd: folder, stdio: ['ignore', 'inherit', 'inherit'] })
const tool = (name) => join(workshop, 'node_modules/.bin', name)
const writeJson = (path, value) => writeFileSync(path, `${JSON.stringify(value, null, 2)}\n`)

function checkBuilt() {
  const missing = [engine, preflight].filter((path) => !existsSync(path))
  if (missing.length) throw new Error(`Build ${missing.join(' and ')} first, as README.md tells`)
}

/** Fetches the original once. The name of the commit vouches for what is in it. */
function fetchOriginal() {
  if (existsSync(source)) return
  mkdirSync(workshop, { recursive: true })
  run(workshop, 'git', 'init', '--quiet')
  run(workshop, 'git', 'remote', 'add', 'origin', ORIGINAL)
  run(workshop, 'git', 'sparse-checkout', 'set', '--no-cone', ...PARTS)
  run(workshop, 'git', 'fetch', '--quiet', '--depth', '1', '--filter=blob:none', 'origin', COMMIT)
  run(workshop, 'git', 'checkout', '--quiet', 'FETCH_HEAD')
}

/** Installs only what this build takes: the original's own list has all of its other packages. */
function installTools() {
  writeJson(join(workshop, 'package.json'), { private: true, type: 'module', dependencies: { ...FONTS, ...TOOLS } })
  rmSync(join(workshop, 'bun.lock'), { force: true })
  run(workshop, 'npm', 'install', '--ignore-scripts', '--no-audit', '--no-fund', '--silent')
}

/** Whether taking the option out again would work, so whether an earlier build added it. */
function hasOption() {
  try {
    execFileSync('git', ['apply', '--reverse', '--check', OPTION], { cwd: workshop, stdio: 'ignore' })
    return true
  } catch {
    return false
  }
}

/** Leaves everything else alone that somebody may have changed in the original's files. */
function addOption() {
  if (!hasOption()) run(workshop, 'git', 'apply', OPTION)
}

function putInEngine() {
  mkdirSync(join(generated, 'preflight'), { recursive: true })
  cpSync(engine, join(generated, 'xlsx_wasm_bg.wasm'))
  // The original has a second, smaller module for viewing. Ours is smaller than that one as it is.
  cpSync(engine, join(generated, 'xlsx_wasm_lean_bg.wasm'))
  cpSync(preflight, join(generated, 'preflight/xlsx_preflight_bg.wasm'))
  for (const ending of ['js', 'd.ts']) {
    cpSync(join(root, `web/engine.${ending}`), join(generated, `xlsx_wasm.${ending}`))
    cpSync(join(root, `preflight/preflight.${ending}`), join(generated, `preflight/xlsx_preflight.${ending}`))
  }
}

function writePackage() {
  rmSync(target, { recursive: true, force: true })
  mkdirSync(target, { recursive: true })
  cpSync(join(source, 'dist'), join(target, 'dist'), { recursive: true })
  const original = JSON.parse(readFileSync(join(source, 'package.json'), 'utf8'))
  writeJson(join(target, 'package.json'), {
    ...Object.fromEntries(FROM_THE_ORIGINAL.map((field) => [field, original[field]])),
    private: true,
    description: 'The API of @betteroffice/xlsx around Bloodsheet, a port of its engine to Blood.',
    dependencies: FONTS,
  })
  for (const file of ['LICENSE', 'NOTICE']) cpSync(join(root, file), join(target, file))
  cpSync(join(source, 'LICENSES'), join(target, 'LICENSES'), { recursive: true })
}

checkBuilt()
fetchOriginal()
installTools()
addOption()
putInEngine()
run(source, tool('tsup'), '--silent')
writePackage()
console.log(`Made ${target}`)
