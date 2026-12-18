import { execFile } from 'node:child_process'
import { createHash } from 'node:crypto'
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { promisify } from 'node:util'
import { runInNewContext } from 'node:vm'
import { chromium, firefox } from 'playwright-core'

const root = fileURLToPath(new URL('../../../', import.meta.url)), { build } = await import(pathToFileURL(createRequire(`${root}app/package.json`).resolve('vite')).href)
const folder = await mkdtemp(join(tmpdir(), 'engine-answers-')), shell = '/System/Library/Frameworks/JavaScriptCore.framework/Versions/Current/Helpers/jsc', isThere = (path) => access(path).then(() => true, () => false)
const found = {}, missing = [], keep = (engine, lines) => { found[engine] = lines }
const noShaper = { name: 'no-shaper', enforce: 'pre', resolveId: (id) => (id === 'harfbuzzjs' ? '\0shaper' : undefined), load: (id) => (id === '\0shaper' ? ['Blob', 'Buffer', 'Face', 'Font', 'Feature', 'Variation', 'shape'].map((name) => `export const ${name} = undefined`).join('\n') : undefined) }
async function inBrowser(engine, launch) {
  const browser = await launch()
  try { const page = await browser.newPage(); await page.addScriptTag({ path: join(folder, 'answers.js') }); keep(`${engine} ${browser.version()}`, await page.evaluate(() => globalThis.answersHere())) } finally { await browser.close() }
}
try {
  await writeFile(join(folder, 'begin.js'), `import { answers } from ${JSON.stringify(`${root}packages/sheet/src/calculator/every-answer.ts`)}\nglobalThis.answersHere = answers\n`)
  await build({ root: folder, configFile: false, logLevel: 'error', plugins: [noShaper], resolve: { alias: [{ find: /^@office\/(\w+)$/, replacement: `${root}packages/$1/src/public.ts` }] }, build: { outDir: folder, emptyOutDir: false, target: 'esnext', minify: false, chunkSizeWarningLimit: 9_000, lib: { entry: join(folder, 'begin.js'), formats: ['iife'], name: 'bundle', fileName: () => 'answers.js' } } })
  const script = await readFile(join(folder, 'answers.js'), 'utf8'), own = { TextEncoder, TextDecoder, URL, crypto, performance, console, structuredClone, setTimeout, clearTimeout }
  keep(`Node ${process.version}`, JSON.parse(runInNewContext(`${script}; JSON.stringify(answersHere())`, own)))
  await inBrowser('Chrome', () => chromium.launch({ channel: 'chrome', headless: true }))
  if (await isThere(shell)) {
    const before = 'globalThis.TextDecoder ??= class { decode() { throw new Error("No text is decoded here") } }; globalThis.TextEncoder ??= class { encode() { throw new Error("No text is encoded here") } }; globalThis.URL ??= class {};'
    await writeFile(join(folder, 'safari.js'), `${before}\n${script}\nprint(JSON.stringify(answersHere()))\n`)
    keep('JavaScriptCore of Safari', JSON.parse((await promisify(execFile)(shell, [join(folder, 'safari.js')], { maxBuffer: 1e9 })).stdout))
  } else missing.push('JavaScriptCore of Safari')
  const firefoxPath = process.env.FIREFOX ?? '/Applications/Firefox.app/Contents/MacOS/firefox'
  if (await isThere(firefoxPath)) await inBrowser('Firefox', () => firefox.launch({ executablePath: firefoxPath, headless: true })); else missing.push('Firefox')
} finally { await rm(folder, { recursive: true, force: true }) }
const [[first, must]] = Object.entries(found), engines = Object.entries(found).map(([engine, lines]) => ({ engine, answers: lines.length, print: createHash('sha256').update(lines.join('\n')).digest('hex').slice(0, 16), differs: lines.flatMap((line, i) => (line === must[i] ? [] : [`${line} instead of ${must[i]}`])).slice(0, 10) }))
process.stdout.write(`${JSON.stringify({ first, engines, missing }, undefined, 2)}\n`)
