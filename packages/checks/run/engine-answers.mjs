import { runInNewContext } from 'node:vm'
import { execFile } from 'node:child_process'
import { compareAnswers } from '../src/engines/engine-comparison.ts'
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { parseArgs, promisify } from 'node:util'
import { chromium, firefox } from 'playwright-core'

const { values } = parseArgs({ options: { available: { type: 'boolean' }, 'require-node': { type: 'boolean' } } })
if (values.available && values['require-node'])
  throw new Error('Choose a development run or a required Node comparison')
const root = fileURLToPath(new URL('../../../', import.meta.url)),
  { build } = await import(pathToFileURL(createRequire(`${root}app/package.json`).resolve('vite')).href)
const folder = await mkdtemp(join(tmpdir(), 'engine-answers-')),
  shell = '/System/Library/Frameworks/JavaScriptCore.framework/Versions/Current/Helpers/jsc',
  isThere = async (path) => {
    try {
      await access(path)
      return true
    } catch (error) {
      if (error.code === 'ENOENT') return false
      throw error
    }
  }
const unavailable = {},
  found = {},
  keep = (engine, lines) => {
    if (!Array.isArray(lines) || lines.some((line) => typeof line !== 'string'))
      throw new Error('Invalid answer sequence from ' + engine)
    found[engine] = lines
  }
const noShaper = {
  name: 'no-shaper',
  enforce: 'pre',
  resolveId: (id) => (id === 'harfbuzzjs' ? '\0shaper' : undefined),
  load: (id) =>
    id === '\0shaper'
      ? ['Blob', 'Buffer', 'Face', 'Font', 'Feature', 'Variation', 'shape']
          .map((name) => `export const ${name} = undefined`)
          .join('\n')
      : undefined,
}
async function inSafari(port, script) {
  if (!/^\d{1,5}$/.test(port) || Number(port) < 1 || Number(port) > 65535)
    throw new Error('N15_SAFARI_PORT must name a local SafariDriver port')
  const command = async (path, body) => {
    const response = await fetch(`http://127.0.0.1:${port}/session${path}`, {
      method: body === undefined ? 'DELETE' : 'POST',
      body: JSON.stringify(body),
      headers: { 'content-type': 'application/json' },
      redirect: 'error',
      signal: AbortSignal.timeout(120_000),
    })
    if (!response.ok) throw new Error('SafariDriver returned ' + String(response.status))
    return (await response.json()).value
  }
  const { sessionId, capabilities } = await command('', {
    capabilities: { alwaysMatch: { browserName: 'safari', timeouts: { script: 110_000 } } },
  })
  if (typeof sessionId !== 'string' || !sessionId) throw new Error('SafariDriver did not return a session')
  const session = '/' + encodeURIComponent(sessionId)
  try {
    if (capabilities.browserName.toLowerCase() !== 'safari' || !capabilities.browserVersion)
      throw new Error('Expected a versioned Safari session')
    keep(
      'Safari ' + capabilities.browserVersion,
      await command(session + '/execute/sync', { script: script + '\nreturn globalThis.answersHere()', args: [] }),
    )
  } finally {
    await command(session)
  }
}
async function inBrowser(engine, launch) {
  const browser = await launch()
  try {
    const page = await browser.newPage()
    await page.addScriptTag({ path: join(folder, 'answers.js') })
    keep(`${engine} ${browser.version()}`, await page.evaluate(() => globalThis.answersHere()))
  } finally {
    await browser.close()
  }
}
try {
  await writeFile(
    join(folder, 'begin.js'),
    `import { answers } from ${JSON.stringify(`${root}packages/sheet/src/calculator/every-answer.ts`)}\nglobalThis.answersHere = answers\n`,
  )
  await build({
    root: folder,
    configFile: false,
    logLevel: 'error',
    plugins: [noShaper],
    resolve: { alias: [{ find: /^@office\/(\w+)$/, replacement: `${root}packages/$1/src/public.ts` }] },
    build: {
      outDir: folder,
      emptyOutDir: false,
      target: 'esnext',
      minify: false,
      chunkSizeWarningLimit: 9_000,
      lib: { entry: join(folder, 'begin.js'), formats: ['iife'], name: 'bundle', fileName: () => 'answers.js' },
    },
  })
  const script = await readFile(join(folder, 'answers.js'), 'utf8')
  keep(
    'Bun ' + Bun.version,
    JSON.parse(
      runInNewContext(`${script}; JSON.stringify(answersHere())`, {
        TextEncoder,
        TextDecoder,
        URL,
        crypto,
        performance,
        console,
        structuredClone,
        setTimeout,
        clearTimeout,
      }),
    ),
  )
  const run = promisify(execFile)
  if (process.env.N15_NODE !== undefined) {
    const file = join(folder, 'node.cjs')
    await writeFile(
      file,
      `if(process.release.name!=='node'||process.versions.bun)throw new Error('N15_NODE requires a separate Node executable');\n${script}\nprocess.stdout.write(JSON.stringify([process.versions.node,globalThis.answersHere()]))\n`,
    )
    const [version, lines] = JSON.parse((await run(process.env.N15_NODE, [file], { maxBuffer: 100_000_000 })).stdout)
    keep('Node ' + version, lines)
  } else unavailable.Node = 'N15_NODE was not supplied'
  await inBrowser('Chrome', () => chromium.launch({ channel: 'chrome', headless: true }))
  if (await isThere(shell)) {
    const before =
      'globalThis.TextDecoder ??= class { decode() { throw new Error("No text is decoded here") } }; globalThis.TextEncoder ??= class { encode() { throw new Error("No text is encoded here") } }; globalThis.URL ??= class {};'
    const file = join(folder, 'javascriptcore.js')
    await writeFile(file, `${before}\n${script}\nprint(JSON.stringify(answersHere()))\n`)
    const { stdout } = await run('/usr/bin/plutil', [
      '-extract',
      'CFBundleVersion',
      'raw',
      join(shell, '../../Resources/Info.plist'),
    ])
    keep('JavaScriptCore ' + stdout.trim(), JSON.parse((await run(shell, [file], { maxBuffer: 100_000_000 })).stdout))
  } else unavailable.JavaScriptCore = 'The standalone JavaScriptCore shell was not found'
  const bundled = firefox.executablePath()
  const firefoxPath =
    process.env.FIREFOX ?? ((await isThere(bundled)) ? bundled : '/Applications/Firefox.app/Contents/MacOS/firefox')
  if (process.env.FIREFOX !== undefined || (await isThere(firefoxPath)))
    await inBrowser('Firefox', () => firefox.launch({ executablePath: firefoxPath, headless: true }))
  else unavailable.Firefox = 'No local Firefox executable was found'
  if (process.env.N15_SAFARI_PORT !== undefined) await inSafari(process.env.N15_SAFARI_PORT, script)
  else unavailable.Safari = 'N15_SAFARI_PORT was not supplied'
} finally {
  await rm(folder, { recursive: true, force: true })
}
const report = compareAnswers(found, values['require-node'] ? ['Node'] : [])
process.stdout.write(`${JSON.stringify({ ...report, unavailable }, null, 2)}\n`)
if (!report.matched) process.exitCode = 1
else if (!report.qualified && !values.available) process.exitCode = 2
