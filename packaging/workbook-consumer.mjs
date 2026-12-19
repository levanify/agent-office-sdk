import { deepStrictEqual, match, ok } from 'node:assert/strict'
import { execFile } from 'node:child_process'
import { cp, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { promisify } from 'node:util'

const here = fileURLToPath(new URL('.', import.meta.url))
const { chromium } = createRequire(join(here, '../packages/checks/package.json'))('playwright-core')
const guide = await readFile(join(here, '../docs/guide/put-it-in-your-app.md'), 'utf8')
const [manifest, config] = [...guide.matchAll(/```json\n([\s\S]*?)```/g)].map((part) => JSON.parse(part[1]))
const folder = await mkdtemp(join(tmpdir(), 'office-workbook-'))
const run = async (...args) => (await promisify(execFile)('pnpm', args, { cwd: folder, maxBuffer: 8e6 })).stdout
const write = (name, data) => writeFile(join(folder, name), data)

async function install() {
  const overrides = {}
  for (const name of ['sheet', 'core', 'draw', 'ooxml']) {
    const archive = 'office-' + name + '-0.1.0.tgz'
    await cp(join(here, 'dist/archives', archive), join(folder, archive))
    overrides['@office/' + name] = 'file:' + archive
  }
  const { react, 'react-dom': dom } = manifest.dependencies
  await cp(join(here, 'workbook'), folder, { recursive: true })
  await write('package.json', JSON.stringify({ ...manifest, dependencies: { ...overrides, react, 'react-dom': dom } }))
  await write('pnpm-workspace.yaml', 'overrides: ' + JSON.stringify(overrides))
  await write('tsconfig.json', JSON.stringify(config))
  await run('install', '--offline', '--ignore-scripts')
  await cp(join(folder, 'node_modules/@office/draw/fonts'), join(folder, 'public/fonts'), { recursive: true })
  await run('exec', 'tsc')
  await write('invalid.ts', "import type { WorkbookEdit } from '@office/sheet'\nconst wrong: WorkbookEdit = { edit: 'setCells', at: 1, values: [[1]] }\nconst unknown: WorkbookEdit = { edit: 'setCellz' }\n")
  const errors = await run('exec', 'tsc').then(() => '', (error) => error.stdout)
  for (const line of [2, 3]) ok(errors.includes('invalid.ts(' + line + ','), 'Expected type error on line ' + line + '\n' + errors)
  await rm(join(folder, 'invalid.ts'))
}

async function inBrowser(expected) {
  const vite = await import(pathToFileURL(createRequire(join(folder, 'package.json')).resolve('vite')))
  await vite.build({ root: folder, logLevel: 'error', build: { target: 'esnext' } })
  const server = await vite.preview({ root: folder, logLevel: 'error', preview: { host: '127.0.0.1', port: 0 } })
  try {
    const browser = await chromium.launch({ channel: 'chrome', headless: true })
    try {
      const page = await browser.newPage()
      const errors = []
      page.on('pageerror', (error) => errors.push(error.message))
      await page.goto(server.resolvedUrls.local[0])
      await page.waitForFunction(() => document.querySelectorAll('img').length === 2 || false, undefined, { timeout: 20000 }).catch((error) => { throw new Error(errors.join('\n') || error.message) })
      for (const target of ['#plain', '#react > div']) {
        const result = await page.locator(target).getAttribute('data-result')
        deepStrictEqual(JSON.parse(result), expected)
        ok(await page.locator(target + ' img').evaluate(async (image) => { await image.decode(); return image.naturalWidth > 0 }))
      }
      deepStrictEqual(errors, [])
    } finally { await browser.close() }
  } finally { await server.close() }
}

try {
  await install()
  const result = JSON.parse(await run('exec', 'node', '--experimental-strip-types', 'node.ts'))
  const { svg, ...numbers } = result
  match(svg, /<path /)
  deepStrictEqual(numbers, { before: 2, after: 15, reopened: 15, undone: 6, events: ['edit 1', 'undo 2'] })
  await inBrowser(result)
  process.stdout.write('Node, DOM and React agree on the calculated total, SVG, Office round trip, undo and events.\n')
} finally { await rm(folder, { recursive: true, force: true }) }
