import { deepStrictEqual, match, ok } from 'node:assert/strict'
import { execFile, spawn } from 'node:child_process'
import { once } from 'node:events'
import { createInterface } from 'node:readline'
import { cp, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { chromium } from 'playwright-core'
import { Result, Schema } from 'effect'
import { giving, isAddress, readAs, taking } from '@office/core'
import { filesInGuide } from './guide.ts'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const here = fileURLToPath(new URL('../../../../packaging/', import.meta.url))
const guide = filesInGuide(await readFile(join(here, '../docs/guide/put-it-in-your-app.md'), 'utf8'))
function fromGuide(name: string): string {
  const file = guide.find((f) => f.name === name)
  if (file === undefined) throw Error('Missing guide ' + name)
  return file.text
}
const parsed = readAs(
  giving({
    dependencies: Schema.Struct({
      react: Schema.String.check(Schema.isMinLength(1)),
      'react-dom': Schema.String.check(Schema.isMinLength(1)),
    }),
  }),
  JSON.parse(fromGuide('package.json')),
)
if (Result.isFailure(parsed)) throw Error('Invalid guide package.json')
const manifest = parsed.success
const config = Schema.decodeUnknownSync(
  giving({ compilerOptions: giving({ strict: Schema.Literal(true), noEmit: Schema.Literal(true) }) }),
)(JSON.parse(fromGuide('tsconfig.json')))
const calculation = taking({
  before: Schema.Finite,
  after: Schema.Finite,
  reopened: Schema.Finite,
  undone: Schema.Finite,
  svg: Schema.String,
  events: Schema.Array(Schema.String),
})
const folder = await mkdtemp(join(tmpdir(), 'office-workbook-'))
const run = async (...args: readonly string[]) =>
  (await promisify(execFile)(process.execPath, ['--no-env-file', ...args], { cwd: folder, maxBuffer: 8e6 })).stdout
const check = async (valid: boolean) => {
  const child = Bun.spawn(
    [process.execPath, '--no-env-file', '--no-install', 'check', '--no-script', '--all', '--no-pretty', '--threads=2'],
    { cwd: folder, stdout: 'pipe', stderr: 'pipe' },
  )
  const [exit, stdout, stderr] = await Promise.all([
    child.exited,
    new Response(child.stdout).text(),
    new Response(child.stderr).text(),
  ])
  if (exit !== (valid ? 0 : 1)) throw Error('Unexpected compiler exit ' + String(exit) + ' ' + stdout + stderr)
  return stdout
}
const write = (name: string, data: string) => writeFile(join(folder, name), data)

async function install(extra: readonly string[] = []) {
  const { version } = await import('../../src/server/release-version.ts')
  const overrides: Record<string, string> = {}
  for (const name of ['sheet', 'core', 'draw', 'ooxml', ...extra]) {
    const archive = 'office-' + name + '-' + version + '.tgz'
    await cp(join(here, 'dist/archives', archive), join(folder, archive))
    overrides['@office/' + name] = 'file:' + archive
  }
  const { react, 'react-dom': dom } = manifest.dependencies
  await cp(join(here, 'workbook'), folder, { recursive: true })
  await write(
    'package.json',
    JSON.stringify({ ...manifest, overrides, dependencies: { ...overrides, react, 'react-dom': dom } }),
  )
  await write('tsconfig.json', JSON.stringify(config))
  await run('install', '--offline', '--ignore-scripts')
  await cp(join(folder, 'node_modules/@office/draw/fonts'), join(folder, 'public/fonts'), { recursive: true })
  if (extra.length > 0) await cp(join(here, 'publications.ts'), join(folder, 'publications.ts'))
  await check(true)
  if (extra.length > 0) {
    await invalid(
      [3, 4, 5],
      [
        "import type { DocumentEdit } from '@office/doc'",
        "import type { DeckEdit } from '@office/deck'",
        "const badText: DocumentEdit = { edit: 'setText', at: 'paragraph 1', text: 'New', tracked: 1 }",
        "const badSlide: DeckEdit = { edit: 'addSlide', where: false }",
        "const wrongFile: DeckEdit = { edit: 'reviewChanges', changes: 'all', accept: true }",
      ].join('\n'),
    )
    return
  }
  await invalid(
    [2, 3],
    "import type { WorkbookEdit } from '@office/sheet'\nconst wrong: WorkbookEdit = { edit: 'setCells', at: 1, values: [[1]] }\nconst unknown: WorkbookEdit = { edit: 'setCellz' }\n",
  )
}
async function invalid(lines: readonly number[], code: string) {
  await write('invalid.ts', code)
  const errors = await check(false)
  for (const line of lines)
    ok(
      errors.includes('invalid.ts(' + String(line) + ','),
      'Expected type error on line ' + String(line) + '\n' + errors,
    )
  await rm(join(folder, 'invalid.ts'))
}

async function inBrowser(expected: typeof calculation.Type) {
  const server = spawn(process.execPath, ['--no-env-file', '--no-install', 'preview.ts'], {
    cwd: folder,
    stdio: ['pipe', 'pipe', 'inherit'],
  })
  const closed = once(server, 'close')
  const lines = createInterface({ input: server.stdout })
  try {
    const first = await lines[Symbol.asyncIterator]().next()
    if (first.done === true) throw Error('Vite closed without a preview address')
    const address = Schema.decodeUnknownSync(
      Schema.String.check(isAddress(), Schema.isPattern(/^http:\/\/127\.0\.0\.1:\d+\/$/)),
    )(first.value)
    const browser = await chromium.launch({ channel: 'chrome', headless: true })
    try {
      const page = await browser.newPage()
      const errors: string[] = []
      page.on('pageerror', (error) => errors.push(error.message))
      await page.goto(address)
      await page
        .waitForFunction(() => document.querySelectorAll('img').length === 2, undefined, { timeout: 20000 })
        .catch((error: unknown) => {
          throw new Error(errors.length > 0 ? errors.join('\n') : String(error))
        })
      for (const target of ['#plain', '#react > div']) {
        const result = await page.locator(target).getAttribute('data-result')
        if (result === null) throw Error('Missing ' + target + ' result')
        deepStrictEqual(Schema.decodeUnknownSync(calculation)(JSON.parse(result)), expected)
        ok(
          await page.locator(target + ' img').evaluate(async (image) => {
            if (!(image instanceof HTMLImageElement)) throw Error('Expected image')
            await image.decode()
            return image.naturalWidth > 0
          }),
        )
      }
      deepStrictEqual(errors, [])
    } finally {
      await browser.close()
    }
  } finally {
    lines.close()
    server.stdin.end()
    deepStrictEqual(await closed, [0, null])
  }
}

try {
  await install()
  const result = Schema.decodeUnknownSync(calculation)(JSON.parse(await run('--no-install', 'node.ts')))
  const { svg, ...numbers } = result
  match(svg, /<path /)
  deepStrictEqual(numbers, { before: 2, after: 15, reopened: 15, undone: 6, events: ['edit 1', 'undo 2'] })
  await inBrowser(result)
  await install(['doc', 'deck'])
  await run('--no-install', 'publications.ts')
  process.stdout.write(
    'Document and deck consumers passed Office import, review, save, undo, redo and edit type checks.\n',
  )
  process.stdout.write('Bun, DOM and React agree on the calculated total, SVG, Office round trip, undo and events.\n')
} finally {
  await rm(folder, { recursive: true, force: true })
}
