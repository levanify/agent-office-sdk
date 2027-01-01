import { cp, mkdir, mkdtemp, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

const long = (name: string): string =>
  `export function ${name}(cells: readonly number[]): number {\n  let most = 0\n  for (const cell of cells) if (cell > most) most = cell * 2 - 1\n  return cells.length === 0 ? -1 : most + cells.length\n}\n`
const wrong: Readonly<Record<string, string>> = {
  'packages/sheet/src/model/said.ts': '// explains itself\nexport const a = 1\n',
  'packages/sheet/src/model/NOTES.md': 'What I did today\n',
  'packages/sheet/src/helpers/thing.ts': 'export const b = 1\n',
  'packages/sheet/src/changing/trial.ts':
    "import { a } from '/Users/someone/office/packages/sheet/src/model/said.ts'\nexport const b = a\n",
  'packaging/trial.mjs':
    "import { readFile } from 'node:fs/promises'\nexport { a } from '/Users/someone/office/a.mjs'\nexport const b = () => import('file:///Users/someone/b.mjs')\nexport const c = [readFile, \"import '/a.mjs'\"]\n",
  'packages/checks/run/trial.mjs': "import '/Users/someone/office/a.mjs'\n",
  'packages/sheet/src/model/most.ts': long('most'),
  'packages/sheet/src/model/largest.ts': long('largest'),
}
describe('the rules of the codebase', () => {
  let folder: string
  const node = async (...args: readonly string[]): Promise<readonly [number, string]> => {
    const { code, out } = await run(process.execPath, args, { in: folder })
    return [code, out]
  }
  const exceptions = (until: string): Promise<void> =>
    writeFile(
      join(folder, 'exceptions.json'),
      JSON.stringify([{ file: 'packages/sheet/src/model/said.ts', rule: 'no-comments', why: 'x', until }]),
    )
  beforeAll(async () => {
    folder = await realpath(await mkdtemp(join(tmpdir(), 'own-rules-')))
    for (const path of [
      'packages/checks/lint',
      'packages/checks/run/lint.mjs',
      '.oxlintrc.json',
      'package.json',
      'tsconfig.json',
      'tsconfig.server.json',
    ])
      await cp(join(ourRepository, path), join(folder, path), { recursive: true })
    for (const part of ['app', 'plugin']) await mkdir(join(folder, part))
    await symlink(join(ourRepository, 'node_modules'), join(folder, 'node_modules'))
    for (const [path, text] of Object.entries(wrong)) {
      await mkdir(dirname(join(folder, path)), { recursive: true })
      await writeFile(join(folder, path), text)
    }
    await exceptions('2999-01-01')
  })
  afterAll(async () => {
    await rm(folder, { recursive: true, force: true })
  })

  it('M06 refuses an import by absolute path in code and in every script, also in those that other rules leave out', async () => {
    const [code, out] = await node('packages/checks/run/lint.mjs')
    expect(code).toBe(1)
    expect([...out.matchAll(/^(\S+trial\.\w+:\d+) \[import-map\]/gm)].map((found) => found[1])).toEqual([
      'packages/sheet/src/changing/trial.ts:1',
      'packages/checks/run/trial.mjs:1',
      'packaging/trial.mjs:2',
      'packaging/trial.mjs:3',
    ])
  })
  it('M06 accepts only the add-in root Vite configuration', async () => {
    const dir = 'packages/office-addins'
    await mkdir(join(folder, dir, 'src'), { recursive: true })
    for (const name of ['vite.config.mjs', 'src/vite.config.mjs'])
      await writeFile(join(folder, dir, name), 'export default {}\n')
    try {
      const [code, out] = await node('packages/checks/run/lint.mjs', dir)
      expect(code).toBe(1)
      expect(out).toContain(dir + '/src/vite.config.mjs:1 [known-place]')
      expect(out).not.toContain(dir + '/vite.config.mjs:1 [known-place]')
    } finally {
      await rm(join(folder, dir), { recursive: true, force: true })
    }
  })
  it('M06 refuses a stray note and a file with no place', async () => {
    const [code, out] = await node('packages/checks/run/lint.mjs', 'packages/sheet/src')
    expect(code).toBe(1)
    expect(out).toMatch(/NOTES\.md:1 \[known-place\]/)
    expect(out).toMatch(/helpers\/thing\.ts:1 \[known-place\]/)
    expect(out).not.toContain('said.ts:1 [no-comments]')
  })
  it('M06 refuses a comment when its exception has ended, and says that it ended', async () => {
    await exceptions('2026-01-01')
    const [code, out] = await node('packages/checks/run/lint.mjs', 'packages/sheet/src/model/said.ts')
    expect([code, out.includes('ended on 2026-01-01')]).toEqual([1, true])
  })
  it('M06 allows only the listed internal import in a check', async () => {
    const file = 'packages/checks/src/engines/try.ts'
    await mkdir(dirname(join(folder, file)), { recursive: true })
    await writeFile(
      join(folder, file),
      "import '../../../sheet/src/model/said.ts'\nimport '../../../sheet/src/model/most.ts'\n",
    )
    await writeFile(
      join(folder, 'exceptions.json'),
      JSON.stringify([
        {
          file,
          rule: 'import-map',
          imports: ['../../../sheet/src/model/said.ts'],
          reason: 'Read a fixture',
          until: '2999-01-01',
        },
      ]),
    )
    const [code, out] = await node('packages/checks/run/lint.mjs', file)
    expect(code).toBe(1)
    expect(out).not.toContain('try.ts:1 [import-map]')
    expect(out).toContain('try.ts:2 [import-map]')
  })
  it('M06 keeps native effects out of engines and SQL connections inside the store', async () => {
    const engine = 'packages/sheet/src/model/unsafe-runtime.ts'
    const server = 'packages/server/src/deploy/unsafe-runtime.ts'
    const database = 'packages/server/src/store/db/driver.ts'
    const samples = {
      [engine]: [
        'export const open = () => Bun.file("book")',
        'export const runtime = Bun',
        'export const time = () => Bun.nanoseconds()',
        'export const indirect = () => globalThis["Bun"].file("book")',
      ],
      [server]: [
        'export const open = () => new Bun.SQL()',
        'export const driver = Bun["SQL"]',
        'export const { SQL } = Bun',
        'export const create = () => Bun.file("book")',
      ],
      [database]: [
        'import { Pool } from "pg"; export const open = () => new Pool()',
        'export const data = () => Bun.file("book")',
        'export const old = () => new Bun.SQL()',
      ],
    }
    try {
      for (const [file, lines] of Object.entries(samples)) {
        await mkdir(dirname(join(folder, file)), { recursive: true })
        await writeFile(join(folder, file), lines.join('\n') + '\n')
      }
      const [code, out] = await node('packages/checks/run/lint.mjs', ...Object.keys(samples))
      expect(code).toBe(1)
      const stopped = out
        .split('\n')
        .filter((line) => line.includes('[one-door]'))
        .flatMap((line) => line.split(' ', 1))
        .sort()
      expect(stopped).toEqual(
        [
          engine + ':1',
          engine + ':2',
          engine + ':3',
          engine + ':4',
          server + ':1',
          server + ':2',
          server + ':3',
          database + ':2',
          database + ':3',
        ].sort(),
      )
    } finally {
      for (const file of Object.keys(samples)) await rm(join(folder, file), { force: true })
    }
  })
  it('M06 reports a function that looks copied, and does not refuse it', async () => {
    const [code, out] = await node('packages/checks/lint/twins.mjs', 'packages/sheet/src', '--list')
    expect(code).toBe(0)
    expect(out).toMatch(/1 functions written more than once[\s\S]*most|largest/)
    expect((await node('packages/checks/run/lint.mjs', 'packages/sheet/src/model/most.ts'))[1]).not.toContain('largest')
  })
})

it('M06 picks real rule examples in a reproducible order independent of directory enumeration', async () => {
  const script =
    "import { sourceFiles } from './packages/checks/lint/source.mjs'; const paths = sourceFiles(); console.log(paths.length > 0 && paths.every((path, i) => !i || path > paths[i - 1]))"
  const result = await run(process.execPath, ['--input-type=module', '-e', script], { in: ourRepository })
  expect(result.code).toBe(0)
  expect(result.out.trim()).toBe('true')
})

it('M06 runs type-aware lint without requiring another JavaScript runtime on PATH', async () => {
  const env = {
    PATH: dirname(process.execPath) + ':/usr/bin:/bin',
    TMPDIR: process.env['TMPDIR'],
    GOMAXPROCS: '2',
    RAYON_NUM_THREADS: '2',
  }
  const result = await run(
    process.execPath,
    ['--no-env-file', '--no-install', 'packages/checks/run/lint.mjs', 'packages/checks/factory/runtime'],
    { in: ourRepository, env },
  )
  expect(result.out).toContain('lint: no problems')
  expect(result.code).toBe(0)
}, 120_000)
