import { cp, mkdir, mkdtemp, realpath, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { vi } from 'vitest'
import { must } from '../../factory/closed/programs.ts'

vi.setConfig({ hookTimeout: 300_000, testTimeout: 300_000 })
export const ourRepository = fileURLToPath(new URL('../../../../', import.meta.url))
type Files = Readonly<Record<string, string | undefined>>
const lint = `import { globSync, readFileSync } from 'node:fs'
import { forbidden } from '../lint/rules.mjs'
const only = process.argv.slice(2), files = globSync('packages/*/src/**/*.ts').filter((f) => only.length === 0 || only.includes(f)).sort()
const found = files.flatMap((f) => forbidden.filter((word) => readFileSync(f, 'utf8').includes(word)).map((word) => f + ':1 [forbidden] ' + word))
console.log(found.join('\\n'))
process.exitCode = found.length > 0 ? 1 : 0
`
const types = `import { spawnSync } from 'node:child_process'
process.exitCode = spawnSync(process.execPath, ['node_modules/typescript/bin/tsc', '-p', 'tsconfig.json', '--pretty', 'false'], { stdio: 'inherit' }).status ?? 1
`
export const smallFiles: Readonly<Record<string, string>> = {
  'package.json': '{ "name": "small", "type": "module" }\n', '.gitignore': '.env\nnode_modules/\n.local/\n', 'exceptions.json': '[]\n',
  'tsconfig.json': '{ "compilerOptions": { "strict": true, "target": "es2025", "module": "esnext", "moduleResolution": "bundler", "allowImportingTsExtensions": true, "noEmit": true, "skipLibCheck": true, "types": [] }, "include": ["packages/sheet/src", "packages/doc/src"] }\n',
  'vitest.config.ts': "import { defineConfig } from 'vitest/config'\nexport default defineConfig({ test: { include: ['packages/*/src/**/*.test.ts'], pool: 'threads', maxWorkers: 2 } })\n",
  'packages/checks/run/types.mjs': types, 'packages/checks/run/lint.mjs': lint, 'packages/checks/lint/rules.mjs': "export const forbidden = ['toLocaleUpperCase']\n",
  'packages/checks/run/models.mjs': "import { readFileSync } from 'node:fs'\nprocess.exitCode = readFileSync('test-files/model.txt', 'utf8') === 'a licensed model' ? 0 : 1\n", 'packages/checks/run/round-trip.mjs': '\n',
  'docs/specs.md': '# Specs\n\nAn average leaves empty cells out.\n', 'packages/server/src/access/roles.ts': "export const mayOpen = (role: string): boolean => role !== 'nobody'\n",
  'packages/sheet/src/model/cells.ts': 'export type Cell = number | null\nexport const filled = (cells: readonly Cell[]): readonly number[] => cells.filter((cell) => cell !== null)\n',
  'packages/sheet/src/model/average.ts': "import type { Cell } from './cells.ts'\n\nexport const average = (cells: readonly Cell[]): number => cells.reduce<number>((sum, cell) => sum + (cell ?? 0), 0) / cells.length\n",
  'packages/sheet/src/model/average.test.ts': "import { expect, it } from 'vitest'\nimport { average } from './average.ts'\n\nit('N05 works out an average', () => {\n  expect(average([1, 2, 3])).toBe(2)\n})\n",
  'packages/sheet/src/model/largest.ts': "import { filled, type Cell } from './cells.ts'\n\nexport const largest = (cells: readonly Cell[]): number => Math.max(...filled(cells))\n",
  'packages/sheet/src/model/largest.test.ts': "import { expect, it } from 'vitest'\nimport { largest } from './largest.ts'\n\nit('N05 finds the largest, also beside empty cells', () => {\n  expect(largest([-3, null, -1])).toBe(-1)\n})\n",
  'packages/doc/src/model/words.ts': "export const words = (text: string): number => text.split(' ').length\n",
}
async function put(folder: string, files: Files): Promise<void> {
  for (const [path, text] of Object.entries(files)) {
    const at = join(folder, path)
    if (text === undefined) { await rm(at); continue }
    await mkdir(dirname(at), { recursive: true })
    await writeFile(at, text)
  }
}
export class SmallRepository {
  readonly folder: string
  readonly #git = (...args: readonly string[]): Promise<string> => must('git', ['-c', 'user.name=t', '-c', 'user.email=t@localhost', '-c', 'commit.gpgsign=false', ...args], { in: this.folder })
  private constructor(folder: string) { this.folder = folder }
  static async make(): Promise<SmallRepository> {
    const made = new SmallRepository(await realpath(await mkdtemp(join(tmpdir(), 'small-repository-'))))
    await cp(join(ourRepository, 'pnpm-lock.yaml'), join(made.folder, 'pnpm-lock.yaml'))
    await symlink(join(ourRepository, 'node_modules'), join(made.folder, 'node_modules'))
    await writeFile(join(made.folder, '.git-exclude'), 'node_modules\n.git-exclude\n')
    await put(made.folder, smallFiles)
    await made.#git('init', '--quiet', '--initial-branch=main')
    await made.#git('config', 'core.excludesFile', join(made.folder, '.git-exclude'))
    await made.commit({}, 'start')
    return made
  }
  async put(files: Files): Promise<void> { await put(this.folder, files) }
  async commit(files: Files, words: string): Promise<string> { await this.put(files); await this.#git('add', '-A'); await this.#git('commit', '--quiet', '--allow-empty', '-m', words); return (await this.#git('rev-parse', 'HEAD')).trim() }
  async change(files: Files): Promise<string> {
    const start = (await this.#git('rev-parse', 'HEAD')).trim(), changed = await this.commit(files, 'a change')
    await this.#git('reset', '--quiet', '--hard', start)
    return changed
  }
  remove(): Promise<void> { return rm(this.folder, { recursive: true, force: true }) }
}
