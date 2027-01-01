import { cp, mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M06 bounds the source batch and still reports cross-file mutability and early syntax violations', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'office-lint-batches-'))
  try {
    for (const part of [
      'packages/checks/lint',
      'packages/checks/run/lint.mjs',
      '.oxlintrc.json',
      'package.json',
      'tsconfig.base.json',
      'tsconfig.json',
    ]) {
      await cp(join(ourRepository, part), join(folder, part), { recursive: true })
    }
    await symlink(join(ourRepository, 'node_modules'), join(folder, 'node_modules'))
    for (const part of ['app', 'plugin', 'packages/sheet/src/model'])
      await mkdir(join(folder, part), { recursive: true })
    await writeFile(join(folder, 'exceptions.json'), '[]')
    const model = join(folder, 'packages/sheet/src/model')
    await writeFile(join(model, 'first.ts'), '// forbidden\nexport const make = () => new Map<string, number>()\n')
    for (let n = 0; n < 127; n++)
      await writeFile(join(model, 'middle-' + String(n) + '.ts'), 'export const value = 1\n')
    await writeFile(join(model, 'tail.ts'), "import { make } from './first.ts'\nexport const cache = make()\n")
    const result = await run(process.execPath, ['packages/checks/run/lint.mjs'], {
      in: folder,
      env: { ...process.env, OFFICE_CHECK_PROFILE: '1' },
    })
    expect(result.code).toBe(1)
    expect(result.out).toContain('first.ts:1 [no-comments]')
    expect(result.out).toContain('tail.ts:2 [no-shared-state]')
    const counts = [...result.out.matchAll(/^lint batch (\d+) files rss [1-9]\d*$/gm)].map((hit) => Number(hit[1]))
    expect(counts).toEqual([128, 1])
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
}, 60_000)
