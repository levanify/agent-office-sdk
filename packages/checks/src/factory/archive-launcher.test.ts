import { cp, mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('C09 rejects missing guide dependencies before accessing archives or executing consumer code', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'archive-launcher-'))
  try {
    await mkdir(join(folder, 'packaging'))
    await mkdir(join(folder, 'docs/guide'), { recursive: true })
    await mkdir(join(folder, 'packages/checks'), { recursive: true })
    await cp(join(ourRepository, 'packaging/workbook-consumer.mjs'), join(folder, 'packaging/workbook-consumer.mjs'))
    await cp(
      join(ourRepository, 'packages/checks/factory/customer'),
      join(folder, 'packages/checks/factory/customer'),
      { recursive: true },
    )
    await symlink(join(ourRepository, 'packages/checks/node_modules'), join(folder, 'packages/checks/node_modules'))
    await writeFile(
      join(folder, 'docs/guide/put-it-in-your-app.md'),
      [
        'Save this as `package.json`:',
        '',
        '```json',
        '{"dependencies":{"react":"19"}}',
        '```',
        '',
        'Save this as `tsconfig.json`:',
        '',
        '```json',
        '{}',
        '```',
      ].join('\n'),
    )
    const result = await run(process.execPath, ['--no-install', '--no-env-file', 'packaging/workbook-consumer.mjs'], {
      in: folder,
    })
    expect(result.code).toBe(1)
    expect(result.out).toContain('Invalid guide package.json')
    expect(result.out).not.toContain('ENOENT')
  } finally {
    await rm(folder, { recursive: true, force: true })
  }
})
