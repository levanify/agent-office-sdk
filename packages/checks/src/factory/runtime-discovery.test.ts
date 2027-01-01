import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts')
const invoke = (folder: string, ...args: readonly string[]) => run(process.execPath, [runner, ...args], { in: folder })
const body =
  "import { expect, it } from 'vitest'\nit('M04 isolated', () => { expect(process.env['OFFICE_LEAK']).toBeUndefined(); process.env['OFFICE_LEAK'] = 'changed' })\n"

it('M04 runs app tests and standalone case modules in isolation without loading environment files', async () => {
  const repo = await SmallRepository.make()
  try {
    await repo.put({
      '.env': 'OFFICE_LEAK=private',
      'app/src/sample.test.tsx': body,
      'packages/doc/src/model/one.cases.ts': body,
      'packages/checks/src/speed/example.test.ts': body,
    })
    const app = 'app/src/sample.test.tsx',
      cases = 'packages/doc/src/model/one.cases.ts'
    const listed = await invoke(repo.folder, '--list')
    expect(listed.code).toBe(0)
    expect(listed.out.trim().split('\n')).toEqual([
      app,
      cases,
      'packages/sheet/src/model/average.test.ts',
      'packages/sheet/src/model/largest.test.ts',
    ])
    expect((await invoke(repo.folder, '--list', '--speed')).out.trim()).toBe(
      'packages/checks/src/speed/example.test.ts',
    )
    const ran = await invoke(repo.folder, '--workers=1', app, cases)
    expect(ran.code).toBe(0)
    expect(ran.out).toContain('2 pass')
    expect((await invoke(repo.folder, '--workers=1', '--speed')).code).toBe(0)
  } finally {
    await repo.remove()
  }
})

it('M07 refuses excessive parallelism, a missing file, empty reports and stale results', async () => {
  const repo = await SmallRepository.make()
  try {
    const file = 'packages/doc/src/model/empty.test.ts',
      stale = join(repo.folder, 'stale.xml')
    await repo.put({ [file]: 'export const empty = 0', 'stale.xml': 'prior success' })
    for (const option of [
      '--workers=0',
      '--workers=1.5',
      '--workers=7',
      '--workers=NaN',
      '../sample.test.ts',
      '--only',
    ]) {
      expect((await invoke(repo.folder, option, 'packages/sheet/src/model/average.test.ts')).code).not.toBe(0)
    }
    expect((await invoke(repo.folder, '--report=' + stale, file)).code).not.toBe(0)
    await expect(readFile(stale)).rejects.toMatchObject({ code: 'ENOENT' })
  } finally {
    await repo.remove()
  }
})
