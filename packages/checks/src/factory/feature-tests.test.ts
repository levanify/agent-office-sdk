import { expect, it } from 'vitest'
import { join } from 'node:path'
import { run } from '../../factory/closed/programs.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const runner = join(ourRepository, 'packages/checks/factory/runtime/tests.ts')
const listed = async (folder: string, ...args: readonly string[]) => {
  const { code, out } = await run(process.execPath, ['--no-env-file', '--no-install', runner, '--list', ...args], {
    in: folder,
  })
  return { code, files: out.trim().split('\n') }
}
const naming = (title: string): string =>
  `import { expect, it } from 'vitest'\nit('${title}', () => { expect(1).toBe(1) })\n`

it('M07 runs only the tests that name a feature, and refuses a feature that no test names', async () => {
  const repo = await SmallRepository.make(),
    one = 'packages/doc/src/model/one.test.ts',
    two = 'packages/doc/src/model/two.test.ts'
  try {
    await repo.put({ [one]: naming('W01 saves [cap:DO-01]'), [two]: naming('W01 saves [cap:DO-01] [cap:DO-012]') })
    expect(await listed(repo.folder, '--feature=DO-01')).toEqual({ code: 0, files: [one, two] })
    expect(await listed(repo.folder, '--feature=DO-012')).toEqual({ code: 0, files: [two] })
    expect(await listed(repo.folder, '--feature=DO-012', one)).toEqual({ code: 0, files: [one, two] })
    expect((await listed(repo.folder, '--feature=DO-02')).code).not.toBe(0)
  } finally {
    await repo.remove()
  }
})
