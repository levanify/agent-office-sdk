import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { ProofHistory } from '../../factory/expanded/history.ts'
import { SmallRepository } from './small-repository.ts'

const id = 'CMD-SPREADSHEET-SAMPLE'
const file = 'packages/sheet/src/model/example.test.ts'
const source = 'packages/sheet/src/model/cells.ts'
const path = 'docs/coverage/commands/' + id + '.json'
const command = JSON.stringify({ id, family: 'Command', parents: ['ACTION-EDIT', 'SH-71'] })
const title = 'M04 confirms a spreadsheet example [cap:CMD-SPREADSHEET-SAMPLE]'

async function verify(prior: string | undefined, pinned: boolean) {
  const repo = await SmallRepository.make()
  try {
    await repo.commit(
      {
        'docs/coverage/specifications.json': '[{"id":"ACTION-EDIT"}]',
        ...(prior === undefined ? {} : { [path]: prior }),
      },
      'specify',
    )
    const build = await repo.commit({ [file]: title }, 'red')
    await repo.commit({ [source]: 'changed', [path]: command }, 'implementation')
    const pins = new Map<string, string>()
    if (pinned) pins.set(id, fingerprint(command))
    const history = new ProofHistory(pins)
    history.build(build)
    history.red(build, { id, file, title, digest: fingerprint(title), paths: [source], report: 'failure' })
    await history.verify(repo.folder, (entry) => entry === source)
    return 'accepted'
  } catch (error) {
    if (error instanceof Error && error.message === id + ' specification missing before red commit') return 'missing'
    throw error
  } finally {
    await repo.remove()
  }
}

it('M04 accepts a pinned edit specification already present before the first failure [cap:WORK-G1]', async () => {
  expect(await verify(command, true)).toBe('accepted')
})
it('M04 refuses a late, rewritten or unregistered edit specification [cap:WORK-G1]', async () => {
  expect(await verify(undefined, true)).toBe('missing')
  expect(await verify(command + ' ', true)).toBe('missing')
  expect(await verify(command, false)).toBe('missing')
})
