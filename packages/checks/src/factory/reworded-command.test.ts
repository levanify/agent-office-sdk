import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { ProofHistory } from '../../factory/expanded/history.ts'
import { reviewTest } from '../../factory/expanded/proof.ts'
import { SmallRepository } from './small-repository.ts'

const id = 'CMD-DOCUMENT-SAMPLE',
  file = 'packages/doc/src/model/example.test.ts',
  source = 'packages/sheet/src/model/cells.ts',
  path = 'docs/coverage/commands/' + id + '.json',
  title = 'M04 names a paragraph [cap:CMD-DOCUMENT-SAMPLE]'
const schema = (letter: string): string => 'editor v1 {"at":"paragraph 1"} under schema ' + letter.repeat(64)
const contract = {
  id,
  family: 'Command',
  parents: ['ACTION-EDIT', 'DO-48'],
  purpose: 'Name a paragraph.',
  inputs: schema('a'),
  outputs: 'Check refusals deleted',
}
const now = JSON.stringify(contract)

async function verify(prior: string, reviewed: readonly string[]): Promise<string> {
  const repo = await SmallRepository.make()
  try {
    const specified = { 'docs/coverage/specifications.json': '[{"id":"ACTION-EDIT"}]', [path]: prior }
    await repo.commit(specified, 'specify')
    const build = await repo.commit({ [file]: title }, 'red')
    await repo.commit({ [source]: 'changed', [path]: now }, 'implementation')
    const history = new ProofHistory(new Map([[id, fingerprint(now)]]), new Map([[id, reviewed]]))
    history.build(build)
    history.red(build, { id, file, title, digest: fingerprint(title), paths: [source], report: 'failure' })
    await history.verify(repo.folder, (entry) => entry === source)
    return 'accepted'
  } catch (error) {
    return error instanceof Error ? error.message : 'unknown'
  } finally {
    await repo.remove()
  }
}

it('M04 accepts a first failure under a reviewed earlier wording of the same command contract [cap:WORK-G1]', async () => {
  const wording = JSON.stringify({ ...contract, purpose: 'Add a name at a paragraph or range.', inputs: schema('b') })
  expect(await verify(wording, [fingerprint(wording)])).toBe('accepted')
  expect(await verify(wording, [])).toContain('specification missing')
  expect(reviewTest('packages/checks/src/factory/reworded-command.test.ts')).toBe(true)
})

it('M04 refuses an earlier command contract that promised something else, even when it is listed [cap:WORK-G1]', async () => {
  const listed = (prior: string) => verify(prior, [fingerprint(prior)])
  expect(await listed(JSON.stringify({ ...contract, purpose: 'Name a range.' }))).toBe('accepted')
  for (const change of [
    { outputs: 'Check refusals invalid' },
    { parents: ['ACTION-EDIT'] },
    { inputs: schema('a').replace('v1', 'v2') },
    { inputs: schema('a').replace('editor', 'viewer') },
  ])
    expect(await listed(JSON.stringify({ ...contract, ...change }))).toContain('specification missing')
})
