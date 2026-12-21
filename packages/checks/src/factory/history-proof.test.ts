import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { SmallRepository } from './small-repository.ts'

const id = 'SH-42', title = 'N05 works out a new case [cap:SH-42]', kind = 'red'
const file = 'packages/sheet/src/model/example.test.ts', source = 'packages/sheet/src/model/cells.ts'
const path = 'docs/coverage/evidence/first.json', specs = 'docs/coverage/specifications.json'
const text = "it('" + title + "', () => expect(value).toBe(2))\n"
const test = { file, title, digest: fingerprint(text), covers: ['behavior'] } as const
async function check(repo: SmallRepository, build: string, claimId = id) {
  const report = JSON.stringify({ id: claimId, build, file, title, kind, run: 'local', fixture: 'cells', expected: 'expected 1 to be 2', actual: 'AssertionError: expected 1 to be 2' })
  await repo.put({ [path]: report })
  const proofs = { kind, report: { path, digest: fingerprint(report) } }
  await verifyProof(repo.folder, { id: claimId, stage: 'partial', sources: [{ path: source, digest: fingerprint('next') }], tests: [test], receipts: [proofs] })
}

it('M04 rejects a parent reference without a prior specification for the tested capability', async () => {
  const repo = await SmallRepository.make()
  try {
    await repo.commit({ [specs]: JSON.stringify([{ id: 'CHILD', parents: [id] }]) }, 'only the child')
    const build = await repo.commit({ [file]: text }, 'failure')
    await repo.commit({ [source]: 'next' }, 'implementation')
    await expect(check(repo, build)).rejects.toMatchObject({ reason: 'specification' })
  } finally { await repo.remove() }
})

it('M04 checks the first parent and refreshes source history across audits, even for the same build', async () => {
  const repo = await SmallRepository.make()
  try {
    await repo.commit({ [specs]: JSON.stringify([{ id }]) }, 'specify')
    const branch = await repo.change({ [file]: text, other: 'elsewhere' }, 'elsewhere')
    const build = await repo.commit({ [file]: text }, 'failure')
    await expect(check(repo, build)).rejects.toThrow()
    await repo.commit({ [source]: 'next' }, 'implementation')
    await check(repo, build)
    await expect(check(repo, branch)).rejects.toThrow()
    const repeated = await repo.commit({ [file]: text }, 'already there')
    await repo.commit({ [source]: 'last' }, 'another change')
    await expect(check(repo, repeated)).rejects.toThrow()
    const mixed = await repo.commit({ [file]: text, [source]: 'mixed' }, 'mixed')
    await repo.commit({ [source]: 'after' }, 'after')
    await expect(check(repo, mixed)).rejects.toThrow()
  } finally { await repo.remove() }
})
