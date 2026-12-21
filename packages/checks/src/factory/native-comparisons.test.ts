import { SmallRepository } from './small-repository.ts'
import { expect, it } from 'vitest'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'

const id = 'FN-BASE', kind = 'native', path = 'docs/coverage/evidence/observed.json'
const observation = { fixture: 'conversions', input: fingerprint('source'), saved: fingerprint('Excel save'), at: 'C1', operation: 'BASE(7,2)', expected: '111', actual: '111' }

it('M04 inspects every native result even when both receipt summaries agree', async () => {
  const repo = await SmallRepository.make()
  try {
    const build = await repo.commit({}, 'native probe')
    const compare = async (rows: readonly unknown[], owner = id, retained: readonly string[] = []) => {
      const body = JSON.stringify({ id: owner, build, rows })
      const summary = rows.length + ' matched'
      const report = JSON.stringify({ id, kind, build, run: 'reopen', fixture: 'conversions', expected: summary, actual: summary, client: 'Excel', scope: 'binary', provider: 'local', path, digest: fingerprint(body) })
      const receipt = 'docs/coverage/evidence/receipt.json'
      await repo.put({ [path]: body, [receipt]: report })
      await verifyProof(repo.folder, { id, stage: 'partial', sources: [], tests: [], receipts: [{ kind, report: { path: receipt, digest: fingerprint(report) } }] }, retained)
    }
    await compare([observation])
    await expect(compare([{ ...observation, actual: '110' }])).rejects.toMatchObject({ reason: 'value' })
    await expect(compare([{ ...observation, actual: 111 }])).rejects.toMatchObject({ reason: 'value' })
    await expect(compare([observation, observation])).rejects.toMatchObject({ reason: 'duplicate' })
    await expect(compare([observation], 'FN-DECIMAL')).rejects.toMatchObject({ reason: 'set' })
    await expect(compare([observation], id, [fingerprint('previous reference')])).rejects.toMatchObject({ reason: 'lost' })
    await expect(compare([{ ...observation, expected: '110', actual: '110' }])).rejects.toMatchObject({ reason: 'replay' })
    await expect(compare([{ ...observation, operation: 'BIN2OCT(1)', expected: '1', actual: '1' }])).rejects.toMatchObject({ reason: 'operation' })
    await expect(compare([])).rejects.toThrow()
  } finally {
    await repo.remove()
  }
})
