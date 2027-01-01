import { Schema } from 'effect'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { record } from '../../factory/expanded/assess.ts'
import { lostCoverage } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

it('M04 rejects the round 16 loss of the unanswered SDK undo failure despite a retained browser failure', async () => {
  const claims = Schema.decodeUnknownSync(Schema.Array(record))(
    JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')),
  )
  const claim = claims.find((item) => item.id === 'ACTION-UNDO')
  if (claim === undefined) throw new Error('Missing ACTION-UNDO')
  const receipt = claim.receipts.find((item) => item.report.path.includes('ce8fabc7'))
  expect(receipt).toBeDefined()
  if (receipt === undefined) throw new Error('Missing SDK failure')
  const kept = [{ id: claim.id, ...receipt.report }]
  expect(lostCoverage([], [claim], kept)).toEqual([])
  const previous = { ...claim, receipts: claim.receipts.filter((item) => !item.report.path.includes('ce8fabc7')) }
  expect(previous.receipts.some((item) => item.kind === 'red')).toBe(true)
  for (const receipts of [
    previous.receipts,
    [{ ...receipt, report: { ...receipt.report, digest: '0'.repeat(64) } }],
    [{ ...receipt, kind: 'integration' } as const],
  ]) {
    const errors = lostCoverage([], [{ ...claim, receipts }], kept)
    expect(errors).toHaveLength(1)
    expect(errors[0]).toContain(claim.id)
    expect(errors[0]).toContain(receipt.report.path)
  }
})
