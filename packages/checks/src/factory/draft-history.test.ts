import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

it('M04 preserves original draft failures and counts only assertions after repairing the undo fixture [cap:WORK-G1]', async () => {
  const rows = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  for (const id of ['SH-71', 'CMD-SPREADSHEET-RANGE-POLICY']) {
    const row = rows.find((r) => r.id === id)
    if (row === undefined) throw Error('Missing ' + id)
    const receipts = row.receipts.filter((r) => /-(83b691f8|cf8de6a1|4a6a09fa)-red.json$/.test(r.report.path))
    expect(receipts).toHaveLength(11)
    const [result] = await Promise.allSettled([verifyProof(ourRepository, { ...row, receipts })])
    expect(result).toEqual({ status: 'fulfilled', value: undefined })
    for (const missing of receipts) {
      const others = receipts.filter((r) => r !== missing)
      await expect(verifyProof(ourRepository, { ...row, receipts: others })).rejects.toThrow()
      await expect(verifyProof(ourRepository, { ...row, receipts: [...receipts, missing] })).rejects.toThrow()
    }
    for (const suffix of ['range-policy-draft.test.ts', 'range-policy-calculation.test.ts']) {
      const tests = row.tests.map((t) =>
        t.file.endsWith(suffix) ? { ...t, digest: fingerprint('changed fixture') } : t,
      )
      await expect(verifyProof(ourRepository, { ...row, receipts, tests })).rejects.toThrow()
    }
  }
})
