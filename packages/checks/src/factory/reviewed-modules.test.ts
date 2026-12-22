import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

it('M04 retains both exact selection failures across a reviewed change to a different pointer case [cap:WORK-G1]', async () => {
  const list = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const row = list.find((r) => r.id === 'SH-70')
  if (row === undefined) throw Error('Missing selection tests')
  const receipts = row.receipts.filter(({ report }) => /-(c001acf1|59b30ed4)-red.json$/.test(report.path))
  expect(receipts).toHaveLength(4)
  const claim = { ...row, receipts }
  const [result] = await Promise.allSettled([verifyProof(ourRepository, claim)])
  expect(result).toEqual({ status: 'fulfilled', value: undefined })
  for (const missing of receipts) {
    await expect(
      verifyProof(ourRepository, { ...claim, receipts: receipts.filter((r) => r !== missing) }),
    ).rejects.toThrow()
  }
  const tests = row.tests.map((t) =>
    t.file.endsWith('/protected-focus.test.ts') ? { ...t, digest: 'a'.repeat(64) } : t,
  )
  await expect(verifyProof(ourRepository, { ...claim, tests })).rejects.toThrow()
})
