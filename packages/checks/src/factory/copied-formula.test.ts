import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 retains chart and range failures when the test formula moves beyond the growing table [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/engines/copied-pivots.test.ts'
  const original = await must('git', ['show', '06b74bdf40739d9f46aa2b0f3bafeb164d176413:' + file], {
    in: ourRepository,
  })
  const revised = original.replaceAll('!D1', '!E1')
  expect(fingerprint(original)).toBe('e696eae29e4aae40fa1ac367c9c483d10c4f02cd5abb6d3ebbdea433576e224c')
  expect(fingerprint(revised)).toBe('4d6d242951cf56e78fd703bbdc946baec16698089227599aa8fd7928b204b60d')
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const entry = entries.find((row) => row.id === 'SH-01')
  if (entry === undefined) throw Error('Missing copied sheet claim')
  const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-06b74bdf-red.json'))
  expect(receipts).toHaveLength(2)
  const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
  expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
  for (const altered of [revised.replace('[41, 41, 61, 61]', '[41, 41, 41, 41]'), revised.replace('!E1', '!F1')]) {
    expect(altered).not.toBe(revised)
    const tests = entry.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(altered) } : t))
    await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
  }
})
