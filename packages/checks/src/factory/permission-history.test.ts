import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 checks the exact SH-71 formula fixture correction without substituting it for either first failure [cap:WORK-G1]', async () => {
  const file = 'packages/sheet/src/changing/principal-gate.test.ts'
  const show = (rev: string) => must('git', ['show', rev + ':' + file], { in: ourRepository })
  const before = await show('0075ae686a76f6ca34b4704a3e06741a9ea68af1')
  const after = await show('e6363ec32c94fdc2f67b0cab9f6a6d2d8513d143')
  expect(after).toBe(
    before.replace(
      "  const bytes = start()\n  const check: Policy = (_reader, change, subject) =>\n    change.kind === 'settled'",
      "  const bytes = calculated(writtenWorkbook({ sheets: { Plan: { A1: '=B1*2', B1: 3 } } }))\n  const check: Policy = (_reader, change, subject) =>\n    change.kind === 'settled'",
    ),
  )
  const rows = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const row = rows.find((r) => r.id === 'SH-71')
  if (row === undefined) throw Error('Missing protected range evidence')
  const receipts = row.receipts.filter((r) => /-(0075ae68|e6363ec3)-red.json$/.test(r.report.path))
  expect(receipts).toHaveLength(5)
  const verify = () => verifyProof(ourRepository, { ...row, receipts })
  const [result] = await Promise.allSettled([verify()])
  expect(result).toEqual({ status: 'fulfilled', value: undefined })
  for (const missing of receipts)
    await expect(
      verifyProof(ourRepository, { ...row, receipts: receipts.filter((r) => r !== missing) }),
    ).rejects.toThrow()
  const tests = row.tests.map((t) =>
    t.file === file ? { ...t, digest: fingerprint(after.replace('not_allowed', 'deleted')) } : t,
  )
  await expect(verifyProof(ourRepository, { ...row, receipts, tests })).rejects.toThrow()
})
