import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 preserves both control warnings while checking the corrected replay origin [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/decks/inactive-controls.test.ts'
  const original = await must('git', ['show', 'c6608a4b9db012ef4d8dec9bbe39f375e97f5646:' + file], {
    in: ourRepository,
  })
  const revised = original.replace(
    "accept(back.undo, undefined, {}, 'redo')",
    "accept(back.undo, undefined, {}, 'undo')",
  )
  expect(fingerprint(original)).toBe('3221813cb4c779fbefe9e60b75cfb1fe94c5b53e3182f099b10fe51a77d57ce9')
  expect(fingerprint(revised)).toBe('c9d3d3c4e28a7dc9decc37c137b4bb2b89500ec1514147168a953141d428aba9')
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const entry = entries.find((row) => row.id === 'SL-60')
  if (entry === undefined) throw Error('Missing evidence claim')
  const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-controls.json'))
  expect(receipts).toHaveLength(2)
  const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
  expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
  for (const receipt of receipts) {
    await expect(verifyProof(ourRepository, { ...entry, receipts: [receipt] })).rejects.toThrow()
  }
  const tests = entry.tests.map((t) =>
    t.file === file ? { ...t, digest: fingerprint(revised.replace('Private label', 'Different label')) } : t,
  )
  await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
})
