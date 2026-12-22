import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 keeps both failures when only the list of invalid download requests gains a type [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/factory/download-wording.test.ts'
  const original = await must('git', ['show', '409a47983c37a6c4d87bf9664d8e600bd5efaac9:' + file], {
    in: ourRepository,
  })
  const revised = original
    .replace('for (const alteration of [', 'const alterations: readonly Partial<typeof download>[] = [')
    .replace(
      '  ])\n    expect(() => evolve([{ ...download, ...alteration',
      '  ]\n  for (const alteration of alterations)\n    expect(() => evolve([{ ...download, ...alteration',
    )
  expect(fingerprint(original)).toBe('90b6b5027b679e9236968061afbc152480881e1cd72d27e35cffe444b6441ba9')
  expect(fingerprint(revised)).toBe('d26534879d54deca7c2164fba89f8f59e67bf359caff89718a745cbaa4261cf3')
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const entry = entries.find((row) => row.id === 'WORK-G1')
  if (entry === undefined) throw Error('Missing evidence claim')
  const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-download-wording.json'))
  expect(receipts).toHaveLength(2)
  const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
  expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
  for (const receipt of receipts) {
    await expect(verifyProof(ourRepository, { ...entry, receipts: [receipt] })).rejects.toThrow()
  }
  const tests = entry.tests.map((t) =>
    t.file === file ? { ...t, digest: fingerprint(revised.replace('viewer', 'editor')) } : t,
  )
  await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
})
