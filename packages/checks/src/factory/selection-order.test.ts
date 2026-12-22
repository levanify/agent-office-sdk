import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 preserves the erased citation failure through a single ordering change for generated comment IDs [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/server/deleted-selection.test.ts'
  const original = await must('git', ['show', '15f1be68b62a6eeeb533a416530b5f501da8f514:' + file], {
    in: ourRepository,
  })
  const revised = original.replace(
    '      )\n    const [root]',
    '      ).toSorted((a, b) => a.text.localeCompare(b.text))\n    const [root]',
  )
  expect(fingerprint(original)).toBe('4c7f53643e51901660204ee447548888bea8c878d4c8a85991dc3f787b715c20')
  expect(fingerprint(revised)).toBe('03ec052ed84fc45e83af4defb3891ed8643a9a36c7d46687144e9d6f13d0544c')
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const entry = entries.find((row) => row.id === 'DO-58')
  if (entry === undefined) throw Error('Missing document selection claim')
  const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-15f1be68-red.json'))
  expect(receipts).toHaveLength(1)
  const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
  expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
  for (const altered of [revised.replace('A place that was deleted', 'Unknown'), revised.replace('.replyTo', '.id')]) {
    const tests = entry.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(altered) } : t))
    await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
  }
})
