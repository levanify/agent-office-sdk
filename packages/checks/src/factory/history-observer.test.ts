import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 keeps the moved cell failure when undo and redo revisions are read from the saved file [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/server/cell-history.test.ts'
  const original = await must('git', ['show', '9d369e4e52b7f9437ff8af10a6a99ec83909de89:' + file], {
    in: ourRepository,
  })
  const revised = original
    .replace('    const redo =', '    const undone = numberIn(await boss.read(id))\n    const redo =')
    .replace('revision: numberIn(redo),', "id: idIn(redo, 'change'),\n        revision: numberIn(await boss.read(id)),")
    .replace('revision: numberIn(undo),', "id: idIn(undo, 'change'),\n        revision: undone,")
  expect(fingerprint(original)).toBe('739ad3ef5321a04ba8fd49c2c052af924b6db602d0fb58f07f65fbcc0f291b44')
  expect(fingerprint(revised)).toBe('23c71ad9f2d39d5b09f48461057bd4fe29774340af8bd3b4e638dca3ae732b91')
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const entry = entries.find((row) => row.id === 'SH-68')
  if (entry === undefined) throw Error('Missing cell history claim')
  const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-9d369e4e-red.json'))
  expect(receipts).toHaveLength(1)
  const [accepted] = await Promise.allSettled([verifyProof(ourRepository, { ...entry, receipts })])
  expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
  for (const altered of [
    revised.replace('[previous, original]', '[original]'),
    revised.replace('revision: undone', 'revision: 1'),
  ]) {
    expect(altered).not.toBe(revised)
    const tests = entry.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(altered) } : t))
    await expect(verifyProof(ourRepository, { ...entry, receipts, tests })).rejects.toThrow()
  }
})
