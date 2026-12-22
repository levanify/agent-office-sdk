import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 binds the protected cell reload and bare address to distinct assertions while keeping the original failures [cap:WORK-G1]', async () => {
  const file = 'packages/checks/src/beside-chat/protected-focus.test.ts'
  const original = await must('git', ['show', '59b30ed4c21e636b06c8b718523e0c81b9e960c8:' + file], {
    in: ourRepository,
  })
  const revised = original.replace(
    "    await page.reload()\n    await page.getByRole('grid').waitFor()",
    [
      "    await until(async () => new URL(page.url()).searchParams.get('place'), 'Sheet1!H600000')",
      '    await page.reload()',
      "    await page.getByRole('grid').waitFor()",
      "    expect(await address.inputValue()).toBe('H600000')",
      "    await page.goto(site.address + '/files/' + id)",
      "    await page.getByRole('grid').waitFor()",
    ].join('\n'),
  )
  expect(await readFile(join(ourRepository, file), 'utf8')).toBe(revised)
  const rows = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const row = rows.find((r) => r.id === 'SH-70')
  if (row === undefined) throw Error('Missing SH-70')
  const receipts = row.receipts.filter((r) => /-(c001acf1|59b30ed4)-red.json$/.test(r.report.path))
  const [result] = await Promise.allSettled([verifyProof(ourRepository, { ...row, receipts })])
  expect(result).toEqual({ status: 'fulfilled', value: undefined })
  for (const wrong of [original, revised.replace("toBe('B3')", "toBe('D1')")]) {
    const tests = row.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(wrong) } : t))
    await expect(verifyProof(ourRepository, { ...row, tests, receipts })).rejects.toThrow()
  }
})
