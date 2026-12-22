import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 preserves both atomic PDF failures when only the exact command inventory expands [cap:WORK-G1]', async () => {
  const file = 'packages/pdf/src/file/atomic-edits.test.ts'
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const before = await must('git', ['show', 'eba0808ab95375c10c1309d0ec74d7b50f85c257:' + file], { in: ourRepository })
  const after = before.replace(
    'toEqual([bookmark.edit, link.edit])',
    "toEqual(['imageRotation', bookmark.edit, link.edit])",
  )
  expect(after).not.toBe(before)
  for (const id of ['CMD-PDF-SET-BOOKMARKS', 'CMD-PDF-SET-LINK-TARGET']) {
    const entry = entries.find((item) => item.id === id)
    if (entry === undefined) throw Error(id)
    const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-atomic-eba0808a-red.json'))
    expect(receipts).toHaveLength(1)
    const check = (text: string) =>
      verifyProof(ourRepository, {
        ...entry,
        receipts,
        tests: entry.tests.map((t) => (t.file === file ? { ...t, digest: fingerprint(text) } : t)),
      })
    await check(before)
    const [reviewed] = await Promise.allSettled([check(after)])
    expect(reviewed).toEqual({ status: 'fulfilled', value: undefined })
    await expect(check(after.replace('bookmark.edit, link.edit', 'bookmark.edit'))).rejects.toThrow()
    await expect(check(after.replace('not_allowed', 'invalid'))).rejects.toThrow()
  }
})
