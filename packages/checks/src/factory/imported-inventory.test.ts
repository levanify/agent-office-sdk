import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 preserves all PDF page operations while adding exactly the two imported text commands [cap:WORK-G1]', async () => {
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const inventory = (build: string) => must('git', ['show', build + ':' + fixture], { in: ourRepository })
  const previous = await inventory('452bd0542166a4d2f58fe051a88074a51e01fe26')
  const imported = await inventory('5ce8a8ccc819d1ea64b76191188ad10d2c18af55')
  const combined = await inventory('1b044b94dabed379820698b600c3c312186be194')
  expect(fingerprint(previous)).toBe('10472496deee991d38c9249c7d4a2ea05e6b82dea38107e0fe526685439e43de')
  expect(fingerprint(imported)).toBe('693c478600b6686280490921cc273ace04d6fec9cf22f9c446185ed81f45f9c7')
  expect(combined).toBe(
    previous
      .replace("'deletePages',", "'deletePages',\n      'editText',")
      .replace("'movePages',", "'movePages',\n      'replaceText',"),
  )
  expect(combined).toBe(
    imported
      .replace("'editText',", "'deletePages',\n      'editText',")
      .replace("'insertPage',", "'insertPage',\n      'movePages',")
      .replace("'replaceText',", "'replaceText',\n      'rotatePages',"),
  )
  expect(fingerprint(combined)).toBe('189528e358f99eda1f2d08ac735ca80f4ef5e3c20ece1ff5ae026deb90139212')
})
it('M04 accepts only the reviewed page, text box and imported text fixture for both original PDF failures [cap:WORK-G1]', async () => {
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const file = 'packages/pdf/src/file/atomic-edits.test.ts'
  const inventory = (build: string) => must('git', ['show', build + ':' + fixture], { in: ourRepository })
  const combined = await inventory('1b044b94dabed379820698b600c3c312186be194')
  const reviewed = await readFile(join(ourRepository, file), 'utf8')
  expect(fingerprint(reviewed)).toBe('64ae73f5161db0ccb9e87bfda48e2db045bae084db458628ca95ea7a8af02985')
  const entries = z
    .array(record)
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  for (const id of ['CMD-PDF-SET-BOOKMARKS', 'CMD-PDF-SET-LINK-TARGET']) {
    const entry = entries.find((e) => e.id === id)
    if (entry === undefined) throw Error(id)
    const receipts = entry.receipts.filter((r) => r.report.path.endsWith('-atomic-eba0808a-red.json'))
    expect(receipts).toHaveLength(1)
    const check = (body: string, proof?: string) =>
      verifyProof(ourRepository, {
        ...entry,
        receipts,
        tests: entry.tests.map((test) => {
          if (test.file !== file) return test
          const helpers = (test.fixtures ?? []).filter((f) => f.path !== fixture)
          if (proof !== undefined) helpers.push({ path: fixture, digest: proof })
          return { ...test, digest: fingerprint(body), fixtures: helpers }
        }),
      })
    const [accepted] = await Promise.allSettled([check(reviewed, fingerprint(combined))])
    expect(accepted).toEqual({ status: 'fulfilled', value: undefined })
    for (const change of [
      combined.replace("'editText',", ''),
      combined.replace("'replaceText',", ''),
      combined.replace("'deletePages',", ''),
      combined.replace("'setTextBox',", "'unknown',"),
      combined.replace("'movePages',", "'movePages','extra',"),
    ]) {
      expect(change).not.toEqual(combined)
      await expect(check(reviewed, fingerprint(change))).rejects.toThrow()
    }
    await expect(check(reviewed.replace('not_allowed', 'invalid'), fingerprint(combined))).rejects.toThrow()
  }
})
