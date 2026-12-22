import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 checks the layer command against the unchanged insertion and link inventory [cap:WORK-G1]', async () => {
  const file = 'packages/pdf/src/file/atomic-edits.test.ts'
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const history = await must('git', ['show', 'eba0808ab95375c10c1309d0ec74d7b50f85c257:' + file], { in: ourRepository })
  const reviewed = history
    .replace(
      "import { openPdf, pdf } from '../public.ts'",
      "import { openPdf } from '../public.ts'\nimport { initialCommands } from './registered-commands.cases.ts'",
    )
    .replace(
      'expect(pdf.edits.map((one) => one.name).sort()).toEqual([bookmark.edit, link.edit])',
      "expect(initialCommands()).toEqual(['imageRotation', bookmark.edit, link.edit])",
    )
  const digest = '1a29104086b496560a395a21343b52ffa7f6f4565d7336d4ff8ba47f39843b04'
  expect(fingerprint(reviewed)).toBe('64ae73f5161db0ccb9e87bfda48e2db045bae084db458628ca95ea7a8af02985')
  const original = await must('git', ['show', '95458feb558300b30c1f2c202588e906e16b09be:' + fixture], {
    in: ourRepository,
  })
  expect(fingerprint(original)).toBe(digest)
  const added = original.replace("['insertPage']", "['insertPage', 'setPdfLink']")
  expect(
    await must('git', ['show', 'cf9839f1769034daac721d82ba47c738083d284d:' + fixture], { in: ourRepository }),
  ).toBe(added)
  const withLayers = added.replace("['insertPage', 'setPdfLink']", "['insertPage', 'setLayer', 'setPdfLink']")
  expect(fingerprint(withLayers)).toBe('b8e73ced33ef5a56f09f416bc4fa8d5322475251a80de02c76582cf8066f48f9')
  expect(
    await must('git', ['show', '94c6625b9fad3bef76288058746ecedc6ba9f3ad:' + fixture], { in: ourRepository }),
  ).toBe(withLayers)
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
    const [retained] = await Promise.allSettled([check(reviewed, digest)])
    expect(retained).toEqual({ status: 'fulfilled', value: undefined })
    const [expanded] = await Promise.allSettled([check(reviewed, fingerprint(added))])
    expect(expanded).toEqual({ status: 'fulfilled', value: undefined })
    await expect(check(reviewed, fingerprint(added.replace("'insertPage', ", '')))).rejects.toThrow()
    const [layer] = await Promise.allSettled([check(reviewed, fingerprint(withLayers))])
    expect(layer).toEqual({ status: 'fulfilled', value: undefined })
    await expect(check(reviewed, fingerprint(withLayers.replace("'setPdfLink'", "'setLayer'")))).rejects.toThrow()
    await expect(check(reviewed)).rejects.toThrow()
    await expect(check(reviewed, fingerprint('ignored insertion'))).rejects.toThrow()
    await expect(check(reviewed.replace('bookmark.edit, link.edit', 'link.edit'), digest)).rejects.toThrow()
    await expect(check(reviewed.replace('not_allowed', 'invalid'), digest)).rejects.toThrow()
  }
})
