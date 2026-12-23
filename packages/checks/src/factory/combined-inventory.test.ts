import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 binds the original PDF batch failures to the reviewed page and text commands [cap:WORK-G1]', async () => {
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const inventory = (build: string) => must('git', ['show', build + ':' + fixture], { in: ourRepository })
  const layers = await inventory('94c6625b9fad3bef76288058746ecedc6ba9f3ad')
  const pages = await inventory('7ca0c3badec3d878d67f711ea3016d7c3ff8ebf0')
  const text = await inventory('2ad64381dff5f68b48cd7fcb796a86151d133dff')
  const combined = await inventory('452bd0542166a4d2f58fe051a88074a51e01fe26')
  expect(fingerprint(layers)).toBe('b8e73ced33ef5a56f09f416bc4fa8d5322475251a80de02c76582cf8066f48f9')
  const formatted = layers
    .replace(
      'if (JSON.stringify(extra) !== JSON.stringify(',
      'if (\n    JSON.stringify(extra) !==\n    JSON.stringify(',
    )
    .replace(']))\n    throw', '])\n  )\n    throw')
  const old = "['insertPage', 'setLayer', 'setPdfLink']"
  expect(pages).toBe(
    formatted.replace(old, "['deletePages', 'insertPage', 'movePages', 'rotatePages', 'setLayer', 'setPdfLink']"),
  )
  expect(text).toBe(
    formatted.replace(old, "['insertPage', 'setLayer', 'setPdfLink', 'setTextBounds', 'setTextBox', 'setTextStyle']"),
  )
  const extra = (body: string) =>
    [...body.slice(body.indexOf('JSON.stringify(['), body.indexOf('throw Error')).matchAll(/'([a-zA-Z]+)'/g)].map((m) =>
      m[0].slice(1, -1),
    )
  expect(extra(combined)).toEqual(
    [...new Set([...extra(pages), ...extra(text)])].sort((a, b) => (a < b ? -1 : a > b ? 1 : 0)),
  )
  expect(fingerprint(combined)).toBe('10472496deee991d38c9249c7d4a2ea05e6b82dea38107e0fe526685439e43de')
})
it('M04 accepts only the exact combined page and text fixture for both original PDF failures [cap:WORK-G1]', async () => {
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const file = 'packages/pdf/src/file/atomic-edits.test.ts'
  const inventory = (build: string) => must('git', ['show', build + ':' + fixture], { in: ourRepository })
  const combined = await inventory('452bd0542166a4d2f58fe051a88074a51e01fe26')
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
