import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { must } from '../../factory/closed/programs.ts'
import { ourRepository } from './small-repository.ts'

it('M04 accepts only the exact added PDF placement, stacking and page box registrations for prior batch failures [cap:WORK-G1]', async () => {
  const fixture = 'packages/pdf/src/file/registered-commands.cases.ts'
  const file = 'packages/pdf/src/file/atomic-edits.test.ts'
  const inventory = (build: string) => must('git', ['show', build + ':' + fixture], { in: ourRepository })
  const previous = await inventory('1b044b94dabed379820698b600c3c312186be194')
  const combined = await inventory('b4ca2708211bfd8f567c6ef1b43eca55ffea3dec')
  const additions = ['imageCrop', 'imageOrder', 'insertImage', 'pageBoxes', 'setImageBounds']
  expect(fingerprint(previous)).toBe('189528e358f99eda1f2d08ac735ca80f4ef5e3c20ece1ff5ae026deb90139212')
  const original = combined
    .split('\n')
    .filter((line) => !additions.some((word) => line === "      '" + word + "',"))
    .join('\n')
  expect(original).toBe(previous)
  expect(fingerprint(combined)).toBe('c997715e3537ebe9c0cf3ed5805566cc5a10231c3d8519a9d2485869bfa40fe3')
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
    expect(accepted.status).toBe('fulfilled')
    for (const change of [
      ...additions.map((name) => combined.replace("'" + name + "',", '')),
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
