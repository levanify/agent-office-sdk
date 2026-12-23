import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { record } from '../../factory/expanded/assess.ts'
import { original } from '../../factory/expanded/catalog.ts'
import { corrections, readCorrections } from '../../factory/expanded/corrected.ts'
import { lostCoverage, retainedFailures } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

const name = 'corrected-failures.json'
const decided = async () => {
  const text = await original(ourRepository, name),
    kept = retainedFailures.parse(JSON.parse(await original(ourRepository, 'first-failures.json')))
  const claims = record
    .array()
    .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')))
  const decision = readCorrections(text)
  return { text, kept, claims, decision, files: new Map([[decision.file, decision.test]]) }
}

it('M04 replaces exactly the two first failures of facing pages that Word 16.118 corrected, and names them [cap:WORK-G1]', async () => {
  const { kept, claims, decision, files } = await decided()
  const { errors, remaining, replaced } = corrections(decision, { kept, claims, files })
  expect(errors).toEqual([])
  expect(replaced.map(({ id, path }) => [id, path])).toEqual([
    ['DO-18', 'docs/coverage/evidence/do-18-red.json'],
    ['DO-18', 'docs/coverage/evidence/do-18-42d606e1-red.json'],
  ])
  expect(kept.filter((one) => !remaining.includes(one)).map(({ path }) => path)).toEqual(
    replaced.map(({ path }) => path),
  )
  expect(lostCoverage([], claims, remaining)).toEqual([])
  expect(lostCoverage([], claims, kept)).toHaveLength(2)
})

it('M04 refuses a third corrected failure, one failure alone and any other claim or test [cap:WORK-G1]', async () => {
  const { text, kept } = await decided(),
    list = z.looseObject({ failures: z.tuple([z.unknown(), z.unknown()]) }).parse(JSON.parse(text)),
    other = kept.find(({ id }) => id === 'WORK-H4')
  if (other === undefined) throw new Error('No other failure to plant')
  const [first, second] = list.failures
  for (const planted of [
    { ...list, failures: [first, second, first] },
    { ...list, failures: [first, second, { path: other.path, digest: other.digest }] },
    { ...list, failures: [first, { path: other.path, digest: other.digest }] },
    { ...list, failures: [first] },
    { ...list, failures: [first, first] },
    { ...list, id: 'WORK-H4' },
    { ...list, file: 'packages/checks/src/server/packing-a-copy.test.ts' },
    { ...list, reason: ' ' },
  ])
    expect(() => readCorrections(JSON.stringify(planted))).toThrow()
})

it('M04 refuses a correction whose test changed again, whose new failure is gone or whose old failure still counts as proof [cap:WORK-G1]', async () => {
  const { kept, claims, decision, files } = await decided()
  const errorsOf = (seen: Partial<Parameters<typeof corrections>[1]>) =>
    corrections(decision, { kept, claims, files, ...seen }).errors.join('\n')
  expect(errorsOf({ files: new Map([[decision.file, '0'.repeat(64)]]) })).toContain('changed after its correction')
  const changed = (receipts: (all: (typeof claims)[number]['receipts']) => (typeof claims)[number]['receipts']) =>
    claims.map((claim) => (claim.id === 'DO-18' ? { ...claim, receipts: receipts(claim.receipts) } : claim))
  expect(
    errorsOf({ claims: changed((all) => all.filter(({ report }) => report.path !== decision.now.path)) }),
  ).toContain('needs the failure of its corrected test')
  const old = decision.failures[0]
  expect(errorsOf({ claims: changed((all) => [...all, { kind: 'red', report: { ...old } }]) })).toContain(
    'replaced and cannot count as proof',
  )
  expect(errorsOf({ kept: kept.filter(({ path }) => path !== old.path) })).toContain(
    'is not a failure that main recorded',
  )
})
