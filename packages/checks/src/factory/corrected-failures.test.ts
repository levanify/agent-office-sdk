import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { record } from '../../factory/expanded/assess.ts'
import { original } from '../../factory/expanded/catalog.ts'
import { corrections, readCorrections } from '../../factory/expanded/corrected.ts'
import { isOut, movedOutAt } from '../../factory/expanded/moved-out.ts'
import { lostCoverage, retainedFailures } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

const name = 'corrected-failures.json',
  planted = giving({ failures: Schema.Array(Schema.Unknown) })
const decided = async () => {
  const text = await original(ourRepository, name),
    out = await movedOutAt(ourRepository),
    kept = Schema.decodeUnknownSync(retainedFailures)(
      JSON.parse(await original(ourRepository, 'first-failures.json')),
    ).filter(({ id, path }) => !isOut(out, id) && !out.failures.includes(path))
  const claims = Schema.decodeUnknownSync(Schema.Array(record))(
    JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')),
  )
  const decision = readCorrections(text)
  return { text, kept, claims, decision, files: new Map(decision.map(({ file, test }) => [file, test] as const)) }
}

it('M04 replaces exactly the two first failures of facing pages, the one of clustered spacing and the three of the archives, and names them [cap:WORK-G1]', async () => {
  const { kept, claims, decision, files } = await decided()
  const { errors, remaining, replaced } = corrections(decision, { kept, claims, files })
  expect(errors).toEqual([])
  expect(replaced.map(({ id, path }) => [id, path])).toEqual([
    ['DO-18', 'docs/coverage/evidence/do-18-red.json'],
    ['DO-18', 'docs/coverage/evidence/do-18-42d606e1-red.json'],
    ['TC03', 'docs/coverage/evidence/tc03-e592d3dd-red.json'],
    ['WORK-H4', 'docs/coverage/evidence/work-h4-f60e55c7-bun-archives-red.json'],
    ['WORK-H4', 'docs/coverage/evidence/work-h4-19ac7afb-bundle-red.json'],
    ['WORK-H4', 'docs/coverage/evidence/work-h4-834ce5c5-red.json'],
  ])
  expect(new Set(kept.filter((one) => !remaining.includes(one)).map(({ path }) => path))).toEqual(
    new Set(replaced.map(({ path }) => path)),
  )
  expect(lostCoverage([], claims, remaining)).toEqual([])
  expect(lostCoverage([], claims, kept)).toHaveLength(6)
})

it('M04 refuses a fourth corrected feature, another failure and any other claim or test [cap:WORK-G1]', async () => {
  const { text, kept } = await decided(),
    [facing, spacing, ...archives] = Schema.decodeUnknownSync(
      Schema.Tuple([planted, planted, planted, planted, planted]),
    )(JSON.parse(text)),
    [packed, bundled, guided] = archives,
    other = kept.find(({ id }) => id === 'WORK-H1')
  if (other === undefined) throw new Error('No other failure to plant')
  const strange = { path: other.path, digest: other.digest },
    [first, second] = facing.failures,
    [only] = spacing.failures
  const refused = [
    [facing, spacing],
    [facing, ...archives],
    [spacing, ...archives],
    [spacing, facing, ...archives],
    [facing, facing, ...archives],
    [facing, spacing, packed, bundled],
    [facing, spacing, bundled, packed, guided],
    [facing, spacing, packed, packed, guided],
    [facing, spacing, ...archives, guided],
    [facing, spacing, ...archives, { ...spacing, id: 'WORK-H1', failures: [strange] }],
    ...[
      { ...facing, failures: [first, second, first] },
      { ...facing, failures: [first, second, strange] },
      { ...facing, failures: [first, strange] },
      { ...facing, failures: [first] },
      { ...facing, failures: [first, first] },
      { ...facing, id: 'WORK-H1' },
      { ...facing, file: 'packages/checks/src/server/packing-a-copy.test.ts' },
      { ...facing, reason: ' ' },
    ].map((one) => [one, spacing, ...archives]),
    ...[
      { ...spacing, failures: [] },
      { ...spacing, failures: [only, strange] },
      { ...spacing, failures: [strange] },
      { ...spacing, id: 'TC04' },
      { ...spacing, file: 'packages/draw/src/charts/stock.test.ts' },
      { ...spacing, reason: ' ' },
    ].map((one) => [facing, one, ...archives]),
    ...[
      { ...guided, failures: [] },
      { ...guided, failures: [...guided.failures, strange] },
      { ...guided, failures: [strange] },
      { ...guided, id: 'WORK-H1' },
      { ...guided, file: 'packages/checks/src/server/image-archives.test.ts' },
      { ...guided, reason: ' ' },
    ].map((one) => [facing, spacing, packed, bundled, one]),
  ]
  for (const list of refused) expect(() => readCorrections(JSON.stringify(list)), JSON.stringify(list)).toThrow()
})

it('M04 refuses a correction whose test changed again, whose new failure is gone or whose old failure still counts as proof [cap:WORK-G1]', async () => {
  const { kept, claims, decision, files } = await decided()
  const errorsOf = (seen: Partial<Parameters<typeof corrections>[1]>) =>
    corrections(decision, { kept, claims, files, ...seen }).errors.join('\n')
  for (const { id, file, now, failures } of decision) {
    expect(errorsOf({ files: new Map([...files, [file, '0'.repeat(64)]]) })).toContain(
      file + ' changed after its correction',
    )
    const changed = (receipts: (all: (typeof claims)[number]['receipts']) => (typeof claims)[number]['receipts']) =>
      claims.map((claim) => (claim.id === id ? { ...claim, receipts: receipts(claim.receipts) } : claim))
    expect(errorsOf({ claims: changed((all) => all.filter(({ report }) => report.path !== now.path)) })).toContain(
      id + ' needs the failure of its corrected test',
    )
    const [old] = failures
    expect(errorsOf({ claims: changed((all) => [...all, { kind: 'red', report: { ...old } }]) })).toContain(
      old.path + ' was replaced and cannot count as proof',
    )
    expect(errorsOf({ kept: kept.filter(({ path }) => path !== old.path) })).toContain(
      old.path + ' is not a failure that main recorded',
    )
  }
})
