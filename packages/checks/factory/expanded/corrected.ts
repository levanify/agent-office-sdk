import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import type { Claim } from './assess.ts'
import type { retainedFailures } from './proof.ts'

const words = Schema.Trim.check(Schema.isMinLength(1)),
  digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const failure = <Path extends string>(path: Path) => taking({ path: Schema.Literal(path), digest })
const correction = <Id extends string, File extends string, Failures extends Schema.Codec<unknown, unknown>>(
  id: Id,
  file: File,
  failures: Failures,
) =>
  taking({
    decided: calendarDate,
    id: Schema.Literal(id),
    file: Schema.Literal(file),
    test: digest,
    reason: words,
    now: taking({ path: words, digest }),
    failures,
  })
const list = Schema.Tuple([
  correction(
    'DO-18',
    'packages/doc/src/layout/facing-pages.test.ts',
    Schema.Tuple([
      failure('docs/coverage/evidence/do-18-red.json'),
      failure('docs/coverage/evidence/do-18-42d606e1-red.json'),
    ]),
  ),
  correction(
    'TC03',
    'packages/draw/src/charts/draw-chart.test.ts',
    Schema.Tuple([failure('docs/coverage/evidence/tc03-e592d3dd-red.json')]),
  ),
  correction(
    'WORK-H4',
    'packages/checks/src/server/bun-archives.test.ts',
    Schema.Tuple([failure('docs/coverage/evidence/work-h4-f60e55c7-bun-archives-red.json')]),
  ),
  correction(
    'WORK-H4',
    'packages/checks/src/server/bun-bundle.test.ts',
    Schema.Tuple([failure('docs/coverage/evidence/work-h4-19ac7afb-bundle-red.json')]),
  ),
  correction(
    'WORK-H4',
    'packages/checks/src/server/consumer-archives.test.ts',
    Schema.Tuple([failure('docs/coverage/evidence/work-h4-834ce5c5-red.json')]),
  ),
])
export type Corrections = typeof list.Type
export const readCorrections = (text: string): Corrections => Schema.decodeUnknownSync(list)(JSON.parse(text))

interface Seen {
  readonly kept: typeof retainedFailures.Type
  readonly claims: readonly Claim[]
  readonly files: ReadonlyMap<string, string>
}
export function corrections(decided: Corrections, { kept, claims, files }: Seen) {
  const each = decided.map(({ id, file, test, reason, now, failures }) => {
    const errors: string[] = [],
      red = (claims.find((claim) => claim.id === id)?.receipts ?? []).filter(({ kind }) => kind === 'red')
    if (files.get(file) !== test) errors.push(file + ' changed after its correction')
    if (!red.some(({ report }) => report.path === now.path && report.digest === now.digest))
      errors.push(id + ' needs the failure of its corrected test ' + now.path)
    for (const { path, digest: hash } of failures) {
      if (!kept.some((one) => one.id === id && one.path === path && one.digest === hash))
        errors.push(path + ' is not a failure that main recorded')
      if (red.some(({ report }) => report.path === path)) errors.push(path + ' was replaced and cannot count as proof')
    }
    return { errors, replaced: failures.map(({ path }) => ({ id, path, reason, now: now.path })) }
  })
  const replaced = each.flatMap((one) => one.replaced),
    isReplaced = (one: (typeof kept)[number]): boolean =>
      replaced.some(({ id, path }) => id === one.id && path === one.path)
  return { errors: each.flatMap(({ errors }) => errors), remaining: kept.filter((one) => !isReplaced(one)), replaced }
}
