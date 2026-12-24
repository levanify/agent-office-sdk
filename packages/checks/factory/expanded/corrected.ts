import { z } from 'zod'
import type { Claim } from './assess.ts'
import type { retainedFailures } from './proof.ts'

const words = z.string().trim().min(1),
  digest = z.string().regex(/^[a-f0-9]{64}$/)
const failure = <Path extends string>(path: Path) => z.strictObject({ path: z.literal(path), digest })
const correction = <Id extends string, File extends string, Failures extends z.ZodType>(
  id: Id,
  file: File,
  failures: Failures,
) =>
  z.strictObject({
    decided: z.iso.date(),
    id: z.literal(id),
    file: z.literal(file),
    test: digest,
    reason: words,
    now: z.strictObject({ path: words, digest }),
    failures,
  })
const list = z
  .tuple([
    correction(
      'DO-18',
      'packages/doc/src/layout/facing-pages.test.ts',
      z
        .tuple([
          failure('docs/coverage/evidence/do-18-red.json'),
          failure('docs/coverage/evidence/do-18-42d606e1-red.json'),
        ])
        .readonly(),
    ),
    correction(
      'TC03',
      'packages/draw/src/charts/draw-chart.test.ts',
      z.tuple([failure('docs/coverage/evidence/tc03-e592d3dd-red.json')]).readonly(),
    ),
    correction(
      'WORK-H4',
      'packages/checks/src/server/bun-archives.test.ts',
      z.tuple([failure('docs/coverage/evidence/work-h4-f60e55c7-bun-archives-red.json')]).readonly(),
    ),
    correction(
      'WORK-H4',
      'packages/checks/src/server/bun-bundle.test.ts',
      z.tuple([failure('docs/coverage/evidence/work-h4-19ac7afb-bundle-red.json')]).readonly(),
    ),
    correction(
      'WORK-H4',
      'packages/checks/src/server/consumer-archives.test.ts',
      z.tuple([failure('docs/coverage/evidence/work-h4-834ce5c5-red.json')]).readonly(),
    ),
  ])
  .readonly()
export type Corrections = z.infer<typeof list>
export const readCorrections = (text: string): Corrections => list.parse(JSON.parse(text))

interface Seen {
  readonly kept: z.infer<typeof retainedFailures>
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
