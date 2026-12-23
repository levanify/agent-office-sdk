import { z } from 'zod'
import type { Claim } from './assess.ts'
import type { retainedFailures } from './proof.ts'

const words = z.string().trim().min(1),
  digest = z.string().regex(/^[a-f0-9]{64}$/)
const failure = <Path extends string>(path: Path) => z.strictObject({ path: z.literal(path), digest })
const list = z.strictObject({
  decided: z.iso.date(),
  id: z.literal('DO-18'),
  file: z.literal('packages/doc/src/layout/facing-pages.test.ts'),
  test: digest,
  reason: words,
  now: z.strictObject({ path: words, digest }),
  failures: z
    .tuple([
      failure('docs/coverage/evidence/do-18-red.json'),
      failure('docs/coverage/evidence/do-18-42d606e1-red.json'),
    ])
    .readonly(),
})
export type Corrections = z.infer<typeof list>
export const readCorrections = (text: string): Corrections => list.parse(JSON.parse(text))

interface Seen {
  readonly kept: z.infer<typeof retainedFailures>
  readonly claims: readonly Claim[]
  readonly files: ReadonlyMap<string, string>
}
export function corrections({ id, file, test, reason, now, failures }: Corrections, { kept, claims, files }: Seen) {
  const errors: string[] = [],
    red = (claims.find((claim) => claim.id === id)?.receipts ?? []).filter(({ kind }) => kind === 'red')
  const linked = (one: typeof now): boolean =>
    red.some(({ report }) => report.path === one.path && report.digest === one.digest)
  const isReplaced = (one: (typeof kept)[number]): boolean =>
    one.id === id && failures.some(({ path, digest: hash }) => path === one.path && hash === one.digest)
  if (files.get(file) !== test) errors.push(file + ' changed after its correction')
  if (!linked(now)) errors.push(id + ' needs the failure of its corrected test ' + now.path)
  for (const { path, digest: hash } of failures) {
    if (!kept.some((one) => one.id === id && one.path === path && one.digest === hash))
      errors.push(path + ' is not a failure that main recorded')
    if (red.some(({ report }) => report.path === path))
      errors.push(path + ' was replaced and cannot count as proof')
  }
  return {
    errors,
    remaining: kept.filter((one) => !isReplaced(one)),
    replaced: failures.map(({ path }) => ({ id, path, reason, now: now.path })),
  }
}
