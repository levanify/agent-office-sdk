import { Schema } from 'effect'
import { taking, calendarDate } from '@office/core'
import type { Claim } from './assess.ts'
import { original } from './protected.ts'

const words = Schema.Trim.check(Schema.isMinLength(1)),
  digest = Schema.String.check(Schema.isPattern(/^[a-f0-9]{64}$/))
const list = taking({
  decided: calendarDate,
  why: words,
  products: Schema.Array(taking({ to: words, starts: Schema.Array(words).check(Schema.isMinLength(1)) })).check(
    Schema.isMinLength(1),
  ),
  gone: Schema.Array(words),
  cases: Schema.Array(taking({ file: words, title: words })),
  failures: Schema.Array(words),
  shared: Schema.Array(taking({ path: words, before: digest, now: digest })),
})
export type MovedOut = typeof list.Type
export const readMovedOut = (text: string): MovedOut => Schema.decodeUnknownSync(list)(JSON.parse(text))
export const movedOutAt = async (repository: string): Promise<MovedOut> =>
  readMovedOut(await original(repository, 'moved-out.json'))

export const isOut = ({ products }: MovedOut, id: string): boolean =>
  products.some(({ starts }) => starts.some((start) => id.startsWith(start)))
export const isGone = ({ gone }: MovedOut, path: string): boolean =>
  gone.some((one) => (one.endsWith('/') ? path.startsWith(one) : path === one))
export const isCaseGone = (moved: MovedOut, file: string, title: string): boolean =>
  isGone(moved, file) || moved.cases.some((one) => one.file === file && one.title === title)

export function beforeMove({ shared }: MovedOut): (path: string, now: string) => string {
  const known = new Map(shared.map((one) => [one.path, one]))
  return (path, now) => {
    const one = known.get(path)
    return one?.now === now ? one.before : now
  }
}
export function asMeasured(moved: MovedOut, claims: readonly Claim[]): readonly Claim[] {
  const before = beforeMove(moved)
  return claims.map((claim) => ({
    ...claim,
    sources: claim.sources.map((one) => ({ ...one, digest: before(one.path, one.digest) })),
    tests: claim.tests.map((one) => ({ ...one, digest: before(one.file, one.digest) })),
  }))
}
