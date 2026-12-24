import { z } from 'zod'
import type { Claim } from './assess.ts'
import { original } from './protected.ts'

const words = z.string().trim().min(1),
  digest = z.string().regex(/^[a-f0-9]{64}$/)
const list = z.strictObject({
  decided: z.iso.date(),
  why: words,
  products: z.array(z.strictObject({ to: words, starts: z.array(words).nonempty() })).nonempty(),
  gone: z.array(words).readonly(),
  cases: z.array(z.strictObject({ file: words, title: words })).readonly(),
  failures: z.array(words).readonly(),
  shared: z.array(z.strictObject({ path: words, before: digest, now: digest })).readonly(),
})
export type MovedOut = z.infer<typeof list>
export const readMovedOut = (text: string): MovedOut => list.parse(JSON.parse(text))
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
