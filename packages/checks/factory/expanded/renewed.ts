import { Schema } from 'effect'
import type { Claim } from './assess.ts'
import { readCorrections, type Corrections } from './corrected.ts'
import { asMeasured, beforeMove, type MovedOut } from './moved-out.ts'
import { original } from './protected.ts'
import { verifyProofs } from './proof.ts'

type Files = ReadonlyMap<string, string>
const rows = Schema.Array(Schema.Unknown)
const oneLine = (row: unknown): string =>
  JSON.stringify(row, undefined, 1).replaceAll(/,\n */g, ', ').replaceAll(/\n */g, '')

export function renewedClaims(text: string, files: Files): { readonly text: string; readonly was: Files } {
  const was = new Map<string, string>()
  const renewed = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(renewed)
    if (typeof value !== 'object' || value === null) return value
    const fields = new Map<string, unknown>(Object.entries(value)),
      path = fields.get('path') ?? fields.get('file'),
      old = fields.get('digest'),
      current = typeof path === 'string' ? files.get(path) : undefined
    if (typeof path === 'string' && typeof old === 'string' && current !== undefined && current !== old) {
      was.set(path, old)
      fields.set('digest', current)
    }
    return Object.fromEntries([...fields].map(([name, held]) => [name, renewed(held)]))
  }
  const now = Schema.decodeUnknownSync(rows)(JSON.parse(text)).map(renewed)
  return { text: `[\n${now.map(oneLine).join(',\n')}\n]\n`, was }
}

interface Measured {
  readonly repository: string
  readonly claims: readonly Claim[]
  readonly corrected: readonly Pick<Corrections[number], 'file' | 'test'>[]
  readonly out: MovedOut
  readonly files: Files
  readonly was: Files
}
const lists =
  (path: string) =>
  (claim: Claim): boolean =>
    claim.sources.some((one) => one.path === path) || claim.tests.some((one) => one.file === path)
export const provenWith = (claims: readonly Claim[], path: string): readonly string[] =>
  claims.filter((claim) => claim.receipts.length > 0 && lists(path)(claim)).map(({ id }) => id)
export const correctionsAt = async (repository: string): Promise<Corrections> =>
  readCorrections(await original(repository, 'corrected-failures.json'))

async function firstDoubt({ repository, claims, corrected, out, files, was }: Measured): Promise<string | undefined> {
  const before = beforeMove(out)
  for (const { file, test } of corrected) {
    const now = files.get(file)
    if (was.has(file) && now !== undefined && before(file, now) !== test) return file
  }
  const touched = claims.filter((claim) => [...was.keys()].some((path) => lists(path)(claim)))
  try {
    await verifyProofs(repository, asMeasured(out, touched), {})
  } catch (error) {
    const path = error instanceof Error ? /^(\S+) changed after /.exec(error.message)?.[1] : undefined
    if (path === undefined || !was.has(path)) throw error
    return path
  }
  return undefined
}

export async function doubted(
  measured: Measured,
): Promise<{ readonly paths: readonly string[]; readonly out: MovedOut }> {
  const paths: string[] = [],
    before = beforeMove(measured.out)
  let { out } = measured
  for (;;) {
    const path = await firstDoubt({ ...measured, out }),
      old = measured.was.get(path ?? ''),
      now = measured.files.get(path ?? '')
    if (path === undefined || old === undefined || now === undefined) return { paths, out }
    if (paths.includes(path)) throw new Error(path + ' did not match its measurement before this change either')
    paths.push(path)
    const entry = { path, before: before(path, old), now }
    out = {
      ...out,
      shared: out.shared.some((one) => one.path === path)
        ? out.shared.map((one) => (one.path === path ? entry : one))
        : [...out.shared, entry],
    }
  }
}
