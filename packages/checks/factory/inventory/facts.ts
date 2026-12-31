import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { record, type Claim } from '../expanded/assess.ts'
import { discover } from '../runtime/discovery.ts'
import type { Facts, Proof } from './entry.ts'

const Specification = giving({ id: Schema.String, purpose: Schema.String }),
  provesOf = new Map<string, Proof['basic']>([
    ['behavior', 'works'],
    ['persist', 'saved'],
    ['undo', 'undone'],
    ['invalid', 'refused'],
    ['performance', 'timed'],
  ])
const proofsOf = ({ tests }: Claim): readonly Proof[] =>
  tests.flatMap(({ file, covers }) =>
    covers.flatMap((cover) => {
      const basic = provesOf.get(cover)
      return basic === undefined ? [] : [{ basic, file }]
    }),
  )
export function markersIn(repository: string): ReadonlyMap<string, readonly string[]> {
  const files = [...discover(repository, false), ...discover(repository, true)],
    marked = new Map<string, string[]>()
  for (const file of files)
    for (const [, id = ''] of readFileSync(join(repository, file), 'utf8').matchAll(/\[cap:([A-Z][A-Z0-9_-]+)\]/g)) {
      const named = marked.get(id) ?? []
      if (!named.includes(file)) named.push(file)
      marked.set(id, named)
    }
  return marked
}
export function factsOf(repository: string): Facts {
  const read = (name: string): unknown =>
    Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(readFileSync(join(repository, 'docs/coverage', name), 'utf8')))
  const claims = new Map(
      Schema.decodeUnknownSync(Schema.Array(record))(read('claims.json')).map((claim) => [claim.id, claim]),
    ),
    marked = markersIn(repository),
    ids = new Set([...claims.keys(), ...marked.keys()])
  return {
    marked,
    names: new Map(
      Schema.decodeUnknownSync(Schema.Array(Specification))(read('specifications.json'))
        .filter(({ id }) => claims.has(id))
        .map(({ id, purpose }) => [id, purpose]),
    ),
    tests: new Map(
      [...ids].map((id) => [
        id,
        [...new Set([...(claims.get(id)?.tests ?? []).map((t) => t.file), ...(marked.get(id) ?? [])])].sort(),
      ]),
    ),
    proofs: new Map([...claims].map(([id, claim]) => [id, proofsOf(claim)])),
  }
}
