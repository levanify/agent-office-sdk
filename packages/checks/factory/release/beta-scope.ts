import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import { record, type Claim } from '../expanded/assess.ts'
import { original } from '../expanded/catalog.ts'
import { verifyProof } from '../expanded/proof.ts'
import { firstReleaseAt, placeOf } from '../expanded/v1.ts'

const registered = Schema.Array(Schema.Struct({ id: Schema.String, family: Schema.String }))
const history = Schema.Record(Schema.String, Schema.Array(Schema.String))

export async function betaFeatures(repository: string): Promise<readonly string[]> {
  const release = await firstReleaseAt(repository),
    rows = Schema.decodeUnknownSync(registered)(JSON.parse(await original(repository, 'specifications.json')))
  return rows
    .filter(({ id }) => release.products.some((start) => id.startsWith(start)))
    .filter((row) => placeOf(release, row) === 'version 1')
    .map(({ id }) => id)
}
export const claimsAt = async (repository: string): Promise<readonly Claim[]> =>
  Schema.decodeUnknownSync(Schema.Array(record))(
    JSON.parse(await readFile(join(repository, 'docs/coverage/claims.json'), 'utf8')),
  )

export async function officeComparisons(
  repository: string,
  claims: readonly Claim[],
  report: (error: unknown) => void,
): Promise<ReadonlySet<string>> {
  const kept = Schema.decodeUnknownSync(history)(JSON.parse(await original(repository, 'native-history.json'))),
    valid = new Set<string>()
  for (const claim of claims) {
    const receipts = claim.receipts.filter(({ kind }) => kind === 'native')
    if (receipts.length === 0) continue
    try {
      await verifyProof(repository, { ...claim, receipts }, kept[claim.id])
      valid.add(claim.id)
    } catch (error) {
      report(error)
    }
  }
  return valid
}
