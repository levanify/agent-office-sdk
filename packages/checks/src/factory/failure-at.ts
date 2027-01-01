import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Schema } from 'effect'
import { must } from '../../factory/closed/programs.ts'
import { record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { ourRepository } from './small-repository.ts'

const evidence = 'docs/coverage/evidence/',
  built = Schema.Struct({ build: Schema.String, file: Schema.String })
export async function proofWith(id: string, name: string, testAt: 'the failure' | 'today') {
  const claims = Schema.decodeUnknownSync(Schema.Array(record))(
      JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8')),
    ),
    claim = claims.find((row) => row.id === id)
  if (claim === undefined) throw Error('Missing claim ' + id)
  const path = evidence + name,
    report = await readFile(join(ourRepository, path), 'utf8'),
    { build, file } = Schema.decodeUnknownSync(built)(JSON.parse(report))
  const digest = fingerprint(
    await (testAt === 'today'
      ? readFile(join(ourRepository, file), 'utf8')
      : must('git', ['show', build + ':' + file], { in: ourRepository })),
  )
  const tests = claim.tests.map((test) => (test.file === file ? { ...test, digest } : test))
  await verifyProof(ourRepository, {
    ...claim,
    tests,
    receipts: [{ kind: 'red', report: { path, digest: fingerprint(report) } }],
  })
  return 'accepted'
}
