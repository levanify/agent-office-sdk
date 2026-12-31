import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { assess, record } from '../../factory/expanded/assess.ts'
import { fingerprint } from '../../factory/expanded/catalog.ts'
import { asMeasured, type MovedOut } from '../../factory/expanded/moved-out.ts'
import { verifyProofs } from '../../factory/expanded/proof.ts'
import { doubted, renewedClaims } from '../../factory/expanded/renewed.ts'
import { SmallRepository } from './small-repository.ts'

const id = 'SH-42',
  title = 'N05 works out a new case [cap:SH-42]',
  file = 'packages/sheet/src/model/example.test.ts',
  source = 'packages/sheet/src/model/cells.ts',
  path = 'docs/coverage/evidence/first.json',
  text = `it('${title}', () => expect(value).toBe(2))\n`
const nothing: MovedOut = {
  decided: '2026-12-31',
  why: 'x',
  products: [],
  gone: [],
  cases: [],
  failures: [],
  shared: [],
}

async function begun() {
  const repo = await SmallRepository.make()
  await repo.commit({ 'docs/coverage/specifications.json': JSON.stringify([{ id }]) }, 'specify')
  const build = await repo.commit({ [file]: text }, 'failure'),
    says = { id, build, file, title, kind: 'red', run: 'local', fixture: 'cells' },
    report = JSON.stringify({ ...says, expected: 'expected 1 to be 2', actual: 'AssertionError: expected 1 to be 2' })
  await repo.commit({ [source]: 'next', [path]: report }, 'implementation')
  const row = {
    id,
    stage: 'partial',
    sources: [{ path: source, digest: fingerprint('next') }],
    tests: [{ file, title, digest: fingerprint(text), covers: ['behavior'] }],
    receipts: [{ kind: 'red', report: { path, digest: fingerprint(report) } }],
  }
  const evidence = `[\n${JSON.stringify(row, undefined, 1).replaceAll(/,\n */g, ', ').replaceAll(/\n */g, '')}\n]\n`
  const renew = async (contents: Readonly<Record<string, string>>) => {
    const files = new Map(Object.entries(contents).map(([name, content]) => [name, fingerprint(content)])),
      titles = contents[file]?.includes(title) === true ? [{ file, title }] : [],
      errorsOf = (claims: string) =>
        assess({
          specs: [{ id, required: ['behavior'], parents: [] }],
          claims: Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(claims)),
          files,
          changed: [source, file],
          titles,
          ran: undefined,
        }).errors,
      { text: now, was } = renewedClaims(evidence, files),
      claims = Schema.decodeUnknownSync(Schema.Array(record))(JSON.parse(now)),
      { paths, out } = await doubted({ repository: repo.folder, claims, corrected: [], out: nothing, files, was })
    return {
      same: now === evidence,
      before: errorsOf(evidence),
      after: errorsOf(now),
      judge: paths,
      proves: (judged: boolean) => verifyProofs(repo.folder, asMeasured(judged ? out : nothing, claims), {}),
    }
  }
  return { repo, renew }
}

it('M04 renews the digest of a changed file, and leaves a test that is gone as an error', async () => {
  const { repo, renew } = await begun()
  try {
    expect(await renew({ [source]: 'next', [file]: text })).toMatchObject({ same: true, before: [], judge: [] })
    const changed = await renew({ [source]: 'better', [file]: text })
    expect(changed).toMatchObject({ before: [`${id} missing or changed ${source}`], after: [], judge: [] })
    await changed.proves(false)
    const lost = `${id} missing or duplicate case ${JSON.stringify([file, title])}`
    expect((await renew({ [source]: 'better' })).after).toEqual([`${id} missing or changed ${file}`, lost])
    expect((await renew({ [source]: 'better', [file]: 'it.skip()\n' })).after).toEqual([lost])
  } finally {
    await repo.remove()
  }
})

it('M04 asks about a file that changed after its first failure, and changes no proof without the answer', async () => {
  const { repo, renew } = await begun()
  try {
    const changed = await renew({ [source]: 'next', [file]: text + '\n' })
    expect(changed).toMatchObject({ after: [], judge: [file] })
    await expect(changed.proves(false)).rejects.toThrow(file + ' changed after the failure')
    await changed.proves(true)
  } finally {
    await repo.remove()
  }
})
