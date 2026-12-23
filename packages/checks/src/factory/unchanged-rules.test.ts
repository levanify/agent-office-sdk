import { readFile, readdir } from 'node:fs/promises'
import { join } from 'node:path'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { must } from '../../factory/closed/programs.ts'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { record } from '../../factory/expanded/assess.ts'
import { commandPins, fingerprint, original, specification } from '../../factory/expanded/catalog.ts'
import { fixturesOf } from '../../factory/expanded/fixtures.ts'
import { verifyProof } from '../../factory/expanded/proof.ts'
import { standingOf } from '../../factory/release/standing.ts'
import { ourRepository } from './small-repository.ts'

const evidence = 'docs/coverage/evidence/',
  built = z.object({ build: z.string(), file: z.string() })
async function proofWith(id: string, name: string, testAt: 'the failure' | 'today') {
  const claims = z
      .array(record)
      .parse(JSON.parse(await readFile(join(ourRepository, 'docs/coverage/claims.json'), 'utf8'))),
    claim = claims.find((row) => row.id === id)
  if (claim === undefined) throw Error('Missing claim ' + id)
  const path = evidence + name,
    report = await readFile(join(ourRepository, path), 'utf8'),
    { build, file } = built.parse(JSON.parse(report))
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

it('M04 refuses a first failure of a test that was edited afterwards, also when it failed again [cap:WORK-G1]', async () => {
  const first = 'sl-60-c6608a4b-controls.json'
  expect(await proofWith('SL-60', first, 'the failure')).toBe('accepted')
  await expect(proofWith('SL-60', first, 'today')).rejects.toThrow()
  await expect(proofWith('SL-60', 'sl-60-f00ad1b4-controls.json', 'the failure')).rejects.toThrow()
})
it('M04 refuses the first failure of the PDF batch after its test was edited [cap:WORK-G1]', async () => {
  const first = 'cmd-pdf-set-bookmarks-atomic-eba0808a-red.json'
  expect(await proofWith('CMD-PDF-SET-BOOKMARKS', first, 'the failure')).toBe('accepted')
  await expect(proofWith('CMD-PDF-SET-BOOKMARKS', first, 'today')).rejects.toThrow()
})
it('C02 M04 refuses any change to the refusal codes of a registered command [cap:WORK-G1]', async () => {
  const rows = z.array(specification).parse(JSON.parse(await original(ourRepository, 'specifications.json')))
  const command = rows.filter((row) => row.id === 'CMD-DECK-REPLACE-PICTURE')
  const prior = command[0]?.outputs ?? ''
  expect(prior).toContain('Check refusals deleted')
  const change = { id: 'CMD-DECK-REPLACE-PICTURE', field: 'outputs', prior, current: prior + ', unsupported' }
  expect(() => evolve(command, [], [], [change])).toThrow()
})
it('M04 links only a case builder beside its test, not one from another folder [cap:WORK-G1]', async () => {
  const linked = async (file: string, from: string) => [
    ...(await fixturesOf(file, "import { made } from '" + from + "'")),
  ]
  expect(await linked('packages/checks/src/beside-chat/watermark.test.ts', '../server/placed-pdf.cases.ts')).toEqual([])
  expect(await linked('packages/doc/src/read/cell-layout.test.ts', '../layout/section-widths.cases.ts')).toEqual([])
  expect(await linked('packages/doc/src/layout/line-margins.test.ts', './section-widths.cases.ts')).toEqual([
    'packages/doc/src/layout/section-widths.cases.ts',
  ])
})
it('M04 keeps T10 open until a person has reviewed the guide, whatever its tests say [cap:WORK-G1]', () => {
  const ran = [
    {
      file: 'packages/checks/src/server/guide-archives.test.ts',
      title: 'T10 installs the full dependency graph declared by the embedding guide in an empty project [cap:WORK-H4]',
      state: 'passed' as const,
    },
    {
      file: 'packages/checks/src/beside-chat/guide-sign-in.test.ts',
      title: 'T10 creates and reopens a private budget with the signed embedding guide [cap:WORK-H4]',
      state: 'passed' as const,
    },
  ]
  const standing = standingOf(
    { id: 'T10', does: 'Be usable by a new developer', judge: 'Rule', unit: '5.6' },
    {
      named: new Set(['T10']),
      ran,
      units: [{ name: '5.6', needs: [], needsOwner: true }],
      officeSaid: [],
      ownerSaid: [],
    },
  )
  expect(standing.state).toBe('open')
})
it('M04 describes and adds no more commands than the owner allowed [cap:WORK-G1]', async () => {
  const folder = join(ourRepository, 'docs/coverage')
  const files = (await readdir(folder)).filter((name) => name.endsWith('wording-revisions.json'))
  const texts = await Promise.all(files.map((name) => readFile(join(folder, name), 'utf8')))
  const described = new Set(
    texts.flatMap((text) => z.array(z.object({ id: z.string() })).parse(JSON.parse(text))).map(({ id }) => id),
  )
  const actions = [...described].filter((id) => !id.startsWith('CMD-')).sort()
  expect(actions).toEqual(['ACTION-DOWNLOAD', 'ACTION-SESSION'])
  expect(described.size - actions.length).toBeLessThanOrEqual(124)
  expect(commandPins.size).toBeLessThanOrEqual(63)
})
