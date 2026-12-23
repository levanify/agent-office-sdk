import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { betaReport, readBeta, type BetaEvidence } from '../../factory/release/beta.ts'
import { betaFeatures } from '../../factory/release/beta-scope.ts'
import { ourRepository } from './small-repository.ts'

const file = 'packages/sheet/src/calculator/sum.test.ts',
  speedFile = 'packages/checks/src/speed/recalculation.test.ts',
  works = { file, title: 'N02 adds a column' },
  keeps = { file, title: 'N02 keeps the total after reopening' },
  fast = { file: speedFile, title: 'N02 adds a long column in time' }
const passed = (one: typeof works) => ({ ...one, state: 'passed' as const })
const decision = {
  decided: '2026-12-23',
  basic: [],
  office: [{ why: 'Totals must match Excel.', ids: ['SH-31'] }],
  speed: [{ why: 'Large totals can get slow.', ids: ['SH-31'], cases: [fast] }],
  exempt: [
    { proof: 'office', why: 'Notes need not match Excel.', ids: ['SH-65'] },
    { proof: 'speed', why: 'Notes are short.', ids: ['SH-65'] },
  ],
  notAsked: [],
}
const claim = (id: string) => ({
  id,
  tests: [
    { ...works, covers: ['behavior'] },
    { ...keeps, covers: ['persist'] },
  ],
})
const evidence: BetaEvidence = {
  features: ['SH-31', 'SH-65'],
  claims: [claim('SH-31'), claim('SH-65')],
  ran: [passed(works), passed(keeps)],
  speed: [passed(fast)],
  office: new Set(['SH-31']),
}
const report = (change: object = {}, seen: Partial<BetaEvidence> = {}) =>
  betaReport(readBeta(JSON.stringify({ ...decision, ...change })), { ...evidence, ...seen })
const exempt = (one: object) => ({ exempt: [...decision.exempt, one] })

it('M04 counts proven, exempt and missing beta proofs apart and never counts an exemption as proven', () => {
  const { proven, exempt: spared, missing, errors, ready } = report()
  expect([proven.length, spared.length, missing.length, errors, ready]).toEqual([6, 2, 0, [], true])
  expect(proven.some(({ id, proof }) => id === 'SH-65' && proof !== 'works' && proof !== 'keeps data')).toBe(false)
  expect(spared.map(({ id, proof }) => [id, proof])).toEqual([
    ['SH-65', 'office'],
    ['SH-65', 'speed'],
  ])
})

it('M04 refuses a beta exemption without a reason, for an unknown feature or for the basic test', () => {
  for (const [one, says] of [
    [{ proof: 'speed', why: ' ', ids: ['SH-31'] }, 'without a reason'],
    [{ proof: 'office', why: 'It is small.', ids: ['SH-99'] }, 'SH-99 is not a feature of the beta'],
    [{ proof: 'works', why: 'It is small.', ids: ['SH-65'] }, 'basic test cannot be exempt'],
    [{ proof: 'keeps data', why: 'It is small.', ids: ['SH-65'] }, 'basic test cannot be exempt'],
    [{ proof: 'taste', why: 'It is small.', ids: ['SH-65'] }, 'unknown proof'],
    [{ proof: 'office', why: 'It is small.', ids: ['SH-31'] }, 'both required and exempt'],
    [{ proof: 'speed', why: 'It is small.', ids: ['SH-65'] }, 'decided twice'],
  ] as const) {
    const { errors, ready } = report(exempt(one))
    expect(errors.join('\n')).toContain(says)
    expect(ready).toBe(false)
  }
  expect(report({ exempt: [] }).errors.join('\n')).toContain('SH-65 has no decision about office')
})

it('M04 keeps the beta from ready while a required proof is failing, was not run or is missing', () => {
  const failed = { ...works, state: 'failed' as const }
  for (const [seen, id, proof] of [
    [{ ran: [failed, passed(keeps)] }, 'SH-31', 'works'],
    [{ ran: [passed(works)] }, 'SH-65', 'keeps data'],
    [{ ran: [passed(works), passed(works), passed(keeps)] }, 'SH-31', 'works'],
    [{ ran: undefined }, 'SH-31', 'works'],
    [{ claims: [claim('SH-31')] }, 'SH-65', 'works'],
    [{ office: new Set<string>() }, 'SH-31', 'office'],
    [{ speed: undefined }, 'SH-31', 'speed'],
    [{ speed: [{ ...fast, state: 'failed' as const }] }, 'SH-31', 'speed'],
  ] as const) {
    const { missing, ready } = report({}, seen)
    expect(missing.map((one) => [one.id, one.proof])).toContainEqual([id, proof])
    expect(ready).toBe(false)
  }
  const other = { file, title: 'N09 fails elsewhere', state: 'failed' as const }
  expect(report({}, { ran: [passed(works), passed(keeps), other] })).toMatchObject({ missing: [], ready: false })
})

it('M04 accepts a named shared case as the basic test and a true Office result beside an exemption', () => {
  const basic = [{ ids: ['SH-65'], works: [works], keepsData: [keeps] }]
  expect(report({ basic }, { claims: [claim('SH-31')] }).ready).toBe(true)
  expect(report({}, { office: new Set(['SH-31', 'SH-65']) }).proven).toHaveLength(7)
  expect(report({ basic: [{ ids: ['SH-99'], works: [works] }] }).errors.join('\n')).toContain('SH-99')
})

it('M04 decides every proof of every Sheets, Documents and Decks feature of the beta', async () => {
  const text = await readFile(ourRepository + '/docs/coverage/beta-proof.json', 'utf8')
  const features = await betaFeatures(ourRepository)
  const { errors, missing } = betaReport(readBeta(text), { ...evidence, features, claims: [], office: new Set() })
  expect(errors).toEqual([])
  expect(features.length).toBeGreaterThan(200)
  expect(features.every((id) => /^(SH|DO|SL)-/.test(id))).toBe(true)
  expect(missing.filter(({ proof }) => proof === 'works').length).toBeGreaterThan(0)
})
