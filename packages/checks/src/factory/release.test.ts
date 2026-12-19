import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { isThere } from '../../factory/closed/if-there.ts'
import { officeSaid, ownerSaid } from '../../factory/release/judged.data.ts'
import { linesIn, linesOf, unitsIn, type Line } from '../../factory/release/plan.ts'
import { releases } from '../../factory/release/releases.data.ts'
import { readiness, standingOf, unknownNumbers, type Evidence, type Ran, type State } from '../../factory/release/standing.ts'
import { ourRepository } from './small-repository.ts'

const page = (name: string): Promise<string> => readFile(join(ourRepository, 'docs', name), 'utf8')
const line = (judge: Line['judge'], unit = '1.3'): Line => ({ id: 'N07', does: 'Round', judge, unit }), passed: Ran = { file: 'a.test.ts', title: 'F01 N07 rounds', state: 'passed' }
const seen: Evidence = { named: new Set(['N07']), ran: [passed], officeSaid: [], ownerSaid: [], units: [{ name: '1.3', needs: [], needsOwner: false }, { name: '1.6', needs: ['1.3'], needsOwner: true }] }
const stateOf = (of: Line, more: Partial<Evidence> = {}): State => standingOf(of, { ...seen, ...more }).state

describe('what is ready for a release', () => {
  it('M04 has the three releases of the plan, each with every line up to its unit', async () => {
    const plan = await page('build-units.md'), lines = linesIn(await page('capabilities.md')), units = unitsIn(plan)
    for (const { title, upTo } of Object.values(releases)) expect(plan).toContain(`| ${title}, after ${upTo} |`)
    const idsUpTo = (upTo: string): readonly string[] => linesOf({ lines, units, upTo }).map((one) => one.id)
    expect(idsUpTo(releases.customers.upTo)).toHaveLength(lines.length)
    expect(idsUpTo('1.3')).toEqual(expect.arrayContaining(['A01', 'F01', 'N13']))
    expect(idsUpTo('1.3')).not.toContain('T21')
  })
  it('M04 calls a line proven only when its tests ran and passed', () => {
    expect(stateOf(line('Rule'))).toBe('proven')
    expect([stateOf(line('Rule'), { named: new Set() }), stateOf(line('Rule'), { ran: undefined }), stateOf(line('Rule'), { ran: [] })]).toEqual(['open', 'open', 'open'])
    expect([stateOf(line('Rule'), { ran: [passed, { ...passed, state: 'failed' }] }), stateOf(line('Rule'), { ran: [passed, { ...passed, state: 'did not run' }] })]).toEqual(['open', 'open'])
  })
  it('M04 keeps what waits for real Office or for the owner apart, and never calls it done', () => {
    expect([stateOf(line('Office')), stateOf(line('Rule', '1.6'))]).toEqual(['waits for real Office', 'waits for the owner'])
    expect(stateOf(line('Office'), { officeSaid: [{ line: 'N07', program: 'Excel', version: '16.0', on: '2026-12-19', evidence: 'docs/status.md' }] })).toBe('proven')
    expect(stateOf(line('Rule', '1.6'), { ownerSaid: [{ unit: '1.6', on: '2026-12-19', words: 'Good' }] })).toBe('proven')
    expect(stateOf(line('Office'), { ran: [{ ...passed, state: 'failed' }] })).toBe('open')
  })
  it('M04 refuses a release with an open line or an unknown number, and waits for a person otherwise', () => {
    const standing = (state: State): ReturnType<typeof standingOf> => ({ line: line('Rule'), state, why: '' })
    expect([readiness([standing('proven')], []), readiness([standing('proven'), standing('waits for the owner')], []), readiness([standing('waits for real Office'), standing('open')], []), readiness([standing('proven')], ['Z99 in a.test.ts']), readiness([], [])]).toEqual(['ready', 'waits for a person', 'not ready', 'not ready', 'not ready'])
  })
  it('M04 finds a test that names a capability which does not exist', () => {
    expect(unknownNumbers(new Set(['F01', 'N07']), [passed, { file: 'b.test.ts', title: 'N07 Z99 rounds' }, { file: 'b.test.ts', title: 'the cell A10 is blank' }])).toEqual(['Z99 in b.test.ts'])
  })
  it('M04 takes a word of Office or of the owner only for a line and a unit that exist, with its evidence', async () => {
    const lines = new Set(linesIn(await page('capabilities.md')).map((one) => one.id)), units = new Set(unitsIn(await page('build-units.md')).map((one) => one.name))
    expect([officeSaid.filter((said) => !lines.has(said.line)), ownerSaid.filter((said) => !units.has(said.unit))]).toEqual([[], []])
    expect(await Promise.all(officeSaid.map((said) => isThere(join(ourRepository, said.evidence))))).toEqual(officeSaid.map(() => true))
  })
})
