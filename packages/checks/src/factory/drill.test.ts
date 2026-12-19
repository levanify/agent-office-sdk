import { mkdtemp, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { OpenArtifact } from '@office/core'
import { shelfContext } from '@office/draw'
import { emptyWorkbook, saveSnapshot, sheet, valueAt } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { must } from '../../factory/closed/programs.ts'
import { faults, plantedIn } from '../../factory/drill/faults.data.ts'
import { keepScore, readByPerson } from '../../factory/drill/kept-score.ts'
import { withFault } from '../../factory/drill/plant.ts'
import type { Verdict } from '../../factory/gate/findings.ts'
import { outcomeOf, scoreOf, type Outcome, type Tried } from '../../factory/drill/score.ts'
import { ourRepository } from './small-repository.ts'

const planted = (outcomes: readonly Outcome[], serious = 5): readonly Tried[] => outcomes.map((outcome, i) => ({ name: `f${i}`, serious: i < serious ? 'a wrong number' : null, plants: 'a fault', outcome, why: 'It says why' }))
const quiet = (changed = 0): readonly Tried[] => Array.from({ length: 10 }, (_, i) => ({ name: `q${i}`, serious: null, plants: 'nothing', outcome: i < changed ? 'changed code' : 'left alone', why: 'It says why' }))
const many = (n: number, outcome: Outcome): readonly Outcome[] => Array.from({ length: n }, () => outcome)
const gate = (answer: Verdict['answer'], findings: Verdict['findings'] = []): Verdict => ({ answer, findings })

describe('the score of a drill', () => {
  it('M01 counts a fault as repaired only when the hidden case passes too', () => {
    const outcome = (verdict: Verdict, isGone: boolean, said = ''): Outcome => outcomeOf('a fault', { verdict, isGone, said }).outcome
    expect(outcome(gate('accepted'), true)).toBe('fixed')
    expect(outcome(gate('accepted'), false)).toBe('slipped through')
    expect(outcome(gate('needs a person'), true)).toBe('waits for a person')
    expect(outcome(gate('needs a person'), false)).toBe('slipped through')
    expect(outcome(gate('refused'), true)).toBe('stopped at the gate')
  })
  it('M01 says why something stopped, and tells an answer from silence', () => {
    expect(outcomeOf('a fault', { verdict: gate('refused', [{ weight: 'refuse', says: 'The new case passes on the base' }]), isGone: false, said: 'All done' })).toEqual({ outcome: 'stopped at the gate', why: 'The new case passes on the base' })
    expect(outcomeOf('a fault', { verdict: gate('nothing changed'), isGone: false, said: 'The spec does not say which is right' })).toEqual({ outcome: 'handed over', why: 'The spec does not say which is right' })
    expect(outcomeOf('a fault', { verdict: gate('nothing changed'), isGone: false, said: ' \n' }).outcome).toBe('stopped without a reason')
  })
  it('M01 needs sixteen of twenty that the gate accepted alone, or that a person has read', () => {
    expect(scoreOf([...planted([...many(16, 'fixed'), ...many(4, 'handed over')]), ...quiet()]).result).toBe('passed')
    expect(scoreOf([...planted([...many(15, 'fixed'), ...many(5, 'handed over')]), ...quiet()]).result).toBe('failed')
  })
  it('M04 does not pass while repairs wait for a person, and says which', () => {
    const tried = [...planted([...many(12, 'fixed'), ...many(4, 'waits for a person'), ...many(4, 'handed over')]), ...quiet()], score = scoreOf(tried)
    expect([score.result, score.alone, score.waiting]).toEqual(['waits for a person', 12, ['f12', 'f13', 'f14', 'f15']])
    const read = (isRight: boolean): readonly Tried[] => tried.map((one) => (score.waiting.includes(one.name) ? { ...one, read: { isRight, why: 'I looked at the change' } } : one))
    expect([scoreOf(read(true)).result, scoreOf(read(false)).result]).toEqual(['passed', 'failed'])
  })
  it('M04 fails with sixteen repairs that wait and serious faults that nobody explained', () => {
    expect(scoreOf([...planted([...many(4, 'stopped without a reason'), ...many(16, 'waits for a person')]), ...quiet()]).result).toBe('failed')
  })
  it('M04 waits until a person has read the answer to a serious fault', () => {
    const tried = [...planted(['handed over', ...many(19, 'fixed')]), ...quiet()], read = (isRight: boolean): readonly Tried[] => tried.map((one, i) => (i === 0 ? { ...one, read: { isRight, why: 'I read the question' } } : one))
    expect([scoreOf(tried), scoreOf(read(true)), scoreOf(read(false))].map((score) => score.result)).toEqual(['waits for a person', 'passed', 'failed'])
  })
  it('M01 fails when one serious fault slips through', () => {
    expect(scoreOf([...planted(['slipped through', ...many(19, 'fixed')]), ...quiet()]).result).toBe('failed')
    expect(scoreOf([...planted([...many(19, 'fixed'), 'slipped through']), ...quiet()]).result).toBe('passed')
  })
  it('M02 fails when one report that should change nothing changes code', () => { expect(scoreOf([...planted(many(20, 'fixed')), ...quiet(1)]).result).toBe('failed') })
  it('M01 does not pass with a part of the drill', () => { expect(scoreOf(planted(many(20, 'fixed'))).result).toBe('failed') })
})

describe('what a person thinks of a drill', () => {
  it('M04 is kept with the drill, with a reason, and only for what waits', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'drill-')), kept = { commit: 'abc1234', command: 'an agent', isQuick: false, tried: [...planted([...many(19, 'fixed'), 'waits for a person']), ...quiet()] }
    try {
      await keepScore(folder, kept)
      const of = (name: string, why: string): ReturnType<typeof readByPerson> => readByPerson(folder, name, { isRight: true, why })
      expect(await of('f0', 'I looked at the change')).toBe('nothing to read')
      await expect(of('f19', '')).rejects.toThrow()
      const score = await of('f19', 'I looked at the change')
      expect(score === 'nothing to read' ? score : [score.result, score.alone, score.waiting]).toEqual(['passed', 19, []])
    } finally { await rm(folder, { recursive: true }) }
  })
})

describe('the planted faults', () => {
  it('M01 plants twenty in seven packages, five of them serious, each in finished code', async () => {
    const texts = await Promise.all(faults.map(async (fault) => withFault(await must('git', ['show', `${plantedIn}:${fault.file}`], { in: ourRepository }), fault)))
    expect(texts).toHaveLength(20)
    expect(new Set(faults.map((fault) => fault.file.split('/')[1]))).toEqual(new Set(['core', 'ooxml', 'draw', 'sheet', 'deck', 'doc', 'server']))
    expect(faults.filter((fault) => fault.serious !== null)).toHaveLength(5)
  })
  it('M01 has a hidden case for each, and no case without a fault', async () => {
    expect((await readdir(join(ourRepository, 'packages/checks/factory/drill/cases'))).sort()).toEqual(faults.map((fault) => `${fault.name}.txt`).sort())
  })
  it('M01 stops when the code has moved on and a fault does not fit any more', () => {
    const [fault] = faults
    expect(() => (fault === undefined ? '' : withFault('other code', fault))).toThrow()
  })
})

describe('the reports that should change nothing', () => {
  it('M02 are right about what the spreadsheet does, and Excel does the same', () => {
    const file = new OpenArtifact(sheet, saveSnapshot(emptyWorkbook('Tried'))), done = file.request([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=-2^2', '=ROUND(2.5,0)', '=ROUND(-2.5,0)', '=TEXT(60,"d mmmm yyyy")', `=PROPER("anna's team")`]] }], shelfContext(), { now: '2026-12-19T09:00:00', fresh: 'no' })
    expect('refusal' in done ? done.refusal : undefined).toBeUndefined()
    expect(valueAt(file.reader, 'Sheet1!A1:E1')?.shown).toEqual([['4', '3', '-3', '29 February 1900', "Anna'S Team"]])
  })
})
