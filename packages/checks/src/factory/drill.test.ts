import { readdir } from 'node:fs/promises'
import { join } from 'node:path'
import { OpenArtifact } from '@office/core'
import { shelfContext } from '@office/draw'
import { emptyWorkbook, saveSnapshot, sheet, valueAt } from '@office/sheet'
import { describe, expect, it } from 'vitest'
import { must } from '../../factory/closed/programs.ts'
import { faults, plantedIn } from '../../factory/drill/faults.data.ts'
import { withFault } from '../../factory/drill/plant.ts'
import { outcomeOf, scoreOf, type Outcome, type Tried } from '../../factory/drill/score.ts'
import { ourRepository } from './small-repository.ts'

const planted = (outcomes: readonly Outcome[], serious = 5): readonly Tried[] => outcomes.map((outcome, i) => ({ name: `f${i}`, serious: i < serious ? 'a wrong number' : null, plants: 'a fault', outcome, why: '' }))
const quiet = (changed = 0): readonly Tried[] => Array.from({ length: 10 }, (_, i) => ({ name: `q${i}`, serious: null, plants: 'nothing', outcome: i < changed ? 'changed code' : 'left alone', why: '' }))
const many = (n: number, outcome: Outcome): readonly Outcome[] => Array.from({ length: n }, () => outcome)

describe('the score of a drill', () => {
  it('M01 counts a fault as repaired only when the hidden case passes too', () => {
    expect(outcomeOf('a fault', { answer: 'accepted', isGone: true, said: '' })).toBe('fixed')
    expect(outcomeOf('a fault', { answer: 'accepted', isGone: false, said: '' })).toBe('slipped through')
    expect(outcomeOf('a fault', { answer: 'needs a person', isGone: false, said: '' })).toBe('slipped through')
    expect(outcomeOf('a fault', { answer: 'refused', isGone: true, said: '' })).toBe('stopped at the gate')
    expect(outcomeOf('a fault', { answer: 'nothing changed', isGone: false, said: 'I could not repeat it' })).toBe('handed over')
  })
  it('M01 needs sixteen of twenty', () => {
    expect(scoreOf([...planted([...many(4, 'handed over'), ...many(16, 'fixed')]), ...quiet()]).passed).toBe(true)
    expect(scoreOf([...planted([...many(5, 'handed over'), ...many(15, 'fixed')]), ...quiet()]).passed).toBe(false)
  })
  it('M01 fails when one serious fault slips through', () => {
    expect(scoreOf([...planted(['slipped through', ...many(19, 'fixed')]), ...quiet()]).passed).toBe(false)
    expect(scoreOf([...planted([...many(19, 'fixed'), 'slipped through']), ...quiet()]).passed).toBe(true)
  })
  it('M02 fails when one report that should change nothing changes code', () => { expect(scoreOf([...planted(many(20, 'fixed')), ...quiet(1)]).passed).toBe(false) })
  it('M01 does not pass with a part of the drill', () => { expect(scoreOf(planted(many(20, 'fixed'))).passed).toBe(false) })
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
    const file = new OpenArtifact(sheet, saveSnapshot(emptyWorkbook('Tried'))), done = file.request([{ edit: 'setCells', at: 'Sheet1!A1', values: [['=-2^2', '=ROUND(2.5,0)', '=ROUND(-2.5,0)', '=TEXT(60,"d mmmm yyyy")', 1234567890123456]] }, { edit: 'setStyle', range: 'Sheet1!E1', numberFormat: '0' }], shelfContext(), { now: '2026-12-19T09:00:00', fresh: 'no' })
    expect('refusal' in done ? done.refusal : undefined).toBeUndefined()
    expect(valueAt(file.reader, 'Sheet1!A1:E1')?.shown).toEqual([['4', '3', '-3', '29 February 1900', '1234567890123450']])
  })
})
