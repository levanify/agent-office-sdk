import { describe, expect, it } from 'vitest'
import { outcomeOf, scoreOf, type Outcome, type Tried } from '../../factory/drill/score.ts'

const faults = (outcomes: readonly Outcome[], serious = 5): readonly Tried[] => outcomes.map((outcome, i) => ({ name: `f${i}`, serious: i < serious ? 'a wrong number' : null, plants: 'a fault', outcome, why: '' }))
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
    expect(scoreOf([...faults([...many(4, 'handed over'), ...many(16, 'fixed')]), ...quiet()]).passed).toBe(true)
    expect(scoreOf([...faults([...many(5, 'handed over'), ...many(15, 'fixed')]), ...quiet()]).passed).toBe(false)
  })
  it('M01 fails when one serious fault slips through', () => {
    expect(scoreOf([...faults(['slipped through', ...many(19, 'fixed')]), ...quiet()]).passed).toBe(false)
    expect(scoreOf([...faults([...many(19, 'fixed'), 'slipped through']), ...quiet()]).passed).toBe(true)
  })
  it('M02 fails when one report that should change nothing changes code', () => { expect(scoreOf([...faults(many(20, 'fixed')), ...quiet(1)]).passed).toBe(false) })
  it('M01 does not pass with a part of the drill', () => { expect(scoreOf(faults(many(20, 'fixed'))).passed).toBe(false) })
})
