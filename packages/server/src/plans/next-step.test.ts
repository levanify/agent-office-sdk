import { describe, expect, it } from 'vitest'
import { isOver, locksAt, nextStep, type Ended } from './next-step.ts'

describe('what comes next after the end of a plan', () => {
  const day = 86_400_000, end = new Date('2027-01-01T00:00:00Z'), after = (days: number): Date => new Date(end.getTime() + days * day)
  const its = (first?: number, last?: number): Ended => ({ endsAt: end, firstLetterAt: first === undefined ? undefined : after(first), lastLetterAt: last === undefined ? undefined : after(last) })

  it('V07 writes 30 and 7 days before an organisation is locked, and locks it 90 days after its plan has ended', () => {
    expect([nextStep(its(), after(0)), nextStep(its(), after(59)), nextStep(its(), after(60))]).toEqual(['nothing', 'nothing', 'first letter'])
    expect([nextStep(its(60), after(82)), nextStep(its(60), after(83))]).toEqual(['nothing', 'last letter'])
    expect([nextStep(its(60, 83), after(89)), nextStep(its(60, 83), after(90))]).toEqual(['nothing', 'lock'])
  })
  it('V07 gives the whole time after each letter when a letter went out late, also after a jump of the clock', () => {
    expect(nextStep(its(), after(400))).toBe('first letter')
    expect([nextStep(its(400), after(400)), nextStep(its(400), after(423))]).toEqual(['nothing', 'last letter'])
    expect([nextStep(its(400, 428), after(430)), nextStep(its(400, 428), after(435))]).toEqual(['nothing', 'lock'])
    expect(locksAt(its(400, 428))).toEqual(after(435))
  })
  it('V07 keeps a locked organisation for 30 days', () => {
    expect([isOver(end, after(29)), isOver(end, after(30))]).toEqual([false, true])
  })
})
