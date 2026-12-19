import { describe, expect, it } from 'vitest'
import { traceOf } from '../read/trace.ts'
import { atNine, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { doing, made, refusedFor } from './trying-edits.ts'

const saved = { A1: 1, A2: 2, A3: 3, B1: { formula: '=_xll.PRICE(A1)', saved: 5 }, B2: { formula: '=_xll.PRICE(A2)', saved: 8 }, B3: { formula: '=_xll.PRICE(A3)' }, C1: { formula: '=B1*2', saved: 10 }, D1: { formula: '=A1+1', saved: 2 } } as const
const savedWithoutCalculating = (): OpenSheet => made({ Plan: { ...saved, D1: { formula: '=A1+1', saved: 77 } } })
const resultAt = (file: OpenSheet, column: number, row: number): unknown => [...file.reader.sheets[0]?.filledRows ?? []].flatMap(([r, cells]) => [...cells].flatMap(([c, cell]) => (r === row && c === column ? [cell.result] : [])))[0]
const results = (file: OpenSheet): readonly unknown[] => [resultAt(file, 2, 1), resultAt(file, 2, 2), resultAt(file, 2, 3), resultAt(file, 3, 1)], hold = { edit: 'confirmResults', oldIsFine: true } as const
const old = (lastKnown: number): unknown => ({ state: 'out_of_date', lastKnown }), maybe = (lastKnown: number): unknown => ({ state: 'may_be_old', lastKnown }), stands = (value: number): unknown => ({ state: 'saved', value }), worked = (value: number): unknown => ({ state: 'calculated', value }), missing = { state: 'missing' }
describe('old numbers that a person says still hold', () => {
  it('F11 signs only the reviewed sparse cells across sheets and rejects a stale value without changing any of them', () => {
    const file = made({ Plan: { ...saved, D1: { formula: '=A1+1', saved: 77 } }, Other: saved }), reviewed = [{ place: 'Plan!B1', value: 5 }, { place: 'Other!B2', value: 8 }]
    expect(refusedFor(file, { ...hold, reviewed: [] })).toBe('invalid')
    expect(refusedFor(file, { ...hold, reviewed: [...reviewed, { place: 'Plan!B2', value: 9 }] })).toBe('deleted')
    expect(refusedFor(file, { ...hold, reviewed: [{ place: 'Plan!C1', value: 10 }] })).toBe('deleted')
    expect(refusedFor(file, { ...hold, reviewed: [{ place: 'Plan!B1:B2', value: 5 }] })).toBe('invalid')
    const changed = done(file.request([{ ...hold, reviewed }], contextOf(), atNine))
    expect(results(file)).toEqual([stands(5), maybe(8), missing, worked(10)])
    expect(file.reader.margin.sources.map((s) => file.reader.addressOf(s.at))).toEqual(['Plan!B1', 'Other!B2'])
    done(file.accept(changed.undo, atNine, {}, 'undo', [changed.resultsBefore]))
    expect(results(file)).toEqual([maybe(5), maybe(8), missing, maybe(10)])
    expect(file.reader.margin.sources).toHaveLength(0)
  })
  it('F11 makes them saved numbers, calculates what rests on them, and keeps who said so', () => {
    const file = savedWithoutCalculating()
    expect(results(file)).toEqual([maybe(5), maybe(8), missing, maybe(10)])
    doing(file, hold)
    for (const its of [file, openSheet(file.save())]) {
      expect(results(its)).toEqual([stands(5), stands(8), missing, worked(10)])
      expect(its.reader.margin.sources.map(({ by, at, when }) => [by, its.reader.addressOf(at), when.slice(0, 10)])).toEqual([['u_1', 'Plan!B1', '2026-12-19'], ['u_1', 'Plan!B2', '2026-12-19']])
    }
  })
  it('F11 says in the trace who said it, and on which day', () => {
    const told = traceOf(doing(savedWithoutCalculating(), hold).reader, { place: 'Plan!C1', after: undefined, limit: 50 })
    expect('sources' in told ? told.sources.filter((s) => s.kind === 'cited').map((s) => [s.place, s.from]) : told).toEqual([['Plan!B1', expect.stringMatching(/Ann.*2026-12-19/)]])
  })
  it('F11 takes the cells that were chosen, one by one, and leaves the others', () => {
    const file = doing(savedWithoutCalculating(), { ...hold, range: 'Plan!B2' })
    expect(results(file)).toEqual([maybe(5), stands(8), missing, maybe(10)])
    expect(results(doing(file, { ...hold, range: 'Plan!B1:D1' }))).toEqual([stands(5), stands(8), missing, worked(10)])
  })
  it('F11 asks a person first, and names every number that would stand', () => {
    const asked = savedWithoutCalculating().request([{ edit: 'confirmResults' }], contextOf(), atNine)
    expect('refusal' in asked ? [asked.refusal.refused, asked.refusal.old] : asked).toEqual(['unconfirmed', [{ place: 'Plan!B1', value: '5' }, { place: 'Plan!B2', value: '8' }]])
  })
  it('F11 refuses a number that is missing, one that is not old, and one that only rests on an old one', () => {
    const file = savedWithoutCalculating(), doubted = doing(made({ Plan: saved }), { edit: 'setCells', at: 'Plan!A1', values: [[9]] })
    expect(refusedFor(file, { ...hold, range: 'Plan!B3' })).toBe('missing_number')
    expect(refusedFor(file, { ...hold, range: 'Plan!A1:A3' })).toBe('invalid')
    expect(results(doubted)[3]).toEqual(old(10))
    expect(refusedFor(doubted, { ...hold, range: 'Plan!C1' })).toBe('invalid')
  })
  it('F11 marks the number as out of date again when an input changes, and lets a person say it again', () => {
    const file = doing(savedWithoutCalculating(), hold, { edit: 'setCells', at: 'Plan!A1', values: [[9]] })
    expect(results(file)).toEqual([old(5), stands(8), missing, old(10)])
    doing(file, hold)
    expect(results(file)).toEqual([stands(5), stands(8), missing, worked(10)])
    expect(file.reader.margin.sources).toHaveLength(2)
  })
  it('F11 does not let a number stand that has changed since the person looked', () => {
    const start = savedWithoutCalculating().save(), said = done(openSheet(start).request([hold], contextOf(), atNine)), later = doing(openSheet(start), { edit: 'setCells', at: 'Plan!B1', values: [[6]] }), tried = later.accept(said.edits, atNine)
    expect('refusal' in tried ? tried.refusal.refused : 'done').toBe('deleted')
  })
  it('F11 takes the yes back, so that the numbers are old again', () => {
    const file = doing(made({ Plan: saved }), { edit: 'setCells', at: 'Plan!A1', values: [[9]] }), before = results(file), said = done(file.request([hold], contextOf(), atNine))
    done(file.accept(said.undo, atNine, {}, 'undo', [said.resultsBefore]))
    expect([results(file), file.reader.margin.sources]).toEqual([before, []])
  })
  it('F11 forgets a yes that was taken back, also in a copy that only follows the changes', () => {
    const file = made({ Plan: saved }), nine = [{ edit: 'setCells', at: 'Plan!A1', values: [[9]] }], follows = (change: ReturnType<typeof done>): void => { file.replay({ edits: change.undo, results: change.resultsBefore }) }
    const set = done(file.request(nine, contextOf(), atNine)), yes = done(file.request([hold], contextOf(), atNine))
    follows(yes)
    file.replay(yes)
    follows(yes)
    follows(set)
    expect(results(file)[0]).toEqual(stands(5))
    done(file.request(nine, contextOf(), atNine))
    expect(results(file)[0]).toEqual(old(5))
  })
})
