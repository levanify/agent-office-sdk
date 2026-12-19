import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { bothClash, doing, made, refusedFor, undone, type Asked } from './trying-edits.ts'

const outside = { formula: '=_xll.PRICE(A1)', saved: 5 }
const sensitive = { A1: 1, A2: outside, B1: 7, C1: 2, C2: { formula: '=A2*C1', saved: 9 }, D1: '=C2', C4: 1, C5: 3, D3: '=C2', D4: { formula: '=TABLE(,C1)', kind: 'data_table', area: 'D4:D5', saved: 6 }, G4: 100, G5: 100, I1: '=B1+1', J1: { formula: '=A1:A2*2', kind: 'array', area: 'J1:J2' } } as const
const array = { A1: 1, A2: 2, A3: 3, B1: { formula: '=A1:A3*_xll.PRICE(A1)', kind: 'array', area: 'B1:B3', saved: 4 }, G1: 100 } as const
const stale = (): OpenSheet => doing(made({ Plan: sensitive, Rows: array }), { edit: 'setCells', at: 'Plan!C5', values: [[4]] }, { edit: 'setCells', at: 'Rows!A1', values: [[8]] })
const stateAt = (file: OpenSheet, place: string): string | undefined => { const found = file.reader.find(place); return found?.sheet.cell(found.area.fromRow, found.area.fromColumn)?.result?.state }
const typedAt = (file: OpenSheet, place: string): unknown => { const found = file.reader.find(place); return found?.sheet.cell(found.area.fromRow, found.area.fromColumn)?.typed }
const ways: readonly (readonly [string, Asked, string])[] = [
  ['an ordinary copy of a sensitivity table', { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F4' }, 'Plan!F5'],
  ['a copy of its formulas', { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F4', what: 'formulas' }, 'Plan!F5'],
  ['a copy of its values', { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F4', what: 'values' }, 'Plan!F5'],
  ['a copy that swaps rows and columns', { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F8', swap: true }, 'Plan!G8'],
  ['a copy that skips blanks', { edit: 'copyCells', from: 'Plan!D4:D6', to: 'Plan!F4', skipBlanks: true }, 'Plan!F5'],
  ['numbers worked into others', { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!G4', combine: 'add' }, 'Plan!G5'],
  ['a fill to the right', { edit: 'fillCells', range: 'Plan!D4:F5', direction: 'right' }, 'Plan!F5'],
  ['a fill as a series', { edit: 'fillCells', range: 'Plan!D5:F5', direction: 'right', mode: 'series' }, 'Plan!F5'],
  ['a fill upwards from its last row', { edit: 'fillCells', range: 'Plan!D5:D8', direction: 'down' }, 'Plan!D8'],
  ['a copy of one part of an array', { edit: 'copyCells', from: 'Rows!B2', to: 'Rows!E1' }, 'Rows!E1'],
  ['a fill from one part of an array', { edit: 'fillCells', range: 'Rows!B2:D2', direction: 'right' }, 'Rows!D2'],
]
describe('a result that is old, and becomes a plain number', () => {
  it.each(ways)('S19 asks for %s, and is done once a person has said yes', (_what, edit, place) => {
    const file = stale()
    expect([stateAt(file, 'Plan!D4'), stateAt(file, 'Rows!B2')]).toEqual(['out_of_date', 'out_of_date'])
    expect(refusedFor(file, edit)).toBe('unconfirmed')
    expect(undone(file, { ...edit, oldIsFine: true })).toBe(true)
    expect(typeof typedAt(doing(file, { ...edit, oldIsFine: true }), place)).toBe('number')
  })
  it('S19 names every old number, and not the ones that are up to date', () => {
    const file = stale(), no = file.request([{ edit: 'copyCells', from: 'Plan!B1:D5', to: 'Plan!K1' }], contextOf(), atNine)
    expect('refusal' in no ? no.refusal.old.map((o) => o.place) : []).toEqual(['Plan!D4', 'Plan!D5'])
  })
  it('S19 does not ask where formulas stay formulas, or where the results are certain', () => {
    const file = stale(), says = (edit: Asked): string => refusedFor(file, edit)
    expect([says({ edit: 'copyCells', from: 'Plan!C2', to: 'Plan!E2' }), says({ edit: 'fillCells', range: 'Plan!I1:K1', direction: 'right' }), says({ edit: 'copyCells', from: 'Plan!J2', to: 'Plan!L1' }), says({ edit: 'copyCells', from: 'Rows!B1:B3', to: 'Rows!D1' }), says({ edit: 'copyCells', from: 'Plan!A2', to: 'Plan!L1', what: 'values' })]).toEqual(Array.from({ length: 5 }, () => 'it was changed'))
  })
  it('S19 refuses a result that is missing, and never writes an empty cell or a zero for it', () => {
    const file = made({ Plan: { A1: 1, B1: { formula: '=_xll.PRICE(A1)*A1:A2', kind: 'array', area: 'B1:B2' }, D1: 5 } })
    for (const edit of [{ edit: 'copyCells', from: 'Plan!B2', to: 'Plan!D1' }, { edit: 'copyCells', from: 'Plan!B2', to: 'Plan!D1', combine: 'add' }, { edit: 'fillCells', range: 'Plan!B2:D2', direction: 'right' }]) expect(refusedFor(file, { ...edit, oldIsFine: true })).toBe('missing_number')
  })
  it('S19 judges the result as it is when the change arrives, and not when it was made', () => {
    const calm = made({ Plan: sensitive }), copy = { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F4' }, change = done(openSheet(calm.save()).request([copy], contextOf(), atNine))
    expect('refusal' in openSheet(calm.save()).accept(change.edits, atNine)).toBe(false)
    const late = doing(openSheet(calm.save()), { edit: 'setCells', at: 'Plan!C5', values: [[4]] }).accept(change.edits, atNine)
    expect('refusal' in late ? late.refusal.refused : 'done').toBe('unconfirmed')
  })
  it('E03 asks when somebody else changes the table that a copy or a fill took its numbers from', () => {
    const start = made({ Plan: sensitive }), other = { edit: 'clearCells', range: 'Plan!D4:D5' }
    expect(bothClash(start, { edit: 'copyCells', from: 'Plan!D4:D5', to: 'Plan!F4' }, other)).toEqual([true, true])
    expect(bothClash(start, { edit: 'fillCells', range: 'Plan!D4:F5', direction: 'right' }, other)).toEqual([true, true])
  })
})
