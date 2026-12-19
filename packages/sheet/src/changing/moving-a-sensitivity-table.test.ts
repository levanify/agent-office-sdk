import { describe, expect, it } from 'vitest'
import { again, atNine, contextOf, done, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'
import { doing, made } from './trying-edits.ts'

const inputs = { A1: 10, A2: 2, D1: '=A1*A2', E1: 2, F1: 5, D2: 4 }
const oneCell = (): OpenSheet => doing(made({ S: inputs }), { edit: 'setSensitivityTable', range: 'S!D1:E2', rowInput: 'S!A2', columnInput: 'S!A1' })
const asIfNew = (file: OpenSheet, places: string): void => { expect(shown(again(file), places)).toEqual(shown(file, places)) }

describe('a sensitivity table that moves', () => {
  it('S15 is worked out in its new place, with a cell beside it that it used to fill', () => {
    const file = oneCell()
    expect(shown(file, 'S!E2')).toEqual([8])
    doing(file, { edit: 'insertCells', range: 'S!C2', shift: 'right' })
    expect(shown(file, 'S!E2 S!F2')).toEqual([4, 2])
    doing(file, { edit: 'setCells', at: 'S!E1', values: [['=A1*A2']] })
    expect(shown(file, 'S!F2')).toEqual([20])
    doing(file, { edit: 'setCells', at: 'S!F1', values: [[6]] })
    expect(shown(file, 'S!F2')).toEqual([24])
    doing(file, { edit: 'setCells', at: 'S!E2', values: [[7]] })
    expect(shown(file, 'S!F2')).toEqual([42])
    asIfNew(file, 'S!E2 S!F2')
  })
  it('S15 forgets its old edges and knows its new ones', () => {
    const file = doing(oneCell(), { edit: 'moveCells', from: 'S!D1:E2', to: 'S!H5' })
    expect(shown(file, 'S!I6')).toEqual([8])
    doing(file, { edit: 'setCells', at: 'S!D1', values: [['=E2', '=I6'], [1, 2]] })
    expect(shown(file, 'S!I6 S!D1 S!E1')).toEqual([8, 2, 8])
    doing(file, { edit: 'setCells', at: 'S!H6', values: [[5]] }, { edit: 'setCells', at: 'S!I5', values: [[3]] })
    expect(shown(file, 'S!I6 S!E1')).toEqual([15, 15])
    asIfNew(file, 'S!I6 S!E1 S!D1')
  })
  it.each([['with the numbers from before', true], ['without them', false]])('S15 comes back alone, %s, when a formula that filled cells in and below it is taken back', (_says, told) => {
    const file = doing(made({ S: { ...inputs, D3: 6 } }), { edit: 'setSensitivityTable', range: 'S!D1:F3', rowInput: 'S!A2', columnInput: 'S!A1' }), before = stateText(file.reader)
    expect(shown(file, 'S!E2 S!F2 S!E3 S!F3')).toEqual([8, 20, 12, 30])
    const change = done(file.request([{ edit: 'setCells', at: 'S!E2', values: [[1, 2], [3, '=SEQUENCE(3)']] }], contextOf(), atNine))
    expect(shown(file, 'S!F3 S!F4 S!F5')).toEqual([1, 2, 3])
    done(file.accept(change.undo, atNine, {}, 'undo', told ? [change.resultsBefore] : []))
    expect(stateText(file.reader)).toBe(before)
  })
})
