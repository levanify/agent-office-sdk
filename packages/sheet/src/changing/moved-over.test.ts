import { describe, expect, it } from 'vitest'
import { formulaAt, valueAt } from '../file/made-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { stateText } from './state-text.ts'

const rich = calculated(), ask = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): ReturnType<OpenSheet['request']> => file.request([edit], contextOf(), atNine)
const shown = (file: OpenSheet, addresses: readonly string[]): readonly unknown[] => { const book = openSnapshot(file.save()); return addresses.map((a) => valueAt(book, a)) }

describe('cells that land on others', () => {
  for (const to of ['Deals!A10', 'Revenue!A7']) it(`S04 moving cells to ${to} empties what their empty cells land on, as Excel does`, () => {
    const file = openSheet(rich), before = stateText(file.reader), sheet = to.slice(0, to.indexOf('!')), row = Number(to.slice(to.indexOf('!A') + 2))
    const change = done(ask(file, { edit: 'moveCells', from: 'Revenue!A4:C6', to, linksMayGo: true }))
    expect(shown(file, [0, 1, 2].flatMap((r) => ['A', 'B', 'C'].map((c) => `${sheet}!${c}${row + r}`)))).toEqual(['AMER', 200, 230, null, null, null, null, null, null])
    done(file.accept(change.undo, atNine, {}, 'undo'))
    expect(stateText(file.reader)).toBe(before)
  })
  it('S15 a sensitivity table that was moved over comes back with its saved numbers', () => {
    const file = openSheet(rich), before = stateText(file.reader), over = done(ask(file, { edit: 'moveCells', from: "'Q1 Notes'!A2:C4", to: 'Model!D1' }))
    expect(formulaAt(openSnapshot(file.save()), 'Model!E2')).not.toContain('TABLE')
    done(file.accept(over.undo, atNine, {}, 'undo'))
    expect(stateText(file.reader)).toBe(before)
  })
  for (const edit of [{ edit: 'moveCells', from: 'Revenue!J3:J4', to: 'Revenue!L3' }, { edit: 'moveCells', from: 'Revenue!J3:J4', to: 'Deals!J10' }, { edit: 'insertCells', range: 'Revenue!J3', shift: 'right' }]) it(`N12 a ${edit.edit} that takes part of what a formula fills, and not the formula, carries no numbers along: ${JSON.stringify(edit)}`, () => {
    const file = openSheet(rich), before = (done(ask(file, { edit: 'setCells', at: 'Revenue!J2', values: [['=SEQUENCE(3)']] })), stateText(file.reader))
    const change = done(ask(file, edit)), after = stateText(file.reader)
    expect(shown(file, ['Revenue!J2', 'Revenue!J3', 'Revenue!J4', 'Revenue!K3', 'Revenue!L3', 'Deals!J10'])).toEqual([1, 2, 3, null, null, null])
    expect(stateText(openSheet(file.save()).reader)).toBe(after)
    done(file.accept(change.undo, atNine, {}, 'undo'))
    expect(stateText(file.reader)).toBe(before)
  })
})
