import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, openSheet, type OpenSheet } from '../../changing/on-the-rich-workbook.ts'
import { stateText } from '../../changing/state-text.ts'
import { writtenWorkbook } from '../../calculator/written-workbook.ts'
import { saveSnapshot } from '../../file/snapshot.ts'
import { shownValue } from '../../model/cell.ts'

const open = (): OpenSheet => openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: { A1: 1, A2: 2, A3: 3 } } })))
const values = (file: OpenSheet, ...addresses: readonly string[]): readonly unknown[] => addresses.map((address) => { const sheet = file.reader.sheetNamed('S'), [, letter = 'A', row = '1'] = /([A-Z])(\d)/.exec(address) ?? [], r = sheet?.rows.keyAt(Number(row)), c = sheet?.columns.keyAt(letter.charCodeAt(0) - 64); return r === undefined || c === undefined ? undefined : shownValue(sheet?.cell(r, c)) })

describe('a name that comes to mean more cells', () => {
  it('S10 makes the formulas that use it fill more cells, and undo takes that back', () => {
    const file = open(), context = contextOf()
    done(file.request([{ edit: 'setName', name: 'X', means: 'S!A1' }, { edit: 'setName', name: 'Y', means: '=X*10' }], context, atNine))
    done(file.request([{ edit: 'setCells', at: 'S!B1', values: [['=X+1', '=Y', '=SUM(X)']] }], context, atNine))
    const before = stateText(file.reader), grown = done(file.request([{ edit: 'setName', name: 'X', means: 'S!A1:A3' }], context, atNine))
    expect(values(file, 'B1', 'B2', 'B3', 'C1', 'C2', 'C3', 'D1', 'D2')).toEqual([2, 3, 4, 10, 20, 30, 6, null])
    done(file.accept(grown.undo, atNine, {}, 'undo', [grown.resultsBefore]))
    expect(stateText(file.reader)).toBe(before)
  })
  it('S10 makes them fill more cells when a name for one sheet goes and the wider name is left', () => {
    const file = open(), context = contextOf()
    done(file.request([{ edit: 'setName', name: 'X', means: 'S!A1:A3' }, { edit: 'setName', name: 'X', means: 'S!A1', sheet: 'S' }], context, atNine))
    done(file.request([{ edit: 'setCells', at: 'S!B1', values: [['=X+1']] }], context, atNine))
    done(file.request([{ edit: 'deleteName', name: 'X', sheet: 'S' }], context, atNine))
    expect(values(file, 'B1', 'B2', 'B3')).toEqual([2, 3, 4])
  })
})
