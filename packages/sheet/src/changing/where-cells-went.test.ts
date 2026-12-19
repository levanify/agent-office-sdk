import { placeFrom } from '@office/core'
import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { shownAt } from '../read/places.ts'
import { valueAt } from '../read/values-at.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { trailOf, wentIn } from './went.ts'
import { chainOfMoves } from './where-cells-went.ts'

const table = calculated(writtenWorkbook({ sheets: { S: { A1: 'Region', B1: 'Revenue', C1: 'Cost', D1: 'Profit', A2: 'North', B2: 120, C2: 70, D2: '=B2-C2', A3: 'East', B3: 100, C3: 50, D3: '=B3-C3', A4: 'South', B4: 80, C4: 30, D4: '=B4-C4' } } }))
function after(address: string, edit: { readonly edit: string; readonly [field: string]: unknown }): readonly [string | undefined, 'same' | 'other'] {
  const file = openSheet(table), markOf = (at: string): readonly string[] => (valueAt(file.reader, at)?.mark ?? '').split('|'), [place = '', ...said] = markOf(address)
  const ways = wentIn(done(file.request([edit], contextOf(), atNine))), at = trailOf(ways === undefined ? [] : [{ id: 'h_1', revision: 1, undoes: [], ways }])(placeFrom(place), 0), now = at === undefined ? undefined : shownAt(file.reader, at)
  return [now, now !== undefined && markOf(now).slice(1).join('|') === said.join('|') ? 'same' : 'other']
}
const sort = { edit: 'sort', range: 'S!A1:D4', by: [{ column: 'Revenue' }] }

describe('where every cell went', () => {
  it('L02 follows every number through chains of sorting, moving, inserting, deleting, undo and redo', () => {
    for (let seed = 1; seed <= 25; seed++) expect(chainOfMoves(seed, 40).wrong, `seed ${seed}`).toEqual([])
  }, 60_000)
  it('L02 knows a number and a result again after their row moved', () => {
    expect([after('S!B2', sort), after('S!D2', sort)]).toEqual([['S!B4', 'same'], ['S!D4', 'same']])
    expect(after('S!B2', { edit: 'moveCells', from: 'S!A1:D4', to: 'S!F10' })).toEqual(['S!G11', 'same'])
  })
  it('L02 says that a number is another one when only its column was sorted, as other labels stand beside it then', () => {
    expect(after('S!B2', { edit: 'sort', range: 'S!B2:B4', by: [{ column: 'B' }], headings: false })).toEqual(['S!B4', 'other'])
  })
  it('L02 moves a range with a row or with the whole table, and keeps a range in its place when its rows are sorted', () => {
    expect([after('S!B2:D2', sort), after('S!B2:B4', sort), after('S!B2:B4', { edit: 'moveCells', from: 'S!A1:D4', to: 'S!F10' })]).toEqual([['S!B4:D4', 'same'], ['S!B2:B4', 'other'], ['S!G11:G13', 'same']])
    expect([after('S!B2:B4', { edit: 'insertCells', range: 'S!B3', shift: 'down' }), after('S!B2:B4', { edit: 'deleteRows', rows: 'S!4:4' })]).toEqual([['S!B2:B5', 'other'], ['S!B2:B3', 'other']])
  })
})
