import { describe, expect, it } from 'vitest'
import { worked } from './worked-workbook.ts'

describe('what a formula hangs on', () => {
  it('N11 keeps the range a formula names when INDIRECT stops pointing at the same range', () => {
    const made = worked({ A1: 10, A2: 20, B1: 0, C1: '=SUM(A1:A2)+IF(B1,0,SUM(INDIRECT("A1:A2")))', D1: '=C1*2' })
    made.type({ B1: 1 })
    made.type({ A2: 200 })
    expect(made.values('C1', 'D1')).toEqual([210, 420])
    made.type({ A2: 20, B1: 0 })
    expect(made.values('C1', 'D1')).toEqual([60, 120])
  })
  it('N12 fills a spill when the merge in its way is split, and takes it back when cells are merged', () => {
    const made = worked({ A1: '=SEQUENCE(3)', C1: '=SUM(A1:A3)' }), found = made.book.find('S!A2:B2')
    if (found === undefined) throw new Error('A2 is there')
    made.book.putPart(found.sheet.id, 'merges', [found.area])
    made.settle()
    expect(made.values('A1', 'C1')).toEqual(['#SPILL!', '#SPILL!'])
    made.book.putPart(found.sheet.id, 'merges', [])
    made.settle()
    expect(made.values('A1', 'A2', 'A3', 'C1')).toEqual([1, 2, 3, 6])
  })
})
