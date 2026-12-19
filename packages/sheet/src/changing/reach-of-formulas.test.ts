import { describe, expect, it } from 'vitest'
import type { KeptReach } from '../model/kept-reach.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'
import { randomEdit, randomFrom, type Random } from './random-edits.ts'
import { reachOf } from './reach-of-formulas.ts'

const start = (): ReturnType<typeof openSheet> => {
  const file = openSheet(calculated())
  done(file.request([
    { edit: 'setName', name: 'Both', means: '=SUM(Revenue!$B$3:$C$6)' }, { edit: 'setName', name: 'Three', means: "=Revenue:'Q1 Notes'!$B$3:$B$6" },
    { edit: 'setCells', at: 'Revenue!P1', values: [['=SUM(B:B)'], ['=SUM(Deals[Price])'], ["=SUM('Revenue:Q1 Notes'!B2:B9)"], ['=SUM(OFFSET(B3,1,0,3,1))'], ['=Both+1'], ['=SUM(Three)'], ['=SUM(INDIRECT("B3:B5"))'], ['=SEQUENCE(3)'], [null], [null], ['=SUM(P8#)'], ['=SUMIF(A3:A9,"x",B3:B9)']] },
  ], contextOf(), atNine))
  return file
}
const places = (book: WorkbookReader, reach: KeptReach, random: Random): readonly unknown[] => book.sheets.flatMap((sheet) => (['touch', 'across'] as const).map((way) => {
  const fromRow = 1 + random(14), fromColumn = 1 + random(16)
  return { way, sheet: sheet.name, over: reach.totalsOver(sheet.id, [{ fromRow, fromColumn, toRow: fromRow + random(3), toColumn: fromColumn + random(2) }, { fromRow: 4, fromColumn: 2, toRow: 4, toColumn: 2 }], way) }
}))
const alone = (book: WorkbookReader): WorkbookReader => ({ ...book, sheet: book.sheet, sheets: book.sheets, names: book.names, calculator: book.calculator, reachWith: (make: () => KeptReach) => make() })
describe('which totals add up a cell', () => {
  it.each(Array.from({ length: 12 }, (_, i) => i + 1))('E03 is known after every edit, undo and moved row as if it was read again (%i of 12)', (seed) => {
    const random = randomFrom(seed * 7_919), file = start()
    reachOf(file.reader).totalsOver(file.reader.sheets[0]?.id ?? expect.fail('A sheet is there'), [{ fromRow: 1, fromColumn: 1, toRow: 9, toColumn: 9 }])
    let made = 0
    for (let step = 0; step < 40; step++) {
      const edits = Array.from({ length: 1 + random(3) }, () => randomEdit(random)), change = file.request(edits, contextOf('u_1', `s${step}`), atNine)
      if (!('refusal' in change)) { made++; if (random(4) === 0) file.takeBack(change) }
      const asked = random(1_000)
      expect({ edits, over: places(file.reader, reachOf(file.reader), randomFrom(asked + 1)) }).toEqual({ edits, over: places(file.reader, reachOf(alone(file.reader)), randomFrom(asked + 1)) })
    }
    expect(made).toBeGreaterThan(5)
  }, 120_000)
})
