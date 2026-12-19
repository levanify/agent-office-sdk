import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { contextOf, done, openSheet, shown, type OpenSheet } from './on-the-rich-workbook.ts'

const context = contextOf(), at = (day: number, hour = '09', fresh: 'no' | 'day' = 'no') => ({ now: `2026-12-${day}T${hour}:00:00`, fresh }) as const
const open = (cells: Readonly<Record<string, string | number>>): OpenSheet => {
  const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: {} } })))
  for (const [address, value] of Object.entries(cells)) done(file.request([{ edit: 'setCells', at: `S!${address}`, values: [[value]] }], context, at(19)))
  return file
}
const type = (file: OpenSheet, address: string, value: string | number, when = at(19)) => done(file.request([{ edit: 'setCells', at: `S!${address}`, values: [[value]] }], context, when))
const december19 = 46_375

describe('functions that change by themselves', () => {
  it('N21 moves NOW once a day, for whoever looks, and not with every edit', () => {
    const file = open({ A1: '=NOW()', B1: '=TODAY()', C1: '=INT(A1)-B1', D1: '=YEAR(NOW())' }), nine = [december19 + 9 / 24, december19, 0, 2026]
    expect(shown(file, 'A1 B1 C1 D1')).toEqual(nine)
    type(file, 'E1', 1, at(19, '17'))
    type(file, 'E1', 2, at(20, '17'))
    expect(shown(file, 'A1 B1 C1 D1')).toEqual(nine)
    const before = file.save(), moved = file.settle(at(20, '06', 'day'))
    expect([moved.count, shown(file, 'A1 B1 C1 D1')]).toEqual([2, [december19 + 1.25, december19 + 1, 0, 2026]])
    expect(shown(openSheet(before), 'A1 B1')).toEqual(nine.slice(0, 2))
    const asked = done(file.request([{ edit: 'recalculate' }], context, at(21, '12')))
    expect(shown(file, 'A1 B1')).toEqual([december19 + 2.5, december19 + 2])
    file.takeBack(asked)
    expect(shown(file, 'A1 B1')).toEqual([december19 + 1.25, december19 + 1])
  })
  it('N21 draws new random numbers only when somebody asks for them, and gives the old ones back with undo', () => {
    const cells = 'A1 B1 C1 D1 A3 B3', file = open({ A1: '=RAND()', B1: '=RANDBETWEEN(1,1000000)', C1: '=A1*2', D1: 5, A3: '=RAND()', B3: '=RAND()+A3' }), drawn = shown(file, cells)
    expect(drawn.every((v) => typeof v === 'number')).toBe(true)
    type(file, 'D1', 5, at(25))
    type(file, 'E1', '=D1+1')
    file.settle(at(26, '09', 'day'))
    const calm = done(file.request([{ edit: 'recalculate' }], context, at(26)))
    expect([shown(file, cells), shown(openSheet(file.save()), cells)]).toEqual([drawn, drawn])
    file.takeBack(calm)
    const copy = openSheet(file.save()), asked = done(file.request([{ edit: 'recalculate', random: true }], context, at(26))), fresh = shown(file, cells)
    copy.replay(asked)
    for (const [i, value] of fresh.entries()) if (i !== 3) expect(value).not.toBe(drawn[i])
    expect([fresh[2], fresh[3], shown(copy, cells), shown(openSheet(file.save()), cells)]).toEqual([2 * Number(fresh[0]), 5, fresh, fresh])
    file.takeBack(asked)
    expect(shown(file, cells)).toEqual(drawn)
  })
  it('N21 takes the address that INDIRECT builds as text, so it stays where it was when rows move, as in Excel', () => {
    const file = open({ A1: 1, A2: 2, A3: 3, B1: 'A2', C1: '=INDIRECT(B1)', C2: '=INDIRECT("A2")+A2', C3: '=SUM(INDIRECT("A1:A"&A3))', C4: '=INDIRECT("R2C1",FALSE)', C5: '=INDIRECT("\'S\'!a2")', C6: '=INDIRECT("Gone!A1")', C7: '=ROWS(INDIRECT("2:4"))' })
    const said = 'C1 C2 C3 C4 C5 C6 C7'
    expect(shown(file, said)).toEqual([2, 4, 6, 2, 2, { error: '#REF!' }, 3])
    const change = done(file.request([{ edit: 'insertRows', before: 'S!2', count: 1 }], context, at(19)))
    expect(shown(file, 'C1 C3 C4 C5 C6 C7 C8')).toEqual([0, 2, 3, 0, 0, { error: '#REF!' }, 3])
    file.takeBack(change)
    type(file, 'B1', 'A3')
    expect(shown(file, 'C1')).toEqual([3])
    done(file.request([{ edit: 'renameSheet', sheet: 'S', name: 'T' }], context, at(19)))
    expect(shown(file, 'C1 C5')).toEqual([3, { error: '#REF!' }])
  })
})
