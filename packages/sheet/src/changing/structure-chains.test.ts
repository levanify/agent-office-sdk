import type { RawEdit } from '@office/core'
import { describe, expect, it } from 'vitest'
import { atNine, contextOf, done, faultsOf, openSheet, shown, workedOutAgain, type OpenSheet } from './on-the-rich-workbook.ts'
import { randomFrom } from './random-edits.ts'
import { lostColumns, plainView, structured, structureEdit } from './structure-edits.ts'

const start = structured().save(), chains = 12, long = 30
const request = (file: OpenSheet, edit: RawEdit, author: string): ReturnType<OpenSheet['request']> => file.request([edit], contextOf(author, `${author}x`), atNine)
const ways = (edit: RawEdit): string => /^(?:insert|delete)(Rows|Columns)$/.exec(edit.edit)?.[1] ?? edit.edit
const orderIsTheirs = (one: RawEdit, other: RawEdit): boolean => [one.edit, other.edit].includes('copySheet') || /^(Rows|Columns)$/.test(ways(one)) && ways(one) === ways(other)

describe('random changes to tables, merged cells, filters and totals', () => {
  for (let seed = 1; seed <= chains; seed++) it(`F02 a file that other programs wrote differently gives the same after every change (${seed} of ${chains})`, () => {
    const random = randomFrom(seed * 6_113), file = openSheet(start)
    for (let made = 0, tries = 0; made < long && tries < long * 10; tries++) {
      const before = plainView(file.reader), edit = structureEdit(random, file.reader), result = file.request([edit], contextOf('u_1', `s${tries}x`), atNine)
      if ('refusal' in result) { expect(plainView(file.reader)).toEqual(before); continue }
      made++
      expect([lostColumns(file.reader), faultsOf(file)], JSON.stringify(edit)).toEqual([[], []])
      expect(plainView(workedOutAgain(file).reader, 'file'), JSON.stringify(edit)).toEqual(plainView(file.reader, 'file'))
    }
  })
  for (let seed = 1; seed <= chains; seed++) it(`E03 two people who are not asked get the same in both orders (${seed} of ${chains})`, () => {
    const random = randomFrom(seed * 7_621), file = openSheet(start)
    for (let tries = 0; tries < long; tries++) {
      const bytes = file.save(), one = structureEdit(random, file.reader), other = structureEdit(random, file.reader), first = request(openSheet(bytes), one, 'u_1'), second = request(openSheet(bytes), other, 'u_2')
      if ('refusal' in first) continue
      done(file.accept(first.edits, atNine))
      if ('refusal' in second || orderIsTheirs(one, other) || openSheet(bytes).clashes(first.touched, second.touched)) continue
      const views = [[first, second], [second, first]].map((order) => { const copy = openSheet(bytes), refused = order.some((change) => 'refusal' in copy.accept(change.edits, atNine)); return refused ? 'refused' : plainView(copy.reader, 'both orders') })
      if (!views.includes('refused')) expect(views[1], JSON.stringify([one, other])).toEqual(views[0])
    }
  })
  it('E03 two people who type into blank cells of one typed total are always asked', () => {
    const random = randomFrom(4_409), totals = 'Data!H1 Data!H2 Data!H3 Data!H4 Data!H5 Data!H6'
    const was = shown(openSheet(start), totals)
    let asked = 0
    for (let tries = 0; tries < 200; tries++) {
      const type = (): RawEdit => ({ edit: 'setCells', at: `${['Data', 'Data', 'Jan', 'Mar'][random(4)] ?? 'Data'}!${'AAB'[random(3)] ?? 'A'}${4 + random(3)}`, values: [[1 + random(90)]] })
      const one = type(), other = type(), numbers = [one, other].map((edit) => { const file = openSheet(start); return { change: done(request(file, edit, 'u_1')), totals: shown(file, totals) } }), [a, b] = numbers
      if (a === undefined || b === undefined || !was.some((_, i) => a.totals[i] !== was[i] && b.totals[i] !== was[i])) continue
      asked++
      expect(openSheet(start).clashes(a.change.touched, b.change.touched), JSON.stringify([one, other])).toBe(true)
    }
    expect(asked).toBeGreaterThan(20)
  })
})
