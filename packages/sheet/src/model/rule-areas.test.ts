import { expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet } from '../changing/on-the-rich-workbook.ts'
import { writeBox } from './address.ts'
import { RuleAreas } from './rule-areas.ts'

it('S14 knows which areas with rules a range crosses while rules come, go and move with their rows', () => {
  const file = openSheet(calculated()),
    near = [{ fromRow: 1, toRow: 60, fromColumn: 1, toColumn: 30 }],
    said: number[] = []
  const agrees = (): void => {
    const sheet = file.reader.sheetNamed('Deals')
    if (sheet === undefined) throw new Error('The sheet is missing')
    const kept = (sheet.areasWithRules?.(near) ?? []).map((box) => writeBox(box)).sort(),
      fresh = [...new Set(new RuleAreas().crossing(sheet, '', near).map((box) => writeBox(box)))].sort()
    expect([...new Set(kept)]).toEqual(fresh)
    said.push(fresh.length)
  }
  let turn = 0
  const act = (edit: { readonly edit: string } & Readonly<Record<string, unknown>>): void => {
    done(file.request([edit], contextOf('u_1', `n${turn++}`), atNine))
    agrees()
  }
  const rule = { when: 'formula', formula: '=ROW()>3', look: { fill: '#FF0000' } }
  agrees()
  for (const range of ['Deals!H2:H9', 'Deals!J2:K9', 'Deals!M2:M40'])
    act({ edit: 'setConditionalFormats', range, rules: [rule], keepOthers: true })
  act({ edit: 'insertRows', before: 'Deals!4:4' })
  act({ edit: 'setConditionalFormats', range: 'Deals!J2:K10', rules: [] })
  expect(said[3]).toBe((said[0] ?? 0) + 3)
  expect(said[5]).toBe((said[4] ?? 0) - 1)
})
