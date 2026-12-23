import { refuse } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

const rule = { edit: 'protectSheet', sheet: 'Plan', on: true, editable: 'Plan!A2:B2' }
const start = () => calculated(writtenWorkbook({ sheets: { Plan: { A2: 'first', B2: 'second', C2: 'third' } } }))

it('S18 conflicts with simultaneous formatting of the exact editable range only [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', () => {
  const bytes = start()
  const mine = done(openSheet(bytes).request([rule], contextOf(), atNine))
  for (const column of ['C', 'B', 'A']) {
    const other = openSheet(bytes)
    const styling = done(
      other.request(
        [{ edit: 'setStyle', range: 'Plan!' + column + '2', font: { italic: true } }],
        contextOf('u_2', 'b'),
        atNine,
      ),
    )
    const result = other.accept(mine.edits, atNine, {
      allow: (touches) =>
        other.clashes(touches, styling.touched)
          ? refuse('changed_since', 'Reopen the changed cell before granting permission')
          : undefined,
    })
    expect('refusal' in result ? result.refusal.refused : 'applied').toBe(column === 'C' ? 'applied' : 'changed_since')
    expect(other.reader.sheets[0]?.parts.protection === null).toBe(column !== 'C')
  }
})
it('S18 refuses a stored editable exception when another author deleted its row [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', () => {
  const bytes = start()
  const mine = done(openSheet(bytes).request([rule], contextOf(), atNine))
  const changed = openSheet(bytes)
  done(changed.request([{ edit: 'deleteRows', rows: 'Plan!2:2' }], contextOf('u_2', 'b'), atNine))
  const before = changed.save()
  expect(changed.accept(mine.edits, atNine)).toMatchObject({ refusal: { refused: 'deleted' } })
  expect(changed.save()).toEqual(before)
})
