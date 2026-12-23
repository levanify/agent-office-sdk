import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { NamedCells } from './named-cells.ts'

it('S10 shows only names that resolve back to the selected address in the active sheet [cap:SH-37]', () => {
  const book = writtenWorkbook({
    sheets: { Central: { A1: 4 }, East: { B2: 8 } },
    names: { Basis: '=Central!$A$1', Office: '=East!$B$2', Extra: '=LAMBDA(v,v+1)' },
  })
  const [central, east] = book.sheets
  const [basis, office, extra] = book.names
  if (!central || !east || !basis || !office || !extra) throw new Error('Missing reference inputs')
  const index = new NamedCells()
  const a1 = { fromRow: 1, toRow: 1, fromColumn: 1, toColumn: 1 }
  const b2 = { fromRow: 2, toRow: 2, fromColumn: 2, toColumn: 2 }
  book.putNames([basis, { ...office, sheet: central.id }, { ...extra, name: basis.name, sheet: central.id }])
  index.read(book, 1)
  expect(index.nameOf(central.id, a1)).toBeUndefined()
  expect(index.nameOf(east.id, b2)).toBeUndefined()
  book.putNames([basis, { ...office, sheet: east.id }])
  index.read(book, 2)
  expect(index.nameOf(central.id, a1)).toBe('Basis')
  expect(index.nameOf(east.id, b2)).toBe('Office')
})
