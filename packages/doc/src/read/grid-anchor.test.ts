import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('W03 uses the same retained cell ID for both axes after insertion and rejects a foreign cell [cap:DO-29] [cap:CMD-DOCUMENT-SET-TABLE-LAYOUT]', () => {
  const file = documents.create('Cell addresses', { context: shelfContext }),
    table = 'table 1'
  done(
    file.edit([
      {
        edit: 'addTable',
        headingRows: 1,
        totalRow: false,
        where: 'end',
        content: [
          ['Name', 'Sales'],
          ['North', 'Red'],
        ],
      },
      { edit: 'addTable', headingRows: 1, totalRow: false, where: 'end', content: [['Group', 'Total']] },
    ]),
  )
  const at = (place: string) => done(file.read({ what: 'object', place })).objects?.[0]?.id
  const id = at('table 1 B2'),
    foreign = at('table 2 A1')
  if (id === undefined || foreign === undefined) throw Error('Missing table cell')
  done(file.edit([{ edit: 'insertTableColumns', table, before: 2, count: 1 }]))
  expect(at('table 1 C2')).toBe(id)
  const move = { axis: 'column', from: id, to: 1 } as const
  expect(isRefusal(file.edit([{ edit: 'setTableLayout', table, move }]))).toBe(false)
  expect(at('table 1 A2')).toBe(id)
  const saved = done(file.save())
  expect(file.edit([{ edit: 'setTableLayout', table, move: { ...move, from: foreign } }])).toHaveProperty(
    'refused',
    'invalid',
  )
  expect(done(file.save())).toEqual(saved)
  const row = { axis: 'row', from: id, to: 1 } as const
  done(file.edit([{ edit: 'setTableLayout', table, move: row }]))
  expect(at('table 1 A1')).toBe(id)
  done(file.undo())
  expect(at('table 1 A2')).toBe(id)
  done(file.undo())
  expect(at('table 1 C2')).toBe(id)
})
