import { Schema } from 'effect'
import { isRefusal, UserText, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'
import { readBlockId } from '../model/ids.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw Error(value.message)
  return value
}
it('W03 resolves the nested paragraph path to its current cell address after a row move [cap:DO-29]', () => {
  const file = documents.create('Items', { context: shelfContext })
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
          ['South', 'Blue'],
        ],
      },
    ]),
  )
  const id = readBlockId(done(file.read({ what: 'object', place: 'table 1 B3 paragraph 1' })).objects?.[0]?.id)
  if (id === undefined) throw Error('Missing paragraph')
  const source = openSnapshot(done(file.save()))
  const path = Schema.decodeUnknownSync(UserText)(source.placeOf(id))
  expect(source.addressOf(Schema.decodeUnknownSync(UserText)(id))).toBe('table 1 B3')
  expect(source.addressOf(path)).toBe('table 1 B3')
  done(file.edit([{ edit: 'setTableLayout', table: 'table 1', move: { axis: 'row', from: 3, to: 2 } }]))
  const moved = openSnapshot(done(file.save()))
  expect(moved.addressOf(path)).toBe('table 1 B2')
  expect(moved.addressOf(Schema.decodeUnknownSync(UserText)('k_other/' + id))).toBeUndefined()
})
