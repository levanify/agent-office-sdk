import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { expect, it } from 'vitest'

let next = 0
const host = {
  context: () => ({
    now: '2026-12-23T09:00:00.000Z',
    author: 'local',
    ids: { next: () => 'local' + ++next },
    linked: () => undefined,
    upload: () => undefined,
  }),
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('D09 fills 3,600 cells of one table, replaces a word in 1,200 of them and undoes both without searching the table for each cell [cap:DO-31]', () => {
  const rows = 1_200,
    session = documents.create('Orders', host),
    shown = () => JSON.stringify(done(session.read({ place: 'table 1', limit: 10_000 })))
  done(
    session.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: [
          {
            table: {
              headingRows: 0,
              totalRow: false,
              content: Array.from({ length: rows }, (_, i) => [`Order ${i}`, 'Paid', String(i)]),
            },
          },
        ],
      },
    ]),
  )
  const plain = shown()
  done(session.edit([{ edit: 'setTableCells', table: 'table 1', cells: `A1:C${rows}`, style: { fill: '#FFEE00' } }]))
  done(session.edit([{ edit: 'replaceText', find: 'Paid', matchCase: true, wholeWords: true, replacement: 'Settled' }]))
  expect(shown()).toContain('Settled')
  expect(shown()).not.toContain('Paid')
  done(session.undo())
  done(session.undo())
  expect(shown()).toBe(plain)
}, 10_000)
