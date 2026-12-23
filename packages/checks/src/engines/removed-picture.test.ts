import { isRefusal, type Refusal } from '@office/core'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'
import { picture } from '../decks/try-deck.ts'

function host() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'item' + ++count },
      linked: () => undefined,
      upload: () => picture,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const add: WorkbookEdit = { edit: 'addPicture', at: 'Second!B2', upload: 'logo', description: 'Logo', name: 'Logo' }
const removals: readonly (readonly [WorkbookEdit, number])[] = [
  [{ edit: 'deleteSheet', sheet: 'Second' }, 0],
  [{ edit: 'deleteShapes', shapes: ['Second!Logo'] }, 0],
  [{ ...add, at: undefined, replace: 'Second!Logo' }, 1],
]
it('F04 writes no picture that the workbook shows nowhere after its sheet or its drawing is deleted [cap:SH-14]', () => {
  for (const [remove, left] of removals) {
    const book = workbooks.create('Pictures', host())
    try {
      done(book.edit([{ edit: 'addSheet', name: 'Second' }, add]))
      const media = () => {
        const pack = OfficePackage.open(done(book.exportOffice()).bytes)
        expect(checkPackage(pack)).toEqual([])
        return pack.paths.filter((path) => path.startsWith('xl/media/'))
      }
      expect(media()).toHaveLength(1)
      done(book.edit([remove]))
      expect(media()).toHaveLength(left)
      done(book.undo())
      expect(media()).toHaveLength(1)
    } finally {
      book.dispose()
    }
  }
})
