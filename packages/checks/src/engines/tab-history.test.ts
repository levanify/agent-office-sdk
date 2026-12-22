import { isRefusal, type Refusal } from '@office/core'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-20T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

type Session = ReturnType<typeof workbooks.create>
type Permission = NonNullable<Extract<WorkbookEdit, { readonly edit: 'protectWorkbook' }>['allowed']>[number]
const lock = (allowed: readonly Permission[]) => ({ edit: 'protectWorkbook' as const, on: true, allowed: [...allowed] })
const sheet = 'Sheet1'
const input = { edit: 'setCells', at: 'Sheet1!A1', values: [[37]] } satisfies WorkbookEdit
const blank = { edit: 'addSheet', name: 'Blank' } as const
const copy = { edit: 'copySheet', sheet, name: 'Review' } as const
const read = (book: Session, at = 'Sheet1!A1') => done(book.objects(at)).objects[0]
const operations: Readonly<Record<Permission, WorkbookEdit>> = {
  add: blank,
  copy,
  delete: { edit: 'deleteSheet', sheet },
  move: { edit: 'moveSheet', sheet, position: 2 },
  rename: { edit: 'renameSheet', sheet, name: 'Sales' },
  visibility: { edit: 'setSheetView', sheet, hidden: true },
}

it('S18 keeps copy authority independent of add across repeated undo and redo [cap:SH-69]', () => {
  const book = workbooks.create('Budget', author())
  done(book.edit([input, lock(['copy', 'delete'])]))
  done(book.edit([copy]))
  const before = read(book, 'Review!A1')
  expect(before?.cell?.value).toBe(37)
  for (let cycle = 0; cycle < 2; cycle++) {
    done(book.undo())
    expect(book.objects('Review!A1')).toHaveProperty('refused')
    const revision = book.revision
    expect(book.edit([blank])).toHaveProperty('refused', 'not_allowed')
    expect(book.revision).toBe(revision)
    expect(book.redo()).toMatchObject({ kind: 'redo', revision: revision + 1 })
    expect(read(book, 'Review!A1')).toEqual(before)
  }
  const saved = workbooks.open(done(book.save()), author())
  expect(read(saved, 'Review!A1')?.cell).toMatchObject({ value: 37, structure: { allowed: ['copy', 'delete'] } })
  const excel = done(workbooks.importOffice(done(saved.exportOffice()).bytes, 'Budget.xlsx', author()))
  expect(read(excel, 'Review!A1')?.cell).toMatchObject({ value: 37, structure: { allowed: [] } })
  expect(excel.edit([{ ...copy, name: 'Another' }])).toHaveProperty('refused', 'not_allowed')
  excel.dispose()
  saved.dispose()
  book.dispose()
})

it('S18 checks every workbook structure action independently and keeps invalid batches atomic [cap:SH-69]', () => {
  const all: Permission[] = ['add', 'copy', 'delete', 'move', 'rename', 'visibility']
  for (const action of all) {
    const book = workbooks.create('Rules', author())
    done(book.edit([{ edit: 'addSheet', name: 'Other' }, lock([action])]))
    for (const denied of all) {
      if (denied === action) continue
      expect(book.edit([input, operations[denied]])).toHaveProperty('refused', 'not_allowed')
      expect(book.revision).toBe(1)
      expect(read(book)?.cell?.value).toBeUndefined()
    }
    done(book.edit([input, operations[action]]))
    book.dispose()
  }
  const book = workbooks.create('Limits', author())
  done(book.edit([lock(all)]))
  expect(read(book)?.cell?.structure?.allowed).toEqual(all)
  for (const action of ['delete', 'visibility'] as const)
    expect(book.edit([operations[action]])).toHaveProperty('refused', 'last_sheet')
  for (const invalid of [lock(['copy', 'copy']), { ...lock(['move']), on: false }]) {
    expect(book.edit([input, invalid])).toHaveProperty('refused', 'invalid')
    expect(book.revision).toBe(1)
    expect(read(book)?.cell?.value).toBeUndefined()
  }
  done(book.edit([lock([]), input]))
  expect(read(book)?.cell).toMatchObject({ value: 37, structure: { allowed: [] } })
  expect(book.editAt(1, [blank])).toHaveProperty('refused', 'changed_since')
  book.dispose()
})
