import { isRefusal, type Refusal } from '@office/core'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-21T09:00:00.000Z',
      author: 'local',
      ids: { next: () => 'id' + ++next },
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
const sheet = 'Sheet1'
const at = 'Sheet1!A1'
const update = { edit: 'setCells', at, values: [[45]] } satisfies WorkbookEdit
const rule = {
  edit: 'protectSheet',
  sheet,
  on: true,
  editable: at,
  allowed: ['selectUnlockedCells'],
} satisfies WorkbookEdit
const prepare = () => {
  const book = workbooks.create('Budget', author())
  done(book.edit([{ edit: 'addSheet', name: 'Other' }, { ...update, values: [[7, 11]] }, rule]))
  return book
}
const describeCells = (book: Session) =>
  done(book.objects('Sheet1!A1:B1')).objects.map((item) => ({
    value: item.cell?.value,
    locked: item.cell?.protection?.locked,
  }))
const permitted = (book: Session) => done(book.objects(at)).objects[0]?.cell?.protection?.allowed

it('S18 refuses duplicate sheet permissions and conflicting removal instructions before changing styles [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', () => {
  const book = prepare()
  const before = describeCells(book)
  for (const wrong of [
    { ...rule, allowed: ['formatRows', 'formatRows'] },
    { edit: 'protectSheet', sheet, on: false, editable: 'Sheet1!B1' },
    { edit: 'protectSheet', sheet, on: false, allowed: ['sort'] },
    { ...rule, editable: 'Other!A1' },
    { ...rule, editable: ['Sheet1!A1', 'Sheet1!$A$1'] },
    { ...rule, editable: 'Sheet1!A1:C700000' },
  ] satisfies WorkbookEdit[]) {
    expect(book.edit([update, wrong])).toHaveProperty('refused', 'invalid')
    expect(book.revision).toBe(1)
    expect(describeCells(book)).toEqual(before)
    expect(permitted(book)).toEqual(rule.allowed)
  }
  done(book.edit([{ edit: 'protectSheet', sheet, on: false }]))
  expect(permitted(book)).toBeUndefined()
  done(book.edit([{ edit: 'protectSheet', sheet, on: true }]))
  expect(describeCells(book)).toEqual(before)
  book.dispose()
})

it('S18 replays allowed sheet actions and editable exceptions independently from other tabs [cap:SH-70] [cap:CMD-SPREADSHEET-PROTECT-SHEET]', () => {
  const book = prepare()
  const after = {
    ...rule,
    allowed: ['selectUnlockedCells', 'formatRows', 'sort'],
    editable: 'Sheet1!B1',
  } satisfies WorkbookEdit
  done(book.edit([after]))
  expect(permitted(book)).toEqual(after.allowed)
  expect(describeCells(book)).toEqual([
    { value: 7, locked: false },
    { value: 11, locked: false },
  ])
  done(book.undo())
  expect(describeCells(book)).toEqual([
    { value: 7, locked: false },
    { value: 11, locked: true },
  ])
  expect(permitted(book)).toEqual(rule.allowed)
  done(book.redo())
  expect(permitted(book)).toEqual(after.allowed)
  const saved = workbooks.open(done(book.save()), author())
  const excel = done(workbooks.importOffice(done(saved.exportOffice()).bytes, 'Budget.xlsx', author()))
  for (const session of [book, saved, excel]) {
    expect(permitted(session)?.toSorted()).toEqual(after.allowed.toSorted())
    expect(describeCells(session)).toEqual([
      { value: 7, locked: false },
      { value: 11, locked: false },
    ])
    expect(done(session.objects('Other!A1')).objects[0]?.cell?.protection).toBeUndefined()
    expect(session.edit([{ ...update, at: 'Sheet1!C1' }])).toHaveProperty('refused', 'not_allowed')
    done(
      session.edit([
        { ...update, at: 'Other!C1' },
        { ...update, at: 'Sheet1!B1' },
      ]),
    )
    session.dispose()
  }
})
