import { isRefusal, type Refusal } from '@office/core'
import { packFiles, unpackFiles } from '@office/ooxml'
import { workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return { context: () => ({ now: '2026-12-20T09:00:00.000Z', author: 'local', ids: { next: () => 'local' + ++next }, linked: () => undefined, upload: () => undefined }) }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const exported = (session: Book) => done(session.exportOffice()).bytes
const part = (session: Book, path = 'xl/worksheets/sheet1.xml') => new TextDecoder().decode(unpackFiles(exported(session)).get(path))
const reopened = (book: Book) => done(workbooks.importOffice(exported(book), 'Operations.xlsx', author()))

const input = { edit: 'setCells' as const, at: 'Sheet1!A1', values: [[10]] }
const sheet = 'Sheet1'
const rename = { edit: 'renameSheet', sheet, name: 'Sales' } as const
const lock = { edit: 'protectWorkbook', on: true } as const
const first = (book: Book) => done(done(book.range('Sheet1!A1')).read()).cells[0]?.[0]?.value

it('S18 refuses a mixed write, copy or fill without changing any editable cell', () => {
  const book = workbooks.create('Input', author())
  done(book.edit([{ ...input, values: [[4], [5], [6]] }, { edit: 'protectSheet', sheet, on: true, editable: 'Sheet1!A1:A2' }]))
  for (const session of [book, workbooks.open(done(book.save()), author()), reopened(book)]) {
    expect(done(session.objects('Sheet1!A1:A3')).objects.map((o) => o.cell?.protection?.locked)).toEqual([false, false, true])
    const revision = session.revision
    for (const denied of [
      { ...input, at: 'Sheet1!A2', values: [[12], [13]] },
      { edit: 'copyCells', from: 'Sheet1!A1:A2', to: 'Sheet1!A2', what: 'values' },
      { edit: 'fillCells', range: 'Sheet1!A1:A3', direction: 'down' },
    ] satisfies WorkbookEdit[]) {
      expect(session.edit([input, denied])).toHaveProperty('refused', 'not_allowed')
      expect(first(session)).toBe(4)
      expect(session.revision).toBe(revision)
    }
    done(session.edit([input]))
    expect(first(session)).toBe(10)
    done(session.undo())
    expect(first(session)).toBe(4)
    session.dispose()
  }
})

it('S18 keeps tab structure locked across save and Excel export while allowing data and zoom', () => {
  const book = workbooks.create('Locked', author())
  done(book.edit([{ edit: 'addSheet', name: 'Other' }, lock]))
  expect(part(book, 'xl/workbook.xml')).toContain('lockStructure="1"')
  for (const session of [book, workbooks.open(done(book.save()), author()), reopened(book)]) {
    for (const denied of [
      rename, { edit: 'addSheet', name: 'Added' }, { edit: 'copySheet', sheet, name: 'Copy' },
      { edit: 'deleteSheet', sheet }, { edit: 'moveSheet', sheet, position: 2 },
      { edit: 'setSheetView', sheet, hidden: true },
    ] as const) expect(session.edit([input, denied])).toHaveProperty('refused', 'not_allowed')
    expect(first(session)).toBeUndefined()
    done(session.edit([input, { edit: 'setSheetView', sheet, zoom: 125 }]))
    expect(first(session)).toBe(10)
    done(session.edit([{ ...lock, on: false }]))
    done(session.undo())
    expect(session.edit([rename])).toHaveProperty('refused', 'not_allowed')
    done(session.redo())
    done(session.edit([rename]))
    expect(part(session, 'xl/workbook.xml')).not.toContain('lockStructure="1"')
  }
})

it('S18 permits only the named tab actions and restores the prior policy on undo', () => {
  const book = workbooks.create('Policy', author())
  done(book.edit([{ ...lock, allowed: ['rename'] }]))
  const copy = workbooks.open(done(book.save()), author())
  expect(copy.edit([{ edit: 'addSheet', name: 'Sales' }])).toHaveProperty('refused', 'not_allowed')
  done(copy.edit([rename]))
  done(copy.undo())
  done(book.undo())
  done(book.edit([{ edit: 'addSheet', name: 'Sales' }]))
})

it('S18 persists each sheet action independently and checks changes before writing', () => {
  const checks = [
    ['formatCells', { edit: 'setStyle', range: 'Sheet1!B2', font: { bold: true } }],
    ['formatColumns', { edit: 'setSize', columns: 'Sheet1!B:C', size: 23 }],
    ['formatRows', { edit: 'setSize', rows: 'Sheet1!2:3', size: 30 }],
    ['insertRows', { edit: 'insertRows', before: 'Sheet1!4', count: 1 }],
    ['insertColumns', { edit: 'insertColumns', before: 'Sheet1!D', count: 1 }],
    ['insertHyperlinks', { edit: 'setHyperlink', at: 'Sheet1!B2', to: 'https://example.com/report' }],
    ['deleteRows', { edit: 'deleteRows', rows: 'Sheet1!4:4' }],
    ['deleteColumns', { edit: 'deleteColumns', columns: 'Sheet1!D:D' }],
    ['sort', { edit: 'sort', range: 'Sheet1!A2:C3', by: [{ column: 'A' }] }],
    ['autoFilter', { edit: 'setFilter', range: 'Sheet1!A1:C3', columns: [{ column: 'Amount', conditions: [{ is: 'greaterThan', value: 15 }] }] }],
    ['objects', { edit: 'setNote', cell: 'Sheet1!B2', text: 'Review' }],
    ['scenarios', { edit: 'setScenario', sheet, name: 'Plan', action: 'capture', inputs: ['Sheet1!C2'] }],
    ['pivotTables', { edit: 'setPivot', at: 'Sheet1!F2', source: 'Data', rows: 'Team', columns: 'Area', values: 'Amount' }],
  ] satisfies readonly (readonly [NonNullable<Extract<WorkbookEdit, { readonly edit: 'protectSheet' }>['allowed']>[number], WorkbookEdit])[]
  const book = workbooks.create('Actions', author())
  done(book.edit([{ ...input, values: [['Team', 'Area', 'Amount'], ['Z', 'East', 10], ['A', 'West', 20]] }]))
  const rule = { edit: 'protectSheet' as const, sheet, on: true, editable: 'Sheet1!A1:I12' }
  for (const [action, change] of checks) {
    const held = workbooks.open(done(book.save()), author())
    if (action === 'pivotTables') done(held.edit([{ edit: 'setTable', name: 'Data', range: 'Sheet1!A1:C3' }]))
    done(held.edit([{ ...rule, allowed: [] }]))
    expect(held.edit([change]), action).toHaveProperty('refused', 'not_allowed')
    done(held.edit([{ ...rule, allowed: [action] }]))
    const again = reopened(held)
    expect(done(again.objects('Sheet1!A1')).objects[0]?.cell?.protection?.allowed).toEqual([action])
    expect(again.edit([change]), action).not.toHaveProperty('refused')
    done(again.undo())
    held.dispose()
    again.dispose()
  }
})

it('S18 keeps externally managed structure protection and unrelated workbook flags intact', () => {
  const book = workbooks.create('External', author()), file = 'xl/workbook.xml'
  done(book.edit([lock]))
  const bytes = packFiles([...unpackFiles(exported(book))].map(([path, original]) => ({
    path, squeeze: true, bytes: path !== file ? original : new TextEncoder().encode(new TextDecoder().decode(original).replace('lockStructure="1"', 'lockStructure="1" lockWindows="1" workbookPassword="ABCD"')),
  })))
  const opened = done(workbooks.importOffice(bytes, 'External.xlsx', author()))
  expect(done(opened.objects(input.at)).objects[0]?.cell?.structure).toEqual({ allowed: [], managed: true })
  expect(opened.edit([{ ...lock, on: false }])).toHaveProperty('refused', 'not_allowed')
  expect(opened.edit([rename])).toHaveProperty('refused', 'not_allowed')
  done(opened.edit([input]))
  const xml = part(opened, file)
  expect(xml).toContain('lockWindows="1"')
  expect(xml).toContain('workbookPassword="ABCD"')
  expect(xml).toContain('lockStructure="1"')
})
