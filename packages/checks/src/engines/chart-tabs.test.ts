import { isRefusal, LocalSession, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { chartsRead, openSnapshot, sheet, workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
function done<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}
function host() {
  let n = 0
  return {
    context: () => ({
      author: 'local',
      now: '2026-12-21T00:00:00.000Z',
      ids: { next: () => 'sample' + ++n },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function bytes(book: { readonly save: () => Uint8Array | Refusal }) {
  const copy = workbooks.open(done(book.save()), host())
  try {
    return done(copy.exportOffice()).bytes
  } finally {
    copy.dispose()
  }
}
const source = 'Sheet1!Trend',
  target = 'Dashboard!Trend',
  move = { edit: 'moveChartToSheet', chart: source, name: 'Dashboard', position: 1 }
const add = { edit: 'addChart', kind: 'line', on: 'Sheet1!E2', name: 'Trend', data: { range: 'Sheet1!A1:B3' } }
function ready() {
  const book = new LocalSession(sheet, sheet.empty('Sales'), host())
  done(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Month', 'Net'],
          ['May', 14],
          ['June', 18],
        ],
      },
      add,
    ]),
  )
  return book
}
function id(book: ReturnType<typeof ready>, name: string) {
  return done(chartsRead(openSnapshot(done(book.save()))).charts.find(name))
}
function checked(bytes: Uint8Array) {
  const file = OfficePackage.open(bytes)
  const rels = (part: string, type: string) =>
    file
      .relations(part)
      .filter((r) => r.type.endsWith('/' + type))
      .map((r) => r.target)
  const single = (part: string, type: string) => {
    const list = rels(part, type)
    expect(list).toHaveLength(1)
    return list[0] ?? ''
  }
  const part = single('xl/workbook.xml', 'chartsheet')
  expect(file.contentType(part)).toBe('application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml')
  expect(file.text(part)).toContain('<chartsheet')
  expect(file.text(part)).not.toContain('sheetData')
  expect(file.text(part)).toContain('orientation="landscape"')
  expect(rels(single('xl/workbook.xml', 'worksheet'), 'drawing')).toEqual([])
  const drawing = single(part, 'drawing')
  expect(file.text(drawing)).toContain('<xdr:absoluteAnchor')
  expect(file.text(drawing)).toMatch(/<xdr:ext cx="[1-9]\d+" cy="[1-9]\d+"/)
  return file.text(single(drawing, 'chart')) ?? ''
}
it('H14 S09 moves a live chart onto a native tab and keeps its source through reorder, undo and Excel reopening [cap:SH-57]', () => {
  const book = ready()
  try {
    const old = id(book, source)
    expect(book.edit([move])).toMatchObject({ kind: 'edit' })
    expect(id(book, target)).toBe(old)
    expect(openSnapshot(done(book.save())).sheets.map((s) => s.name)).toEqual(['Dashboard', 'Sheet1'])
    expect(checked(bytes(book))).toContain('Sheet1')
    done(book.undo())
    expect(id(book, source)).toBe(old)
    expect(openSnapshot(done(book.save())).sheets.map((s) => s.name)).toEqual(['Sheet1'])
    done(book.redo())
    expect(id(book, target)).toBe(old)
    done(book.edit([{ edit: 'moveSheet', sheet: 'Dashboard', position: 2 }]))
    const imported = done(workbooks.importOffice(bytes(book), 'Sales.xlsx', host()))
    try {
      expect(openSnapshot(done(imported.save())).sheets.map((s) => s.name)).toEqual(['Sheet1', 'Dashboard'])
      expect(imported.edit([{ edit: 'setCells', at: 'Dashboard!A1', values: [[1]] }])).toHaveProperty('refused')
      done(imported.edit([{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Details' }]))
      done(
        imported.edit([
          { edit: 'setCells', at: 'Details!B3', values: [[38]] },
          { edit: 'setChartText', chart: target, title: 'Latest' },
        ]),
      )
      const xml = checked(done(imported.exportOffice()).bytes)
      expect(xml).toContain('Details')
      expect(xml).toContain('<c:v>38</c:v>')
      expect(xml).toContain('Latest')
    } finally {
      imported.dispose()
    }
  } finally {
    book.dispose()
  }
})
it('H14 S18 keeps hidden and protected drawings in place and rejects grid edits on a chart tab [cap:SH-57]', () => {
  const book = ready()
  try {
    expect(sheet.listed(move.edit)).toBeDefined()
    for (const rejected of [
      { ...move, position: 4 },
      { ...move, name: 'Sheet1' },
      { ...move, name: 'Bad?' },
      { ...move, chart: 'Missing' },
    ])
      expect(book.edit([rejected])).toHaveProperty('refused')
    done(book.edit([{ edit: 'addSheet', name: 'Extra' }]))
    for (const lock of [
      { edit: 'setSheetView', sheet: 'Sheet1', hidden: true },
      { edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['sort'] },
      { edit: 'protectWorkbook', on: true, allowed: ['move'] },
    ]) {
      done(book.edit([lock]))
      expect(book.edit([move])).toHaveProperty('refused')
      done(book.undo())
    }
    done(book.edit([move]))
    const revision = book.revision
    for (const rejected of [
      { edit: 'setCells', at: 'Dashboard!A1', values: [[5]] },
      { ...add, on: 'Dashboard!E2' },
      { ...move, chart: target, name: 'Second' },
      { edit: 'deleteShapes', shapes: [target] },
      { edit: 'placeOnSheet', shape: target, width: 99 },
    ])
      expect(book.edit([rejected])).toHaveProperty('refused')
    expect(book.revision).toBe(revision)
  } finally {
    book.dispose()
  }
})
