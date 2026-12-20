import { describe, expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { richWorkbook } from '../../changing/rich-workbook.ts'
import { plainColour } from '../../model/plain-colour.ts'
import { readWorkbook } from '../../file/read-workbook.ts'
import { writeWorkbook } from '../../file/write-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { setSheetView } from '../sheets/set-sheet-view.ts'
import { setStyle } from './set-style.ts'

const context = { ids: { next: () => 'i1' }, author: 'u_1', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
function coloured(): WorkbookReader {
  const book = richWorkbook(), style = setStyle.prepare(book, { range: 'Revenue!B3', fill: '#1f3a5f', font: { colour: '#1F3A5F' } }, context)
  if (isRefusal(style) || isRefusal(style.run(book))) throw new Error('The style was refused')
  const view = setSheetView.prepare(book, { sheet: 'Revenue', tabColour: '#1f3a5f' }, context)
  if (isRefusal(view) || isRefusal(view.run(book))) throw new Error('The colour of the sheet was refused')
  return book
}
function colours(book: WorkbookReader): readonly (string | undefined)[] {
  const sheet = book.sheetNamed('Revenue'), row = sheet?.rows.keyAt(3), column = sheet?.columns.keyAt(2), style = row === undefined || column === undefined ? undefined : book.style(sheet?.cell(row, column)?.style ?? 0)
  return [style?.fill.colour, style?.font.colour, sheet?.parts.view.tabColour].map((c) => plainColour(c, book.theme))
}

describe('a fixed colour', () => {
  it('S07 is the colour that was asked for', () => { expect(colours(coloured())).toEqual(['#1F3A5F', '#1F3A5F', '#1F3A5F']) })
  it('S07 is the same colour after saving as xlsx and opening again', () => {
    const { bytes } = writeWorkbook(coloured(), { copy: 'full', now: '2026-12-19T00:00:00.000Z' })
    expect(colours(readWorkbook(bytes, { title: 'Model', zone: 'UTC' }).book)).toEqual(['#1F3A5F', '#1F3A5F', '#1F3A5F'])
  })
})
