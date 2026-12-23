import { isRefusal, type Refusal } from '@office/core'
import { attribute, bytesOfText, child, childrenOf, OfficePackage, type Element } from '@office/ooxml'
import { workbooks } from '@office/sheet'

export type LineBook = ReturnType<typeof workbooks.create>
export function lineHost() {
  let count = 0
  return {
    context: () => ({
      now: '2026-12-23T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
export function given<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw Error(item.message)
  return item
}
export const opened = (bytes: Uint8Array, name: string): LineBook =>
  given(workbooks.importOffice(bytes, name, lineHost()))
const has = (element: Element, name: string) => attribute(element, name) === '1'
const number = (element: Element | undefined, name: string) => {
  const text = attribute(element, name)
  return text === undefined ? undefined : Number(text)
}
export function modernLines(book: LineBook) {
  const sheet = OfficePackage.open(given(book.exportOffice()).bytes).xml('xl/worksheets/sheet1.xml'),
    format = child(sheet, 'sheetFormatPr'),
    outline = child(child(sheet, 'sheetPr'), 'outlinePr')
  return {
    rows: childrenOf(child(sheet, 'sheetData'), 'row')
      .filter((row) => ['ht', 'outlineLevel', 'hidden', 'collapsed'].some((name) => attribute(row, name) !== undefined))
      .map((row) => ({
        at: number(row, 'r'),
        height: number(row, 'ht'),
        chosen: has(row, 'customHeight'),
        level: number(row, 'outlineLevel') ?? 0,
        hidden: has(row, 'hidden'),
        folded: has(row, 'collapsed'),
      })),
    columns: childrenOf(child(sheet, 'cols'), 'col').map((column) => ({
      from: number(column, 'min'),
      to: number(column, 'max'),
      units: Math.round((number(column, 'width') ?? 0) * 256),
      level: number(column, 'outlineLevel') ?? 0,
      hidden: has(column, 'hidden'),
      folded: has(column, 'collapsed'),
    })),
    levels: [number(format, 'outlineLevelRow') ?? 0, number(format, 'outlineLevelCol') ?? 0],
    standard: [number(format, 'defaultRowHeight'), Math.round((number(format, 'defaultColWidth') ?? 0) * 256)],
    before: [attribute(outline, 'summaryBelow') === '0', attribute(outline, 'summaryRight') === '0'],
  }
}
export function measuredBook(rows: string): Uint8Array {
  const book = workbooks.create('Measured', lineHost())
  try {
    given(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Long text'], [2], [3]] }]))
    const file = OfficePackage.open(given(book.exportOffice()).bytes),
      path = 'xl/worksheets/sheet1.xml',
      text = file.text(path) ?? ''
    file.setBytes(path, bytesOfText(text.replace(/<row r="2"/, rows)))
    return file.save()
  } finally {
    book.dispose()
  }
}
