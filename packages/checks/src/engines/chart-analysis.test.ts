import { unpackFiles } from '@office/ooxml'
import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

const host = () => {
  let next = 0
  return { context: () => ({ now: '2026-12-19T09:00:00.000Z', author: 'local', ids: { next: () => `place${++next}` }, linked: () => undefined, upload: () => undefined }) }
}
function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('H14 S22 commits a fit with error bars as a single reversible SDK change and reopens the sheet chart', () => {
  const book = workbooks.create('Monthly results', host())
  success(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Month', 'Sales'], ['May', 12], ['June', 18], ['July', 30]] },
    { edit: 'addChart', on: 'Sheet1!E2', kind: 'line', title: 'Sales', data: { range: 'Sheet1!A1:B4' } }]))
  const xml = (bytes: Uint8Array): string => {
    const part = [...unpackFiles(bytes)].find(([name]) => /^xl\/charts\/chart\d+\.xml$/.test(name))
    if (part === undefined) throw new Error('Missing sheet chart')
    return new TextDecoder().decode(part[1])
  }
  const chart = () => xml(success(book.exportOffice()).bytes)
  const input = { edit: 'setSeries', series: 1, chart: 'Sheet1!Chart 1', fit: 'linear' } as const
  const before = chart()
  expect(book.edit([{ ...input, errors: { minus: [1], plus: [1] } }])).toMatchObject({ refused: 'invalid' })
  expect(chart()).toEqual(before)
  success(book.edit([{ ...input, errors: { minus: [1, 0, 3], plus: [1, 2, 4] } }]))
  const after = chart()
  expect(after).toContain('<c:errValType val="cust"')
  success(book.undo())
  expect(chart()).toEqual(before)
  success(book.redo())
  expect(chart()).toEqual(after)
  const copy = success(workbooks.importOffice(success(book.exportOffice()).bytes, 'Monthly.xlsx', host()))
  expect(xml(success(copy.exportOffice()).bytes)).toContain('<c:trendlineType val="linear"')
  copy.dispose()
  book.dispose()
})
