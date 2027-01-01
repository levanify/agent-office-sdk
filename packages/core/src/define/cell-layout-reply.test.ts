import { Result } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { inspectedObjects } from './content-fields.ts'

const cell = { table: 'k_1', anchor: 'A3', rowSpan: 1, columnSpan: 1 }
const accepted = (extra: object) =>
  Result.isSuccess(
    readAs(inspectedObjects, [
      { kind: 'table cell', id: 'k_3', place: 'table 1 A3', documentCell: { ...cell, ...extra } },
    ]),
  )
it('T13 validates measured column widths and resolved cell colours [cap:DO-31]', () => {
  expect(accepted({})).toBe(true)
  const format = {
    width: 70,
    columnWidths: [70],
    vertical: 'middle',
    alignment: 'right',
    fill: '#325784',
    borders: { top: null, left: null, right: null, bottom: null },
  }
  expect(accepted({ format })).toBe(true)
  expect(accepted({ format: { ...format, vertical: 'baseline' } })).toBe(true)
  for (const bad of [
    { width: -1 },
    { columnWidths: [-1] },
    { vertical: 5 },
    { fill: 42 },
    { alignment: false },
    { borders: { left: 'wide' } },
  ])
    expect(accepted({ format: { ...format, ...bad } })).toBe(false)
})
it('T13 validates row identity, repeated headings and paginated cell bounds [cap:DO-32]', () => {
  const flow = { row: 'k_row', headingRows: 1, rowsMayBreak: false }
  const page = { page: 2, row: 3, repeated: false, x: 20, y: 25, width: 70, height: 24 }
  expect(accepted({ flow })).toBe(true)
  expect(accepted({ flow: { ...flow, fragments: [page] } })).toBe(true)
  for (const bad of [
    { row: '' },
    { headingRows: -1 },
    { rowsMayBreak: 0 },
    { fragments: [{ ...page, page: 0 }] },
    { fragments: [{ ...page, height: -1 }] },
  ])
    expect(accepted({ flow: { ...flow, ...bad } })).toBe(false)
})
