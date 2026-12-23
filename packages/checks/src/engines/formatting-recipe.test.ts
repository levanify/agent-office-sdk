import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { captureFormatting, inspectFormatting, workbooks, type WorkbookEdit } from '@office/sheet'
import { expect, it } from 'vitest'

function done<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
const options = { context: shelfContext }
const target = "'Q2''s report'!C4"
const from = [
  { edit: 'setStyle', range: "'Q1 report'!G8", numberFormat: '0.0' },
  { edit: 'setStyle', range: "'Q1 report'!F7:G7", numberFormat: '0.00' },
  { edit: 'setStyle', range: "'Q1 report'!G7:G8", font: { italic: true } },
] satisfies WorkbookEdit[]
it('S07 captures a portable sequence from actual formatting and inspects another workbook before editing [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const source = workbooks.create('First quarter', options)
  done(source.edit([{ edit: 'addSheet', name: 'Q1 report', position: 2 }]))
  done(source.edit(from))
  const steps = done(captureFormatting(from))
  expect(steps.map((s) => s.range)).toEqual(['B2', 'A1:B1', 'B1:B2'])
  expect(JSON.stringify(steps)).not.toContain('Q1')
  source.dispose()
  const report = workbooks.create('Summary', options)
  done(report.edit([{ edit: 'addSheet', name: "Q2's report", position: 1 }]))
  done(
    report.edit([
      {
        edit: 'setCells',
        at: target,
        values: [
          [2, 3],
          [4, 5],
        ],
      },
    ]),
  )
  const revision = report.revision
  expect(done(inspectFormatting(steps, target))).toEqual(
    from.map((style, i) => ({ ...style, range: "'Q2''s report'!" + ['D5', 'C4:D4', 'D4:D5'][i] })),
  )
  expect(report.revision).toBe(revision)
  done(report.edit([{ edit: 'recordOperations', action: 'replay', steps, parameters: { target } }]))
  expect(report.revision).toBe(revision + 1)
  const values = (file: typeof report) =>
    done(done(file.range(target + ':D5')).read()).cells.map((row) =>
      row.map((cell) => cell.shown ?? String(cell.value)),
    )
  for (const copy of [
    workbooks.open(done(report.save()), options),
    done(workbooks.importOffice(done(report.exportOffice()).bytes, 'Summary.xlsx', options)),
  ]) {
    expect(values(copy)).toEqual([
      ['2.00', '3.00'],
      ['4', '5.0'],
    ])
    copy.dispose()
  }
  done(report.undo())
  expect(values(report)).toEqual([
    ['2', '3'],
    ['4', '5'],
  ])
  done(report.redo())
  expect(values(report)).toEqual([
    ['2.00', '3.00'],
    ['4', '5.0'],
  ])
  report.dispose()
})
it('S07 confines captured steps to bounded relative visual changes and one destination [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const valid = { edit: 'setStyle', range: 'A1', numberFormat: '0.00' }
  for (const steps of [
    [],
    [valid, { ...valid, hidden: true }],
    [{ ...valid, locked: false }],
    [{ ...valid, edit: 'setCells', values: [[1]] }],
    [{ ...valid, range: 'B!A1' }],
    [{ ...valid, range: 'A1:D12501' }],
    [{ ...valid, range: 'A1:A50000' }, valid],
    [{ edit: 'setStyle', range: 'A1', font: {} }],
    Array.from({ length: 65 }, () => valid),
  ])
    expect(inspectFormatting(steps, target)).toHaveProperty('refused', 'invalid')
  expect(
    inspectFormatting(
      Array.from({ length: 64 }, () => valid),
      target,
    ),
  ).toHaveLength(64)
  expect(inspectFormatting([{ ...valid, range: 'A1:B25000' }], target)).toHaveLength(1)
  expect(inspectFormatting([{ ...valid, range: 'A1:B1' }], 'Sheet1!XFD1')).toHaveProperty('refused', 'invalid')
  expect(inspectFormatting([valid], 'Sheet1!A1:B2')).toHaveProperty('refused', 'invalid')
  expect(captureFormatting([...from, { ...valid, range: 'Sheet2!A1' }])).toHaveProperty('refused', 'invalid')
  expect(captureFormatting([{ edit: 'setStyle', range: 'Sheet1!A1', locked: true }])).toHaveProperty(
    'refused',
    'invalid',
  )
})
