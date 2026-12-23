import { it, expect } from 'vitest'
import { OfficePackage } from '@office/ooxml'
import { openSheet } from '../changing/on-the-rich-workbook.ts'
import { doing, made, refusedFor } from '../changing/trying-edits.ts'
import { written, opened, rewritten } from './made-file.ts'
import { saveSnapshot } from './snapshot.ts'

const move = { edit: 'moveChartToSheet', chart: 'Data!HiddenTrend', name: 'Summary' }
function hidden(onTab: boolean) {
  const file = doing(made({ Data: { A1: 'Date', B1: 'Count', A2: 'May', B2: 17, A3: 'June', B3: 8 } }), {
    edit: 'addChart',
    kind: 'line',
    name: 'HiddenTrend',
    on: 'Data!D2',
    data: { range: 'Data!A1:B3' },
  })
  if (onTab) doing(file, move)
  const bytes = rewritten(written(file.reader).bytes, (text) => text.replace('<xdr:cNvPr ', '<xdr:cNvPr hidden="1" '))
  const book = opened(bytes)
  expect(book.sheetNamed(onTab ? 'Summary' : 'Data')?.parts.drawings[0]?.kept).toContain('hidden="1"')
  return book
}
it('H14 S18 refuses a move of a hidden drawing on a visible worksheet [cap:SH-57]', () => {
  const file = openSheet(saveSnapshot(hidden(false)))
  expect(refusedFor(file, move)).toBe('not_allowed')
  expect(file.reader.sheets.map((s) => s.name)).toEqual(['Data'])
})
it('H14 F10 keeps every chart tab readable after omitting a hidden drawing from a shared copy [cap:SH-57]', () => {
  const book = hidden(true)
  const again = opened(written(book).bytes)
  expect(again.sheetNamed('Summary')?.parts.drawings[0]?.kept).toContain('hidden="1"')
  for (const kind of ['clean', 'numbers'] as const) {
    const bytes = written(book, kind).bytes,
      parts = OfficePackage.open(bytes)
    const tab = parts.relations('xl/workbook.xml').find((r) => r.type.endsWith('/chartsheet'))?.target
    expect(tab).toBeDefined()
    expect(parts.text(tab ?? '')).toContain('<chartsheet')
    expect(parts.text(tab ?? '')).toContain('<drawing')
    const drawing = parts.relations(tab ?? '').find((r) => r.type.endsWith('/drawing'))?.target
    expect(parts.text(drawing ?? '')).toContain('xdr:wsDr')
    expect(parts.paths.filter((p) => p.startsWith('xl/charts/'))).toEqual([])
    expect(opened(bytes).sheetNamed('Summary')?.parts.drawings).toEqual([])
  }
})
