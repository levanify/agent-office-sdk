import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

async function excel() {
  const values = [['Month', 'Revenue', 'Private'], ['May', 125, 678], ['June', 98, 945], ['Hidden', 500, 0]]
  const range = {
    address: 'Data!A1:C4', rowIndex: 0, columnIndex: 0, rowCount: 4, columnCount: 3,
    worksheet: { id: 'tab', name: 'Data', load() {} }, load() {},
    getRow: (i: number) => ({ rowHidden: i === 3, load() {} }), getColumn: (i: number) => ({ columnHidden: i === 2, load() {} }),
    values, formulas: [values[0], ['May', '=25*5', 678], values[2], values[3]],
    get text() { return values.map((row) => row.map(String)) },
    valueTypes: values.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: values.map(() => ['General', 'General', 'General']),
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook: { getSelectedRange: () => range }, sync: async () => {} }) }
  return { pane: accepted(await openExcel(office, runtime)), values }
}

test('H09 updates a standalone PPTX native chart and keeps the approved rows through a second import [cap:XL06]', async () => {
  const { pane, values } = await excel(), snapshot = accepted(await pane.read())
  const host = { context: shelfContext }, original = decks.create('Report', host)
  const chart = 'Slide 1/Sales'
  const initial = () => {
    try {
      accepted(original.edit([
        { edit: 'addSlide', layout: 'Blank', where: 'end' },
        { edit: 'addChart', on: 'Slide 1', name: 'Sales', title: 'Monthly results', kind: 'column', data: { labels: ['April'], series: [{ name: 'Revenue', values: [17] }] } },
        { edit: 'addShape', slide: 'Slide 1', kind: 'rect', position: { x: 30, y: 20, width: 160, height: 30, rotation: 0, flipH: false, flipV: false }, text: 'Retain this note' },
      ]))
      return accepted(original.exportOffice()).bytes
    } finally {
      original.dispose()
    }
  }
  const file = accepted(decks.importOffice(initial(), 'Report.pptx', host))
  try {
    const before = accepted(file.save())
    const target = { chart, revision: file.revision, category: 'Month', series: ['Revenue'] }
    expect(pane).toMatchObject({ standaloneFormats: ['pptx'] })
    expect(pane.standalone(snapshot, { ...target, series: ['Private'] })).toMatchObject({ refused: 'not_allowed' })
    const plan = accepted(pane.standalone(snapshot, target))
    expect(JSON.stringify(plan)).not.toMatch(/Hidden|Private|25\*5|678|945/)
    accepted(file.editAt(plan.revision, plan.edits))
    expect(file.editAt(plan.revision, plan.edits)).toMatchObject({ refused: 'changed_since' })
    accepted(file.undo())
    expect(accepted(file.compare(before)).differences).toEqual([])
    accepted(file.redo())
    const bytes = accepted(file.exportOffice()).bytes
    const opened = accepted(decks.importOffice(bytes, 'Updated.pptx', host))
    try {
      const text = accepted(opened.read({ place: chart })).text?.[0]?.text
      expect(text).toContain('Monthly results')
      expect(text).toContain('May | 125')
      expect(text).toContain('June | 98')
      expect(text).not.toMatch(/April|Hidden|Private/)
      expect(JSON.stringify(accepted(opened.read({ place: 'Slide 1' })))).toContain('Retain this note')
    } finally { opened.dispose() }
    values[1] = ['June', 42, 0]
    const fresh = accepted(await pane.read())
    expect(pane.standalone(snapshot, target)).toMatchObject({ refused: 'changed_since' })
    expect(pane.standalone(fresh, target)).toMatchObject({ refused: 'invalid' })
  } finally { file.dispose() }
})
