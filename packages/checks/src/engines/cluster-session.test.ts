import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'

function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('H07 changes clustered spacing in the Decks SDK and rejects a partial style batch [cap:TC03]', () => {
  const host = { context: shelfContext }, session = decks.create('Comparison', host), chart = 'Slide 1/Sales'
  const data = { labels: ['Q1', 'Q2'], series: [{ name: 'A', values: [1, 2] }, { name: 'B', values: [3, 4] }] }
  const style = { edit: 'setChartStyle' as const, chart, gap: 45, overlap: -20 }
  try {
    success(session.edit([{ edit: 'addSlide', layout: 'Blank', where: 'end' }, { edit: 'addChart', name: 'Sales', on: 'Slide 1', kind: 'column', data }]))
    const before = success(session.save())
    expect(session.edit([style, { ...style, gap: -1 }])).toHaveProperty('refused')
    expect(success(session.compare(before)).differences).toEqual([])
    success(session.edit([style]))
    success(session.undo())
    expect(success(session.compare(before)).differences).toEqual([])
    success(session.redo())
    const copy = success(decks.importOffice(success(session.exportOffice()).bytes, 'Sales.pptx', host))
    try {
      expect(JSON.stringify(success(copy.read({ place: 'Slide 1' })))).toContain('gap 45% · overlap -20%')
    } finally { copy.dispose() }
  } finally { session.dispose() }
})
