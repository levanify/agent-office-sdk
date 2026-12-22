import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { expect, it } from 'vitest'
import { doing, made } from '../changing/trying-edits.ts'
import { SheetMetrics } from './sheet-metrics.ts'

it('R03 reuses a displayed chart after unrelated edits and refreshes its formulas, labels and bounds [cap:GATE-530]', async () => {
  const fonts = await loadFonts((file) => readFile(new URL(`../../../draw/fonts/${file}`, import.meta.url)))
  const file = made({ Plan: { A1: 'North', A2: 'South', B1: '=C1*2', B2: 7, C1: 5 } })
  doing(file, {
    edit: 'addChart',
    on: 'Plan!D1',
    kind: 'stacked_column',
    title: 'Costs',
    data: { labels: 'Plan!A1:A2', series: [{ name: 'Actual', values: 'Plan!B1:B2' }] },
  })
  const sheet = file.reader.sheets[0]
  if (sheet === undefined) throw new Error('Missing sheet')
  const fresh = () => new SheetMetrics(file.reader, sheet, fonts)
  const view = fresh()
  const paint = (metrics: SheetMetrics, width = 350) => {
    const drawing = sheet.parts.drawings[0]
    if (drawing === undefined) throw new Error('Missing chart')
    const picture = metrics.objects.of(drawing, { x: 5, y: 10, height: 230, width })
    if (typeof picture === 'string') throw new Error(picture)
    return picture
  }
  const change = (at: string, value: string | number) => {
    doing(file, { edit: 'setCells', at: 'Plan!' + at, values: [[value]] })
    view.changed()
    const current = paint(view)
    expect(current.instructions).toEqual(paint(fresh()).instructions)
    return current
  }
  const before = paint(view)
  expect(before.instructions.length).toBeGreaterThan(0)
  const cost = change('C1', 18)
  expect(cost.instructions).not.toEqual(before.instructions)
  const label = change('A1', 'East')
  expect(label.instructions).not.toEqual(cost.instructions)
  const wider = paint(view, 450)
  expect(wider.instructions).toEqual(paint(fresh(), 450).instructions)
  expect(wider.instructions).not.toEqual(label.instructions)
  const originalWidth = paint(view)
  const revisited = change('C2', 45)
  expect(revisited.instructions === originalWidth.instructions).toBe(true)
  expect(revisited.targets === originalWidth.targets).toBe(true)
  expect(change('B2', 36).instructions).not.toEqual(revisited.instructions)
})
