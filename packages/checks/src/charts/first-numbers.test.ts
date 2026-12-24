import { chartKinds } from '@office/draw'
import { firstNumbersOf } from '@office/draw/editor'
import { expect, it } from 'vitest'
import { chartIn } from './uploaded-chart.ts'

it('D12 starts a funnel with numbers that fall, so that it looks like a funnel at once [cap:SH-55]', () => {
  const rows = chartIn.deck({ kind: 'funnel', data: firstNumbersOf('funnel') }).says().rows
  expect(rows.map((row) => row.at(-1))).toEqual(['19', '14', '10'])
})
it('D12 starts every kind of chart with numbers that fit it [cap:SH-55]', () => {
  for (const kind of chartKinds)
    expect(chartIn.deck({ kind, data: firstNumbersOf(kind) }).says().rows.length).toBeGreaterThan(0)
})
