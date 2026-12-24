import { describe, expect, it } from 'vitest'
import { chartIn, type ChartAtWork, type Done } from './uploaded-chart.ts'

const fieldsIn = (value: unknown): readonly string[] =>
  Array.isArray(value)
    ? value.flatMap(fieldsIn)
    : typeof value === 'object' && value !== null
      ? Object.entries(value).flatMap(([name, inside]) => [name, ...fieldsIn(inside)])
      : []
const hosts: readonly (readonly [string, () => ChartAtWork, readonly [string, object] | undefined])[] = [
  ['deck', () => chartIn.deck(), ['setPosition', { shapes: ['Slide 1/Chart 1'], x: 40, y: 50 }]],
  ['document', () => chartIn.text(), undefined],
  ['sheet', () => chartIn.sheet(), ['placeOnSheet', { shape: 'Sheet1!Chart 1', at: 'Sheet1!C9' }]],
]

describe('what an ordinary chart stores', () => {
  it.each(hosts)(
    'H12 stores nothing in a %s that the last release does not know when an ordinary chart changes, moves and is undone [cap:SH-55]',
    (_, make, move) => {
      const work = make(),
        done: Done[] = [
          work.run('setChartText', { title: 'Sold' }),
          work.run('setSeries', { series: 1, colour: '#445566' }),
          work.run('setSeries', { series: 'all', kind: 'line' }),
          ...(move === undefined ? [] : [work.run(...move)]),
        ]
      for (const one of done.toReversed()) expect(one.undo()).toBeUndefined()
      for (const { recorded } of done) expect(fieldsIn([recorded.edits, recorded.undo])).not.toContain('around')
      expect(work.says().kind).toBe('column')
    },
  )
})
