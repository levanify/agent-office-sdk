import { child, element, withChild } from '@office/ooxml'
import type { Instruction } from '../model/drawing.ts'
import { valueOf } from './assembled.ts'
import { drawTrends, type Trended } from './draw-axes.ts'
import type { LookPainter } from './paint-looks.ts'
import type { PlotSpace } from './plot-place.ts'
import { errorsOf } from './series-analysis.ts'

export function scatterRanges(series: Trended, looks: LookPainter, space: PlotSpace): readonly Instruction[] {
  const across = space.first.across
  if (across === undefined || !series.kept.some((e) => e.name === 'c:errBars' && valueOf(e, 'c:errDir') === 'x'))
    return drawTrends(series, looks, space)
  return series.kept.flatMap((e) => {
    if (e.name !== 'c:errBars' || valueOf(e, 'c:errDir') !== 'x')
      return drawTrends({ ...series, kept: [e] }, looks, space)
    const along = withChild(e, element('c:errDir', { val: 'y' }), ['c:errDir', 'c:errBarType'])
    const bars = errorsOf(along)
    if (bars === undefined || child(e, 'c:errBarType') === undefined) {
      looks.note('Unsupported horizontal scatter error bars are left out')
      return []
    }
    const points = series.spots.map(({ x, y, row }) => {
      const range = bars.interval(row, x)
      if (range === undefined) looks.note('A horizontal scatter interval is missing or has no width')
      else if (range.low < across.least || range.high > across.most)
        looks.note('A horizontal scatter interval extends beyond the visible x axis')
      return { x: y, y: x, row }
    })
    const turned: Trended = {
      spots: points,
      curved: series.curved,
      kept: [along],
      placed: ({ x, y }) => {
        const p = series.placed({ x: y, y: x })
        return p === undefined ? undefined : { x: p.y, y: p.x }
      },
    }
    return drawTrends(turned, looks, { ...space, flat: true })
  })
}
