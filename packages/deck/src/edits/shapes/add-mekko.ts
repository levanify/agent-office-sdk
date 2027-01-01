import { Schema } from 'effect'
import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { mekko } from '@office/draw'
import { chartGroup } from '../../model/chart-group.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toPoints, toUnits } from '../../model/ids.ts'
import { keptXml } from '../../model/parts.ts'
import { PlaceInput, ShapeName } from '../../model/place-input.ts'
import { freeName, topOf } from '../../model/shape-tree.ts'
import { At, changes, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const colours = ['#174664', '#007F74', '#934531', '#60548D', '#385991', '#785819'] as const
const edge = (points: number): number => toPoints(toUnits(points))
const short = (number: number) => String(Number(number.toPrecision(5)))
const percentage = (share: number) => short(share * 100) + '%'
const label = Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(80))

export const addMekko = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'addMekko',
  role: 'editor',
  refuses: ['invalid', 'deleted'],
  says: 'Group editable snapshot stacks. Units need widths. Percent defaults to column totals unless all widths are given.',
  input: taking({
    slide: At,
    name: Schema.optional(ShapeName),
    position: PlaceInput,
    mode: Schema.Literals(['units', 'percent']),
    series: Schema.Array(label).check(Schema.isMinLength(1), Schema.isMaxLength(6)),
    columns: Schema.Array(
      taking({
        label,
        width: Schema.optional(Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(1e15))),
        values: Schema.Array(
          Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1e15)),
        ).check(Schema.isMinLength(1), Schema.isMaxLength(6)),
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(32)),
    order: Schema.optional(Schema.Literals(['input', 'width', 'total'])),
    otherAfter: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(31))),
    horizontal: Schema.optional(Schema.Boolean),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const plan = mekko(input)
    if (isRefusal(plan)) return plan
    const { position, series, horizontal = false, mode } = input,
      { x, y, width, height } = position
    if (width < 240 || height < 144) return refuse('invalid', 'Give the chart at least 240 by 144 points')
    const tree = deck.tree(slide.path),
      { part, group } = chartGroup(tree, context, input.name ?? freeName(tree, 'Mekko'), position)
    const legend = mode === 'units' ? [...series, 'Weighted mean · ' + short(plan.mean)] : series
    const keyWidth = width / legend.length
    legend.forEach((text, i) => {
      part(
        'key ' + (i + 1),
        { x: x + i * keyWidth, y, width: keyWidth, height: 24 },
        i < series.length ? colours[i] : undefined,
        text,
      )
    })
    const plot = {
      x: horizontal ? x + 110 : x,
      y: y + 34,
      width: horizontal ? width - 110 : width,
      height: height - (horizontal ? 34 : 60),
    }
    const span = horizontal ? plot.height : plot.width,
      origin = horizontal ? plot.y : plot.x
    let start = edge(origin)
    for (const [i, c] of plan.columns.entries()) {
      if (span * c.width < 1)
        return refuse(
          'invalid',
          'A category is narrower than one point. Increase the chart size or combine smaller categories into Other',
        )
      const end = edge(origin + span * (c.left + c.width)),
        across = end - start
      const tag = horizontal
        ? { x, y: start, width: 110, height: across }
        : { x: start, y: plot.y + plot.height, width: across, height: 26 }
      part(
        'width ' + (i + 1),
        tag,
        undefined,
        c.label + ' · ' + (mode === 'percent' ? percentage(c.width) : short(c.basis)),
      )
      let base = edge(horizontal ? plot.x : plot.y + plot.height)
      for (const [j, segment] of c.segments.entries()) {
        if (segment.height === 0) continue
        const top = edge(horizontal ? plot.x + (1 - segment.top) * plot.width : plot.y + segment.top * plot.height)
        const box = horizontal
          ? { x: base, y: start, width: top - base, height: across }
          : { x: start, y: top, width: across, height: base - top }
        part(
          'segment ' + (i + 1) + '.' + (j + 1),
          box,
          colours[j],
          mode === 'percent' ? percentage(segment.height) : short(segment.value),
        )
        base = top
      }
      start = end
    }
    return changes(deck, [{ kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(group()) }])
  },
  example: {
    slide: 'Slide 1',
    mode: 'percent',
    position: { x: 40, y: 100, width: 880, height: 360, rotation: 0, flipH: false, flipV: false },
    series: ['Current', 'New'],
    columns: [
      { label: 'East', values: [30, 10] },
      { label: 'West', values: [10, 50] },
    ],
  },
})
