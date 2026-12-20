import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { mekko } from '@office/draw'
import type { Element } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toPoints, toUnits } from '../../model/ids.ts'
import { newGroup, newPresetShape, newTextBox } from '../../model/new-shape.ts'
import { withBody } from '../../model/new-slide.ts'
import { keptXml } from '../../model/parts.ts'
import { PlaceInput, ShapeName } from '../../model/place-input.ts'
import { plain, type Box } from '../../model/position.ts'
import { withWholeLook } from '../../model/shape-look.ts'
import { everyShape, freeName, numberOfShape, topOf } from '../../model/shape-tree.ts'
import { withParagraphStyle, withTextStyle } from '../../model/style-input.ts'
import { At, changes, newShapeId, slideAt } from '../../model/targets.ts'
import { changeParagraphs, changeRuns, replaceWhole } from '../../model/text-body.ts'
import { asChanges } from '../undo/put-back.ts'

const colours = ['#174664', '#007F74', '#934531', '#60548D', '#385991', '#785819'] as const
const edge = (points: number): number => toPoints(toUnits(points))
const short = (number: number) => String(Number(number.toPrecision(5)))
const percentage = (share: number) => short(share * 100) + '%'
const label = z.string().trim().min(1).max(80)

export const addMekko = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'addMekko', role: 'editor', refuses: ['invalid', 'deleted'],
  says: 'Draw an editable PowerPoint shape group with variable-width stacks. Units require widths. Percent uses column totals unless every category supplies a width. Values are a snapshot.',
  input: z.strictObject({
    slide: At, name: ShapeName.optional(), position: PlaceInput, mode: z.enum(['units', 'percent']),
    series: z.array(label).min(1).max(6),
    columns: z.array(z.strictObject({ label, width: z.number().positive().max(1e15).optional(), values: z.array(z.number().min(0).max(1e15)).min(1).max(6) })).min(1).max(32),
    order: z.enum(['input', 'width', 'total']).optional(), otherAfter: z.int().min(1).max(31).optional(), horizontal: z.boolean().optional(),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const plan = mekko(input)
    if (isRefusal(plan)) return plan
    const { position, series, horizontal = false, mode } = input, { x, y, width, height } = position
    if (width < 240 || height < 144) return refuse('invalid', 'Give the chart at least 240 by 144 points')
    const tree = deck.tree(slide.path), used = new Set(everyShape(tree).map((s) => numberOfShape(s.element)))
    const name = input.name ?? freeName(tree, 'Mekko'), shapes: Element[] = []
    let number = 1
    const identity = () => {
      do { number++ } while (used.has(String(number)))
      return { id: newShapeId(context), number }
    }
    const part = (title: string, box: Box, fill: string | undefined, text: string) => {
      const start = { ...identity(), name: name + ' / ' + title, position: plain(box), description: undefined }
      const shape = fill === undefined ? newTextBox(start) : newPresetShape(start, 'rect')
      const styled = withWholeLook(shape, { fill: fill ?? 'none', line: 'none', textBox: { anchor: 'middle', fit: 'shrink', wrap: false, inset: { top: 0, bottom: 0, left: 0, right: 0 } } })
      const range = { from: 0, to: text.length }
      shapes.push(withBody(styled, (body) => {
        const written = changeRuns(replaceWhole(body, text), range, (run) => withTextStyle(run, { size: 12, colour: fill === undefined ? '#18354A' : '#FFFFFF', bold: true }))
        return changeParagraphs(written, range, (p) => withParagraphStyle(p, { align: 'centre' }))
      }))
    }
    const legend = mode === 'units' ? [...series, 'Weighted mean · ' + short(plan.mean)] : series
    const keyWidth = width / legend.length
    legend.forEach((text, i) => { part('key ' + (i + 1), { x: x + i * keyWidth, y, width: keyWidth, height: 24 }, i < series.length ? colours[i] : undefined, text) })
    const plot = { x: horizontal ? x + 110 : x, y: y + 34, width: horizontal ? width - 110 : width, height: height - (horizontal ? 34 : 60) }
    const span = horizontal ? plot.height : plot.width, origin = horizontal ? plot.y : plot.x
    let start = edge(origin)
    for (const [i, c] of plan.columns.entries()) {
      if (span * c.width < 1) return refuse('invalid', 'A category is narrower than one point. Increase the chart size or combine smaller categories into Other')
      const end = edge(origin + span * (c.left + c.width)), across = end - start
      const tag = horizontal ? { x, y: start, width: 110, height: across } : { x: start, y: plot.y + plot.height, width: across, height: 26 }
      part('width ' + (i + 1), tag, undefined, c.label + ' · ' + (mode === 'percent' ? percentage(c.width) : short(c.basis)))
      let base = edge(horizontal ? plot.x : plot.y + plot.height)
      for (const [j, segment] of c.segments.entries()) {
        if (segment.height === 0) continue
        const top = edge(horizontal ? plot.x + (1 - segment.top) * plot.width : plot.y + segment.top * plot.height)
        const box = horizontal
          ? { x: base, y: start, width: top - base, height: across }
          : { x: start, y: top, width: across, height: base - top }
        part('segment ' + (i + 1) + '.' + (j + 1), box, colours[j], mode === 'percent' ? percentage(segment.height) : short(segment.value))
        base = top
      }
      start = end
    }
    const group = newGroup({ ...identity(), name, position }, shapes)
    return changes(deck, [{ kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(group) }])
  },
  example: { slide: 'Slide 1', mode: 'percent', position: { x: 40, y: 100, width: 880, height: 360, rotation: 0, flipH: false, flipV: false }, series: ['Current', 'New'], columns: [{ label: 'East', values: [30, 10] }, { label: 'West', values: [10, 50] }] },
})
