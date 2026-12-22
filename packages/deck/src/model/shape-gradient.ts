import { z } from 'zod'
import { refuse, type Refusal } from '@office/core'
import {
  child,
  childrenOf,
  element,
  elementsOf,
  shareAt,
  withAttributes,
  withChild,
  withChildren,
  without,
  type Element,
} from '@office/ooxml'
import { isColour } from './colour.ts'
import { fillNames } from './grouping.ts'
import { order } from './order.data.ts'
import { ColourInput, colourElement, FillInput, withFill } from './style-input.ts'

export const maxGradientStops = 128
const at = z.number().min(0).max(1)
const angle = z.number().min(0).max(360)
const index = z.number().int().nonnegative().describe('Zero-based position in the current ordered stops')
const stop = z.strictObject({ at, colour: ColourInput })
const gradient = z.strictObject({ angle, stops: z.array(stop).min(2).max(maxGradientStops) })
export const ShapeFill = z
  .union([FillInput, gradient])
  .describe('Use a solid colour or linear gradient with an angle in degrees and stops at fractions from zero to one')
export const GradientEdit = z
  .discriminatedUnion('action', [
    z.strictObject({ action: z.literal('add'), ...stop.shape }),
    z.strictObject({ action: z.literal('move'), index, at }),
    z.strictObject({ action: z.literal('opacity'), index, opacity: at }),
    z.strictObject({ action: z.literal('colour'), index, colour: ColourInput }),
    z.strictObject({ action: z.literal('remove'), index }),
    z.strictObject({ action: z.literal('angle'), angle }),
  ])
  .describe('Edit an explicit linear shape gradient in place. Leave fill out of the same change')
const offset = (at: number) => Math.round(at * 100_000)
const turn = (angle: number) => Math.round(angle * 60_000) % 21_600_000
const native = ({ at, colour }: z.infer<typeof stop>) => element('a:gs', { pos: offset(at) }, [colourElement(colour)])
const location = (node: Element) => shareAt(node, 'pos') ?? 0
const sorted = (nodes: readonly Element[]) => [...nodes].sort((first, last) => location(first) - location(last))
const sequence = ['a:gsLst', 'a:lin', 'a:path', 'a:tileRect'] as const

export function withShapeFill(look: Element, fill: z.infer<typeof ShapeFill>): Element {
  if (typeof fill === 'string' || !('stops' in fill)) return withFill(look, fill, order.shapeLook)
  const made = element('a:gradFill', { rotWithShape: '1' }, [
    element('a:gsLst', {}, sorted(fill.stops.map(native))),
    element('a:lin', { ang: turn(fill.angle), scaled: '0' }),
  ])
  return withChild(without(look, ...fillNames), made, order.shapeLook)
}
export function editableGradient(look: Element | undefined) {
  const fill = child(look, 'a:gradFill'),
    list = child(fill, 'a:gsLst'),
    line = child(fill, 'a:lin')
  if (fill === undefined || list === undefined || line === undefined || child(fill, 'a:path') !== undefined)
    return undefined
  const stops = childrenOf(list, 'a:gs')
  if (stops.length < 2 || stops.length > maxGradientStops || stops.length !== elementsOf(list).length) return undefined
  return { fill, list, line, stops: sorted(stops) }
}
export function changeGradient(
  pieces: readonly Element[],
  edit: z.infer<typeof GradientEdit>,
): readonly Element[] | Refusal<'invalid'> {
  const look = pieces.find((piece) => piece.name === 'p:spPr')
  const current = editableGradient(look)
  if (look === undefined || current === undefined)
    return refuse('invalid', 'Choose a shape with an editable linear gradient')
  const { fill, list, line, stops } = current
  let next = fill
  if (edit.action === 'angle') {
    next = withChild(fill, withAttributes(line, { ang: turn(edit.angle) }), sequence)
  } else {
    if (edit.action === 'add') {
      if (stops.length >= maxGradientStops) return refuse('invalid', 'Remove a stop before adding another')
      stops.push(native(edit))
    } else {
      const selected = stops[edit.index]
      if (selected === undefined) return refuse('invalid', 'Choose a stop in the current gradient')
      if (edit.action === 'remove') {
        if (stops.length <= 2) return refuse('invalid', 'A gradient needs at least two stops')
        stops.splice(edit.index, 1)
      } else if (edit.action === 'opacity') {
        const colour = elementsOf(selected).find(isColour)
        if (colour === undefined) return refuse('invalid', 'Choose a stop with an editable colour')
        const stripped = without(colour, 'a:alpha', 'a:alphaOff', 'a:alphaMod')
        const ink = withChildren(stripped, [...stripped.children, element('a:alpha', { val: offset(edit.opacity) })])
        stops[edit.index] = withChildren(
          selected,
          selected.children.map((node) => (node === colour ? ink : node)),
        )
      } else {
        stops[edit.index] =
          edit.action === 'move'
            ? withAttributes(selected, { pos: offset(edit.at) })
            : withChildren(selected, [colourElement(edit.colour)])
      }
    }
    next = withChild(fill, withChildren(list, sorted(stops)), sequence)
  }
  return pieces.map((piece) => (piece === look ? withChild(look, next, order.shapeLook) : piece))
}
