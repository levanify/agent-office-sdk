import { child, elementsOf, localName, numberAt, type Element } from '@office/ooxml'
import { blend, childFill, linePart, shadeOf, type ChartTheme, type Shade } from '../charts/theme-colours.ts'
import { gradientPaint } from '../charts/paint-looks.ts'
import type { Frame, Instruction } from '../model/drawing.ts'
import { effectNotes } from '../model/effect-notes.ts'
import { isHiddenObject } from '../model/hidden-object.ts'
import { rectangle } from '../text/draw-line.ts'
import { geometryIn } from './geometry-in.ts'
import { drawnLine, readLineForm, strokeOf } from './line-form.ts'
import { asGroup, matrixOf, outOfGroup, readPlacement, uprightWords, type Placement } from './placing.ts'

export interface ShapeWork {
  readonly theme: ChartTheme
  readonly note: (text: string) => void
  readonly words: (shape: Element, frame: Frame, on: string | undefined) => readonly Instruction[]
  readonly picture: (picture: Element, at: Placement) => readonly Instruction[]
}
export const partOf = (e: Element | undefined, name: string): Element | undefined =>
  e === undefined ? undefined : elementsOf(e).find((c) => localName(c.name) === name)
const shapes: ReadonlySet<string> = new Set(['wsp', 'sp', 'cxnSp']),
  groups: ReadonlySet<string> = new Set(['wgp', 'grpSp', 'wpc']),
  others: ReadonlySet<string> = new Set(['pic', 'graphicFrame', 'contentPart', 'AlternateContent'])
const isDrawn = (e: Element): boolean =>
  [shapes, groups, others].some((kinds) => kinds.has(localName(e.name))) && !isHiddenObject(e)
const lookIn = (e: Element): Element | undefined => partOf(e, groups.has(localName(e.name)) ? 'grpSpPr' : 'spPr')
export const transformIn = (e: Element): Element | undefined => child(lookIn(e), 'a:xfrm')

function shadeIn(
  fill: Element | undefined,
  style: Element | undefined,
  { theme, note }: ShapeWork,
  what: 'A shape' | 'A line',
): Shade | undefined {
  if (fill === undefined) return (numberAt(style, 'idx') ?? 0) === 0 ? undefined : shadeOf(style, theme)
  if (fill.name === 'a:noFill' || fill.name === 'a:grpFill') return undefined
  if (fill.name === 'a:solidFill') return shadeOf(fill, theme)
  if (fill.name === 'a:blipFill') {
    note(`${what} filled with a picture is drawn without it`)
    return undefined
  }
  if (fill.name !== 'a:gradFill' || what === 'A line')
    note(`${what} with a ${fill.name === 'a:gradFill' ? 'gradient' : 'pattern'} is drawn in one colour`)
  return shadeOf(child(child(fill, 'a:gsLst'), 'a:gs') ?? child(fill, 'a:fgClr'), theme)
}
const officeWidths: readonly number[] = [0.5, 1, 1.5]
const shades: ReadonlyMap<string, readonly [string, number]> = new Map<string, readonly [string, number]>([
  ['lighten', ['#FFFFFF', 0.4]],
  ['lightenLess', ['#FFFFFF', 0.2]],
  ['darken', ['#000000', 0.4]],
  ['darkenLess', ['#000000', 0.2]],
])
const inPart = ({ colour, opacity }: Shade, part: string): Shade => {
  const change = shades.get(part)
  return { colour: change === undefined ? colour : blend(change[0], colour, change[1]), opacity }
}

function oneShape(shape: Element, at: Placement, work: ShapeWork, around: Element | undefined): readonly Instruction[] {
  const look = partOf(shape, 'spPr'),
    style = partOf(shape, 'style'),
    own = childFill(look),
    { width, height } = at,
    geometry = geometryIn(look, width, height)
  if (geometry === undefined) work.note('A shape of an unknown kind is drawn as a rectangle')
  for (const text of effectNotes(look, 'A shape')) work.note(text)
  const paths = geometry?.paths ?? [{ path: rectangle(0, 0, width, height), fill: 'norm', stroke: true }],
    isOpen = localName(shape.name) === 'cxnSp' || paths.every((p) => p.fill === 'none')
  const filling = own?.name === 'a:grpFill' ? around : own,
    fade =
      isOpen || filling?.name !== 'a:gradFill'
        ? undefined
        : gradientPaint(filling, { x: 0, y: 0, width, height }, work.theme)
  const fill = isOpen ? undefined : shadeIn(filling, child(style, 'a:fillRef'), work, 'A shape')
  const line = linePart(look),
    usual = child(style, 'a:lnRef'),
    ink = shadeIn(childFill(line), usual, work, 'A line'),
    form = readLineForm(line, officeWidths[(numberAt(usual, 'idx') ?? 0) - 1]),
    stroke = ink === undefined ? undefined : strokeOf(form, ink)
  if (stroke !== undefined) for (const text of form.notes) work.note(text)
  const inside = paths
    .filter((p) => p.path !== '')
    .flatMap((p): readonly Instruction[] => [
      ...(fill === undefined || p.fill === 'none'
        ? []
        : [
            {
              kind: 'path' as const,
              path: p.path,
              fill:
                fade !== undefined && p.fill === 'norm' ? fade : { kind: 'solid' as const, ...inPart(fill, p.fill) },
            },
          ]),
      ...(stroke === undefined || !p.stroke ? [] : drawnLine(p.path, stroke, form)),
    ])
  const { frame, matrix } = uprightWords(geometry?.textFrame ?? { x: 0, y: 0, width, height }, at),
    words = work.words(shape, frame, fill?.colour)
  return [
    ...(inside.length === 0 ? [] : [{ kind: 'group' as const, matrix: matrixOf(at), inside }]),
    ...(words.length === 0 ? [] : [{ kind: 'group' as const, matrix, inside: words }]),
  ]
}
export function drawPlainShape(
  shape: Element,
  at: Placement,
  work: ShapeWork,
  around?: Element,
): readonly Instruction[] {
  const name = localName(shape.name)
  if (shapes.has(name)) return oneShape(shape, at, work, around)
  if (name === 'pic') return work.picture(shape, at)
  if (!groups.has(name)) {
    work.note('A part of a drawing group is not drawn')
    return []
  }
  const own = childFill(lookIn(shape)),
    fill = own === undefined || own.name === 'a:grpFill' ? around : own,
    group = asGroup(transformIn(shape), at)
  return elementsOf(shape)
    .filter(isDrawn)
    .flatMap((e) => drawPlainShape(e, outOfGroup(readPlacement(transformIn(e)), group), work, fill))
}
