import { WarpInput, withWarp } from './text-warp.ts'
import { floorKey } from './font-floor.ts'
import { nativeMode, writingModes } from './writing-mode.ts'
import { Schema } from 'effect'
import { taking, byDefault } from '@office/core'
import { child, element, withAttributes, withChild, without, withChildren, type Element } from '@office/ooxml'
import { ShapeFill, withShapeFill } from './shape-gradient.ts'
import { toUnits } from './ids.ts'
import { order } from './order.data.ts'
import { readPiece } from './pieces.ts'
import { ColourInput, colourElement, LineInput, withLine } from './style-input.ts'
import { emptyBody } from './text-body.ts'

export const ShadowInput = Schema.Union([
  Schema.Literal('none'),
  taking({
    colour: byDefault(ColourInput, { fixed: '#000000', opacity: 0.35 }),
    blur: byDefault(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(500)), 4),
    distance: byDefault(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(500)), 3),
    angle: byDefault(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(360)), 45),
  }),
])
export const TextFitInput = taking({
  warp: Schema.optional(WarpInput),
  minFont: Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(4000)).annotate({
      description: 'Minimum points with shrink',
    }),
  ),
  writingMode: Schema.optional(Schema.Literals(writingModes)),
  fit: Schema.optional(
    Schema.Literals(['none', 'shrink', 'grow']).annotate({ description: 'shrink scales text, grow expands the box' }),
  ),
  wrap: Schema.optional(Schema.Boolean),
  anchor: Schema.optional(Schema.Literals(['top', 'middle', 'bottom'])),
  inset: Schema.optional(
    taking({
      left: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000))),
      top: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000))),
      right: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000))),
      bottom: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1000))),
    }),
  ),
  columns: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(16))),
}).check(
  Schema.makeFilter((value) => value.minFont === undefined || value.fit === 'shrink', {
    message: 'Use minFont with shrink',
  }),
)
export const LookInput = taking({
  fill: Schema.optional(ShapeFill),
  line: Schema.optional(LineInput),
  shadow: Schema.optional(Schema.NullOr(ShadowInput)),
  textBox: Schema.optional(TextFitInput),
  description: Schema.optional(
    Schema.String.check(Schema.isMaxLength(10_000)).annotate({
      description: 'What it shows, for people who cannot see it',
    }),
  ),
})
export type LookInput = typeof LookInput.Type

const anchors = { top: 't', middle: 'ctr', bottom: 'b' } as const,
  effects = [
    'a:blur',
    'a:fillOverlay',
    'a:glow',
    'a:innerShdw',
    'a:outerShdw',
    'a:prstShdw',
    'a:reflection',
    'a:softEdge',
  ] as const
export function withTextFit(body: Element, input: typeof TextFitInput.Type): Element {
  const before = child(body, 'a:bodyPr') ?? element('a:bodyPr'),
    inset = (value: number | undefined, now: string | undefined): string | undefined =>
      value === undefined ? now : String(toUnits(value))
  const { attributes } = before
  const changed = withAttributes(before, {
    ...(input.writingMode === undefined ? {} : { vert: nativeMode[input.writingMode] }),
    ...(input.wrap === undefined ? {} : { wrap: input.wrap ? 'square' : 'none' }),
    ...(input.anchor === undefined ? {} : { anchor: anchors[input.anchor] }),
    ...(input.columns === undefined ? {} : { numCol: input.columns }),
    lIns: inset(input.inset?.left, attributes['lIns']),
    tIns: inset(input.inset?.top, attributes['tIns']),
    rIns: inset(input.inset?.right, attributes['rIns']),
    bIns: inset(input.inset?.bottom, attributes['bIns']),
  })
  const next =
    input.fit === undefined
      ? changed
      : withChild(
          without(changed, 'a:noAutofit', 'a:normAutofit', 'a:spAutoFit'),
          element(input.fit === 'none' ? 'a:noAutofit' : input.fit === 'shrink' ? 'a:normAutofit' : 'a:spAutoFit', {
            [floorKey]: input.minFont,
          }),
          order.bodySettings,
        )
  return withChild(body, withWarp(next, input.warp), order.textBody)
}
export function withLook(look: Element, input: LookInput): Element {
  const name = look.name
  let next = look
  if (input.fill !== undefined) next = withShapeFill(next, input.fill)
  if (input.line !== undefined) next = withChild(next, withLine(child(next, 'a:ln'), input.line), order.shapeLook)
  if (input.shadow === undefined) return next
  next = without(next, 'a:effectDag')
  if (input.shadow === null) return without(next, 'a:effectLst')
  const list = child(next, 'a:effectLst') ?? element('a:effectLst')
  if (input.shadow === 'none')
    return withChild(next, without(list, 'a:outerShdw', 'a:prstShdw', 'a:innerShdw'), order.shapeLook)
  const shadow = element(
    'a:outerShdw',
    {
      blurRad: toUnits(input.shadow.blur),
      dist: toUnits(input.shadow.distance),
      dir: Math.round(input.shadow.angle * 60_000),
      algn: 'ctr',
      rotWithShape: '0',
    },
    [colourElement(input.shadow.colour)],
  )
  return withChild(
    next,
    withChild(without(list, 'a:prstShdw'), shadow, effects),
    name === 'p:grpSpPr' ? order.groupLook : order.shapeLook,
  )
}
export const lookPiece = (shape: Element, input: LookInput): readonly Element[] => {
  const piece = readPiece(shape, 'look')
  return piece.children.flatMap((c) => (typeof c === 'string' ? [] : [c.name === 'p:style' ? c : withLook(c, input)]))
}
export const describedPiece = (shape: Element, description: string): readonly Element[] =>
  readPiece(shape, 'about').children.flatMap((c) =>
    typeof c === 'string'
      ? []
      : [
          withChildren(
            c,
            c.children.map((d) =>
              typeof d !== 'string' && d.name === 'p:cNvPr' ? withAttributes(d, { descr: description }) : d,
            ),
          ),
        ],
  )
export const bodyOrEmpty = (shape: Element): Element => child(shape, 'p:txBody') ?? emptyBody('p:txBody')
export function withWholeLook(shape: Element, input: LookInput): Element {
  return withChildren(
    shape,
    shape.children.map((c) =>
      typeof c === 'string'
        ? c
        : c.name === 'p:spPr'
          ? withLook(c, input)
          : c.name === 'p:txBody' && input.textBox !== undefined
            ? withTextFit(c, input.textBox)
            : c,
    ),
  )
}
