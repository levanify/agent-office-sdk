import {
  attribute,
  child,
  element,
  elementsOf,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { z } from 'zod'
import { ColourInput, themeNames } from './style-input.ts'

const themed: ReadonlyMap<(typeof themeNames)[number], string> = new Map([
  ['light1', 'bg1'],
  ['dark1', 'tx1'],
  ['light2', 'bg2'],
  ['dark2', 'tx2'],
  ['accent1', 'accent1'],
  ['accent2', 'accent2'],
  ['accent3', 'accent3'],
  ['accent4', 'accent4'],
  ['accent5', 'accent5'],
  ['accent6', 'accent6'],
  ['hyperlink', 'hlink'],
  ['followedHyperlink', 'folHlink'],
])
const share = z.number().min(0).max(1),
  arrow = z.enum(['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'])
const inside = z.number().min(0).max(1_000)
export const ShapeLook = z
  .strictObject({
    fill: z
      .union([
        ColourInput,
        z.strictObject({
          stops: z
            .array(z.strictObject({ at: share, colour: ColourInput }))
            .min(2)
            .max(10),
          angle: z.number().min(0).max(360).optional().describe('0 runs to the right, 90 runs down'),
        }),
      ])
      .nullable()
      .describe('A colour, or stops for a fade. null leaves it empty'),
    opacity: share.describe('How solid the fill is, 1 for fully'),
    line: ColourInput.nullable().describe('The colour of the outline. null takes it away'),
    lineWidth: z.number().min(0.25).max(100).describe('In points'),
    dash: z.enum(['solid', 'sysDot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash']),
    startArrow: arrow,
    endArrow: arrow,
    font: z
      .strictObject({
        name: z.string().min(1).max(31),
        size: z.number().min(1).max(400),
        bold: z.boolean(),
        italic: z.boolean(),
        underline: z.boolean(),
        colour: ColourInput,
      })
      .partial(),
    across: z.enum(['left', 'centre', 'right', 'justify']),
    down: z.enum(['top', 'middle', 'bottom']),
    words: z
      .enum(['level', 'down', 'up'])
      .describe('Direction of the text: level, or turned a quarter so that it reads down or up'),
    wrap: z.boolean().describe('Whether text goes to a new line at the edge of the shape'),
    margins: z
      .strictObject({ left: inside, top: inside, right: inside, bottom: inside })
      .partial()
      .describe('Space between the text and the edges, in points'),
    turn: z.number().min(-360).max(360).describe('Degrees, clockwise'),
    mirror: z.enum(['none', 'across', 'down', 'both']),
    adjust: z
      .record(z.string().regex(/^(adj\d?|hf|vf)$/), z.int().min(-100_000_000).max(100_000_000))
      .describe('The yellow handles of the shape in Excel units, such as {"adj":25000}'),
  })
  .partial()
  .describe('Colours, outline, text and turn. What is left out stays as it was')
export type ShapeLook = z.infer<typeof ShapeLook>

export function solid(colour: ColourInput, opacity?: number): Element {
  return element('a:solidFill', {}, [inked(colour, opacity)])
}
function inked(colour: ColourInput, opacity?: number): Element {
  const clear =
    opacity === undefined || opacity === 1 ? [] : [element('a:alpha', { val: Math.round(opacity * 100_000) })]
  if (typeof colour === 'string') return element('a:srgbClr', { val: colour.slice(1).toUpperCase() }, clear)
  const { theme, lighter, darker } = colour,
    part = (n: number): number => Math.round(n * 100_000)
  return element('a:schemeClr', { val: themed.get(theme) ?? 'accent1' }, [
    ...(lighter === undefined && darker === undefined
      ? []
      : [element('a:lumMod', { val: part(1 - (lighter ?? darker ?? 0)) })]),
    ...(lighter === undefined ? [] : [element('a:lumOff', { val: part(lighter) })]),
    ...clear,
  ])
}
const fills: ReadonlySet<string> = new Set([
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
])
function filled({ fill, opacity }: ShapeLook, was: Element | undefined): Element | undefined {
  if (fill === undefined) {
    const [ink] = was?.name === 'a:solidFill' ? elementsOf(was) : []
    if (opacity === undefined || ink === undefined) return was
    return element('a:solidFill', {}, [
      withChildren(ink, [
        ...elementsOf(ink).filter((e) => e.name !== 'a:alpha'),
        element('a:alpha', { val: Math.round(opacity * 100_000) }),
      ]),
    ])
  }
  if (fill === null) return element('a:noFill')
  if (typeof fill === 'string' || !('stops' in fill)) return solid(fill, opacity)
  return element('a:gradFill', { rotWithShape: true }, [
    element(
      'a:gsLst',
      {},
      fill.stops
        .toSorted((a, b) => a.at - b.at)
        .map((s) => element('a:gs', { pos: Math.round(s.at * 100_000) }, [inked(s.colour, opacity)])),
    ),
    element('a:lin', { ang: Math.round((fill.angle ?? 0) * 60_000), scaled: false }),
  ])
}
function outlined({ line, lineWidth, dash, startArrow, endArrow }: ShapeLook, was: Element | undefined): Element {
  const base = was ?? element('a:ln', { w: 12_700 }),
    kept = (name: string): readonly Element[] => elementsOf(base).filter((e) => e.name === name),
    head = (name: string, kind: ShapeLook['endArrow']): readonly Element[] =>
      kind === undefined ? kept(name) : kind === 'none' ? [] : [element(name, { type: kind })]
  return withChildren(lineWidth === undefined ? base : withAttributes(base, { w: Math.round(lineWidth * 12_700) }), [
    ...(line === undefined
      ? elementsOf(base).filter((e) => fills.has(e.name))
      : [line === null ? element('a:noFill') : solid(line)]),
    ...(dash === undefined ? kept('a:prstDash') : [element('a:prstDash', { val: dash })]),
    ...elementsOf(base).filter((e) => ['a:round', 'a:bevel', 'a:miter'].includes(e.name)),
    ...head('a:headEnd', startArrow),
    ...head('a:tailEnd', endArrow),
  ])
}
function placed({ turn, mirror }: ShapeLook, was: Element | undefined): Element | undefined {
  if (turn === undefined && mirror === undefined) return was
  const base =
    was ?? element('a:xfrm', {}, [element('a:off', { x: 0, y: 0 }), element('a:ext', { cx: 12_700, cy: 12_700 })])
  return withAttributes(base, {
    ...(turn === undefined ? {} : { rot: Math.round((((turn % 360) + 360) % 360) * 60_000) }),
    ...(mirror === undefined
      ? {}
      : { flipH: mirror === 'across' || mirror === 'both', flipV: mirror === 'down' || mirror === 'both' }),
  })
}
function adjusted({ adjust }: ShapeLook, was: Element | undefined): Element | undefined {
  return adjust === undefined || was?.name !== 'a:prstGeom'
    ? was
    : withChildren(was, [
        element(
          'a:avLst',
          {},
          Object.entries(adjust).map(([name, value]) => element('a:gd', { name, fmla: `val ${value}` })),
        ),
      ])
}
const across = { left: 'l', centre: 'ctr', right: 'r', justify: 'just' } as const,
  down = { top: 't', middle: 'ctr', bottom: 'b' } as const
const words = { level: 'horz', down: 'vert', up: 'vert270' } as const
const boxOf = (look: ShapeLook) => ({
  ...(look.words === undefined ? {} : { vert: words[look.words] }),
  ...(look.wrap === undefined ? {} : { wrap: look.wrap ? 'square' : 'none' }),
  ...(look.margins?.left === undefined ? {} : { lIns: Math.round(look.margins.left * 12_700) }),
  ...(look.margins?.top === undefined ? {} : { tIns: Math.round(look.margins.top * 12_700) }),
  ...(look.margins?.right === undefined ? {} : { rIns: Math.round(look.margins.right * 12_700) }),
  ...(look.margins?.bottom === undefined ? {} : { bIns: Math.round(look.margins.bottom * 12_700) }),
  ...(look.down === undefined ? {} : { anchor: down[look.down] }),
})
function lettered(body: Element, look: ShapeLook): Element {
  const { font } = look,
    run = (e: Element): Element =>
      font === undefined
        ? e
        : withChildren(
            withAttributes(e, {
              ...(font.size === undefined ? {} : { sz: Math.round(font.size * 100) }),
              ...(font.bold === undefined ? {} : { b: font.bold }),
              ...(font.italic === undefined ? {} : { i: font.italic }),
              ...(font.underline === undefined ? {} : { u: font.underline ? 'sng' : 'none' }),
            }),
            [
              ...elementsOf(e).filter((c) => c.name === 'a:ln'),
              ...(font.colour === undefined ? elementsOf(e).filter((c) => fills.has(c.name)) : [solid(font.colour)]),
              ...elementsOf(e).filter(
                (c) =>
                  c.name !== 'a:ln' &&
                  !fills.has(c.name) &&
                  !(font.name !== undefined && ['a:latin', 'a:ea', 'a:cs'].includes(c.name)),
              ),
              ...(font.name === undefined
                ? []
                : [element('a:latin', { typeface: font.name }), element('a:ea', { typeface: font.name })]),
            ],
          )
  return mapElements(body, (e) => {
    if (e.name === 'a:rPr' || e.name === 'a:endParaRPr') return run(e)
    if (e.name === 'a:pPr' && look.across !== undefined) return withAttributes(e, { algn: across[look.across] })
    if (e.name === 'a:bodyPr') return withAttributes(e, boxOf(look))
    return e
  })
}
export function dressed(shape: Element, look: ShapeLook): Element {
  return withChildren(
    shape,
    elementsOf(shape).map((part) => {
      if (part.name === 'xdr:txBody') return lettered(part, look)
      if (part.name !== 'xdr:spPr') return part
      const fill = elementsOf(part).find((e) => fills.has(e.name)),
        geometry = child(part, 'a:prstGeom') ?? child(part, 'a:custGeom'),
        line = child(part, 'a:ln'),
        lines = [look.line, look.lineWidth, look.dash, look.startArrow, look.endArrow].some((v) => v !== undefined),
        first = [placed(look, child(part, 'a:xfrm')), adjusted(look, geometry), filled(look, fill)],
        done = new Set(['a:xfrm', 'a:prstGeom', 'a:custGeom', 'a:ln'])
      return withChildren(part, [
        ...first.flatMap((e) => (e === undefined ? [] : [e])),
        ...(lines ? [outlined(look, line)] : line === undefined ? [] : [line]),
        ...elementsOf(part).filter((e) => !done.has(e.name) && !fills.has(e.name)),
      ])
    }),
  )
}
export const isLineKind = (kind: string | undefined): boolean => kind !== undefined && /Connector\d$|^line/.test(kind)
export const tooThin = (kind: string | undefined, width: number | undefined, height: number | undefined): boolean =>
  isLineKind(kind) ? Math.max(width ?? 4, height ?? 4) < 4 : Math.min(width ?? 4, height ?? 4) < 4
export const kindOf = (shape: Element | undefined): string | undefined =>
  attribute(child(child(shape, 'xdr:spPr'), 'a:prstGeom'), 'prst')
