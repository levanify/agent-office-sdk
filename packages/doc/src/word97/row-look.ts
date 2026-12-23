import { element, type Element } from '@office/ooxml'
import { put, setting } from '../model/tree.ts'
import type { Setting, Settings } from './changes.ts'
import { table as codes } from './codes.data.ts'
import { borderAt, oldBorderAt, oldShadeAt, shadeAt } from './lines-and-colours.ts'
import type { Stream } from './stream.ts'

export interface OldCell {
  readonly from: number
  readonly to: number
  readonly joins: 'start' | 'left' | undefined
  readonly look: Element
}
export interface OldRow {
  readonly cells: readonly OldCell[]
  readonly look: Element
  readonly align: string | undefined
  readonly left: number
  readonly gap: number
  readonly borders: readonly Element[]
  readonly rightToLeft: boolean
}
const cellSides = ['w:top', 'w:left', 'w:bottom', 'w:right'] as const,
  tableSides = ['w:top', 'w:left', 'w:bottom', 'w:right', 'w:insideH', 'w:insideV'] as const,
  verticals = ['top', 'center', 'bottom'] as const,
  aligns = ['left', 'center', 'right'] as const
interface Shape {
  readonly edges: readonly number[]
  readonly cells: readonly (Stream | undefined)[]
}
function shapeOf(value: Stream): Shape | undefined {
  if (value.length < 1) return undefined
  const count = value.byte(0),
    from = 1 + 2 * (count + 1)
  if (count === 0 || count > 63 || !value.holds(1, 2 * (count + 1))) return undefined
  return {
    edges: Array.from({ length: count + 1 }, (_, i) => value.short(1 + 2 * i)),
    cells: Array.from({ length: count }, (_, i) =>
      value.holds(from + 20 * i, 20) ? value.part(from + 20 * i, 20) : undefined,
    ),
  }
}
type Sides = ReadonlyMap<string, Element>
function sidesOver(all: readonly Sides[], value: Stream, isNew: boolean): readonly Sides[] {
  if (value.length < 3 + (isNew ? 8 : 4)) return all
  const from = value.byte(0),
    to = value.byte(1),
    which = value.byte(2)
  return all.map((sides, i) =>
    i < from || i >= to
      ? sides
      : new Map([
          ...sides,
          ...cellSides.flatMap((side, bit): readonly (readonly [string, Element])[] => {
            const line =
              (which & (1 << bit)) === 0 ? undefined : isNew ? borderAt(side, value, 3) : oldBorderAt(side, value, 3)
            return line === undefined ? [] : [[side, line]]
          }),
        ]),
  )
}
function shadesOver(settings: Settings, count: number): readonly (Element | undefined)[] {
  const out: (Element | undefined)[] = Array.from({ length: count })
  const old = settings.findLast((one) => one.code === codes.oldShade)?.value
  if (old !== undefined) for (let i = 0; i < count; i++) out[i] = oldShadeAt(old, 2 * i)
  for (const [code, first] of [
    [codes.shade, 0],
    [codes.moreShade, 22],
    [codes.lastShade, 44],
  ] as const) {
    const value = settings.findLast((one) => one.code === code)?.value
    if (value !== undefined)
      for (let i = 0; value.holds(10 * i, 10) && first + i < count; i++)
        out[first + i] = shadeAt(value, 10 * i) ?? out[first + i]
  }
  return out
}
const merged = (flags: number): Element | undefined =>
  (flags & 0x20) === 0 ? undefined : (flags & 0x40) === 0 ? element('w:vMerge') : setting('w:vMerge', 'restart')
export function rowOf(settings: Settings): OldRow | undefined {
  const said = (code: number): Setting['value'] | undefined => settings.findLast((one) => one.code === code)?.value,
    value = said(codes.shape),
    shape = value === undefined ? undefined : shapeOf(value)
  if (shape === undefined) return undefined
  const count = shape.cells.length,
    ownSides = shape.cells.map((cell): Sides => {
      const own = new Map<string, Element>()
      if (cell !== undefined)
        cellSides.forEach((side, i) => {
          const line = oldBorderAt(side, cell, 4 + 4 * i)
          if (line !== undefined && line.attributes['w:val'] !== 'nil') own.set(side, line)
        })
      return own
    }),
    shades = shadesOver(settings, count),
    upright = shape.cells.map((cell) => verticals[((cell?.word(0) ?? 0) >> 7) & 3])
  let sides: readonly Sides[] = ownSides
  for (const one of settings) {
    if (one.code === codes.oneCell || one.code === codes.oneOldCell)
      sides = sidesOver(sides, one.value, one.code === codes.oneCell)
    if (one.code === codes.vertical && one.value.length >= 3)
      for (let i = one.value.byte(0); i < Math.min(count, one.value.byte(1)); i++)
        upright[i] = verticals[one.value.byte(2)]
  }
  const cells = shape.cells.map((cell, i): OldCell => {
    const from = shape.edges[i] ?? 0,
      to = Math.max(from, shape.edges[i + 1] ?? from),
      flags = cell?.word(0) ?? 0,
      shade = shades[i],
      vertical = upright[i],
      up = merged(flags)
    let look = element('w:tcPr', {}, [element('w:tcW', { 'w:w': to - from, 'w:type': 'dxa' })])
    if (up !== undefined) look = put(look, up)
    const lines = cellSides.flatMap((side) => sides[i]?.get(side) ?? [])
    if (lines.length > 0) look = put(look, element('w:tcBorders', {}, lines))
    if (shade !== undefined) look = put(look, shade)
    if ((flags & 0x2000) !== 0) look = put(look, element('w:noWrap'))
    const turned = (flags >> 2) & 7
    if (turned === 1 || turned === 3) look = put(look, setting('w:textDirection', turned === 1 ? 'tbRl' : 'btLr'))
    if (vertical !== undefined && vertical !== 'top') look = put(look, setting('w:vAlign', vertical))
    return { from, to, joins: (flags & 3) === 2 ? 'left' : (flags & 1) !== 0 ? 'start' : undefined, look }
  })
  let look = element('w:trPr')
  const height = said(codes.height)?.short(0) ?? 0,
    whole = said(codes.whole) ?? said(codes.oldWhole)
  if (whole !== undefined && whole.byte(0) !== 0) look = put(look, element('w:cantSplit'))
  if (height !== 0)
    look = put(look, element('w:trHeight', { 'w:val': Math.abs(height), 'w:hRule': height < 0 ? 'exact' : 'atLeast' }))
  if ((said(codes.heading)?.byte(0) ?? 0) !== 0) look = put(look, element('w:tblHeader'))
  const borders = said(codes.borders),
    oldBorders = said(codes.oldBorders)
  return {
    cells,
    look,
    align: aligns[(said(codes.align) ?? said(codes.oldAlign))?.word(0) ?? 0],
    left: shape.edges[0] ?? 0,
    gap: said(codes.gapHalf)?.word(0) ?? 0,
    rightToLeft: (said(codes.rightToLeft)?.word(0) ?? 0) !== 0,
    borders: tableSides.flatMap((side, i) => {
      const line =
        borders === undefined
          ? oldBorders === undefined
            ? undefined
            : oldBorderAt(side, oldBorders, 4 * i)
          : borders.holds(8 * i, 8)
            ? borderAt(side, borders.part(8 * i, 8))
            : undefined
      return line === undefined ? [] : [line]
    }),
  }
}
