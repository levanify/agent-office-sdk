import { child, element, elementsOf, type Element } from '@office/ooxml'
import { isColour, type Palette } from './colour.ts'
import type { Surroundings } from './inherit.ts'
import { fillIn, readFill, type Fill } from './read-fill.ts'
import { readLine, themedFill, themedLine, type Line } from './read-look.ts'

export const sides = ['left', 'right', 'top', 'bottom'] as const
export type SideName = (typeof sides)[number]
export type Border = Line | 'none'
export interface CellLook { readonly fill: Fill | undefined; readonly words: Element | undefined; readonly borders: Readonly<Record<SideName, Border | undefined>>; readonly layers: Readonly<Record<SideName, number>> }
export interface TableShape { readonly rows: number; readonly columns: number; readonly settings: Element | undefined; readonly style: Element | undefined }
const isOn = (e: Element | undefined, name: string): boolean => e?.attributes[name] === '1' || e?.attributes[name] === 'true'

interface Region { readonly part: string; readonly top: boolean; readonly bottom: boolean; readonly left: boolean; readonly right: boolean }
function regions({ rows, columns, settings }: TableShape, row: number, column: number): readonly Region[] {
  const on = { top: isOn(settings, 'firstRow'), bottom: isOn(settings, 'lastRow'), left: isOn(settings, 'firstCol'), right: isOn(settings, 'lastCol') }, at = { top: row === 0, bottom: row === rows - 1, left: column === 0, right: column === columns - 1 }
  const across = { top: true, bottom: true, left: at.left, right: at.right }, down = { top: at.top, bottom: at.bottom, left: true, right: true }, one = { top: true, bottom: true, left: true, right: true }
  const header = on.top && at.top, footer = on.bottom && at.bottom, out: Region[] = [{ part: 'a:wholeTbl', ...at }]
  if (isOn(settings, 'bandCol') && !(on.left && at.left) && !(on.right && at.right)) out.push({ part: (column - (on.left ? 1 : 0)) % 2 === 0 ? 'a:band1V' : 'a:band2V', ...down })
  if (isOn(settings, 'bandRow') && !header && !footer) out.push({ part: (row - (on.top ? 1 : 0)) % 2 === 0 ? 'a:band1H' : 'a:band2H', ...across })
  if (on.left && at.left) out.push({ part: 'a:firstCol', ...down })
  if (on.right && at.right) out.push({ part: 'a:lastCol', ...down })
  if (footer) out.push({ part: 'a:lastRow', ...across })
  if (header) out.push({ part: 'a:firstRow', ...across })
  if (header && on.left && at.left) out.push({ part: 'a:nwCell', ...one })
  if (header && on.right && at.right) out.push({ part: 'a:neCell', ...one })
  if (footer && on.left && at.left) out.push({ part: 'a:swCell', ...one })
  if (footer && on.right && at.right) out.push({ part: 'a:seCell', ...one })
  return out
}
function wordsOf(style: Element | undefined): Element | undefined {
  if (style === undefined) return undefined
  const { b, i } = style.attributes, colour = elementsOf(style).find(isColour), face = child(style, 'a:fontRef')?.attributes['idx']
  const given = { ...(b === 'on' || b === 'off' ? { b: b === 'on' ? '1' : '0' } : {}), ...(i === 'on' || i === 'off' ? { i: i === 'on' ? '1' : '0' } : {}) }
  return element('a:defRPr', given, [colour === undefined ? undefined : element('a:solidFill', {}, [colour]), face === 'major' || face === 'minor' ? element('a:latin', { typeface: face === 'major' ? '+mj-lt' : '+mn-lt' }) : undefined])
}
const together = (under: Element | undefined, over: Element | undefined): Element | undefined => {
  if (under === undefined || over === undefined) return over ?? under
  const names = new Set(elementsOf(over).map((e) => e.name))
  return element('a:defRPr', { ...under.attributes, ...over.attributes }, [...elementsOf(under).filter((e) => !names.has(e.name)), ...elementsOf(over)])
}
export function cellLook(table: TableShape, row: number, column: number, around: Surroundings, palette: Palette): CellLook {
  let fill: Fill | undefined, words: Element | undefined
  const borders: Record<SideName, Border | undefined> = { left: undefined, right: undefined, top: undefined, bottom: undefined }, layers: Record<SideName, number> = { left: 0, right: 0, top: 0, bottom: 0 }
  for (const [layer, region] of regions(table, row, column).entries()) {
    const part = child(table.style, region.part), look = child(part, 'a:tcStyle'), edges = child(look, 'a:tcBdr'), own = fillIn(child(look, 'a:fill'))
    words = together(words, wordsOf(child(part, 'a:tcTxStyle')))
    fill = own !== undefined ? readFill(own, palette) : themedFill(child(look, 'a:fillRef'), around, palette) ?? fill
    for (const side of sides) {
      const holder = child(edges, region[side] ? `a:${side}` : side === 'left' || side === 'right' ? 'a:insideV' : 'a:insideH'), line = child(holder, 'a:ln'), reference = child(holder, 'a:lnRef')
      if (line !== undefined) borders[side] = readLine(line, palette) ?? 'none'
      else if (reference !== undefined) borders[side] = themedLine(reference, around, palette) ?? 'none'
      if (line !== undefined || reference !== undefined) layers[side] = layer
    }
  }
  return { fill, words, borders, layers }
}
export const cellSides: Readonly<Record<SideName, string>> = { left: 'a:lnL', right: 'a:lnR', top: 'a:lnT', bottom: 'a:lnB' } as const
export function ownBorder(settings: Element | undefined, side: SideName, palette: Palette): Border | undefined {
  const e = child(settings, cellSides[side])
  return e === undefined || fillIn(e) === undefined ? undefined : readLine(e, palette) ?? 'none'
}
