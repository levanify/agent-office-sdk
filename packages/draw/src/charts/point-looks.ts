import { child, elementsOf, type Element } from '@office/ooxml'
import { valueOf } from './assembled.ts'
import type { Dots, Line } from './chart-spec.ts'
import { seriesColour } from './defaults.ts'
import { solid } from './looks.ts'
import { shadeOf, type ChartTheme, type Shade } from './theme-colours.ts'

export const seriesShade = (number: number, theme: ChartTheme): Shade =>
  shadeOf(solid(seriesColour(number)), theme) ?? { colour: '#000000', opacity: 1 }
export interface PointLook {
  readonly look: Element | undefined
  readonly usual: Shade
  readonly marker: Element | undefined
  readonly apart: number
}
export interface SeriesLooks {
  readonly usual: Shade
  readonly point: (key: number, row: number) => PointLook
}
export type Varying = boolean | readonly number[]
export function looksOf(s: Line | Dots, varied: Varying, theme: ChartTheme): SeriesLooks {
  const usual = seriesShade(s.number, theme),
    points = new Map(s.points.map((p) => [p.key, p.parts])),
    all = Number(s.kept.find((e) => e.name === 'c:explosion')?.attributes['val'] ?? 0)
  return {
    usual,
    point: (key, row) => {
      const parts = points.get(key),
        apart = parts?.find((e) => e.name === 'c:explosion')
      return {
        look: parts?.find((e) => e.name === 'c:spPr') ?? s.look,
        usual: varied === false ? usual : seriesShade(varied === true ? row : (varied[row] ?? row), theme),
        marker: parts?.find((e) => e.name === 'c:marker') ?? s.marker,
        apart: apart === undefined ? all : Number(apart.attributes['val'] ?? 0),
      }
    },
  }
}
const automatic = ['diamond', 'square', 'triangle', 'x', 'star', 'circle'] as const
export const symbolOf = (marker: Element | undefined, number: number, shown: boolean): string => {
  const said = valueOf(marker, 'c:symbol')
  return said !== undefined && said !== 'auto'
    ? said
    : shown
      ? (automatic[number % automatic.length] ?? 'circle')
      : 'none'
}
export const symbolSize = (marker: Element | undefined): number => Number(valueOf(marker, 'c:size') ?? 5)
const half = 0.5522847498
export function circle(x: number, y: number, r: number): string {
  const k = r * half
  return `M${x + r} ${y}C${x + r} ${y + k} ${x + k} ${y + r} ${x} ${y + r}C${x - k} ${y + r} ${x - r} ${y + k} ${x - r} ${y}C${x - r} ${y - k} ${x - k} ${y - r} ${x} ${y - r}C${x + k} ${y - r} ${x + r} ${y - k} ${x + r} ${y}Z`
}
export function symbolPath(
  symbol: string,
  x: number,
  y: number,
  size: number,
): { readonly path: string; readonly open: boolean } | undefined {
  const r = size / 2
  switch (symbol) {
    case 'none':
      return undefined
    case 'square':
    case 'picture':
      return { path: `M${x - r} ${y - r}H${x + r}V${y + r}H${x - r}Z`, open: false }
    case 'diamond':
      return { path: `M${x} ${y - r}L${x + r} ${y}L${x} ${y + r}L${x - r} ${y}Z`, open: false }
    case 'triangle':
      return { path: `M${x} ${y - r}L${x + r} ${y + r}H${x - r}Z`, open: false }
    case 'x':
      return { path: `M${x - r} ${y - r}L${x + r} ${y + r}M${x + r} ${y - r}L${x - r} ${y + r}`, open: true }
    case 'plus':
      return { path: `M${x} ${y - r}V${y + r}M${x - r} ${y}H${x + r}`, open: true }
    case 'star':
      return {
        path: `M${x - r} ${y - r}L${x + r} ${y + r}M${x + r} ${y - r}L${x - r} ${y + r}M${x} ${y - r}V${y + r}`,
        open: true,
      }
    case 'dash':
      return { path: `M${x - r} ${y - r / 4}H${x + r}V${y + r / 4}H${x - r}Z`, open: false }
    case 'dot':
      return { path: circle(x, y, r / 2), open: false }
    default:
      return { path: circle(x, y, r), open: false }
  }
}
export const hasLine = (look: Element | undefined, usual: boolean): boolean => {
  const line = child(look, 'a:ln')
  return line === undefined ? usual : !elementsOf(line).some((e) => e.name === 'a:noFill')
}
