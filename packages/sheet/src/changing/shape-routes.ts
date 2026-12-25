import { element, type Element } from '@office/ooxml'

export const sides = ['left', 'top', 'right', 'bottom'] as const
export type Side = (typeof sides)[number]
export const routes = ['straight', 'elbow', 'curved'] as const
export type Route = (typeof routes)[number]
export interface Port {
  readonly x: number
  readonly y: number
  readonly side: Side
}
export interface Path {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly kind: string
  readonly transform: Element
  readonly bend: number | undefined
}
const gap = 228_600,
  quarter = 5_400_000
const lies = (side: Side): boolean => side === 'left' || side === 'right'
const outward = (side: Side): 1 | -1 => (side === 'right' || side === 'bottom' ? 1 : -1)

export function routeBetween(route: Route, a: Port, b: Port): Path {
  const x = Math.min(a.x, b.x),
    y = Math.min(a.y, b.y),
    back = route !== 'straight' && a.side === b.side,
    width = Math.max(back && lies(a.side) ? 12_700 : 0, Math.abs(a.x - b.x)),
    height = Math.max(back && !lies(a.side) ? 12_700 : 0, Math.abs(a.y - b.y))
  const box = (rot: number, flipH: boolean, flipV: boolean, wide: number, high: number): Element =>
    element('a:xfrm', { ...(rot === 0 ? {} : { rot }), flipH, flipV }, [
      element('a:off', { x: Math.round(x + (width - wide) / 2), y: Math.round(y + (height - high) / 2) }),
      element('a:ext', { cx: wide, cy: high }),
    ])
  const place = { x, y, width, height }
  if (route === 'straight')
    return {
      ...place,
      kind: 'straightConnector1',
      transform: box(0, b.x < a.x, b.y < a.y, width, height),
      bend: undefined,
    }
  const word = route === 'elbow' ? 'bentConnector' : 'curvedConnector',
    along = lies(a.side),
    turned = along !== lies(b.side),
    reach = along ? width : height,
    ahead = along ? b.x - a.x : b.y - a.y
  const transform = along
    ? box(0, b.x < a.x, b.y < a.y, width, height)
    : ahead >= 0
      ? box(quarter, false, b.x > a.x, height, width)
      : box(3 * quarter, false, b.x < a.x, height, width)
  const way = ahead >= 0 ? 1 : -1,
    past = (back ? Math.max(0, outward(a.side) * ahead) + gap : 0) * outward(a.side) * way
  return {
    ...place,
    kind: `${word}${turned ? 2 : 3}`,
    transform,
    bend: back ? Math.round((past / Math.max(1, reach)) * 100_000) : undefined,
  }
}
