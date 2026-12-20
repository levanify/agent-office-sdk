import type { Frame } from '@office/draw'

export interface Size { readonly width: number; readonly height: number }
export interface DeskPage extends Size { readonly index: number; readonly left: number; readonly top: number }
export interface Desk {
  readonly pages: readonly DeskPage[]
  readonly zoom: number
  readonly scale: number
  readonly wide: number
  readonly high: number
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly sharpness: number
}
export interface DeskAsk { readonly continuous?: boolean; readonly sizes: readonly Size[]; readonly zoom: number; readonly room: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }; readonly sharpness: number }
export const pixelsPerPoint = 96 / 72, pageGap = 16, deskEdge = 24
export const leastZoom = 0.25, mostZoom = 4

export function deskOf({ sizes, zoom, room, sharpness, continuous }: DeskAsk): Desk {
  const scale = zoom * pixelsPerPoint, whole = (n: number): number => Math.round(n * sharpness) / sharpness, widest = sizes.reduce((most, s) => Math.max(most, s.width), 0) * scale, wide = Math.max(room.width, Math.ceil(widest) + 2 * deskEdge)
  const gap = continuous === true ? 0 : pageGap
  let top = deskEdge
  const pages = sizes.map(({ width, height }, index): DeskPage => {
    const at = { index, left: whole((wide - width * scale) / 2), top: continuous === true ? top : whole(top), width: width * scale, height: height * scale }
    top += height * scale + gap
    return at
  })
  return { pages, zoom, scale, wide, high: Math.max(room.height, Math.ceil(top - gap + deskEdge)), x: room.x, y: room.y, width: room.width, height: room.height, sharpness }
}
export function pageAt({ pages }: Pick<Desk, 'pages'>, y: number): number {
  let low = 0, high = pages.length - 1
  while (low < high) { const middle = (low + high) >> 1, page = pages[middle]; if (page !== undefined && (page.top + page.height + (pages[middle + 1]?.top ?? page.top + page.height)) / 2 <= y) low = middle + 1; else high = middle }
  return low
}
export function pagesSeen(desk: Desk): readonly DeskPage[] {
  const first = pageAt(desk, desk.y), seen: DeskPage[] = []
  for (let i = first; i < desk.pages.length; i++) { const page = desk.pages[i]; if (page === undefined || page.top > desk.y + desk.height) break; if (page.top + page.height >= desk.y) seen.push(page) }
  return seen
}
export interface OnPage { readonly page: number; readonly x: number; readonly y: number }
export function pointOnPage(desk: Desk, at: { readonly x: number; readonly y: number }): OnPage | undefined {
  const x = at.x + desk.x, y = at.y + desk.y, page = desk.pages[pageAt(desk, y)]
  return page === undefined ? undefined : { page: page.index, x: (x - page.left) / desk.scale, y: Math.max(0, Math.min(page.height, y - page.top)) / desk.scale }
}
export function frameOnDesk({ pages, scale }: Desk, page: number, { x, y, width, height }: Frame): Frame | undefined {
  const on = pages[page]
  return on === undefined ? undefined : { x: on.left + x * scale, y: on.top + y * scale, width: width * scale, height: height * scale }
}
export function scrollToShow(desk: Desk, frame: Frame, gap = 28): { readonly x: number; readonly y: number } | undefined {
  const along = (from: number, long: number, at: number, room: number): number => (long + 2 * gap >= room || from - gap < at ? from - gap : from + long + gap > at + room ? from + long + gap - room : at)
  const x = desk.wide <= desk.width ? desk.x : Math.max(0, along(frame.x, frame.width, desk.x, desk.width)), seen = frame.y - gap >= desk.y && frame.y + frame.height + gap <= desk.y + desk.height, y = seen ? desk.y : Math.max(0, along(frame.y, frame.height, desk.y, desk.height))
  return Math.abs(x - desk.x) < 1 && Math.abs(y - desk.y) < 1 ? undefined : { x, y }
}
export interface Held extends OnPage { readonly across: number; readonly down: number }
export function heldAt(desk: Desk, at: { readonly x: number; readonly y: number }): Held | undefined {
  const on = pointOnPage(desk, at)
  return on === undefined ? undefined : { ...on, across: at.x, down: at.y }
}
export function scrollForHeld(desk: Desk, held: Held): { readonly x: number; readonly y: number } {
  const page = desk.pages[Math.min(held.page, desk.pages.length - 1)]
  return page === undefined ? { x: 0, y: 0 } : { x: Math.max(0, page.left + held.x * desk.scale - held.across), y: Math.max(0, page.top + held.y * desk.scale - held.down) }
}
