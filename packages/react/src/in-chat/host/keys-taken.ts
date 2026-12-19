const boxOf = (element: HTMLElement): HTMLElement => element.ownerDocument.documentElement
type Takes = HTMLInputElement | HTMLTextAreaElement
export function takesKeys(element: Takes | null): () => void {
  if (element === null) return () => undefined
  const before = element.ownerDocument.activeElement
  element.focus({ preventScroll: true })
  element.setSelectionRange(element.value.length, element.value.length)
  bringInSight(element)
  return () => {
    const now = element.ownerDocument.activeElement, isFree = now === null || now === element || now === element.ownerDocument.body || now === boxOf(element)
    if (isFree && before instanceof HTMLElement && before.isConnected) before.focus({ preventScroll: true })
  }
}
export function bringInSight(element: HTMLElement | null): void {
  const scroller = element?.closest('[data-scrolls]')
  if (element === null || scroller === null || scroller === undefined) return
  const its = element.getBoundingClientRect(), room = scroller.getBoundingClientRect(), head = Number(scroller.getAttribute('data-head') ?? 0), side = Number(scroller.getAttribute('data-side') ?? 0), air = 8
  const above = its.top - room.top - head - air, below = its.bottom - room.bottom + air, before = its.left - room.left - side - air, after = its.right - room.right + air
  if (above < 0) scroller.scrollTop += above; else if (below > 0) scroller.scrollTop += Math.min(below, above)
  if (before < 0) scroller.scrollLeft += before; else if (after > 0) scroller.scrollLeft = wholeColumnFrom(scroller, scroller.scrollLeft + after, scroller.scrollLeft + before + air, side)
}
function wholeColumnFrom(scroller: Element, least: number, most: number, side: number): number {
  const starts = [...scroller.querySelectorAll<HTMLElement>('[data-column]')].map((column) => column.offsetLeft - side)
  return starts.find((at) => at >= least && at <= most) ?? Math.min(least, most)
}
export const hasLeft = (element: HTMLElement): boolean => element.ownerDocument.activeElement !== element
export const spotUnder = (target: EventTarget): string | undefined => (target instanceof Element ? target.closest('[data-at]')?.getAttribute('data-at') ?? undefined : undefined)
