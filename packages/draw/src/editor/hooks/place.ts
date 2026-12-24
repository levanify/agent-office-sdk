import type { Frame } from '../../model/drawing.ts'

export function pointIn(
  element: Element,
  event: { readonly clientX: number; readonly clientY: number },
): { readonly x: number; readonly y: number } {
  const box = element.getBoundingClientRect()
  return { x: event.clientX - box.left, y: event.clientY - box.top }
}
export function frameIn(root: Element, element: Element): Frame {
  const outer = root.getBoundingClientRect(),
    box = element.getBoundingClientRect()
  return { x: box.left - outer.left, y: box.top - outer.top, width: box.width, height: box.height }
}
export function onPage(
  element: Element,
  { x, y }: { readonly x: number; readonly y: number },
): { readonly x: number; readonly y: number } {
  const box = element.getBoundingClientRect()
  return { x: box.left + x, y: box.top + y }
}
export interface Scrolled {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}
export const scrolledTo = (element: Element): Scrolled => ({
  x: element.scrollLeft,
  y: element.scrollTop,
  width: element.clientWidth,
  height: element.clientHeight,
})
export function scrollTo(element: Element, x: number, y: number): void {
  if (Math.abs(element.scrollLeft - x) >= 0.5) element.scrollLeft = x
  if (Math.abs(element.scrollTop - y) >= 0.5) element.scrollTop = y
}
export function sizeTo(element: HTMLElement, width: number, height: number): void {
  element.style.width = `${width}px`
  element.style.height = `${height}px`
}
export function bringIntoView(element: Element | null): void {
  element?.scrollIntoView({ block: 'nearest' })
}
export const isApple = (): boolean => /Mac|iPhone|iPad/.test(navigator.platform)
export function letterAt(
  element: Element,
  event: { readonly clientX: number; readonly clientY: number },
): number | undefined {
  const at = document.caretPositionFromPoint(event.clientX, event.clientY)
  if (at === null || !element.contains(at.offsetNode)) return undefined
  const before = document.createRange()
  before.selectNodeContents(element)
  before.setEnd(at.offsetNode, at.offset)
  return before.toString().length
}
