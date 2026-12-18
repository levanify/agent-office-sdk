import type { KeyboardEvent } from 'react'

export const wayRound = 'F6 goes to the next part of the editor, Shift and F6 to the part before'
const takesKeys = 'button:enabled, input:enabled, select:enabled, textarea:enabled, a[href], [tabindex="0"]'
export function goRound(event: KeyboardEvent<HTMLElement>, toThePage: () => void): void {
  const { target, currentTarget: root } = event
  if (event.key !== 'F6' || event.defaultPrevented || event.ctrlKey || event.metaKey || event.altKey || event.nativeEvent.isComposing || !(target instanceof Element) || target.closest('dialog, [popover]') !== null) return
  const parts = [...root.querySelectorAll<HTMLElement>('[data-round]')], inside = parts.findIndex((part) => part.contains(target)), here = inside === -1 ? parts.findIndex((part) => part.dataset['round'] === 'page') : inside, order = event.shiftKey ? [...parts.slice(here + 1), ...parts.slice(0, Math.max(0, here))].toReversed() : [...parts.slice(here + 1), ...parts.slice(0, Math.max(0, here))]
  event.preventDefault()
  for (const part of order) {
    if (part.dataset['round'] === 'page') { toThePage(); return }
    const first = [part, ...part.querySelectorAll<HTMLElement>(takesKeys)].filter((element) => element.matches(takesKeys)).find((element) => element.checkVisibility())
    if (first !== undefined) { first.focus(); return }
  }
}
