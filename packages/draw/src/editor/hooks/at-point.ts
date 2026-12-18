export const openAt = (x: number, y: number) => (box: HTMLDivElement): (() => void) => {
  box.showPopover()
  const { width, height } = box.getBoundingClientRect(), page = document.documentElement
  box.style.left = `${Math.max(4, Math.min(x, page.clientWidth - width - 4))}px`
  box.style.top = `${Math.max(4, y + height > page.clientHeight - 4 ? Math.max(4, y - height) : y)}px`
  box.querySelector<HTMLElement>('button:not(:disabled)')?.focus()
  return () => { if (box.matches(':popover-open')) box.hidePopover() }
}
export function moveAmong(box: HTMLElement, by: number): void {
  const items = [...box.querySelectorAll<HTMLElement>('button:not(:disabled)')], now = items.findIndex((item) => item === document.activeElement)
  items[(now + by + items.length) % items.length]?.focus()
}
