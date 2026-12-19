import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { moveAmong, openAt } from './hooks/at-point.ts'
import { MenuItems, type MenuItem } from './menu.tsx'

export function MenuAt({ says, x, y, items, onClose }: { readonly says: string; readonly x: number; readonly y: number; readonly items: readonly MenuItem[]; readonly onClose: () => void }): ReactNode {
  const [open] = useState(() => openAt(x, y))
  const press = (event: KeyboardEvent<HTMLElement>): void => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return
    event.preventDefault()
    moveAmong(event.currentTarget, event.key === 'ArrowDown' ? 1 : -1)
  }
  return <div ref={open} popover="auto" role="menu" aria-label={says} tabIndex={-1} className="ao-over ao-menu ao-at-point" onKeyDown={press} onToggle={(event) => { if (event.newState === 'closed') onClose() }}><MenuItems items={items.map((item) => ({ ...item, onPress: () => { onClose(); item.onPress() } }))} /></div>
}
