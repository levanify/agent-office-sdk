import type { ReactNode } from 'react'
import { Menu } from './menu.tsx'

export type PasteWay = 'linked' | 'plain' | 'picture'
const tables = { linked: 'Linked table', plain: 'Plain table', picture: 'Picture' } as const, ones = { linked: 'Linked number', plain: 'Plain number', picture: 'Picture' } as const
interface Ways { readonly ways: readonly PasteWay[]; readonly way: PasteWay; readonly isOneCell: boolean; readonly at: { readonly x: number; readonly y: number }; readonly onChoose: (way: PasteWay) => void; readonly onLeave: () => void }
export function WaysToPaste({ ways, way, isOneCell, at, onChoose, onLeave }: Ways): ReactNode {
  return <div data-round="bar" className="ao-ways-to-paste" style={{ left: at.x, top: at.y }} onKeyDown={(event) => { if (event.key === 'Escape' && event.target instanceof Element && event.target.closest('[popover]') === null) { event.stopPropagation(); onLeave() } }}>
    <Menu says="Ways to paste" icon="paste" look="plain" items={ways.map((each) => ({ says: (isOneCell ? ones : tables)[each], on: each === way, onPress: () => { onChoose(each) } }))} />
  </div>
}
