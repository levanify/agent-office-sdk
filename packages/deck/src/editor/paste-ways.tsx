import type { ReactNode } from 'react'
import { Menu, usePart, type MenuItem } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import type { PasteWay } from './pasted-cells.ts'

const tables = { linked: 'Linked table', plain: 'Plain table', picture: 'Picture' } as const, ones = { linked: 'Linked number', plain: 'Plain number', picture: 'Picture' } as const
const itemFor = (view: DeckView, way: PasteWay, now: PasteWay, isOneCell: boolean): MenuItem => ({ says: (isOneCell ? ones : tables)[way], on: way === now, onPress: () => { view.pasted?.choose(way); view.takeKeys() } })
export function PasteWays({ view }: { readonly view: DeckView }): ReactNode {
  const ways = usePart(view.followers, 'state', () => view.pasted?.ways), way = usePart(view.followers, 'state', () => view.pasted?.way), isOneCell = usePart(view.followers, 'state', () => view.pasted?.isOneCell === true), x = usePart(view.followers, 'frame', () => view.pasted?.at?.x), y = usePart(view.followers, 'frame', () => view.pasted?.at?.y)
  if (ways === undefined || way === undefined || ways.length < 2 || x === undefined || y === undefined) return null
  return <div data-round="bar" className="ao-paste-ways" style={{ left: x, top: y }} onKeyDown={(event) => { if (event.key === 'Escape' && event.target instanceof Element && event.target.closest('[popover]') === null) { event.stopPropagation(); view.showPasted(undefined); view.takeKeys() } }}>
    <Menu says="Ways to paste" icon="paste" look="plain" items={ways.map((each) => itemFor(view, each, way, isOneCell))} />
  </div>
}
