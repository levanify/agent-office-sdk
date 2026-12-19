import type { ReactNode } from 'react'
import { usePart, WaysToPaste } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'

export function PasteWays({ view }: { readonly view: DeckView }): ReactNode {
  const ways = usePart(view.followers, 'state', () => view.pasted?.ways), way = usePart(view.followers, 'state', () => view.pasted?.way), isOneCell = usePart(view.followers, 'state', () => view.pasted?.isOneCell === true), x = usePart(view.followers, 'frame', () => view.pasted?.at?.x), y = usePart(view.followers, 'frame', () => view.pasted?.at?.y)
  if (ways === undefined || way === undefined || ways.length < 2 || x === undefined || y === undefined) return null
  return <WaysToPaste ways={ways} way={way} isOneCell={isOneCell} at={{ x, y }} onChoose={(each) => { view.pasted?.choose(each); view.takeKeys() }} onLeave={() => { view.showPasted(undefined); view.takeKeys() }} />
}
